"""Главный оркестратор софта для Octo Browser."""
from concurrent.futures import ThreadPoolExecutor
import random
import signal
import threading
import time
import uuid

from playwright.sync_api import sync_playwright
import requests

import config as C
from excel_db import ExcelDB, Row
from logger import log
from module.auth_module import AuthQRError, run_authorization
from module.brand_module import (
    _find_matching_claim_item,
    _get_claim_lookup,
    append_brand_task_line,
    find_brand_row_by_channel,
    find_brand_row_strict,
    load_brand1_tasks,
    load_brand2_tasks,
    load_check_3f_tasks,
    remove_brand_task_line,
    run_brand1_task,
    run_brand2_task,
    update_brand_row,
)
from module.claim_module import (
    ClaimNoAccountError,
    check_channel_3f_tristate,
    compact_claim_sheet,
    run_claim,
)
from module.cookie_robot import run_cookie_farm
from module.error_handler import (
    capture_error,
    detect_network_error_page,
    is_network_error_exception,
)
from module.manual_recorder import is_manual_takeover_requested, wait_if_manual_takeover
from module.proxy_manager import prepare_proxy, to_octo_proxy
from octo_api import OctoClient, OctoError
from panel_api import (
    PANEL_COMMAND_KINDS,
    PANEL_TXT_HEADER,
    HeartbeatThread,
    LeaseRenewer,
    PanelAPIError,
    PanelClient,
    PanelStateStore,
    build_channel_sync_item,
    flush_pending_results,
    format_brand1_line,
    format_brand2_line,
    lookup_profile_email,
    make_panel_scope_key,
    parse_iso_utc_timestamp,
    parse_panel_job,
    sanitize_panel_id,
    submit_panel_result,
)

_STOP_EVENT = threading.Event()


def _install_signal_handlers():
    def _on_sig(signum, frame):
        _STOP_EVENT.set()

    for sig_name in ("SIGINT", "SIGTERM"):
        sig = getattr(signal, sig_name, None)
        if sig is not None:
            try:
                signal.signal(sig, _on_sig)
            except Exception:
                pass


def _stop_requested() -> bool:
    return _STOP_EVENT.is_set() or C.STOP_FLAG_FILE.exists()


def _stop_after_thread_requested() -> bool:
    return _stop_requested() or C.STOP_AFTER_THREAD_FILE.exists()


def _sleep_interruptible(seconds: float) -> bool:
    """Спит до `seconds` сек. Возвращает True, если поступил сигнал остановки."""
    end = time.time() + max(0.0, float(seconds))
    while time.time() < end:
        if _stop_requested():
            return True
        time.sleep(min(0.4, max(0.05, end - time.time())))
    return _stop_requested()


def _close_extra_browser_tabs(ctx, keep_page, tag: str):
    """Сразу закрывает все лишние открытые вкладки браузера, оставляя только одну рабочую вкладку."""
    closed = 0
    for p in list(ctx.pages):
        if p == keep_page:
            continue
        try:
            p.close(run_before_unload=False)
            closed += 1
        except Exception:
            pass
    if closed:
        log(f"{tag} закрыл лишние вкладки при старте: {closed}")


def _minimize_browser_window(ctx, page, tag: str):
    """Сворачивает окно браузера через CDP."""
    try:
        cdp = ctx.new_cdp_session(page)
        win_info = cdp.send("Browser.getWindowForTarget")
        win_id = win_info.get("windowId")
        if win_id is not None:
            cdp.send("Browser.setWindowBounds", {
                "windowId": win_id,
                "bounds": {"windowState": "minimized"},
            })
    except Exception:
        pass


def _reopen_fresh_tab(ctx, old_page, tag: str, minimize: bool = False):
    """Открывает новую чистую вкладку и закрывает старую (вместе со всеми лишними вкладками)
    для повторной попытки при сетевой ошибке загрузки страницы (This site can't be reached / ERR_SOCKS_CONNECTION_FAILED)."""
    new_page = ctx.new_page()
    new_page.set_default_timeout(60_000)
    for p in list(ctx.pages):
        if p == new_page:
            continue
        try:
            p.close(run_before_unload=False)
        except Exception:
            pass
    if minimize:
        _minimize_browser_window(ctx, new_page, tag)
    else:
        try:
            new_page.bring_to_front()
        except Exception:
            pass
    time.sleep(2.5)
    return new_page


_MODE_SUCCESS_LABELS = {
    "cookie": "успешный нагул куки",
    "autoriz": "успешная авторизация",
    "claim": "успешная добыча",
    "brand1": "успешная выдача brand1",
    "brand2": "успешная передача brand2",
}


def _success_label_for_mode(mode: str) -> str:
    return _MODE_SUCCESS_LABELS.get(str(mode or "").strip().lower(), "поток успешно завершён")


def _format_row_summary_label(row: Row) -> str:
    resolved = (getattr(row, "_resolved_profile_name", "") or "").strip()
    name = (row.profile or resolved or (row.profile_id[:8] if row.profile_id else "")).strip()
    num = str(row.num or row.excel_row).strip()
    if name:
        return f"#{num} {name}"
    return f"строка #{num}"


def _format_brand_task_summary_label(task: dict) -> str:
    saved = (task.get("_profile_label") or "").strip()
    if saved:
        return saved
    ch_id = str(task.get("channel") or "").strip()
    pid = str(task.get("profile_id") or "").strip()
    line_no = task.get("line_no", "?")
    if pid and ch_id:
        return f"#{line_no} {pid[:8]} ({ch_id})"
    return f"#{line_no} {ch_id or pid or 'без названия'}"


def _log_run_summary(
    items: list,
    results: list[bool],
    label_fn,
    header_prefix: str = "=== ИТОГО",
):
    """Выводит итоговую строку и список всех обработанных профилей (успешные и неуспешные)."""
    ok_lines: list[str] = []
    fail_lines: list[str] = []
    skipped_lines: list[str] = []

    for item, ok in zip(items, results):
        label = label_fn(item)
        is_skipped = (
            bool(item.get("_skipped_by_stop", False))
            if isinstance(item, dict)
            else bool(getattr(item, "_skipped_by_stop", False))
        )
        if is_skipped:
            skipped_lines.append(f"  [~] {label} — пропущен (остановка)")
        elif ok:
            ok_lines.append(f"  [+] {label} — успешно")
        else:
            extra = ""
            if not isinstance(item, dict):
                st = (getattr(item, "status", "") or "").strip().lower()
                if st and st not in ("bad", "good"):
                    extra = f" ({st})"
            fail_lines.append(f"  [-] {label} — не успешно{extra}")

    ok_cnt = len(ok_lines)
    fail_cnt = len(fail_lines)
    skip_cnt = len(skipped_lines)
    total_cnt = ok_cnt + fail_cnt
    skip_part = f" | Пропущено: {skip_cnt}" if skip_cnt else ""

    if header_prefix.startswith("==="):
        log(
            f"{header_prefix} | Всего потоков: {total_cnt} | "
            f"Успешно: {ok_cnt} | Не успешно: {fail_cnt}{skip_part} ==="
        )
    else:
        log(f"{header_prefix} | Успешно: {ok_cnt} | Не успешно: {fail_cnt}{skip_part}")

    for entry in ok_lines:
        log(entry)
    for entry in fail_lines:
        log(entry)
    for entry in skipped_lines:
        log(entry)


def _finish_row_status(db: ExcelDB, row: Row, mode: str, status: str):
    """Фиксирует режим и итоговый статус строки в bd.xlsx строго по окончании работы потока."""
    db.set_mode(row, mode)
    db.set_status(row, status)


def _prepare_proxy_for_row(
    row: Row | None,
    octo: OctoClient,
    settings: dict,
    display_name: str,
    num_lbl: str,
    tag: str,
) -> tuple[dict | None, str, bool]:
    """Готовит прокси и обновляет IP строго ДО запуска профиля браузера. Возвращает (proxy_payload, new_tag, ok)."""
    if row is None or not row.proxy:
        log(f"{tag} прокси не указан — профиль будет работать без прокси")
        return None, tag, True

    raw_p = row.proxy.strip()
    if ":" not in raw_p and "@" not in raw_p and "/" not in raw_p:
        from module.proxy_manager import resolve_octo_proxy_ref, rotate_octo_proxy_smart
        proxy_payload, rot_url = resolve_octo_proxy_ref(octo, raw_p, tag=tag)
        if proxy_payload is not None:
            log(f"{tag} найден сохранённый прокси Octo '{raw_p}' (новый не создаётся)")
        else:
            log(f"{tag} ВНИМАНИЕ: сохранённый прокси '{raw_p}' не найден в Octo Browser — оставляю текущий прокси профиля без изменений")
        new_tag = f"[#{num_lbl} {display_name} | {raw_p}]"
        if rot_url:
            wait_sec = max(1.0, C.as_float(settings, "rotate_wait"))
            max_att = max(1, C.as_int(settings, "proxy_attempts")) if "proxy_attempts" in settings else 2
            rot_ok = rotate_octo_proxy_smart(rot_url, tag, wait_sec=wait_sec, min_sync_wait=2.0, attempts=max_att)
            if not rot_ok:
                reason = f"Не удалось обновить IP прокси '{raw_p}' за {max_att} попыток"
                capture_error(None, row.account, row.profile, reason, new_tag)
                return None, new_tag, False
        return proxy_payload, new_tag, True

    proxy, ip = prepare_proxy(row, settings, tag)
    if not ip:
        max_att = max(1, C.as_int(settings, "proxy_attempts")) if "proxy_attempts" in settings else max(1, row.attempts)
        reason = f"Прокси не заработал за {max_att} попыток"
        log(f"{tag} {reason}")
        capture_error(None, row.account, row.profile, reason, tag)
        return None, tag, False
    proxy_payload = to_octo_proxy(proxy) if proxy is not None else None
    return proxy_payload, f"[#{num_lbl} {display_name} | {ip}]", True


def process_brand_task(task: dict, mode: str, octo: OctoClient, db: ExcelDB, settings: dict, on_step=None, strict_match: bool = False) -> bool:
    if _stop_after_thread_requested():
        task["_skipped_by_stop"] = True
        return False
    """Обрабатывает одну строку из resourse/brand1.txt или resourse/brand2.txt:
    1) сверяет строку на листе `brand` по `channel` + `profile_id` + `id_brand` (в strict_match без подстановки первой попавшейся);
    2) в brand1 записывает `gmail_client` (и `name_client`, если указан; не берёт старое имя при новой почте);
    3) в brand2 сверяет `gmail_client` приказа с записью заказа в bd.xlsx;
    4) ищет профиль в Octo (не найден -> brand status=bad, IP не меняется);
    5) обновляет IP, запускает профиль, выполняет brand1/brand2;
    6) при успехе удаляет строку из brand1.txt / brand2.txt."""
    ch_id = task["channel"]
    tag = f"[{mode} #{task['line_no']} {ch_id}]"
    admin_enabled = str(settings.get("admin_enabled", "нет")).strip().lower() in ("да", "yes", "true", "1")
    valid_stages = C.MODE_STAGES.get(mode, ["старт"])
    raw_stage = (settings.get("start_stage") or "").strip().lower()
    start_stage = raw_stage if (admin_enabled and raw_stage in valid_stages) else valid_stages[0]
    hide_profiles = str(settings.get("hide_profiles", "нет")).strip().lower() in ("да", "yes", "true", "1")

    if strict_match or task.get("profile_id") or task.get("id_brand"):
        brand_row, match_status = find_brand_row_strict(
            db,
            ch_id,
            profile_id=task.get("profile_id", ""),
            id_brand=task.get("id_brand", ""),
        )
        if brand_row is None:
            reason_map = {
                "missing": f"Канал '{ch_id}' не найден на листе 'brand' в bd.xlsx",
                "ambiguous": f"Найдено несколько конфликтующих строк для канала '{ch_id}' на листе 'brand'",
                "profile_mismatch": f"Расхождение profile_id в приказе и на листе 'brand' для канала '{ch_id}'",
                "brand_mismatch": f"Расхождение id_brand в приказе и на листе 'brand' для канала '{ch_id}'",
            }
            reason = reason_map.get(match_status, f"Не удалось однозначно сопоставить канал '{ch_id}' в bd.xlsx")
            log(f"{tag} ОШИБКА сверки ({match_status}): {reason}")
            capture_error(None, "", ch_id, reason, tag)
            return False
    else:
        brand_row = find_brand_row_by_channel(db, ch_id)
        if brand_row is None:
            reason = f"Канал '{ch_id}' не найден на листе 'brand' в bd.xlsx"
            log(f"{tag} ОШИБКА: {reason}")
            capture_error(None, "", ch_id, reason, tag)
            return False

    excel_r = brand_row["row"]
    tag = f"[{mode} brand#{excel_r} {ch_id}]"

    # В режиме brand1 сразу вписываем gmail_client и name_client (если указан; при смене почты старое имя очищаем)
    if mode == "brand1":
        prev_gm = (brand_row.get("gmail_client") or "").strip()
        new_gm = (task.get("gmail_client") or "").strip()
        init_fields = {"gmail_client": new_gm}
        if task.get("name_client"):
            init_fields["name_client"] = task["name_client"]
            brand_row["name_client"] = task["name_client"]
        elif prev_gm and new_gm and prev_gm.lower() != new_gm.lower():
            init_fields["name_client"] = ""
            brand_row["name_client"] = ""
        update_brand_row(db, excel_r, init_fields, tag)
        brand_row["gmail_client"] = new_gm

    # В режиме brand2 проверяем конфликт получателя ДО запуска браузера
    if mode == "brand2":
        exp_gm = (task.get("gmail_client") or "").strip()
        row_gm = (brand_row.get("gmail_client") or "").strip()
        if exp_gm and row_gm and row_gm.lower() != exp_gm.lower():
            reason = f"Конфликт получателя Brand 2 для канала '{ch_id}' (строка brand #{excel_r})"
            log(f"{tag} ОШИБКА: {reason} — передача отменена до запуска браузера")
            capture_error(None, "", ch_id, reason, tag)
            return False

    # Если в задании переданы id_profile или id_brand — подхватываем при пустых ячейках (конфликты уже отсеяны выше)
    if task.get("id_brand") and not (brand_row.get("id_brand") or "").strip():
        brand_row["id_brand"] = str(task["id_brand"]).strip()
    if task.get("profile_id") and not (brand_row.get("profile_id") or "").strip():
        brand_row["profile_id"] = str(task["profile_id"]).strip()

    # Ищем соответствующую строку на листе main (строго по profile_id; без подстановки другого профиля в strict_match)
    profile_id = (brand_row.get("profile_id") or "").strip()
    main_row = db.find_main_row_by_profile_id(profile_id) if profile_id else None
    if main_row is None and not strict_match:
        claim_items = _get_claim_lookup(db)
        c_item = _find_matching_claim_item(claim_items, brand_row["channel"], brand_row["id_brand"], "")
        if c_item and c_item.get("gmail"):
            main_row = db.find_main_row_by_gmail(c_item["gmail"])
            if main_row is not None and not profile_id and main_row.profile_id:
                profile_id = main_row.profile_id
                update_brand_row(db, excel_r, {"id": profile_id}, tag)

    if main_row is not None and (main_row.profile or profile_id):
        m_num = str(main_row.num or main_row.excel_row).strip()
        m_name = (main_row.profile or profile_id[:8]).strip()
        task["_profile_label"] = f"#{m_num} {m_name} ({ch_id})"
    elif profile_id:
        task["_profile_label"] = f"brand#{excel_r} {profile_id[:8]} ({ch_id})"

    # Админ-этап brand2 -> 'запись': финализация без запуска браузера
    source_txt = task.get("source_txt") or (C.BRAND1_TXT if mode == "brand1" else C.BRAND2_TXT)
    if mode == "brand2" and start_stage == "запись":
        try:
            ok = run_brand2_task(
                None,
                db,
                brand_row,
                main_row,
                settings,
                tag,
                expected_gmail_client=task.get("gmail_client", ""),
            )
            if ok:
                remove_brand_task_line(source_txt, task["raw"], tag)
                return True
            update_brand_row(db, excel_r, {"mode": mode, "status": "bad"}, tag)
            return False
        except Exception as e:
            log(f"{tag} ОШИБКА [этап 'запись']: {type(e).__name__}: {e}")
            capture_error(None, getattr(main_row, "account", ""), ch_id, f"{type(e).__name__}: {e}", tag)
            update_brand_row(db, excel_r, {"mode": mode, "status": "bad"}, tag)
            return False

    if not profile_id:
        reason = f"В строке brand #{excel_r} не указан ID профиля Octo Browser (столбец id)"
        log(f"{tag} ОШИБКА: {reason} (status = bad)")
        capture_error(None, getattr(main_row, "account", ""), ch_id, reason, tag)
        update_brand_row(db, excel_r, {"mode": mode, "status": "bad"}, tag)
        return False

    prof_uuid = None
    page = None
    try:
        # 1. Сначала ищем профиль в Octo Browser по ID из листа brand (ДО обновления IP!)
        prof_title = getattr(main_row, "profile", "") or ""
        found_uuid, chosen_profile, cloud_found = octo.find_existing_profile(
            title=prof_title,
            profile_id=profile_id,
            tag=tag,
            keep_existing_proxy=False,
        )
        if found_uuid is None:
            raise OctoError(f"{tag} профиль с ID '{profile_id}' не найден в Octo Browser — IP не обновляется")

        if isinstance(chosen_profile, dict) and chosen_profile.get("title"):
            resolved_title = str(chosen_profile["title"]).strip()
            if resolved_title and not prof_title:
                prof_title = resolved_title
                prefix_num = f"#{main_row.num or main_row.excel_row}" if main_row is not None else f"brand#{excel_r}"
                task["_profile_label"] = f"{prefix_num} {resolved_title} ({ch_id})"

        # 2. Обновляем IP / готовим прокси (если у профиля на листе main указан прокси)
        disp = prof_title or profile_id[:8]
        proxy_payload, tag, proxy_ok = _prepare_proxy_for_row(main_row, octo, settings, disp, str(excel_r), tag)
        if not proxy_ok:
            update_brand_row(db, excel_r, {"mode": mode, "status": "bad"}, tag)
            return False

        prof_uuid = found_uuid
        if cloud_found and main_row is not None:
            octo.apply_profile_updates(
                uuid=prof_uuid,
                chosen=chosen_profile,
                folder_name=main_row.group,
                proxy_payload=proxy_payload,
                tag=tag,
                keep_existing_proxy=False,
            )

        # 3. Запускаем профиль и подключаемся по CDP
        log(f"{tag} запускаю профиль {prof_uuid} в Octo Browser...")
        ws_endpoint = octo.start_profile(prof_uuid, headless=False)
        log(f"{tag} профиль запущен, подключаюсь к браузеру...")

        with sync_playwright() as pw:
            browser = pw.chromium.connect_over_cdp(ws_endpoint, timeout=60_000)
            ctx = browser.contexts[0] if browser.contexts else browser.new_context()
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            page.set_default_timeout(60_000)
            _close_extra_browser_tabs(ctx, page, tag)
            if hide_profiles:
                _minimize_browser_window(ctx, page, tag)
                log(f"{tag} окно браузера свёрнуто (скрыть профиля = да)")

            try:
                ok = False
                for tab_attempt in (1, 2):
                    try:
                        if mode == "brand1":
                            ok = run_brand1_task(
                                page,
                                db,
                                brand_row,
                                main_row,
                                task["gmail_client"],
                                settings,
                                tag,
                                name_client=task.get("name_client", ""),
                                on_step=on_step,
                            )
                            if ok:
                                remove_brand_task_line(source_txt, task["raw"], tag)
                                octo.add_tag_to_profile(prof_uuid, C.TAG_CLAIM_OK, tag)
                        else:
                            ok = run_brand2_task(
                                page,
                                db,
                                brand_row,
                                main_row,
                                settings,
                                tag,
                                expected_gmail_client=task.get("gmail_client", ""),
                            )
                            if ok:
                                remove_brand_task_line(source_txt, task["raw"], tag)
                                octo.add_tag_to_profile(prof_uuid, C.TAG_CLAIM_OK, tag)
                        break
                    except Exception as inner_err:
                        err_page = getattr(main_row, "_active_page", None) or page
                        net_reason = detect_network_error_page(err_page) or (
                            str(inner_err) if is_network_error_exception(inner_err) else ""
                        )
                        if tab_attempt == 1 and net_reason:
                            log(
                                f"{tag} страница не загрузилась ({net_reason}) — "
                                f"открываю новую вкладку, закрываю старую и пробую заново (попытка 2/2)..."
                            )
                            page = _reopen_fresh_tab(ctx, err_page, tag, minimize=hide_profiles)
                            if main_row is not None:
                                try:
                                    setattr(main_row, "_active_page", page)
                                except Exception:
                                    pass
                            continue
                        capture_error(err_page, getattr(main_row, "account", ""), ch_id, f"{type(inner_err).__name__}: {inner_err}", tag)
                        if is_manual_takeover_requested():
                            m_wait = max(5.0, C.as_float(settings, "manual_wait_sec"))
                            wait_if_manual_takeover(err_page, tag=tag, mode=mode, timeout_sec=m_wait, reason=str(inner_err))
                        raise
            finally:
                try:
                    browser.close()
                except Exception:
                    pass

        if ok:
            log(f"{tag} {_success_label_for_mode(mode)} (status = good)")
        return bool(ok)
    except Exception as e:
        log(f"{tag} ОШИБКА: {type(e).__name__}: {e} (status = bad)")
        if page is None:
            capture_error(None, getattr(main_row, "account", ""), ch_id, f"{type(e).__name__}: {e}", tag)
        update_brand_row(db, excel_r, {"mode": mode, "status": "bad"}, tag)
        return False
    finally:
        if prof_uuid:
            log(f"{tag} закрываю профиль в Octo Browser")
            octo.stop_profile(prof_uuid)


def process_check_3f_task(task: dict, octo: OctoClient, db: ExcelDB, settings: dict) -> bool | None:
    """Отдельный обработчик приказа 3 Check (check_3f / CHECK_3F):
    - не запускает Brand 1 / Brand 2 и не перерегистрирует профиль;
    - открывает целевой профиль Octo и проверяет 3-ю функцию строго на указанном channel_id;
    - возвращает True (подтверждено наличие), False (подтверждено отсутствие) или None (не удалось проверить)."""
    ch_id = str(task.get("channel") or "").strip()
    profile_id = str(task.get("profile_id") or "").strip()
    tag = f"[check_3f #{task.get('line_no', '?')} {ch_id}]"
    hide_profiles = str(settings.get("hide_profiles", "нет")).strip().lower() in ("да", "yes", "true", "1")

    if not ch_id or not profile_id:
        log(f"{tag} недостаточно идентификаторов (channel/profile_id) -> indeterminate (None)")
        return None

    main_row = db.find_main_row_by_profile_id(profile_id)
    prof_uuid = None
    page = None
    try:
        prof_title = getattr(main_row, "profile", "") or ""
        found_uuid, chosen_profile, cloud_found = octo.find_existing_profile(
            title=prof_title,
            profile_id=profile_id,
            tag=tag,
            keep_existing_proxy=True,
        )
        if found_uuid is None:
            log(f"{tag} профиль '{profile_id}' не найден в Octo Browser -> indeterminate (None)")
            return None

        disp = prof_title or profile_id[:8]
        proxy_payload, tag, proxy_ok = _prepare_proxy_for_row(main_row, octo, settings, disp, str(task.get("line_no", "")), tag)
        if not proxy_ok:
            return None

        prof_uuid = found_uuid
        if cloud_found and main_row is not None:
            octo.apply_profile_updates(
                uuid=prof_uuid,
                chosen=chosen_profile,
                folder_name=main_row.group,
                proxy_payload=proxy_payload,
                tag=tag,
                keep_existing_proxy=True,
            )

        log(f"{tag} запускаю профиль {prof_uuid} в Octo Browser для проверки 3f...")
        ws_endpoint = octo.start_profile(prof_uuid, headless=False)
        with sync_playwright() as pw:
            browser = pw.chromium.connect_over_cdp(ws_endpoint, timeout=60_000)
            ctx = browser.contexts[0] if browser.contexts else browser.new_context()
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            page.set_default_timeout(60_000)
            _close_extra_browser_tabs(ctx, page, tag)
            if hide_profiles:
                _minimize_browser_window(ctx, page, tag)

            res: bool | None = None
            try:
                for tab_attempt in (1, 2):
                    try:
                        res = check_channel_3f_tristate(page, ch_id, tag)
                        break
                    except Exception as inner_err:
                        net_reason = detect_network_error_page(page) or (
                            str(inner_err) if is_network_error_exception(inner_err) else ""
                        )
                        if tab_attempt == 1 and net_reason:
                            log(f"{tag} сетевой сбой ({net_reason}) — переоткрываю вкладку (попытка 2/2)...")
                            page = _reopen_fresh_tab(ctx, page, tag, minimize=hide_profiles)
                            continue
                        log(f"{tag} ошибка проверки 3f ({type(inner_err).__name__}) -> indeterminate (None)")
                        res = None
                        break
            finally:
                try:
                    browser.close()
                except Exception:
                    pass

        if res in (True, False) and task.get("raw"):
            source_txt = task.get("source_txt") or C.BRAND3_TXT
            remove_brand_task_line(source_txt, task["raw"], tag)
        return res
    except Exception as e:
        log(f"{tag} ОШИБКА check_3f: {type(e).__name__} -> indeterminate (None)")
        return None
    finally:
        if prof_uuid:
            log(f"{tag} закрываю профиль в Octo Browser")
            octo.stop_profile(prof_uuid)


def process_account(row: Row, octo: OctoClient, db: ExcelDB, settings: dict, panel_on_channel=None) -> bool:
    if _stop_after_thread_requested():
        setattr(row, "_skipped_by_stop", True)
        return False
    display_name = row.profile or (row.profile_id[:8] if row.profile_id else "")
    tag = f"[#{row.num or row.excel_row} {display_name}]"
    mode = settings.get("mode", "cookie")
    hide_profiles = str(settings.get("hide_profiles", "нет")).strip().lower() in ("да", "yes", "true", "1")

    if not row.profile_id and not row.profile:
        log(f"{tag} пустые ID (столбец C) и название профиля (столбец E) — пропуск (status = bad)")
        _finish_row_status(db, row, mode, "bad")
        return False

