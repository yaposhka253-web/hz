    prof_uuid = None
    page = None
    allow_create = (mode == "cookie")
    keep_existing_proxy = (mode == "autoriz")

    try:
        # 1. СНАЧАЛА ищем профиль браузера (ДО обновления IP!)
        donor_id = (settings.get("template_profile_id") or "").strip()
        if not donor_id:
            legacy_tpl = (settings.get("template") or "").strip()
            if octo._looks_like_uuid(legacy_tpl):
                donor_id = legacy_tpl

        found_uuid, chosen_profile, cloud_found = octo.find_existing_profile(
            title=row.profile,
            profile_id=row.profile_id,
            tag=tag,
            keep_existing_proxy=keep_existing_proxy,
        )
        if isinstance(chosen_profile, dict) and chosen_profile.get("title"):
            setattr(row, "_resolved_profile_name", str(chosen_profile["title"]).strip())

        if found_uuid is None:
            if not allow_create:
                missing_ref = row.profile_id or row.profile
                raise OctoError(
                    f"{tag} профиль '{missing_ref}' не найден в Octo Browser (создание разрешено только в режиме cookie) — IP не обновляется"
                )
            if donor_id and donor_id.lower() not in ("без шаблона", "none", "no", "0"):
                octo.get_donor_profile(donor_id, tag=tag)

        # 2. ТОЛЬКО после того как профиль найден (или подтверждено создание в cookie) — обновляем IP / готовим прокси.
        # Профиль браузера открывается строго ПОСЛЕ успешной смены IP.
        proxy_payload, tag, proxy_ok = _prepare_proxy_for_row(
            row,
            octo,
            settings,
            display_name,
            str(row.num or row.excel_row),
            tag,
        )
        if not proxy_ok:
            _finish_row_status(db, row, mode, "bad")
            return False

        # 3. Обновляем найденный профиль или создаём новый (в режиме cookie)
        if found_uuid is not None:
            prof_uuid = found_uuid
            created = False
            if cloud_found:
                octo.apply_profile_updates(
                    uuid=prof_uuid,
                    chosen=chosen_profile,
                    folder_name=row.group,
                    proxy_payload=proxy_payload,
                    tag=tag,
                    keep_existing_proxy=keep_existing_proxy,
                )
        else:
            prof_uuid = octo.create_new_profile(
                title=row.profile,
                folder_name=row.group,
                proxy_payload=proxy_payload,
                tag=tag,
                template_profile_id=donor_id,
            )
            created = True

        # Всегда фиксируем фактический UUID профиля на объекте row (для записи в столбец `id` листа brand и отправки в панель)
        if prof_uuid:
            row.profile_id = prof_uuid

        donor_used = bool(donor_id and donor_id.lower() not in ("без шаблона", "none", "no", "0"))
        created_desc = f"создан по профилю-шаблону {donor_id!r}" if donor_used else "создан с базовыми параметрами"
        if created or cloud_found:
            log(
                f"{tag} профиль {created_desc if created else 'найден и обновлён'} в Octo "
                f"(папка: '{row.group or 'без папки'}', uuid: {prof_uuid})"
            )
        if mode == "cookie" and (created or not row.profile_id):
            db.set_profile_id(row, prof_uuid)
            log(f"{tag} ID профиля ({prof_uuid}) записан в столбец ID (C) таблицы bd.xlsx")

        # 4. Запуск профиля и подключение Playwright по CDP (строго после успешной смены IP)
        if not created and not cloud_found:
            log(f"{tag} запускаю профиль напрямую в Octo Browser (uuid: {prof_uuid})...")
        else:
            log(f"{tag} запускаю профиль в Octo Browser...")
        ws_endpoint = octo.start_profile(prof_uuid, headless=False)
        log(f"{tag} профиль запущен, подключаюсь к браузеру...")

        with sync_playwright() as pw:
            browser = pw.chromium.connect_over_cdp(ws_endpoint, timeout=60_000)
            ctx = browser.contexts[0] if browser.contexts else browser.new_context()
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            page.set_default_timeout(60_000)
            _close_extra_browser_tabs(ctx, page, tag)
            if hide_profiles or mode == "cookie":
                _minimize_browser_window(ctx, page, tag)
                log(f"{tag} окно браузера свёрнуто ({'скрыть профиля = да' if hide_profiles else 'режим cookie'})")

            try:
                for tab_attempt in (1, 2):
                    try:
                        if mode == "cookie":
                            ok = run_cookie_farm(page, settings, tag)
                            if ok:
                                octo.add_tag_to_profile(prof_uuid, C.TAG_COOKIE_OK, tag)
                        elif mode == "autoriz":
                            ok = run_authorization(page, row, db, settings, tag)
                            if ok:
                                octo.add_tag_to_profile(prof_uuid, C.TAG_AUTH_OK, tag)
                        elif mode == "claim":
                            try:
                                setattr(row, "_db", db)
                                setattr(row, "_claim_claimed_count", 0)
                                if callable(panel_on_channel):
                                    setattr(row, "_panel_on_channel", panel_on_channel)
                            except Exception:
                                pass
                            ok = run_claim(page, row, settings, tag)
                            claimed_n = getattr(row, "_claim_claimed_count", 0)
                            if ok and claimed_n > 0:
                                octo.add_tag_to_profile(prof_uuid, C.TAG_CLAIM_OK, tag)
                            else:
                                log(f"{tag} [Claim] тег {C.TAG_CLAIM_OK} не присвоен (добыто каналов: {claimed_n})")
                        else:
                            raise ValueError(f"Неизвестный режим mode={mode!r}")
                        break
                    except ClaimNoAccountError as no_acc_err:
                        err_page = getattr(row, "_active_page", None) or page
                        net_reason = detect_network_error_page(err_page)
                        if tab_attempt == 1 and net_reason:
                            log(
                                f"{tag} страница не загрузилась ({net_reason}) — "
                                f"открываю новую вкладку, закрываю старую и пробую заново (попытка 2/2)..."
                            )
                            page = _reopen_fresh_tab(ctx, err_page, tag, minimize=(hide_profiles or mode == "cookie"))
                            try:
                                setattr(row, "_active_page", page)
                            except Exception:
                                pass
                            continue
                        capture_error(err_page, row.account, row.profile, f"NoAccount: {no_acc_err}", tag)
                        log(f"{tag} ОШИБКА: {no_acc_err} (status = no account)")
                        _finish_row_status(db, row, mode, "no account")
                        return False
                    except AuthQRError as qr_err:
                        err_page = getattr(row, "_active_page", None) or page
                        net_reason = detect_network_error_page(err_page)
                        if tab_attempt == 1 and net_reason:
                            log(
                                f"{tag} страница не загрузилась ({net_reason}) — "
                                f"открываю новую вкладку, закрываю старую и пробую заново (попытка 2/2)..."
                            )
                            page = _reopen_fresh_tab(ctx, err_page, tag, minimize=(hide_profiles or mode == "cookie"))
                            try:
                                setattr(row, "_active_page", page)
                            except Exception:
                                pass
                            continue
                        capture_error(err_page, row.account, row.profile, f"AuthQRError: {qr_err}", tag)
                        try:
                            octo.add_tag_to_profile(prof_uuid, C.TAG_QR_ERROR, tag)
                        except Exception as tag_e:
                            log(f"{tag} не удалось присвоить тег {C.TAG_QR_ERROR}: {tag_e}")
                        raise
                    except Exception as inner_err:
                        err_page = getattr(row, "_active_page", None) or page
                        net_reason = detect_network_error_page(err_page) or (
                            str(inner_err) if is_network_error_exception(inner_err) else ""
                        )
                        if tab_attempt == 1 and net_reason:
                            log(
                                f"{tag} страница не загрузилась ({net_reason}) — "
                                f"открываю новую вкладку, закрываю старую и пробую заново (попытка 2/2)..."
                            )
                            page = _reopen_fresh_tab(ctx, err_page, tag, minimize=(hide_profiles or mode == "cookie"))
                            try:
                                setattr(row, "_active_page", page)
                            except Exception:
                                pass
                            continue
                        capture_error(err_page, row.account, row.profile, f"{type(inner_err).__name__}: {inner_err}", tag)
                        if is_manual_takeover_requested():
                            m_wait = max(5.0, C.as_float(settings, "manual_wait_sec"))
                            wait_if_manual_takeover(err_page, tag=tag, mode=mode, timeout_sec=m_wait, reason=str(inner_err))
                        raise
            finally:
                try:
                    browser.close()
                except Exception:
                    pass

        _finish_row_status(db, row, mode, "good")
        log(f"{tag} {_success_label_for_mode(mode)} (status = good)")
        return True

    except Exception as e:
        log(f"{tag} ОШИБКА: {type(e).__name__}: {e} (status = bad)")
        if page is None:
            capture_error(None, row.account, row.profile, f"{type(e).__name__}: {e}", tag)
        _finish_row_status(db, row, mode, "bad")
        return False
    finally:
        if prof_uuid:
            log(f"{tag} закрываю профиль в Octo Browser")
            octo.stop_profile(prof_uuid)


# =========================================================
# Автономный режим взаимодействия с Telegram-панелью +900
# =========================================================
def _flush_pending_accounts(panel: PanelClient, store: PanelStateStore):
    """Повторно отправляет в панель пакеты каналов, которые не удалось доставить из-за сбоя сети."""
    pending = store.list_pending_accounts()
    for item in pending:
        if _stop_requested():
            return
        eid = item.get("event_id", "")
        pid = item.get("profile_id", "")
        email = item.get("email", "")
        channels = item.get("channels") or []
        lines = item.get("lines") or []
        full = bool(item.get("full", False))
        if not eid or not pid or (not channels and not lines):
            store.remove_pending_accounts(eid)
            continue
        try:
            reg_email = email or lookup_profile_email(pid, C.EXCEL_FILE)
            panel.register_profile(pid, reg_email)
            if channels:
                resp = panel.sync_channels(pid, eid, channels, full=full)
                cnt = resp.get("count", len(channels))
            else:
                resp = panel.send_accounts(pid, eid, lines, full=full)
                cnt = resp.get("count", len(lines))
            store.remove_pending_accounts(eid)
            log(f"[Панель | sync] отложенный пакет доставлен (event_id={eid[:8]}, count={cnt})")
        except PanelAPIError as e:
            log(f"[Панель | sync] ошибка доставки event_id={eid[:8]}: HTTP {e.status}" + (f" ({e.detail})" if e.detail else ""))
            if e.status in (409, 415, 422):
                store.remove_pending_accounts(eid)
        except Exception as e:
            log(f"[Панель | sync] сеть недоступна при повторе event_id={eid[:8]} ({type(e).__name__})")
            break


def _make_panel_channel_sender(panel: PanelClient, store: PanelStateStore):
    """Возвращает коллбэк для отправки добытого канала в панель со всеми полями (POST /channels/sync)."""
    def _send_channel(profile_id: str, email: str, meta: dict, tag: str = ""):
        m = meta or {}
        cid = str(m.get("id_yt") or "").strip()
        pid = str(profile_id or "").strip()
        em = str(email or "").strip().lower() or lookup_profile_email(pid, C.EXCEL_FILE)
        if not cid:
            log(f"{tag} [Панель | sync] пропуск: у канала отсутствует id_yt")
            return
        if not pid:
            log(f"{tag} [Панель | sync] пропуск {cid}: отсутствует profile_id профиля Octo")
            return
        try:
            ch_obj = build_channel_sync_item(
                cid,
                brand_account_id=sanitize_panel_id(m.get("id_brand", "")),
                google_name=str(m.get("name_brand") or "").strip(),
                channel_name=str(m.get("name_channel") or "").strip(),
                created_raw=m.get("created"),
                views=m.get("views", 0),
                has_3f=m.get("3f", 0),
            )
        except ValueError as fmt_err:
            log(f"{tag} [Панель | sync] пропуск {cid}: {fmt_err}")
            return

        event_id = str(uuid.uuid4())
        store.add_pending_accounts(event_id, pid, em, channels=[ch_obj], full=False)
        try:
            panel.register_profile(pid, em)
            resp = panel.sync_channels(pid, event_id, [ch_obj], full=False)
            store.remove_pending_accounts(event_id)
            log(f"{tag} [Панель | sync] канал {cid} отправлен в панель (count={resp.get('count', 1)})")
        except PanelAPIError as e:
            log(f"{tag} [Панель | sync] ошибка API для {cid}: HTTP {e.status}" + (f" ({e.detail})" if e.detail else ""))
            if e.status in (409, 415, 422):
                store.remove_pending_accounts(event_id)
        except Exception as e:
            log(f"{tag} [Панель | sync] ошибка сети для {cid} ({type(e).__name__}) — сохранён в очередь повтора")

    return _send_channel


def _handle_panel_job(
    job: dict,
    panel: PanelClient,
    store: PanelStateStore,
    octo: OctoClient | None,
    db: ExcelDB | None,
    settings: dict,
    hb: HeartbeatThread,
):
    """Выполняет один приказ, полученный от панели через POST /claim (brand1 / brand2 / check_3f)."""
    cmd_id = job.get("id")
    attempt = str(job.get("attempt") or "").strip()
    kind = str(job.get("kind") or "").strip()
    cmd_name = str(job.get("command") or "").strip()
    prof_id = str(job.get("profile_id") or "").strip()
    txt_only = str(settings.get("panel_txt_only", "нет")).strip().lower() == "да"
    tag = f"[Панель | приказ #{cmd_id}]"

    if not cmd_id or not attempt:
        log(f"{tag} некорректный объект приказа без id/attempt — пропуск")
        return

    lease_dl = parse_iso_utc_timestamp(job.get("lease"))
    if lease_dl is not None and time.time() >= lease_dl:
        store.mark_job_finished(cmd_id, attempt, "review")
        log(f"{tag} срок аренды приказа уже истёк до старта — пропуск")
        return

    rec = store.get_job_record(cmd_id, attempt)
    if rec is not None:
        prev_state = str(rec.get("state") or "")
        if prev_state in ("confirmed", "review"):
            log(f"{tag} попытка {attempt[:8]} уже завершена ({prev_state}) — повторный запуск запрещён")
            return
        if prev_state == "result_pending":
            log(f"{tag} попытка {attempt[:8]} ожидает досылки /result — досылаю без повторного действия")
            flush_pending_results(panel, store)
            return
        if prev_state == "running":
            log(f"{tag} попытка {attempt[:8]} прервана во время выполнения — не повторяю внешнее действие, отправляю UNKNOWN")
            submit_panel_result(job, panel, store, "UNKNOWN", deadline_ts=lease_dl, tag=tag)
            return

    if store.has_other_attempt_for_job(cmd_id, attempt):
        log(f"{tag} получен новый attempt {attempt[:8]} для уже известного job.id — требуется сверка, отправляю UNKNOWN")
        submit_panel_result(job, panel, store, "UNKNOWN", deadline_ts=lease_dl, tag=tag)
        return

    store.mark_job_running(cmd_id, attempt)

    hb_state = hb.get_state()
    if prof_id and prof_id in hb_state.get("blocked", set()) and kind != "CHECK_ACCOUNT":
        log(f"{tag} профиль отмечен как blocked в heartbeat — отправляю UNKNOWN (REVIEW)")
        submit_panel_result(job, panel, store, "UNKNOWN", deadline_ts=lease_dl, tag=tag)
        return

    # Строгая проверка согласованной пары (command, kind) ДО любых действий
    known_kinds = set(PANEL_COMMAND_KINDS.values())
    if cmd_name not in PANEL_COMMAND_KINDS and kind not in known_kinds:
        log(f"{tag} служебный неподдерживаемый приказ kind={kind or '?'} — отправляю UNKNOWN (REVIEW)")
        submit_panel_result(job, panel, store, "UNKNOWN", deadline_ts=lease_dl, tag=tag)
        return

    if cmd_name not in PANEL_COMMAND_KINDS or kind != PANEL_COMMAND_KINDS[cmd_name]:
        log(f"{tag} противоречивая пара command={cmd_name!r}, kind={kind!r} — выполнение отменено, отправляю UNKNOWN")
        submit_panel_result(job, panel, store, "UNKNOWN", deadline_ts=lease_dl, tag=tag)
        return

    # Строгий разбор и сверка JSON <-> 5-колоночной CSV txt_line
    try:
        task = parse_panel_job(job)
    except ValueError as val_err:
        log(f"{tag} [{cmd_name}/{kind}] ошибка валидации приказа: {val_err} — отправляю UNKNOWN (REVIEW)")
        submit_panel_result(job, panel, store, "UNKNOWN", deadline_ts=lease_dl, tag=tag)
        return

    # В обычном (автоматическом) режиме софта приказы от панели пишутся в resourse/temporary.txt
    # (файлы в resourse/admin/ используются только в ручном режиме через кнопки интерфейса)
    target_txt = C.TEMPORARY_TXT
    task["source_txt"] = target_txt
    append_brand_task_line(target_txt, task["raw"], tag, header=PANEL_TXT_HEADER)

    # Режим «Только приём в TXT» (без запуска Octo Browser)
    if txt_only:
        resp = submit_panel_result(job, panel, store, "UNKNOWN", deadline_ts=lease_dl, tag=tag)
        srv_status = (resp or {}).get("status", "REVIEW")
        log(
            f"{tag} [{cmd_name}/{kind}] режим 'только приём в TXT': "
            f"строка сохранена в {target_txt.name}, статус панели: {srv_status}"
        )
        return

    if octo is None or db is None:
        log(f"{tag} [{cmd_name}/{kind}] нет подключения к Octo/bd.xlsx — отправляю UNKNOWN (REVIEW)")
        submit_panel_result(job, panel, store, "UNKNOWN", deadline_ts=lease_dl, tag=tag)
        return

    renewer = LeaseRenewer(panel, job, interval_sec=50.0)
    renewer.start()
    try:
        # ---------- brand1 (TRANSFER_CHANNEL) ----------
        if cmd_name == "brand1" and kind == "TRANSFER_CHANNEL":
            log(f"{tag} [brand1] приказ принят (записан в {target_txt.name}), запускаю выдачу...")

            sent_steps: set[str] = set()

            def _on_brand1_step(step_name: str, owner_name: str | None = None):
                if renewer.is_expired():
                    raise RuntimeError("Аренда приказа истекла (HTTP 409)")
                if step_name in sent_steps:
                    return
                if step_name == "OWNER" and not str(owner_name or "").strip():
                    raise ValueError("Для этапа OWNER требуется непустой фактический owner_name")
                panel.progress(job, step_name, owner_name=owner_name, deadline_ts=renewer.deadline_ts)
                sent_steps.add(step_name)
                log(f"{tag} [brand1] прогресс подтверждён сервером: {step_name}")

            run_cfg = dict(settings)
            run_cfg["mode"] = "brand1"
            run_cfg["admin_enabled"] = "нет"
            run_cfg["start_stage"] = "вход"

            ok = process_brand_task(task, "brand1", octo, db, run_cfg, on_step=_on_brand1_step, strict_match=True)
            if renewer.is_expired():
                log(f"{tag} [brand1] аренда истекла во время выполнения — итог не отправляется")
                store.mark_job_finished(cmd_id, attempt, "review")
                return

            # По разделу 06 ТЗ: запрещено генерировать неподтверждённый ACCEPTED или фиктивный OWNER.
            # OK отправляется только если все 6 шагов (включая подтверждённый ACCEPTED) реально зафиксированы.
            required_steps = {"CHECKED", "CATEGORY", "OWNER", "READY", "INVITED", "ACCEPTED"}
            if ok and required_steps.issubset(sent_steps):
                res = submit_panel_result(job, panel, store, "OK", deadline_ts=renewer.deadline_ts, tag=tag)
                log(f"{tag} [brand1] все этапы подтверждены, статус панели: {(res or {}).get('status', 'DONE')}")
            elif ok:
                res = submit_panel_result(job, panel, store, "UNKNOWN", deadline_ts=renewer.deadline_ts, tag=tag)
                log(
                    f"{tag} [brand1] приглашение отправлено (этапы: {sorted(sent_steps)}), "
                    f"принятие ACCEPTED не подтверждено -> отправлен UNKNOWN ({(res or {}).get('status', 'REVIEW')})"
                )
            else:
                res = submit_panel_result(job, panel, store, "UNKNOWN", deadline_ts=renewer.deadline_ts, tag=tag)
                log(f"{tag} [brand1] выполнение не завершено успешно -> отправлен UNKNOWN ({(res or {}).get('status', 'REVIEW')})")
            return

        # ---------- brand2 (FINALIZE_TRANSFER) ----------
        if cmd_name == "brand2" and kind == "FINALIZE_TRANSFER":
            log(f"{tag} [brand2] приказ принят (записан в {target_txt.name}), запускаю передачу...")

            run_cfg = dict(settings)
            run_cfg["mode"] = "brand2"
            run_cfg["admin_enabled"] = "нет"
            run_cfg["start_stage"] = "передача"

            ok = process_brand_task(task, "brand2", octo, db, run_cfg, strict_match=True)
            if renewer.is_expired():
                log(f"{tag} [brand2] аренда истекла во время выполнения — итог не отправляется")
                store.mark_job_finished(cmd_id, attempt, "review")
                return

            if ok:
                res = submit_panel_result(job, panel, store, "OK", deadline_ts=renewer.deadline_ts, tag=tag)
                log(f"{tag} [brand2] передача/очистка завершена, статус панели: {(res or {}).get('status', 'DONE')}")
            else:
                res = submit_panel_result(job, panel, store, "UNKNOWN", deadline_ts=renewer.deadline_ts, tag=tag)
                log(f"{tag} [brand2] выполнение не завершено успешно -> отправлен UNKNOWN ({(res or {}).get('status', 'REVIEW')})")
            return

        # ---------- 3 Check (check_3f / CHECK_3F) ----------
        if cmd_name == "check_3f" and kind == "CHECK_3F":
            log(f"{tag} [check_3f] приказ принят (записан в {target_txt.name}), запускаю проверку 3f...")
            has_3f_res = process_check_3f_task(task, octo, db, settings)
            if renewer.is_expired():
                log(f"{tag} [check_3f] аренда истекла во время выполнения — итог не отправляется")
                store.mark_job_finished(cmd_id, attempt, "review")
                return

            if has_3f_res is True or has_3f_res is False:
                res = submit_panel_result(
                    job, panel, store, "OK", has_3f=has_3f_res, deadline_ts=renewer.deadline_ts, tag=tag
                )
                log(
                    f"{tag} [check_3f] результат has_3f={has_3f_res}, "
                    f"статус панели: {(res or {}).get('status', 'DONE')}"
                )
            else:
                res = submit_panel_result(job, panel, store, "UNKNOWN", deadline_ts=renewer.deadline_ts, tag=tag)
                log(
                    f"{tag} [check_3f] 3f не определена -> отправлен UNKNOWN "
                    f"({(res or {}).get('status', 'REVIEW')})"
                )
            return

    except PanelAPIError as e:
        log(f"{tag} ошибка API панели при обработке приказа: HTTP {e.status}" + (f" ({e.detail})" if e.detail else ""))
        if e.status in (401, 403):
            raise
    except Exception as e:
        log(f"{tag} ошибка выполнения приказа ({type(e).__name__})")
        if not renewer.is_expired():
            submit_panel_result(job, panel, store, "UNKNOWN", deadline_ts=renewer.deadline_ts, tag=tag)
    finally:
        renewer.stop()
        if db is not None and not txt_only:
            if not db.save():
                log(f"{tag} [!] Не удалось сохранить bd.xlsx — закройте файл в Excel!")


def _run_autonomous_mode(settings: dict, db: ExcelDB | None, octo: OctoClient | None):
    """Запускает непрерывную автономную работу софта в связке с Telegram-панелью +900."""
    _install_signal_handlers()
    if C.STOP_FLAG_FILE.exists():
        try:
            C.STOP_FLAG_FILE.unlink()
        except Exception:
            pass

    panel_key = settings.get("panel_api_key", "")
    panel_url = settings.get("panel_url", C.DEFAULTS["panel_url"])
    panel_mode = settings.get("panel_mode", "claim")
    txt_only = str(settings.get("panel_txt_only", "нет")).strip().lower() == "да"
    threads = max(1, C.as_int(settings, "threads"))
    poll_interval = max(3.0, C.as_float(settings, "panel_poll_interval"))
    hb_interval = max(15.0, C.as_float(settings, "panel_heartbeat_interval"))
    hide_lbl = settings.get("hide_profiles", "нет")

    if not panel_key:
        raise SystemExit("Для автономной работы укажите «API панели» в разделе «# Дополнительные настройки».")

    panel = PanelClient(api_key=panel_key, base_url=panel_url)
    scope_key = make_panel_scope_key(panel_url, panel_key)
    store = PanelStateStore(C.PANEL_STATE_FILE, scope_key=scope_key)
    hb = HeartbeatThread(panel, interval_sec=hb_interval)

    try:
        # Взаимодействие 1: сообщаем панели выбранный режим при старте
        log(f"[Панель | mode] отправляю активный режим '{panel_mode}' на сервер...")
        confirmed = panel.set_mode(panel_mode)
        verified = panel.get_mode()
        log(f"[Панель | mode] режим установлен: {confirmed}, проверка GET /mode: {verified}")
        if verified != panel_mode:
            raise SystemExit(f"Панель вернула неожиданный режим {verified!r} вместо {panel_mode!r}")

        hb.start()
        mode_desc = f"{panel_mode} (только приём в TXT)" if (panel_mode == "brand" and txt_only) else panel_mode
        log(
            f"=== СТАРТ АВТОНОМНОГО РЕЖИМА | Основной режим панели: {mode_desc} | "
            f"Потоков: {threads} | Скрыть профиля: {hide_lbl} | Heartbeat: {int(hb_interval)}с ==="
        )

        if panel_mode == "claim":
            _flush_pending_accounts(panel, store)
            sender_cb = _make_panel_channel_sender(panel, store)

            run_cfg = dict(settings)
            run_cfg["mode"] = "claim"

            rows = db.enabled_rows() if db is not None else []
            if rows and octo is not None and db is not None:
                log(f"[Автономный режим | claim] найдено включённых строк (On = 1): {len(rows)} — запускаю добычу и отправку accounts...")
                with ThreadPoolExecutor(max_workers=threads) as pool:
                    results = list(
                        pool.map(lambda r: process_account(r, octo, db, run_cfg, panel_on_channel=sender_cb), rows)
                    )
                compact_claim_sheet(db, tag="[Автономный режим | claim]")
                if not db.save():
                    log("[!] Не удалось сохранить bd.xlsx — закройте файл в Excel!")
                _log_run_summary(
                    rows,
                    results,
                    _format_row_summary_label,
                    header_prefix="[Автономный режим | claim] проход завершён",
                )
            else:
                log("[Автономный режим | claim] в bd.xlsx нет строк с On = 1 — остаюсь онлайн в режиме ожидания")

            log("[Автономный режим | claim] софт остаётся включённым и держит связь с панелью (нажмите «Остановить» для выхода)...")
            last_mode_check = time.time()
            while not _stop_requested():
                _flush_pending_accounts(panel, store)
                if time.time() - last_mode_check >= 60.0:
                    try:
                        srv_mode = panel.get_mode()
                        if srv_mode != "claim":
                            log(f"[Панель | mode] предупреждение: на сервере сейчас режим '{srv_mode}', возвращаю 'claim'...")
                            panel.set_mode("claim")
                    except Exception as e:
                        log(f"[Панель | mode] ошибка периодической проверки режима: {type(e).__name__}")
                    last_mode_check = time.time()
                _sleep_interruptible(5.0)
            return

        # ---------- Основной режим панели: brand (ожидание приказов brand1 / brand2 / check_3f) ----------
        log(f"[Автономный режим | brand] перехожу к постоянному опросу приказов POST /claim каждые ~{poll_interval:g} сек...")
        flush_pending_results(panel, store)
        # Дообрабатываем приказы, сохранённые в 'received' перед предыдущей остановкой
        for pending_job in store.list_received_jobs():
            if _stop_requested():
                break
            _handle_panel_job(pending_job, panel, store, octo, db, settings, hb)

        last_pause_log = 0.0
        err_backoff = 4.0

        while not _stop_requested():
            flush_pending_results(panel, store)
            hb_state = hb.get_state()
            if hb_state.get("stop"):
                if time.time() - last_pause_log >= 60.0:
                    log("[Автономный режим | brand] панель прислала stop=true (пауза/обслуживание) — жду возобновления...")
                    last_pause_log = time.time()
                _sleep_interruptible(5.0)
                continue

            req_id = store.get_or_create_claim_request_id()
            try:
                job = panel.claim_job(req_id)
                err_backoff = 4.0
            except PanelAPIError as e:
                if e.status == 409:
                    store.clear_claim_request_id()
                    log(f"[Панель | claim] HTTP 409 ({e.detail or 'конфликт'}) — обновляю request_id")
                    _sleep_interruptible(poll_interval)
                elif e.status in (401, 403):
                    store.clear_claim_request_id()
                    log(f"[Панель | claim] доступ приостановлен HTTP {e.status}: {e.detail or 'проверьте ключ/статус оператора'} — повтор через 30с")
                    _sleep_interruptible(30.0)
                elif e.status in (429, 503):
                    log(f"[Панель | claim] временное ограничение HTTP {e.status} — пауза {err_backoff:.0f}с")
                    _sleep_interruptible(err_backoff + random.uniform(0.2, 1.0))
                    err_backoff = min(30.0, err_backoff * 2.0)
                else:
                    store.clear_claim_request_id()
                    log(f"[Панель | claim] ошибка API HTTP {e.status} ({e.detail or ''}) — пауза {err_backoff:.0f}с")
                    _sleep_interruptible(err_backoff)
                    err_backoff = min(30.0, err_backoff * 2.0)
                continue
            except requests.RequestException as e:
                # При сетевом сбое request_id НЕ очищаем — повторяем тот же ID согласно протоколу!
                log(f"[Панель | claim] сетевая ошибка ({type(e).__name__}) — повтор с тем же request_id через {err_backoff:.0f}с")
                _sleep_interruptible(err_backoff + random.uniform(0.2, 1.0))
                err_backoff = min(30.0, err_backoff * 2.0)
                continue

            if job is None:
                store.clear_claim_request_id()
                _sleep_interruptible(poll_interval + random.uniform(0.0, 0.7))
                continue

            # Атомарно сохраняем job в 'received' ДО очистки request_id
            store.record_job_received(job)
            try:
                _handle_panel_job(job, panel, store, octo, db, settings, hb)
            except PanelAPIError as auth_err:
                if auth_err.status in (401, 403):
                    log(f"[Панель] доступ приостановлен HTTP {auth_err.status} — пауза 30с, проверьте ключ оператора")
                    _sleep_interruptible(30.0)
                else:
                    raise

    except PanelAPIError as e:
        raise SystemExit(f"Ошибка API панели (HTTP {e.status}): {e.detail or 'проверьте API панели и доступ оператора'}")
    except requests.RequestException as e:
        raise SystemExit(f"Нет связи с сервером панели ({type(e).__name__}). Проверьте интернет и TLS.")
    finally:
        log("[Автономный режим] завершаю работу, отправляю heartbeat(stopped=true)...")
        hb.stop(notify_stopped=True)
        panel.close()
        if C.STOP_FLAG_FILE.exists():
            try:
                C.STOP_FLAG_FILE.unlink()
            except Exception:
                pass


def main():
    settings = C.load_settings()
    threads = max(1, C.as_int(settings, "threads"))
    mode = settings.get("mode", "cookie")
    admin_lbl = settings.get("admin_enabled", "нет")
    start_stage = settings.get("start_stage", "")
    hide_lbl = settings.get("hide_profiles", "нет")
    autonomous = settings.get("autonomous_mode", "нет") == "да"
    panel_mode = settings.get("panel_mode", "claim")
    panel_txt_only = settings.get("panel_txt_only", "нет") == "да"
    stage_info = f"да ({start_stage})" if admin_lbl == "да" else "нет"

    # Очищаем одноразовые флаги предыдущего запуска
    for stale_flag in (C.STOP_AFTER_THREAD_FILE, C.MANUAL_RECORD_ACTIVE_FILE, C.MANUAL_RECORD_STOP_FILE):
        try:
            if stale_flag.exists():
                stale_flag.unlink()
        except Exception:
            pass

    # Автономный режим работы с Telegram-панелью +900
    if autonomous:
        need_browser = not (panel_mode == "brand" and panel_txt_only)
        db = ExcelDB(C.EXCEL_FILE) if (need_browser or C.EXCEL_FILE.exists()) else None
        octo = None
        if need_browser:
            if db is None:
                raise SystemExit(f"Не найден файл {C.EXCEL_FILE}")
            octo = OctoClient(
                cloud_url=settings["cloud_url"],
                local_url=settings["local_url"],
                api_key=settings["api_key"],
                delay=C.as_float(settings, "api_delay"),
            )
            try:
                octo.check_connection()
            except OctoError as e:
                raise SystemExit(str(e))
        _run_autonomous_mode(settings, db, octo)
        return

    if not C.EXCEL_FILE.exists():
        raise SystemExit(f"Не найден файл {C.EXCEL_FILE}")

    db = ExcelDB(C.EXCEL_FILE)

    # Обычный (локальный) режим: brand1 / brand2 из resourse/admin/brand1.txt и resourse/admin/brand2.txt
    if mode in ("brand1", "brand2"):
        tasks = load_brand1_tasks() if mode == "brand1" else load_brand2_tasks()
        txt_name = C.BRAND1_TXT.name if mode == "brand1" else C.BRAND2_TXT.name
        if not tasks:
            raise SystemExit(f"В файле resourse/admin/{txt_name} нет строк для работы в режиме {mode}")

        need_octo = not (mode == "brand2" and admin_lbl == "да" and start_stage == "запись")
        octo = OctoClient(
            cloud_url=settings["cloud_url"],
            local_url=settings["local_url"],
            api_key=settings["api_key"],
            delay=C.as_float(settings, "api_delay"),
        )
        if need_octo:
            try:
                octo.check_connection()
            except OctoError as e:
                raise SystemExit(str(e))

        log(
            f"=== СТАРТ СОФТА | Режим: {mode} | Источник: resourse/admin/{txt_name} ({len(tasks)} строк) | "
            f"Админ: {stage_info} | Скрыть профиля: {hide_lbl} | Потоков: {threads} ==="
        )
        with ThreadPoolExecutor(max_workers=threads) as pool:
            results = list(pool.map(lambda t: process_brand_task(t, mode, octo, db, settings), tasks))

        if not db.save():
            log("[!] Не удалось сохранить bd.xlsx — закройте файл в Excel!")
        if C.STOP_AFTER_THREAD_FILE.exists():
            try:
                C.STOP_AFTER_THREAD_FILE.unlink()
            except Exception:
                pass
            log("=== ОСТАНОВКА ПОСЛЕ ЗАВЕРШЕНИЯ ПОТОКА (по кнопке «Остановить запись») ===")
        _log_run_summary(tasks, results, _format_brand_task_summary_label)
        return

    octo = OctoClient(
        cloud_url=settings["cloud_url"],
        local_url=settings["local_url"],
        api_key=settings["api_key"],
        delay=C.as_float(settings, "api_delay"),
    )
    try:
        octo.check_connection()
    except OctoError as e:
        raise SystemExit(str(e))

    rows = db.enabled_rows()
    if not rows:
        raise SystemExit("В bd.xlsx нет включённых строк (On = 1)")

    log(
        f"=== СТАРТ СОФТА | Режим: {mode} | Админ: {stage_info} | "
        f"Скрыть профиля: {hide_lbl} | Аккаунтов: {len(rows)} | Потоков: {threads} ==="
    )

    with ThreadPoolExecutor(max_workers=threads) as pool:
        results = list(pool.map(lambda r: process_account(r, octo, db, settings), rows))

    if mode == "claim":
        compact_claim_sheet(db, tag="[Claim]")
    if not db.save():
        log("[!] Не удалось сохранить bd.xlsx — закройте файл в Excel!")
    if C.STOP_AFTER_THREAD_FILE.exists():
        try:
            C.STOP_AFTER_THREAD_FILE.unlink()
        except Exception:
            pass
        log("=== ОСТАНОВКА ПОСЛЕ ЗАВЕРШЕНИЯ ПОТОКА (по кнопке «Остановить запись») ===")
    _log_run_summary(rows, results, _format_row_summary_label)


if __name__ == "__main__":
    try:
        main()
    except SystemExit as exit_err:
        if str(exit_err):
            log(f"[ОСТАНОВКА] {exit_err}")
        raise
    except Exception as fatal_err:
        log(f"[КРИТИЧЕСКАЯ ОШИБКА] {type(fatal_err).__name__}: {fatal_err}")
        raise
