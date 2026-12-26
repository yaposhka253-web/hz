"""Графический интерфейс (GUI) настроек и запуска Octo Browser Automation."""
import json
import os
import shutil
import subprocess
import sys
import threading
import time
import tkinter as tk
import uuid
from pathlib import Path
from tkinter import font as tkfont
from tkinter import messagebox, ttk

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent
SOFT_DIR = ROOT / "soft"
MAIN_PY = SOFT_DIR / "main.py"
LOG_FILE = SOFT_DIR / "log.txt"
EXCEL_FILE = ROOT / "bd.xlsx"
GUI_SETTINGS_FILE = SOFT_DIR / "gui_settings.json"
PANEL_STATE_FILE = SOFT_DIR / "panel_state.json"
STOP_FLAG_FILE = SOFT_DIR / "stop.flag"
STOP_AFTER_THREAD_FILE = SOFT_DIR / "stop_after_thread.flag"
MANUAL_RECORD_FLAG_FILE = SOFT_DIR / "manual_record.flag"
MANUAL_RECORD_ACTIVE_FILE = SOFT_DIR / "manual_record_active.flag"
MANUAL_RECORD_STOP_FILE = SOFT_DIR / "manual_record_stop.flag"
RECORDINGS_DIR = SOFT_DIR / "recordings"
RESOURSE_DIR = ROOT / "resourse"
ADMIN_DIR = RESOURSE_DIR / "admin"
TEMPORARY_TXT = RESOURSE_DIR / "temporary.txt"
CLAIM_ACCS_TXT = ADMIN_DIR / "claim_accs.txt"
BRAND1_TXT = ADMIN_DIR / "brand1.txt"
BRAND2_TXT = ADMIN_DIR / "brand2.txt"
BRAND3_TXT = ADMIN_DIR / "brand3.txt"
CHECK_3F_TXT = BRAND3_TXT
_GUI_LOG_LOCK = threading.Lock()


def _write_gui_log(msg: str):
    """Потокобезопасно дописывает строку с отметкой времени в soft/log.txt."""
    line = f"{time.strftime('%Y-%m-%d %H:%M:%S')} | {msg}"
    with _GUI_LOG_LOCK:
        try:
            LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
            with open(LOG_FILE, "a", encoding="utf-8") as fh:
                fh.write(line + "\n")
        except Exception:
            pass

if str(SOFT_DIR) not in sys.path:
    sys.path.insert(0, str(SOFT_DIR))

MODES = ["cookie", "autoriz", "claim", "Режим +900", "Bestie"]
_MODE_NORM_MAP = {m.lower(): m for m in MODES}
MANUAL_WORK_MODES = ["brand1", "brand2", "3f"]
PANEL_MODES = ["claim", "brand"]
CLAIM_START_MODES = ["claim", "parse"]
HIDE_PROFILES_OPTIONS = ["нет", "да"]
YES_NO_OPTIONS = ["нет", "да"]

DEFAULT_PANEL_URL = "https://imlox.online/v1/worker"
DEFAULT_PANEL_API_KEY = "a9dea12964076aa7df59458f077cc00eaa6e3a609d22253ad80622e5c0bba27d"

MODE_STAGES = {
    "cookie": ["старт"],
    "autoriz": ["старт"],
    "claim": ["claim", "parse"],
    "brand1": ["вход", "инвайт", "имя"],
    "brand2": ["передача", "выход", "запись"],
    "bestie": ["старт"],
}

_STAGE_ALIASES = {
    "клейм": "claim",
    "парсинг": "parse",
    "парс": "parse",
    "студия": "parse",
}

CAPTCHA_SERVICES = [
    "2Captcha",
    "RuCaptcha",
    "CapMonster Cloud",
    "CapSolver",
    "Anti-Captcha",
    "CapGuru",
    "DeathByCaptcha",
    "NextCaptcha",
    "SolveCaptcha",
    "AZcaptcha",
    "TrueCaptcha",
    "NopeCHA",
    "AnyCaptcha",
]

SMS_SERVICES = [
    "Greedy_bot",
    "OnlineSIM",
]

SMS_COUNTRIES = [
    "Австралия", "Австрия", "Азербайджан", "Албания", "Алжир", "Ангола", "Андорра",
    "Антигуа и Барбуда", "Аргентина", "Армения", "Афганистан", "Багамские Острова",
    "Бангладеш", "Барбадос", "Бахрейн", "Беларусь", "Белиз", "Бельгия", "Бенин",
    "Болгария", "Боливия", "Босния и Герцеговина", "Ботсвана", "Бразилия", "Бруней",
    "Буркина-Фасо", "Бурунди", "Бутан", "Вануату", "Ватикан", "Великобритания",
    "Венгрия", "Венесуэла", "Восточный Тимор", "Вьетнам", "Габон", "Гаити", "Гайана",
    "Гамбия", "Гана", "Гватемала", "Гвинея", "Гвинея-Бисау", "Германия", "Гондурас",
    "Гонконг", "Гренада", "Греция", "Грузия", "Дания", "Джибути", "Доминика",
    "Доминиканская Республика", "Египет", "Замбия", "Зимбабве", "Израиль", "Индия",
    "Индонезия", "Иордания", "Ирак", "Иран", "Ирландия", "Исландия", "Испания",
    "Италия", "Йемен", "Кабо-Верде", "Казахстан", "Камбоджа", "Камерун", "Канада",
    "Катар", "Кения", "Кипр", "Киргизия", "Кирибати", "Китай", "Колумбия", "Коморы",
    "Конго (Браззавиль)", "Конго (Киншаса)", "Коста-Рика", "Кот-д’Ивуар", "Куба",
    "Кувейт", "Лаос", "Латвия", "Лесото", "Либерия", "Ливан", "Ливия", "Литва",
    "Лихтенштейн", "Люксембург", "Маврикий", "Мавритания", "Мадагаскар", "Макао",
    "Малави", "Малайзия", "Мали", "Мальдивы", "Мальта", "Марокко", "Маршалловы Острова",
    "Мексика", "Микронезия", "Мозамбик", "Молдова", "Монако", "Монголия", "Мьянма",
    "Намибия", "Науру", "Непал", "Нигер", "Нигерия", "Нидерланды", "Никарагуа",
    "Новая Зеландия", "Норвегия", "ОАЭ", "Оман", "Пакистан", "Палау", "Палестина",
    "Панама", "Папуа — Новая Гвинея", "Парагвай", "Перу", "Польша", "Португалия",
    "Пуэрто-Рико", "Россия", "Руанда", "Румыния", "Сальвадор", "Самоа", "Сан-Марино",
    "Сан-Томе и Принсипи", "Саудовская Аравия", "Северная Корея", "Северная Македония",
    "Сейшельские Острова", "Сенегал", "Сент-Винсент и Гренадины", "Сент-Китс и Невис",
    "Сент-Люсия", "Сербия", "Сингапур", "Сирия", "Словакия", "Словения",
    "Соломоновы Острова", "Сомали", "Судан", "Суринам", "США", "Сьерра-Леоне",
    "Таджикистан", "Таиланд", "Тайвань", "Танзания", "Того", "Тонга",
    "Тринидад и Тобаго", "Тувалу", "Тунис", "Туркменистан", "Турция", "Уганда",
    "Узбекистан", "Украина", "Уругвай", "Фиджи", "Филиппины", "Финляндия", "Франция",
    "Хорватия", "ЦАР", "Чад", "Черногория", "Чехия", "Чили", "Швейцария", "Швеция",
    "Шри-Ланка", "Эквадор", "Экваториальная Гвинея", "Эритрея", "Эсватини", "Эстония",
    "Эфиопия", "ЮАР", "Южная Корея", "Южный Судан", "Ямайка", "Япония",
]

DEFAULT_LOG_FONT_SIZE = 12
MIN_LOG_FONT_SIZE = 8
MAX_LOG_FONT_SIZE = 32

DEFAULTS = {
    "autonomous_mode": "нет",
    "panel_mode": "claim",
    "panel_txt_only": "да",
    "panel_api_key": DEFAULT_PANEL_API_KEY,
    "test_profile_id": "test-profile-1",
    "test_profile_email": "test-operator@example.com",
    "threads": 1,
    "mode": "claim",
    "rotate_wait": 20,
    "proxy_attempts": 3,
    "template_profile_id": "d155cc6f1c9b42f3aa019cdcad0f3b86",
    "web": 50,
    "cookie_tabs": 3,
    "claim": 6,
    "sms_service": "Greedy_bot",
    "sms_api_key_greedy": "01a29e2a-ee69-73fd-bf2d-b00903a0cebf",
    "sms_api_key_onlinesim": "3XaYB645X2s2es8-zhtJKT7U-p3YW5kA7-cwat7sR5-vZ399xTarRwD4J2",
    "sms_api_key": "01a29e2a-ee69-73fd-bf2d-b00903a0cebf",
    "sms_code_wait": 30,
    "sms_price_min": 1,
    "sms_price_max": 100,
    "sms_country": "Россия",
    "captcha_service": "2Captcha",
    "captcha_api_key": "",
    "api_key": "d572f429bdca4e25aea5fd6de36f5890",
    "hide_profiles": "нет",
    "manual_wait_sec": 60,
    "manual_work_enabled": "нет",
    "manual_work_mode": "brand1",
    "admin_enabled": "нет",
    "start_stage": "claim",
    "claim_start_mode": "claim",
}


def _find_python_console() -> str:
    """Возвращает путь к python.exe (запускается с CREATE_NO_WINDOW, без чёрного окна CMD)."""
    exe = Path(sys.executable)
    if os.name == "nt" and exe.name.lower() == "pythonw.exe":
        cand = exe.with_name("python.exe")
        if cand.exists():
            return str(cand)
        found = shutil.which("python")
        if found:
            return found
    return str(exe)


def _clamp_font_size(raw) -> int:
    try:
        val = int(float(str(raw).strip().replace(",", ".")))
    except (TypeError, ValueError):
        return DEFAULT_LOG_FONT_SIZE
    return max(MIN_LOG_FONT_SIZE, min(MAX_LOG_FONT_SIZE, val))


def _load_log_font_size() -> int:
    if GUI_SETTINGS_FILE.exists():
        try:
            saved = json.loads(GUI_SETTINGS_FILE.read_text(encoding="utf-8"))
            if isinstance(saved, dict) and "log_font_size" in saved:
                return _clamp_font_size(saved["log_font_size"])
        except Exception:
            pass
    return DEFAULT_LOG_FONT_SIZE


def _load_initial_settings() -> dict:
    data = dict(DEFAULTS)

    # 1. Подтягиваем значения из bd.xlsx -> лист set, если он есть
    if EXCEL_FILE.exists():
        try:
            wb = load_workbook(EXCEL_FILE, data_only=True)
            if "set" in wb.sheetnames:
                ws = wb["set"]
                mapping = {
                    "autonomous_mode": "autonomous_mode",
                    "автономная работа": "autonomous_mode",
                    "panel_mode": "panel_mode",
                    "основной режим": "panel_mode",
                    "panel_txt_only": "panel_txt_only",
                    "только приём в txt": "panel_txt_only",
                    "panel_api_key": "panel_api_key",
                    "api панели": "panel_api_key",
                    "threads": "threads",
                    "mode": "mode",
                    "rotate_wait": "rotate_wait",
                    "ожидание ответа (сек)": "rotate_wait",
                    "кол-во попыток подключения": "proxy_attempts",
                    "proxy_attempts": "proxy_attempts",
                    "template_profile_id": "template_profile_id",
                    "id профиля-шаблона": "template_profile_id",
                    "id профиля": "template_profile_id",
                    "web": "web",
                    "кол-во сайтов посещения": "web",
                    "cookie_tabs": "cookie_tabs",
                    "кол-во вкладок": "cookie_tabs",
                    "количество вкладок": "cookie_tabs",
                    "claim": "claim",
                    "кол-во запросов на поток": "claim",
                    "sms_service": "sms_service",
                    "сервис sms": "sms_service",
                    "выбор sms сервиса": "sms_service",
                    "sms_api_key_greedy": "sms_api_key_greedy",
                    "api ключ greedy_bot": "sms_api_key_greedy",
                    "sms_api_key_onlinesim": "sms_api_key_onlinesim",
                    "api ключ onlinesim": "sms_api_key_onlinesim",
                    "sms_api_key": "sms_api_key_greedy",
                    "api сервиса": "sms_api_key_greedy",
                    "sms_code_wait": "sms_code_wait",
                    "ожидание кода (сек)": "sms_code_wait",
                    "sms_price_min": "sms_price_min",
                    "sms_price_max": "sms_price_max",
                    "sms_country": "sms_country",
                    "страна номера": "sms_country",
                    "captcha_service": "captcha_service",
                    "выбор сервиса": "captcha_service",
                    "captcha_api_key": "captcha_api_key",
                    "api ключ капчи": "captcha_api_key",
                    "api_key": "api_key",
                    "api octo browser": "api_key",
                    "hide_profiles": "hide_profiles",
                    "скрыть профиля": "hide_profiles",
                    "manual_wait_sec": "manual_wait_sec",
                    "ожидание ручных действий (сек)": "manual_wait_sec",
                    "admin_enabled": "admin_enabled",
                    "включить админ-настройки": "admin_enabled",
                    "start_stage": "start_stage",
                    "этап старта": "start_stage",
                    "claim_start_mode": "claim_start_mode",
                    "с какого режима начинать?": "claim_start_mode",
                }
                for r in range(1, ws.max_row + 1):
                    raw_k = ws.cell(r, 1).value
                    raw_v = ws.cell(r, 2).value
                    if raw_k is None or raw_v is None:
                        continue
                    k_norm = " ".join(str(raw_k).strip().lower().split())
                    if k_norm in mapping:
                        data[mapping[k_norm]] = str(raw_v).strip()
        except Exception:
            pass

    # 2. Перезаписываем сохранёнными настройками из gui_settings.json
    if GUI_SETTINGS_FILE.exists():
        try:
            saved = json.loads(GUI_SETTINGS_FILE.read_text(encoding="utf-8"))
            if isinstance(saved, dict):
                for k in DEFAULTS:
                    if k in saved and saved[k] is not None:
                        data[k] = saved[k]
        except Exception:
            pass

    return data


def _parse_int_range(raw: str, label: str, min_v: int, max_v: int) -> int:
    txt = (raw or "").strip().replace(",", ".")
    try:
        val = int(float(txt))
    except ValueError:
        raise ValueError(f"«{label}» должно быть целым числом от {min_v} до {max_v}.")
    if val < min_v or val > max_v:
        raise ValueError(f"«{label}» должно быть в диапазоне от {min_v} до {max_v}.")
    return val


def _check_panel_api_sync(
    api_key: str,
    base_url: str = DEFAULT_PANEL_URL,
    expected_mode: str = "",
) -> tuple[bool, str]:
    """Выполняет безопасную проверку GET /v1/worker/mode (ничего не меняет на сервере)."""
    import requests
    from panel_api import PanelAPIError, PanelClient, sanitize_panel_api_key

    clean_key = sanitize_panel_api_key(api_key)
    if not clean_key:
        return False, "Не указан API ключ панели."

    client = PanelClient(clean_key, base_url=base_url)
    try:
        info = client.check_connection()
        srv_mode = info.get("mode", "?")
        exp = str(expected_mode or "").strip().lower()
        if exp in PANEL_MODES and srv_mode != exp:
            return True, f"API работает! Ключ принят. Режим в панели: {srv_mode} (в интерфейсе выбран: {exp})"
        return True, f"API работает! Ключ принят, режим панели: {srv_mode}"
    except PanelAPIError as exc:
        if exc.status == 401:
            return False, f"Ошибка 401: {exc.detail or 'Ключ недействителен или отозван'}"
        if exc.status == 403:
            return False, f"Ошибка 403: {exc.detail or 'Оператор отключён'}"
        return False, f"Ошибка API (HTTP {exc.status}): {exc.detail or 'сервер отклонил запрос'}"
    except requests.RequestException:
        return False, "Нет связи с сервером панели (проверьте интернет и TLS)."
    except Exception as exc:
        return False, f"Ошибка проверки API: {exc}"
    finally:
        client.close()


def _sync_panel_mode_sync(
    api_key: str,
    mode: str,
    base_url: str = DEFAULT_PANEL_URL,
) -> tuple[bool, str]:
    """Отправляет POST /mode (claim/brand) и POST /heartbeat в панель."""
    import requests
    from panel_api import PanelAPIError, PanelClient, sanitize_panel_api_key

    clean_key = sanitize_panel_api_key(api_key)
    if not clean_key:
        return False, "Не указан API ключ панели."

    client = PanelClient(clean_key, base_url=base_url)
    try:
        confirmed = client.set_mode(mode)
        client.heartbeat(stopped=False)
        verified = client.get_mode()
        if verified != confirmed:
            return False, f"Панель вернула режим «{verified}» вместо «{confirmed}»."
        return True, f"Связь установлена! Панель +900 видит основной режим: {verified} (онлайн)."
    except PanelAPIError as exc:
        if exc.status == 401:
            return False, f"Ошибка 401: {exc.detail or 'Ключ недействителен'}"
        if exc.status == 403:
            return False, f"Ошибка 403: {exc.detail or 'Оператор отключён'}"
        return False, f"Ошибка API (HTTP {exc.status}): {exc.detail or 'не удалось передать режим'}"
    except requests.RequestException:
        return False, "Не удалось передать режим в панель: ошибка сети/TLS."
    except Exception as exc:
        return False, f"Ошибка передачи режима: {exc}"
    finally:
        client.close()


class _PillButton(tk.Canvas):
    """Современная скруглённая pill-кнопка с индикатором и плавным hover-эффектом."""

    def __init__(
        self,
        parent,
        text: str,
        command=None,
        bg: str = "#16a34a",
        hover_bg: str = "#15803d",
        fg: str = "#ffffff",
        dot_color: str | None = None,
        min_width: int = 120,
        height: int = 28,
        pad_x: int = 14,
        parent_bg: str = "#ffffff",
    ):
        self._font = tkfont.Font(family="Segoe UI", size=9, weight="bold")
        self._text = text
        self._command = command
        self._fill = bg
        self._hover_fill = hover_bg
        self._disabled_fill = "#94a3b8"
        self._fg = fg
        self._dot_color = dot_color
        self._min_width = min_width
        self._height = height
        self._pad_x = pad_x
        self._parent_bg = parent_bg
        self._hovered = False
        self._state = "normal"

        super().__init__(
            parent,
            width=self._calc_width(),
            height=height,
            bg=parent_bg,
            highlightthickness=0,
            bd=0,
            cursor="hand2",
        )
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self._redraw()

    def _calc_width(self) -> int:
        tw = self._font.measure(self._text)
        dot_extra = 14 if self._dot_color else 0
        return max(self._min_width, tw + dot_extra + self._pad_x * 2)

    def _redraw(self):
        self.delete("all")
        w = self._calc_width()
        h = self._height
        super().configure(width=w, height=h)

        if self._state == "disabled":
            fill = self._disabled_fill
            fg = "#e2e8f0"
            dot_c = "#cbd5e1" if self._dot_color else None
        else:
            fill = self._hover_fill if self._hovered else self._fill
            fg = self._fg
            dot_c = self._dot_color

        x0, y0, x1, y1 = 1, 1, w - 2, h - 2
        r = min(13, (h - 2) // 2)
        d = 2 * r

        self.create_arc(x0, y0, x0 + d, y0 + d, start=90, extent=90, fill=fill, outline=fill)
        self.create_arc(x1 - d, y0, x1, y0 + d, start=0, extent=90, fill=fill, outline=fill)
        self.create_arc(x0, y1 - d, x0 + d, y1, start=180, extent=90, fill=fill, outline=fill)
        self.create_arc(x1 - d, y1 - d, x1, y1, start=270, extent=90, fill=fill, outline=fill)
        self.create_rectangle(x0 + r, y0, x1 - r, y1, fill=fill, outline=fill)
        self.create_rectangle(x0, y0 + r, x1, y1 - r, fill=fill, outline=fill)

        cy = h / 2
        tw = self._font.measure(self._text)
        if dot_c:
            dot_r = 3.5
            gap = 7
            total_w = dot_r * 2 + gap + tw
            start_x = (w - total_w) / 2
            cx_dot = start_x + dot_r
            self.create_oval(
                cx_dot - dot_r,
                cy - dot_r,
                cx_dot + dot_r,
                cy + dot_r,
                fill=dot_c,
                outline=dot_c,
            )
            self.create_text(
                start_x + dot_r * 2 + gap,
                cy,
                text=self._text,
                fill=fg,
                font=self._font,
                anchor="w",
            )
        else:
            self.create_text(w / 2, cy, text=self._text, fill=fg, font=self._font, anchor="center")

    def _on_enter(self, _event=None):
        if self._state != "disabled":
            self._hovered = True
            self._redraw()

    def _on_leave(self, _event=None):
        if self._hovered:
            self._hovered = False
            self._redraw()

    def _on_press(self, _event=None):
        if self._state != "disabled":
            self._hovered = True
            self._redraw()

    def _on_release(self, event=None):
        if self._state == "disabled":
            return
        inside = (
            event is None
            or (0 <= event.x <= self.winfo_width() and 0 <= event.y <= self.winfo_height())
        )
        if inside and callable(self._command):
            self._command()

    def configure(self, **kwargs):
        redraw = False
        if "text" in kwargs:
            self._text = str(kwargs.pop("text"))
            redraw = True
        if "bg" in kwargs:
            self._fill = str(kwargs.pop("bg"))
            redraw = True
        if "hover_bg" in kwargs:
            self._hover_fill = str(kwargs.pop("hover_bg"))
            redraw = True
        if "activebackground" in kwargs:
            self._hover_fill = str(kwargs.pop("activebackground"))
            redraw = True
        if "fg" in kwargs:
            self._fg = str(kwargs.pop("fg"))
            redraw = True
        if "dot_color" in kwargs:
            self._dot_color = kwargs.pop("dot_color")
            redraw = True
        if "state" in kwargs:
            self._state = str(kwargs.pop("state"))
            super().configure(cursor="arrow" if self._state == "disabled" else "hand2")
            redraw = True
        if kwargs:
            super().configure(**kwargs)
        if redraw:
            self._redraw()

    config = configure


class OctoGUI:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Octo Browser Automation — Настройки")
        self.root.resizable(False, False)
        self.root.configure(bg="#f4f6f9")

        self.proc = None
        self.log_win = None
        self.log_text = None
        self._log_font = None
        self._log_size_lbl = None
        self._log_font_size = _load_log_font_size()
        self._log_pos = 0
        self._poll_job = None
        self._log_refresh_job = None

        self._api_checking = False
        self._panel_connecting = False
        self._sending_claim_accs = False
        self._receiving_panel_orders = False
        self._panel_manual_enabled = True
        self._panel_interaction_mode = "manual"  # "manual" | "auto"
        self._panel_menu_popup = None
        self._panel_menu_closed_at = 0.0
        self._manual_takeover_enabled = MANUAL_RECORD_FLAG_FILE.exists()
        self._mode_sync_seq = 0
        self._panel_mode_lock = threading.Lock()

        init = _load_initial_settings()

        style = ttk.Style(root)
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure("Section.TLabel", font=("Segoe UI", 10, "bold"), padding=(8, 3))
        style.configure("Field.TLabel", font=("Segoe UI", 10), background="#ffffff", padding=(8, 3))
        style.configure("Action.TButton", font=("Segoe UI", 10, "bold"), padding=(14, 6))

        outer = tk.Frame(root, bg="#f4f6f9", padx=14, pady=6)
        outer.pack(fill="both", expand=True)

        table = tk.Frame(outer, bg="#cfd6e0", bd=1, relief="solid")
        table.pack(fill="both", expand=True)
        table.grid_columnconfigure(0, minsize=310, weight=1)
        table.grid_columnconfigure(1, minsize=340, weight=1)

        init_auto = str(init.get("autonomous_mode", "нет")).strip().lower()
        init_auto = "да" if init_auto in ("да", "yes", "true", "1") else "нет"
        self._panel_interaction_mode = "auto" if init_auto == "да" else "manual"
        self._panel_manual_enabled = (self._panel_interaction_mode == "manual")

        init_panel_mode = str(init.get("panel_mode", "claim")).strip().lower()
        if init_panel_mode not in PANEL_MODES:
            init_panel_mode = "claim"

        init_panel_txt_only = str(init.get("panel_txt_only", DEFAULTS["panel_txt_only"])).strip().lower()
        init_panel_txt_only = "да" if init_panel_txt_only in ("да", "yes", "true", "1") else "нет"

        init_panel_key = str(init.get("panel_api_key", DEFAULT_PANEL_API_KEY)).strip() or DEFAULT_PANEL_API_KEY

        init_country = str(init.get("sms_country", "Россия"))
        if init_country not in SMS_COUNTRIES:
            init_country = "Россия"

        init_sms_srv = str(init.get("sms_service", "Greedy_bot")).strip()
        if init_sms_srv not in SMS_SERVICES:
            init_sms_srv = SMS_SERVICES[0]

        init_sms_key_greedy = str(
            init.get("sms_api_key_greedy") or init.get("sms_api_key") or DEFAULTS["sms_api_key_greedy"]
        ).strip()
        init_sms_key_onlinesim = str(
            init.get("sms_api_key_onlinesim") or DEFAULTS["sms_api_key_onlinesim"]
        ).strip()

        init_captcha_srv = str(init.get("captcha_service", "2Captcha"))
        if init_captcha_srv not in CAPTCHA_SERVICES:
            init_captcha_srv = CAPTCHA_SERVICES[0]

        raw_init_mode = str(init.get("mode", "claim")).strip().lower()
        init_mode = _MODE_NORM_MAP.get(raw_init_mode, "claim")

        init_manual_work_enabled = str(init.get("manual_work_enabled", "нет")).strip().lower()
        self._manual_work_enabled = init_manual_work_enabled in ("да", "yes", "true", "1")

        init_manual_work_mode = str(
            init.get("manual_work_mode")
            or (raw_init_mode if raw_init_mode in MANUAL_WORK_MODES else DEFAULTS["manual_work_mode"])
        ).strip().lower()
        if init_manual_work_mode not in MANUAL_WORK_MODES:
            init_manual_work_mode = MANUAL_WORK_MODES[0]

        init_hide = str(init.get("hide_profiles", "нет")).strip().lower()
        init_hide = "да" if init_hide in ("да", "yes", "true", "1") else "нет"

        init_claim_start = str(init.get("claim_start_mode", init.get("start_stage", "claim"))).strip().lower()
        init_claim_start = _STAGE_ALIASES.get(init_claim_start, init_claim_start)
        if init_claim_start not in CLAIM_START_MODES:
            init_claim_start = "claim"

        init_test_pid = str(init.get("test_profile_id", DEFAULTS["test_profile_id"])).strip() or DEFAULTS["test_profile_id"]
        init_test_email = str(init.get("test_profile_email", DEFAULTS["test_profile_email"])).strip() or DEFAULTS["test_profile_email"]

        self.vars: dict[str, tk.StringVar] = {
            "autonomous_mode": tk.StringVar(value=init_auto),
            "panel_mode": tk.StringVar(value=init_panel_mode),
            "panel_txt_only": tk.StringVar(value=init_panel_txt_only),
            "panel_api_key": tk.StringVar(value=init_panel_key),
            "test_profile_id": tk.StringVar(value=init_test_pid),
            "test_profile_email": tk.StringVar(value=init_test_email),
            "threads": tk.StringVar(value=str(init["threads"])),
            "mode": tk.StringVar(value=init_mode),
            "rotate_wait": tk.StringVar(value=str(init["rotate_wait"])),
            "proxy_attempts": tk.StringVar(value=str(init["proxy_attempts"])),
            "template_profile_id": tk.StringVar(value=str(init["template_profile_id"])),
            "web": tk.StringVar(value=str(init["web"])),
            "cookie_tabs": tk.StringVar(value=str(init["cookie_tabs"])),
            "claim": tk.StringVar(value=str(init["claim"])),
            "sms_service": tk.StringVar(value=init_sms_srv),
            "sms_api_key_greedy": tk.StringVar(value=init_sms_key_greedy),
            "sms_api_key_onlinesim": tk.StringVar(value=init_sms_key_onlinesim),
            "sms_code_wait": tk.StringVar(value=str(init.get("sms_code_wait", DEFAULTS["sms_code_wait"]))),
            "sms_price_min": tk.StringVar(value=str(init["sms_price_min"])),
            "sms_price_max": tk.StringVar(value=str(init["sms_price_max"])),
            "sms_country": tk.StringVar(value=init_country),
            "captcha_service": tk.StringVar(value=init_captcha_srv),
            "captcha_api_key": tk.StringVar(value=str(init["captcha_api_key"])),
            "api_key": tk.StringVar(value=str(init["api_key"])),
            "hide_profiles": tk.StringVar(value=init_hide),
            "manual_wait_sec": tk.StringVar(value=str(init.get("manual_wait_sec", DEFAULTS["manual_wait_sec"]))),
            "manual_work_mode": tk.StringVar(value=init_manual_work_mode),
            "claim_start_mode": tk.StringVar(value=init_claim_start),
        }
        self.mode_combo = None
        self.claim_start_lbl = None
        self.claim_start_combo = None
        self._claim_start_row_idx = None
        self.btn_manual_work_toggle = None
        self._manual_work_mode_row_idx = None
        self.manual_work_mode_lbl = None
        self.manual_work_mode_combo = None
        self.btn_panel_toggle = None
        self.btn_panel_connect = None
        self.btn_manual_takeover = None
        self.btn_stop_recording = None
        self.btn_check_api = None
        self.btn_test_api = None
        self.btn_receive_orders = None
        self._panel_manual_row_idx = None
        self.panel_manual_lbl = None
        self.panel_manual_frame = None
        self.panel_manual_inner = None
        self.panel_auto_inner = None
        self.panel_auto_mode_lbl = None

        row_idx = 0

        def add_section(title: str, bg_color: str, fg_color: str = "#1f2328", is_top: bool = False):
            nonlocal row_idx
            lbl = tk.Label(
                table,
                text=title,
                bg=bg_color,
                fg=fg_color,
                font=("Segoe UI", 11 if is_top else 10, "bold"),
                anchor="center",
                pady=5 if is_top else 3,
            )
            lbl.grid(row=row_idx, column=0, columnspan=2, sticky="nsew", pady=(0, 1))
            row_idx += 1

        def add_row(label: str, widget_factory):
            nonlocal row_idx
            cur_r = row_idx
            lbl = tk.Label(table, text=label, bg="#ffffff", fg="#1f2328", font=("Segoe UI", 10), anchor="center", padx=10, pady=3)
            lbl.grid(row=cur_r, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
            w = widget_factory(table)
            w.grid(row=cur_r, column=1, sticky="nsew", pady=(0, 1))
            row_idx += 1
            return cur_r, lbl, w

        def make_manual_takeover_widget(parent):
            frame = tk.Frame(parent, bg="#ffffff")
            inner = tk.Frame(frame, bg="#ffffff")
            inner.pack(expand=True, pady=2)
            self.btn_manual_takeover = tk.Button(
                inner,
                text="Выключить" if self._manual_takeover_enabled else "Включить",
                bg="#dc2626" if self._manual_takeover_enabled else "#16a34a",
                fg="#ffffff",
                activebackground="#b91c1c" if self._manual_takeover_enabled else "#15803d",
                activeforeground="#ffffff",
                font=("Segoe UI", 9, "bold"),
                padx=14,
                pady=3,
                relief="flat",
                cursor="hand2",
                command=self._on_toggle_manual_takeover,
            )
            self.btn_manual_takeover.pack(side="left", padx=(0, 8))
            self.btn_stop_recording = tk.Button(
                inner,
                text="Остановить запись",
                bg="#94a3b8",
                fg="#ffffff",
                activebackground="#b45309",
                activeforeground="#ffffff",
                disabledforeground="#e2e8f0",
                font=("Segoe UI", 9, "bold"),
                padx=12,
                pady=3,
                relief="flat",
                cursor="hand2",
                state="disabled",
                command=self._on_stop_manual_recording,
            )
            self.btn_stop_recording.pack(side="left")
            return frame

        def make_panel_toggle_widget(parent):
            frame = tk.Frame(parent, bg="#ffffff")
            inner = tk.Frame(frame, bg="#ffffff")
            inner.pack(expand=True, pady=2)
            self.btn_panel_toggle = _PillButton(
                inner,
                text="Ручное ▾",
                bg="#7c3aed",
                hover_bg="#6d28d9",
                fg="#ffffff",
                dot_color="#ddd6fe",
                min_width=158,
                height=28,
                pad_x=14,
                parent_bg="#ffffff",
                command=self._on_toggle_panel_menu,
            )
            self.btn_panel_toggle.pack(side="left", padx=(0, 8))
            self.btn_check_api = _PillButton(
                inner,
                text="Тест связи",
                bg="#2563eb",
                hover_bg="#1d4ed8",
                fg="#ffffff",
                dot_color=None,
                min_width=104,
                height=28,
                pad_x=14,
                parent_bg="#ffffff",
                command=self.on_check_panel_api,
            )
            self.btn_check_api.pack(side="left")
            return frame

        def make_panel_manual_actions_widget(parent):
            frame = tk.Frame(parent, bg="#ffffff")

            # Блок кнопок для режима «Ручное»
            manual_inner = tk.Frame(frame, bg="#ffffff")
            self.panel_manual_inner = manual_inner
            self.btn_test_api = tk.Button(
                manual_inner,
                text="Отправить данные",
                bg="#7c3aed",
                fg="#ffffff",
                activebackground="#6d28d9",
                activeforeground="#ffffff",
                font=("Segoe UI", 9, "bold"),
                padx=12,
                pady=3,
                relief="flat",
                cursor="hand2",
                command=self.on_send_claim_accs_direct,
            )
            self.btn_test_api.pack(side="left", padx=(0, 8))
            self.btn_receive_orders = tk.Button(
                manual_inner,
                text="Получить приказы в txt",
                bg="#0f766e",
                fg="#ffffff",
                activebackground="#115e59",
                activeforeground="#ffffff",
                font=("Segoe UI", 9, "bold"),
                padx=12,
                pady=3,
                relief="flat",
                cursor="hand2",
                command=self.on_receive_panel_orders_direct,
            )
            self.btn_receive_orders.pack(side="left")

            # Блок кнопок для режима «Автоматическое» (кнопка «Связь» + текущий основной режим)
            auto_inner = tk.Frame(frame, bg="#ffffff")
            self.panel_auto_inner = auto_inner
            self.btn_panel_connect = _PillButton(
                auto_inner,
                text="Связь",
                bg="#16a34a",
                hover_bg="#15803d",
                fg="#ffffff",
                dot_color="#86efac",
                min_width=116,
                height=28,
                pad_x=16,
                parent_bg="#ffffff",
                command=self.on_panel_connect_sync,
            )
            self.btn_panel_connect.pack(side="left", padx=(0, 10))
            self.panel_auto_mode_lbl = tk.Label(
                auto_inner,
                text=f"режим: {self.vars['panel_mode'].get()}",
                bg="#f1f5f9",
                fg="#334155",
                font=("Segoe UI", 9, "bold"),
                padx=10,
                pady=3,
            )
            self.panel_auto_mode_lbl.pack(side="left")
            return frame

        def make_sms_price_widget(parent):
            frame = tk.Frame(parent, bg="#ffffff")
            inner = tk.Frame(frame, bg="#ffffff")
            inner.pack(expand=True, pady=2)
            tk.Label(inner, text="от", bg="#ffffff", fg="#374151", font=("Segoe UI", 9)).pack(side="left", padx=(0, 4))
            tk.Spinbox(
                inner,
                from_=1,
                to=100,
                width=6,
                textvariable=self.vars["sms_price_min"],
                font=("Segoe UI", 10),
                justify="center",
                bd=1,
                relief="solid",
                highlightthickness=0,
            ).pack(side="left")
            tk.Label(inner, text="до", bg="#ffffff", fg="#374151", font=("Segoe UI", 9)).pack(side="left", padx=(10, 4))
            tk.Spinbox(
                inner,
                from_=1,
                to=100,
                width=6,
                textvariable=self.vars["sms_price_max"],
                font=("Segoe UI", 10),
                justify="center",
                bd=1,
                relief="solid",
                highlightthickness=0,
            ).pack(side="left")
            tk.Label(inner, text="₽", bg="#ffffff", fg="#374151", font=("Segoe UI", 10, "bold")).pack(side="left", padx=(6, 0))
            return frame

        # Основные настройки (самый верхний раздел; лишние разделы удалены)
        add_section("# Основные настройки", "#fff2cc", "#1f2328", is_top=True)

        def make_panel_mode_combo(parent):
            cb = ttk.Combobox(parent, textvariable=self.vars["panel_mode"], values=PANEL_MODES, state="readonly", font=("Segoe UI", 10), justify="center")
            cb.bind("<<ComboboxSelected>>", self._on_panel_mode_changed)
            return cb

        add_row("Основной режим", make_panel_mode_combo)
        add_row("Потоки", lambda p: tk.Spinbox(p, from_=1, to=100, textvariable=self.vars["threads"], font=("Segoe UI", 10), justify="center", bd=0, highlightthickness=0))

        def make_mode_combo(parent):
            cb = ttk.Combobox(parent, textvariable=self.vars["mode"], values=MODES, state="readonly", font=("Segoe UI", 10), justify="center")
            cb.bind("<<ComboboxSelected>>", self._on_mode_changed)
            self.mode_combo = cb
            return cb

        add_row("Режим", make_mode_combo)

        def make_claim_start_combo(parent):
            cb = ttk.Combobox(parent, textvariable=self.vars["claim_start_mode"], values=CLAIM_START_MODES, state="readonly", font=("Segoe UI", 10), justify="center")
            self.claim_start_combo = cb
            return cb

        self._claim_start_row_idx, self.claim_start_lbl, _ = add_row("С какого режима начинать?", make_claim_start_combo)

        # Прокси
        add_section("# Прокси", "#f8d7da", "#58151c")
        add_row("Ожидание ответа (сек)", lambda p: tk.Spinbox(p, from_=1, to=100, textvariable=self.vars["rotate_wait"], font=("Segoe UI", 10), justify="center", bd=0, highlightthickness=0))
        add_row("Кол-во попыток подключения", lambda p: tk.Spinbox(p, from_=1, to=100, textvariable=self.vars["proxy_attempts"], font=("Segoe UI", 10), justify="center", bd=0, highlightthickness=0))

        # Настройки режимов
        add_section("# Настройки режимов", "#d1e7dd", "#0f5132")
        add_row("ID профиля-шаблона", lambda p: tk.Entry(p, textvariable=self.vars["template_profile_id"], font=("Segoe UI", 10), justify="center", bd=0, highlightthickness=0))
        add_row("Кол-во сайтов посещения", lambda p: tk.Spinbox(p, from_=0, to=1000, textvariable=self.vars["web"], font=("Segoe UI", 10), justify="center", bd=0, highlightthickness=0))
        add_row("Кол-во вкладок", lambda p: tk.Spinbox(p, from_=1, to=20, textvariable=self.vars["cookie_tabs"], font=("Segoe UI", 10), justify="center", bd=0, highlightthickness=0))
        add_row("Кол-во запросов на поток", lambda p: tk.Spinbox(p, from_=1, to=100, textvariable=self.vars["claim"], font=("Segoe UI", 10), justify="center", bd=0, highlightthickness=0))

        # Sms (Greedy_bot и OnlineSIM)
        add_section("# Sms", "#e0e7ff", "#1e3a8a")
        add_row("Выбор сервиса", lambda p: ttk.Combobox(p, textvariable=self.vars["sms_service"], values=SMS_SERVICES, state="readonly", font=("Segoe UI", 10), justify="center"))
        add_row("API ключ Greedy_bot", lambda p: tk.Entry(p, textvariable=self.vars["sms_api_key_greedy"], font=("Segoe UI", 9), justify="center", bd=0, highlightthickness=0))
        add_row("API ключ OnlineSIM", lambda p: tk.Entry(p, textvariable=self.vars["sms_api_key_onlinesim"], font=("Segoe UI", 9), justify="center", bd=0, highlightthickness=0))
        add_row("Ожидание кода (сек)", lambda p: tk.Spinbox(p, from_=5, to=300, textvariable=self.vars["sms_code_wait"], font=("Segoe UI", 10), justify="center", bd=0, highlightthickness=0))
        add_row("Цена за номер (руб., 1–100)", make_sms_price_widget)
        add_row("Страна номера", lambda p: ttk.Combobox(p, textvariable=self.vars["sms_country"], values=SMS_COUNTRIES, state="readonly", font=("Segoe UI", 10), justify="center"))

        # Капча (только настройки в интерфейсе; API ключ капчи — 1-я строка)
        add_section("# Капча", "#f3e8ff", "#581c87")
        add_row("API ключ капчи", lambda p: tk.Entry(p, textvariable=self.vars["captcha_api_key"], font=("Segoe UI", 10), justify="center", bd=0, highlightthickness=0))
        add_row("Выбор сервиса", lambda p: ttk.Combobox(p, textvariable=self.vars["captcha_service"], values=CAPTCHA_SERVICES, state="readonly", font=("Segoe UI", 10), justify="center"))

        def make_manual_work_toggle_widget(parent):
            frame = tk.Frame(parent, bg="#ffffff")
            inner = tk.Frame(frame, bg="#ffffff")
            inner.pack(expand=True, pady=2)
            self.btn_manual_work_toggle = _PillButton(
                inner,
                text="Выключить" if self._manual_work_enabled else "Включить",
                bg="#dc2626" if self._manual_work_enabled else "#16a34a",
                hover_bg="#b91c1c" if self._manual_work_enabled else "#15803d",
                fg="#ffffff",
                dot_color="#fecaca" if self._manual_work_enabled else "#86efac",
                min_width=136,
                height=28,
                pad_x=16,
                parent_bg="#ffffff",
                command=self._on_toggle_manual_work,
            )
            self.btn_manual_work_toggle.pack(side="left")
            return frame

        def make_manual_work_mode_combo(parent):
            cb = ttk.Combobox(
                parent,
                textvariable=self.vars["manual_work_mode"],
                values=MANUAL_WORK_MODES,
                state="readonly",
                font=("Segoe UI", 10),
                justify="center",
            )
            self.manual_work_mode_combo = cb
            return cb

        # Ручная работа
        add_section("# Ручная работа", "#cffafe", "#164e63")
        add_row("Ручная работа", make_manual_work_toggle_widget)
        self._manual_work_mode_row_idx, self.manual_work_mode_lbl, _ = add_row(
            "Режим ручной работы",
            make_manual_work_mode_combo,
        )
        add_row("Взаимодействие с панелью +900", make_panel_toggle_widget)
        add_row("API панели", lambda p: tk.Entry(p, textvariable=self.vars["panel_api_key"], font=("Segoe UI", 9), justify="center", bd=0, highlightthickness=0))
        self._panel_manual_row_idx, self.panel_manual_lbl, self.panel_manual_frame = add_row("Ручной режим", make_panel_manual_actions_widget)

        # Дополнительные настройки
        add_section("# Дополнительные настройки", "#ffe5d0", "#7c2d12")
        add_row("Api Octo Browser", lambda p: tk.Entry(p, textvariable=self.vars["api_key"], font=("Segoe UI", 10), justify="center", bd=0, highlightthickness=0))
        add_row("Скрыть профиля", lambda p: ttk.Combobox(p, textvariable=self.vars["hide_profiles"], values=HIDE_PROFILES_OPTIONS, state="readonly", font=("Segoe UI", 10), justify="center"))
        add_row("Ручной перехват (запись)", make_manual_takeover_widget)
        add_row("Ожидание ручных действий (сек)", lambda p: tk.Spinbox(p, from_=5, to=600, textvariable=self.vars["manual_wait_sec"], font=("Segoe UI", 10), justify="center", bd=0, highlightthickness=0))

        self._sync_claim_start_visibility()
        self._sync_manual_work_visibility()
        self._sync_panel_manual_visibility()

        # Нижняя панель: слева «Сохранить» и «Открыть лог», справа «Остановить» (при запуске) и «Запустить»
        btn_bar = tk.Frame(outer, bg="#f4f6f9", pady=8)
        btn_bar.pack(fill="x")

        btn_save = tk.Button(btn_bar, text="Сохранить", bg="#e5e7eb", fg="#111827", font=("Segoe UI", 10, "bold"), padx=20, pady=7, relief="flat", cursor="hand2", command=self.on_save)
        btn_open_log = tk.Button(btn_bar, text="Открыть лог", bg="#334155", fg="#ffffff", activebackground="#475569", activeforeground="#ffffff", font=("Segoe UI", 10, "bold"), padx=18, pady=7, relief="flat", cursor="hand2", command=self._open_log_window)
        self.btn_stop = tk.Button(btn_bar, text="Остановить", bg="#dc2626", fg="#ffffff", font=("Segoe UI", 10, "bold"), padx=20, pady=7, relief="flat", cursor="hand2", command=self.on_stop)
        self.btn_run = tk.Button(btn_bar, text="Запустить", bg="#16a34a", fg="#ffffff", font=("Segoe UI", 10, "bold"), padx=24, pady=7, relief="flat", cursor="hand2", command=self.on_run)
        btn_save.pack(side="left")
        btn_open_log.pack(side="left", padx=(10, 0))
        self.btn_run.pack(side="right")

        self.status_lbl = tk.Label(outer, text="", bg="#f4f6f9", fg="#374151", font=("Segoe UI", 9))
        self.status_lbl.pack(fill="x")

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _save_panel_mode_silent(self, mode: str):
        try:
            SOFT_DIR.mkdir(parents=True, exist_ok=True)
            payload = {}
            if GUI_SETTINGS_FILE.exists():
                try:
                    existing = json.loads(GUI_SETTINGS_FILE.read_text(encoding="utf-8"))
                    if isinstance(existing, dict):
                        payload.update(existing)
                except Exception:
                    pass
            payload["panel_mode"] = mode
            GUI_SETTINGS_FILE.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass

    def _log_gui(self, msg: str):
        """Пишет строку в soft/log.txt и сразу обновляет окно лога, если оно открыто."""
        _write_gui_log(msg)
        try:
            self.root.after(0, self._update_log_view)
        except Exception:
            pass

    # ---------- Автопередача режима при переключении «Основной режим» ----------
    def _update_auto_mode_badge(self, mode: str, synced: bool = False):
        if self.panel_auto_mode_lbl is None:
            return
        try:
            if synced:
                self.panel_auto_mode_lbl.config(
                    text=f"✓ {mode}",
                    bg="#dcfce7",
                    fg="#166534",
                )
            else:
                self.panel_auto_mode_lbl.config(
                    text=f"режим: {mode}",
                    bg="#f1f5f9",
                    fg="#334155",
                )
        except Exception:
            pass

    def _on_panel_mode_changed(self, event=None):
        mode = self.vars["panel_mode"].get().strip().lower()
        raw_key = self.vars["panel_api_key"].get().strip()
        if mode not in PANEL_MODES:
            return
        self._update_auto_mode_badge(mode, synced=False)
        self._save_panel_mode_silent(mode)
        if not raw_key:
            return
        self._mode_sync_seq += 1
        seq = self._mode_sync_seq
        self.status_lbl.config(text=f"Передаю режим «{mode}» в панель...", fg="#1d4ed8")
        self._log_gui(f"[Панель | Режим] -> POST {DEFAULT_PANEL_URL}/mode {{\"mode\": \"{mode}\"}} + POST /heartbeat")

        def _worker():
            with self._panel_mode_lock:
                if seq != self._mode_sync_seq:
                    return
                ok, msg = _sync_panel_mode_sync(raw_key, mode, base_url=DEFAULT_PANEL_URL)
            self._log_gui(f"[Панель | Режим] <- {'OK' if ok else 'ОШИБКА'}: {msg}")
            def _apply():
                if seq != self._mode_sync_seq:
                    return
                self.status_lbl.config(text=msg, fg="#15803d" if ok else "#b91c1c")
                if ok:
                    self._update_auto_mode_badge(mode, synced=True)
            try:
                self.root.after(0, _apply)
            except Exception:
                pass

        threading.Thread(target=_worker, name="sync-panel-mode", daemon=True).start()

    # ---------- Кнопка «Связь» (передача и подтверждение основного режима claim / brand в панель +900) ----------
    def on_panel_connect_sync(self):
        if self._panel_connecting:
            return
        raw_key = self.vars["panel_api_key"].get().strip()
        if not raw_key:
            self.status_lbl.config(text="Укажите «API панели» перед связью с панелью.", fg="#b91c1c")
            self._log_gui("[Панель | Связь] ОШИБКА: поле «API панели» пустое.")
            messagebox.showwarning("Связь с панелью +900", "Поле «API панели» пустое.")
            return

        mode = self.vars["panel_mode"].get().strip().lower()
        if mode not in PANEL_MODES:
            mode = "claim"
            self.vars["panel_mode"].set(mode)

        self._save_panel_mode_silent(mode)
        self._panel_connecting = True
        if self.btn_panel_connect is not None:
            self.btn_panel_connect.configure(state="disabled", text="Связываюсь...")
        self.status_lbl.config(text=f"Устанавливаю связь с панелью +900 (основной режим: {mode})...", fg="#1d4ed8")
        self._log_gui(
            f"[Панель | Связь] -> POST {DEFAULT_PANEL_URL}/mode {{\"mode\": \"{mode}\"}} + POST /heartbeat + GET /mode"
        )

        def _worker():
            with self._panel_mode_lock:
                ok, msg = _sync_panel_mode_sync(raw_key, mode, base_url=DEFAULT_PANEL_URL)
            self._log_gui(f"[Панель | Связь] <- {'OK' if ok else 'ОШИБКА'}: {msg}")
            try:
                self.root.after(0, lambda: self._on_panel_connect_sync_done(ok, msg, mode))
            except Exception:
                pass

        threading.Thread(target=_worker, name="panel-connect-sync", daemon=True).start()

    def _on_panel_connect_sync_done(self, ok: bool, msg: str, mode: str):
        self._panel_connecting = False
        if self.btn_panel_connect is not None:
            self.btn_panel_connect.configure(state="normal", text="Связь")
        if ok:
            self._update_auto_mode_badge(mode, synced=True)
            self.status_lbl.config(text=msg, fg="#15803d")
            messagebox.showinfo("Связь с панелью +900", msg)
        else:
            self._update_auto_mode_badge(mode, synced=False)
            self.status_lbl.config(text=msg, fg="#b91c1c")
            messagebox.showerror("Связь с панелью +900", msg)

    # ---------- Проверка работоспособности API панели ----------
    def on_check_panel_api(self):
        if self._api_checking:
            return
        raw_key = self.vars["panel_api_key"].get().strip()
        if not raw_key:
            self.status_lbl.config(text="Укажите «API панели» перед проверкой.", fg="#b91c1c")
            self._log_gui("[Панель | Тест связи] ОШИБКА: поле «API панели» пустое.")
            messagebox.showwarning("Проверка API", "Поле «API панели» пустое.")
            return

        expected_mode = self.vars["panel_mode"].get().strip().lower()
        self._api_checking = True
        if self.btn_check_api is not None:
            self.btn_check_api.configure(state="disabled", text="Проверяю API...")
        self.status_lbl.config(text="Проверяю связь с API панели (GET /mode)...", fg="#1d4ed8")
        self._log_gui(f"[Панель | Тест связи] -> GET {DEFAULT_PANEL_URL}/mode (ожидаемый режим: {expected_mode})")

        def _worker():
            # Ждём завершения активного POST /mode, чтобы исключить гонку при быстром клике после смены режима
            with self._panel_mode_lock:
                ok, msg = _check_panel_api_sync(raw_key, base_url=DEFAULT_PANEL_URL, expected_mode=expected_mode)
            self._log_gui(f"[Панель | Тест связи] <- {'OK' if ok else 'ОШИБКА'}: {msg}")
            try:
                self.root.after(0, lambda: self._on_check_panel_api_done(ok, msg))
            except Exception:
                pass

        threading.Thread(target=_worker, name="check-panel-api", daemon=True).start()

    def _on_check_panel_api_done(self, ok: bool, msg: str):
        self._api_checking = False
        if self.btn_check_api is not None:
            self.btn_check_api.configure(state="normal", text="Тест связи")
        if ok:
            self.status_lbl.config(text=msg, fg="#15803d")
            messagebox.showinfo("Проверка API панели", msg)
        else:
            self.status_lbl.config(text=msg, fg="#b91c1c")
            messagebox.showerror("Проверка API панели", msg)

    # ---------- Прямая отправка resourse/claim_accs.txt из главного окна ----------
    def on_send_claim_accs_direct(self):
        if self._sending_claim_accs:
            return
        raw_key = self.vars["panel_api_key"].get().strip()
        if not raw_key:
            self.status_lbl.config(text="Укажите «API панели» перед отправкой.", fg="#b91c1c")
            self._log_gui("[Панель | claim_accs.txt] ОШИБКА: поле «API панели» пустое.")
            messagebox.showwarning("Отправка claim_accs.txt", "Поле «API панели» пустое.")
            return
        self._sending_claim_accs = True
        if self.btn_test_api is not None:
            self.btn_test_api.configure(state="disabled", text="Отправляю...")
        self.status_lbl.config(text="Отправляю resourse/admin/claim_accs.txt в панель...", fg="#1d4ed8")
        self._log_gui(f"[Панель | admin/claim_accs.txt] --- Старт отправки файла resourse/admin/{CLAIM_ACCS_TXT.name} ---")

        def _worker():
            import requests
            from panel_api import (
                PanelAPIError,
                PanelClient,
                is_standard_youtube_channel_id,
                lookup_profile_email,
                parse_claim_accs_file,
            )
            client = None
            try:
                records, errs = parse_claim_accs_file(CLAIM_ACCS_TXT)
                if errs:
                    for e_ln in errs:
                        self._log_gui(f"[Панель | claim_accs.txt] ОШИБКА ФАЙЛА: {e_ln}")
                    msg = "; ".join(errs[:3])
                    def _err():
                        self.status_lbl.config(text=f"Ошибка claim_accs.txt: {msg}", fg="#b91c1c")
                        messagebox.showerror("Ошибка claim_accs.txt", "\n".join(errs[:10]))
                    self.root.after(0, _err)
                    return
                if not records:
                    self._log_gui("[Панель | claim_accs.txt] Файл пуст — нет строк для отправки.")
                    def _empty():
                        self.status_lbl.config(text="resourse/admin/claim_accs.txt пуст.", fg="#b91c1c")
                        messagebox.showwarning("Отправка данных", "Файл resourse/admin/claim_accs.txt пуст.")
                    self.root.after(0, _empty)
                    return

                by_profile: dict[str, list[dict]] = {}
                non_std = []
                for rec in records:
                    by_profile.setdefault(rec["profile_id"], []).append(rec["channel"])
                    cid_val = rec["channel"]["channel_id"]
                    if not is_standard_youtube_channel_id(cid_val):
                        non_std.append(cid_val)

                self._log_gui(
                    f"[Панель | claim_accs.txt] Прочитано каналов: {len(records)} (профилей: {len(by_profile)}). "
                    f"-> POST /mode claim + POST /heartbeat"
                )
                client = PanelClient(raw_key, base_url=DEFAULT_PANEL_URL)
                with self._panel_mode_lock:
                    confirmed_mode = client.set_mode("claim")
                    hb_resp = client.heartbeat(stopped=False)
                self._save_panel_mode_silent(confirmed_mode)
                if isinstance(hb_resp, dict):
                    self._log_gui(
                        f"[Панель | claim_accs.txt] <- mode={confirmed_mode}, heartbeat: "
                        f"stop={hb_resp.get('stop')}, flags={hb_resp.get('flags', [])}, blocked={len(hb_resp.get('blocked') or [])}"
                    )

                total_sent = 0
                for pid, ch_list in by_profile.items():
                    email = lookup_profile_email(pid, EXCEL_FILE)
                    self._log_gui(f"[Панель | claim_accs.txt] -> POST /profiles/register (profile_id={pid})")
                    client.register_profile(pid, email)
                    for ch in ch_list:
                        self._log_gui(
                            f"  [Канал] id={ch['channel_id']} | brand_id={ch.get('brand_account_id', '—')} | "
                            f"google_name={ch.get('brand_account_UID', '—')} | channel_name={ch.get('channel_name', '—')} | "
                            f"date={ch.get('created_on', '—')} | views={ch.get('views', 0)} | 3f={1 if ch.get('has_3f') else 0}"
                        )
                    eid = str(uuid.uuid4())
                    self._log_gui(f"[Панель | claim_accs.txt] -> POST /channels/sync (profile_id={pid}, full=true, channels={len(ch_list)})")
                    resp = client.sync_channels(pid, eid, ch_list, full=True)
                    cnt = int(resp.get("count", len(ch_list)) if isinstance(resp, dict) else len(ch_list))
                    self._log_gui(f"[Панель | claim_accs.txt] <- HTTP 200 OK (count={cnt})")
                    total_sent += cnt

                extra = f" (нестандартная длина ID: {', '.join(non_std[:3])})" if non_std else ""
                ok_msg = f"Отправлено каналов в панель: {total_sent} (профилей: {len(by_profile)}){extra}."
                self._log_gui(f"[Панель | claim_accs.txt] ГОТОВО: {ok_msg}")
                self._log_gui(
                    "[Панель | claim_accs.txt] Примечание: новые ID появятся во вкладке «Продажа». "
                    "Если ID уже были ранее в базе (например, в «Неактивные»/архиве или на другом профиле), "
                    "сервер обновит checked_at или запишет «Конфликт профилей» в «Инциденты»."
                )
                def _done():
                    self.vars["panel_mode"].set("claim")
                    self.status_lbl.config(text=ok_msg, fg="#15803d")
                    messagebox.showinfo("Отправка claim_accs.txt", ok_msg)
                self.root.after(0, _done)
            except PanelAPIError as exc:
                err_msg = f"Ошибка API (HTTP {exc.status}): {exc.detail or 'сервер отклонил запрос'}"
                self._log_gui(f"[Панель | claim_accs.txt] ОШИБКА: {err_msg}")
                self.root.after(0, lambda m=err_msg: (self.status_lbl.config(text=m, fg="#b91c1c"), messagebox.showerror("Ошибка API", m)))
            except requests.RequestException as exc:
                err_msg = f"Ошибка сети/TLS: {type(exc).__name__}"
                self._log_gui(f"[Панель | claim_accs.txt] ОШИБКА: {err_msg}")
                self.root.after(0, lambda m=err_msg: (self.status_lbl.config(text=m, fg="#b91c1c"), messagebox.showerror("Ошибка сети", m)))
            except Exception as exc:
                err_msg = f"Ошибка отправки: {exc}"
                self._log_gui(f"[Панель | claim_accs.txt] ОШИБКА: {err_msg}")
                self.root.after(0, lambda m=err_msg: (self.status_lbl.config(text=m, fg="#b91c1c"), messagebox.showerror("Ошибка", m)))
            finally:
                if client is not None:
                    client.close()
                def _restore():
                    self._sending_claim_accs = False
                    if self.btn_test_api is not None:
                        self.btn_test_api.configure(state="normal", text="Отправить данные")
                try:
                    self.root.after(0, _restore)
                except Exception:
                    pass

        threading.Thread(target=_worker, name="send-claim-accs-direct", daemon=True).start()

    # ---------- Прямой приём приказов (Brand 1 / Brand 2 / 3 Check) в TXT ----------
    def on_receive_panel_orders_direct(self):
        if self._receiving_panel_orders:
            return
        raw_key = self.vars["panel_api_key"].get().strip()
        if not raw_key:
            self.status_lbl.config(text="Укажите «API панели» перед получением приказов.", fg="#b91c1c")
            self._log_gui("[Панель | Приём в TXT] ОШИБКА: поле «API панели» пустое.")
            messagebox.showwarning("Получение приказов", "Поле «API панели» пустое.")
            return

        self._receiving_panel_orders = True
        if self.btn_receive_orders is not None:
            self.btn_receive_orders.configure(state="disabled", text="Получаю...")
        self.status_lbl.config(text="Получаю приказы (Brand 1 / Brand 2 / 3 Check) в TXT...", fg="#0f766e")
        self._log_gui("[Панель | Приём в TXT] --- Старт получения приказов от панели (POST /mode=brand -> POST /claim) ---")

        def _worker():
            import requests
            from panel_api import (
                PanelAPIError,
                PanelClient,
                PanelStateStore,
                drain_panel_orders_to_txt,
                make_panel_scope_key,
            )
            client = None
            try:
                client = PanelClient(raw_key, base_url=DEFAULT_PANEL_URL)
                store = PanelStateStore(PANEL_STATE_FILE, scope_key=make_panel_scope_key(DEFAULT_PANEL_URL, raw_key))
                with self._panel_mode_lock:
                    confirmed_mode = client.set_mode("brand")
                    client.heartbeat(stopped=False, accepting=True)
                self._save_panel_mode_silent(confirmed_mode)
                self._log_gui(f"[Панель | Приём в TXT] <- режим панели подтверждён: {confirmed_mode}")

                target_paths = {
                    "brand1": BRAND1_TXT,
                    "brand2": BRAND2_TXT,
                    "check_3f": BRAND3_TXT,
                }
                stats = drain_panel_orders_to_txt(
                    client,
                    store,
                    target_paths,
                    max_jobs=200,
                    log_cb=self._log_gui,
                )
                total = stats["total"]
                summary = (
                    f"Получено приказов: {total} "
                    f"(brand1: {stats['brand1']}, brand2: {stats['brand2']}, brand3: {stats['check_3f']}"
                    + (f", пропущено: {stats['skipped']}" if stats["skipped"] else "")
                    + (f", ошибок: {stats['errors']}" if stats["errors"] else "")
                    + ")"
                )
                self._log_gui(f"[Панель | Приём в TXT] ГОТОВО: {summary}")

                def _ok_ui():
                    self.vars["panel_mode"].set("brand")
                    if total > 0:
                        self.status_lbl.config(text=summary, fg="#15803d")
                        messagebox.showinfo(
                            "Получение приказов в txt",
                            f"{summary}\n\nФайлы обновлены в папке resourse/admin/:\n"
                            f"- brand1.txt\n- brand2.txt\n- brand3.txt",
                        )
                    else:
                        self.status_lbl.config(text="Очередь приказов панели пуста.", fg="#374151")
                        messagebox.showinfo("Получение приказов в txt", "В очереди панели сейчас нет новых приказов.")
                self.root.after(0, _ok_ui)
            except PanelAPIError as exc:
                err_msg = f"HTTP {exc.status}: {exc.detail or 'ошибка API панели'}"
                self._log_gui(f"[Панель | Приём в TXT] ОШИБКА: {err_msg}")
                self.root.after(0, lambda m=err_msg: (self.status_lbl.config(text=f"Ошибка панели: {m}", fg="#b91c1c"), messagebox.showerror("Получение приказов", m)))
            except requests.RequestException:
                err_msg = "Нет связи с сервером панели (проверьте интернет и TLS)."
                self._log_gui(f"[Панель | Приём в TXT] ОШИБКА: {err_msg}")
                self.root.after(0, lambda m=err_msg: (self.status_lbl.config(text=m, fg="#b91c1c"), messagebox.showerror("Получение приказов", m)))
            except Exception as exc:
                err_msg = f"{type(exc).__name__}: {exc}"
                self._log_gui(f"[Панель | Приём в TXT] ОШИБКА: {err_msg}")
                self.root.after(0, lambda m=err_msg: (self.status_lbl.config(text=f"Ошибка: {m}", fg="#b91c1c"), messagebox.showerror("Получение приказов", m)))
            finally:
                if client is not None:
                    client.close()
                def _restore():
                    self._receiving_panel_orders = False
                    if self.btn_receive_orders is not None:
                        self.btn_receive_orders.configure(state="normal", text="Получить приказы в txt")
                try:
                    self.root.after(0, _restore)
                except Exception:
                    pass

        threading.Thread(target=_worker, name="receive-panel-orders-direct", daemon=True).start()

    def _on_toggle_manual_takeover(self):
        self._manual_takeover_enabled = not self._manual_takeover_enabled
        if self._manual_takeover_enabled:
            try:
                SOFT_DIR.mkdir(parents=True, exist_ok=True)
                MANUAL_RECORD_FLAG_FILE.write_text("on", encoding="utf-8")
            except Exception as exc:
                self._manual_takeover_enabled = False
                messagebox.showerror("Ручной перехват", f"Не удалось включить ручной перехват:\n{exc}")
                return
            if self.btn_manual_takeover is not None:
                self.btn_manual_takeover.configure(
                    text="Выключить",
                    bg="#dc2626",
                    activebackground="#b91c1c",
                )
            wait_s = self.vars["manual_wait_sec"].get().strip() or "60"
            msg = (
                f"Ручной перехват ВКЛЮЧЁН — при неизвестном окне или проблеме бот отдаст управление "
                f"(до {wait_s}с) и запишет ваши действия в soft/recordings/."
            )
            self.status_lbl.config(text=msg, fg="#b91c1c")
            self._log_gui(f"[Ручной перехват] {msg}")
        else:
            try:
                if MANUAL_RECORD_FLAG_FILE.exists():
                    MANUAL_RECORD_FLAG_FILE.unlink()
            except Exception:
                pass
            if self.btn_manual_takeover is not None:
                self.btn_manual_takeover.configure(
                    text="Включить",
                    bg="#16a34a",
                    activebackground="#15803d",
                )
            msg = "Ручной перехват ВЫКЛЮЧЕН — запись сохранена, автоматика продолжает работу."
            self.status_lbl.config(text=msg, fg="#15803d")
            self._log_gui(f"[Ручной перехват] {msg}")
        self._sync_stop_recording_button()

    def _sync_stop_recording_button(self):
        if self.btn_stop_recording is None:
            return
        is_active = (
            self.proc is not None
            and self.proc.poll() is None
            and MANUAL_RECORD_ACTIVE_FILE.exists()
        )
        try:
            if is_active:
                self.btn_stop_recording.configure(
                    state="normal",
                    bg="#d97706",
                    activebackground="#b45309",
                )
            else:
                self.btn_stop_recording.configure(
                    state="disabled",
                    bg="#94a3b8",
                )
        except Exception:
            pass

    def _on_stop_manual_recording(self):
        if not MANUAL_RECORD_ACTIVE_FILE.exists():
            self._sync_stop_recording_button()
            return
        try:
            SOFT_DIR.mkdir(parents=True, exist_ok=True)
            MANUAL_RECORD_STOP_FILE.write_text("stop", encoding="utf-8")
            STOP_AFTER_THREAD_FILE.write_text("stop", encoding="utf-8")
        except Exception as exc:
            messagebox.showerror("Остановка записи", f"Не удалось остановить запись:\n{exc}")
            return
        msg = "Запись остановлена — текущий поток доработает, после чего софт остановится."
        self.status_lbl.config(text=msg, fg="#b45309")
        self._log_gui(f"[Ручной перехват] {msg}")
        if self.btn_stop_recording is not None:
            self.btn_stop_recording.configure(state="disabled", bg="#94a3b8")

    def _close_panel_mode_menu(self, _event=None):
        popup = self._panel_menu_popup
        self._panel_menu_popup = None
        self._panel_menu_closed_at = time.monotonic()
        if popup is not None:
            try:
                popup.destroy()
            except Exception:
                pass

    def _on_toggle_panel_menu(self):
        if self._panel_menu_popup is not None and self._panel_menu_popup.winfo_exists():
            self._close_panel_mode_menu()
            return
        # Если меню только что закрылось кликом по самой кнопке — не открываем повторно мгновенно
        if time.monotonic() - self._panel_menu_closed_at < 0.18:
            return

        btn = self.btn_panel_toggle
        if btn is None:
            return
        btn.update_idletasks()
        bx = btn.winfo_rootx()
        by = btn.winfo_rooty() + btn.winfo_height() + 4

        popup = tk.Toplevel(self.root)
        popup.overrideredirect(True)
        popup.attributes("-topmost", True)
        popup.configure(bg="#cbd5e1")
        self._panel_menu_popup = popup

        card = tk.Frame(popup, bg="#ffffff", padx=5, pady=5)
        card.pack(padx=1, pady=1)

        items = [
            ("manual", "Ручное", "отправка данных и приём в txt", "#7c3aed"),
            ("auto", "Автоматическое", "автономная работа + кнопка Связь", "#0f766e"),
        ]

        for mode_key, title, subtitle, dot_col in items:
            is_active = (self._panel_interaction_mode == mode_key)
            base_bg = "#f5f3ff" if (is_active and mode_key == "manual") else (
                "#f0fdfa" if (is_active and mode_key == "auto") else "#ffffff"
            )
            hover_bg = "#ede9fe" if mode_key == "manual" else "#ccfbf1"

            row_f = tk.Frame(card, bg=base_bg, padx=10, pady=6, cursor="hand2")
            row_f.pack(fill="x", pady=1)

            dot_lbl = tk.Label(row_f, text="●", bg=base_bg, fg=dot_col, font=("Segoe UI", 10), cursor="hand2")
            dot_lbl.pack(side="left", padx=(0, 8))

            txt_box = tk.Frame(row_f, bg=base_bg, cursor="hand2")
            txt_box.pack(side="left", fill="x", expand=True)

            title_lbl = tk.Label(
                txt_box,
                text=title,
                bg=base_bg,
                fg="#0f172a",
                font=("Segoe UI", 9, "bold"),
                anchor="w",
                cursor="hand2",
            )
            title_lbl.pack(fill="x")

            sub_lbl = tk.Label(
                txt_box,
                text=subtitle,
                bg=base_bg,
                fg="#64748b",
                font=("Segoe UI", 8),
                anchor="w",
                cursor="hand2",
            )
            sub_lbl.pack(fill="x")

            check_lbl = tk.Label(
                row_f,
                text="✓" if is_active else "",
                bg=base_bg,
                fg=dot_col,
                font=("Segoe UI", 10, "bold"),
                width=2,
                cursor="hand2",
            )
            check_lbl.pack(side="right", padx=(8, 0))

            widgets = (row_f, dot_lbl, txt_box, title_lbl, sub_lbl, check_lbl)

            def _set_bg(color, ws=widgets):
                for w in ws:
                    try:
                        w.configure(bg=color)
                    except Exception:
                        pass

            def _pick(_ev=None, mk=mode_key):
                self._close_panel_mode_menu()
                self._set_panel_interaction_mode(mk)

            for w in widgets:
                w.bind("<Enter>", lambda _e, c=hover_bg, ws=widgets: _set_bg(c, ws))
                w.bind("<Leave>", lambda _e, c=base_bg, ws=widgets: _set_bg(c, ws))
                w.bind("<Button-1>", _pick)

        popup.update_idletasks()
        pw = popup.winfo_reqwidth()
        ph = popup.winfo_reqheight()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        px = min(bx, max(8, sw - pw - 8))
        py = by if (by + ph <= sh - 40) else max(8, btn.winfo_rooty() - ph - 4)
        popup.geometry(f"+{px}+{py}")

        def _on_focus_out(_event=None):
            def _check():
                if self._panel_menu_popup is not popup:
                    return
                try:
                    focused = popup.focus_get()
                    if focused is None or focused.winfo_toplevel() is not popup:
                        self._close_panel_mode_menu()
                except Exception:
                    self._close_panel_mode_menu()
            try:
                self.root.after(20, _check)
            except Exception:
                self._close_panel_mode_menu()

        popup.bind("<Escape>", self._close_panel_mode_menu)
        popup.bind("<FocusOut>", _on_focus_out)
        popup.focus_force()

    def _set_panel_interaction_mode(self, mode: str, announce: bool = True):
        if mode not in ("manual", "auto"):
            mode = "manual"
        self._panel_interaction_mode = mode
        self._panel_manual_enabled = (mode == "manual")
        self.vars["autonomous_mode"].set("да" if mode == "auto" else "нет")
        self._sync_panel_manual_visibility()
        if not announce:
            return
        if mode == "manual":
            self.status_lbl.config(
                text="Взаимодействие с панелью +900: Ручное (отправка и приём в txt).",
                fg="#6d28d9",
            )
        else:
            cur_pm = self.vars["panel_mode"].get().strip().lower()
            self.status_lbl.config(
                text=f"Взаимодействие с панелью +900: Автоматическое (нажмите «Связь» для синхронизации режима {cur_pm}).",
                fg="#0f766e",
            )

    def _sync_panel_manual_visibility(self):
        if self.panel_manual_lbl is None or self.panel_manual_frame is None or self._panel_manual_row_idx is None:
            return
        mode = self._panel_interaction_mode
        self.panel_manual_lbl.grid(row=self._panel_manual_row_idx, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
        self.panel_manual_frame.grid(row=self._panel_manual_row_idx, column=1, sticky="nsew", pady=(0, 1))

        if mode == "manual":
            self.panel_manual_lbl.config(text="Ручной режим")
            if self.panel_auto_inner is not None:
                self.panel_auto_inner.pack_forget()
            if self.panel_manual_inner is not None:
                self.panel_manual_inner.pack(expand=True, pady=2)
            if self.btn_panel_toggle is not None:
                self.btn_panel_toggle.configure(
                    text="Ручное ▾",
                    bg="#7c3aed",
                    hover_bg="#6d28d9",
                    dot_color="#ddd6fe",
                )
        else:
            self.panel_manual_lbl.config(text="Автоматический режим")
            if self.panel_manual_inner is not None:
                self.panel_manual_inner.pack_forget()
            if self.panel_auto_inner is not None:
                self.panel_auto_inner.pack(expand=True, pady=2)
            if self.btn_panel_toggle is not None:
                self.btn_panel_toggle.configure(
                    text="Автоматическое ▾",
                    bg="#0f766e",
                    hover_bg="#115e59",
                    dot_color="#5eead4",
                )

    def _sync_manual_work_visibility(self):
        if (
            self.manual_work_mode_lbl is None
            or self.manual_work_mode_combo is None
            or self._manual_work_mode_row_idx is None
        ):
            return
        if self._manual_work_enabled:
            self.manual_work_mode_lbl.grid(
                row=self._manual_work_mode_row_idx, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1)
            )
            self.manual_work_mode_combo.grid(
                row=self._manual_work_mode_row_idx, column=1, sticky="nsew", pady=(0, 1)
            )
            if self.btn_manual_work_toggle is not None:
                self.btn_manual_work_toggle.configure(
                    text="Выключить",
                    bg="#dc2626",
                    hover_bg="#b91c1c",
                    dot_color="#fecaca",
                )
        else:
            self.manual_work_mode_lbl.grid_remove()
            self.manual_work_mode_combo.grid_remove()
            if self.btn_manual_work_toggle is not None:
                self.btn_manual_work_toggle.configure(
                    text="Включить",
                    bg="#16a34a",
                    hover_bg="#15803d",
                    dot_color="#86efac",
                )

    def _on_toggle_manual_work(self):
        self._manual_work_enabled = not self._manual_work_enabled
        self._sync_manual_work_visibility()
        if self._manual_work_enabled:
            cur_m = self.vars["manual_work_mode"].get().strip()
            self.status_lbl.config(text=f"Ручная работа включена (режим: {cur_m}).", fg="#15803d")
        else:
            self.status_lbl.config(text="Ручная работа выключена.", fg="#374151")

    def _sync_claim_start_visibility(self):
        if self.claim_start_lbl is None or self.claim_start_combo is None or self._claim_start_row_idx is None:
            return
        mode = self.vars["mode"].get().strip().lower()
        if mode == "claim":
            self.claim_start_lbl.grid(row=self._claim_start_row_idx, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
            self.claim_start_combo.grid(row=self._claim_start_row_idx, column=1, sticky="nsew", pady=(0, 1))
        else:
            self.claim_start_lbl.grid_remove()
            self.claim_start_combo.grid_remove()

    def _on_mode_changed(self, event=None):
        self._sync_claim_start_visibility()

    def _on_close(self):
        self._close_panel_mode_menu()
        for fl in (MANUAL_RECORD_FLAG_FILE, MANUAL_RECORD_ACTIVE_FILE, MANUAL_RECORD_STOP_FILE, STOP_AFTER_THREAD_FILE):
            try:
                if fl.exists():
                    fl.unlink()
            except Exception:
                pass
        for job_attr in ("_poll_job", "_log_refresh_job"):
            job = getattr(self, job_attr, None)
            if job is not None:
                try:
                    self.root.after_cancel(job)
                except Exception:
                    pass
                setattr(self, job_attr, None)
        self.root.destroy()

    def collect_and_validate(self) -> dict:
        autonomous_mode = self.vars["autonomous_mode"].get().strip().lower()
        if autonomous_mode not in YES_NO_OPTIONS:
            raise ValueError("В поле «Автономная работа» выберите «да» или «нет».")

        panel_mode = self.vars["panel_mode"].get().strip().lower()
        if panel_mode not in PANEL_MODES:
            raise ValueError(f"В поле «Основной режим» выберите значение из списка: {', '.join(PANEL_MODES)}")

        panel_txt_only = self.vars["panel_txt_only"].get().strip().lower()
        if panel_txt_only not in YES_NO_OPTIONS:
            raise ValueError("В поле «Только приём в TXT» выберите «да» или «нет».")

        panel_api_key = self.vars["panel_api_key"].get().strip()
        if autonomous_mode == "да" and not panel_api_key:
            raise ValueError("Для автономной работы укажите «API панели».")

        threads = _parse_int_range(self.vars["threads"].get(), "threads (Потоки)", 1, 100)
        raw_mode = self.vars["mode"].get().strip().lower()
        mode = _MODE_NORM_MAP.get(raw_mode)
        if not mode:
            raise ValueError(f"Выберите режим из списка: {', '.join(MODES)}")
        manual_work_enabled = "да" if self._manual_work_enabled else "нет"
        manual_work_mode = self.vars["manual_work_mode"].get().strip().lower()
        if manual_work_mode not in MANUAL_WORK_MODES:
            manual_work_mode = MANUAL_WORK_MODES[0]
        rotate_wait = _parse_int_range(self.vars["rotate_wait"].get(), "Ожидание ответа (сек)", 1, 100)
        proxy_attempts = _parse_int_range(self.vars["proxy_attempts"].get(), "Кол-во попыток подключения", 1, 100)
        template_profile_id = self.vars["template_profile_id"].get().strip()
        web = _parse_int_range(self.vars["web"].get(), "Кол-во сайтов посещения", 0, 1000)
        cookie_tabs = _parse_int_range(self.vars["cookie_tabs"].get(), "Кол-во вкладок", 1, 20)
        claim = _parse_int_range(self.vars["claim"].get(), "Кол-во запросов на поток", 1, 100)

        sms_service = self.vars["sms_service"].get().strip()
        if sms_service not in SMS_SERVICES:
            raise ValueError(f"Выберите SMS-сервис из списка: {', '.join(SMS_SERVICES)}")
        sms_api_key_greedy = self.vars["sms_api_key_greedy"].get().strip()
        sms_api_key_onlinesim = self.vars["sms_api_key_onlinesim"].get().strip()
        sms_api_key = sms_api_key_onlinesim if sms_service == "OnlineSIM" else sms_api_key_greedy
        sms_code_wait = _parse_int_range(self.vars["sms_code_wait"].get(), "Ожидание кода (сек)", 5, 300)
        sms_price_min = _parse_int_range(self.vars["sms_price_min"].get(), "Цена за номер (от, руб.)", 1, 100)
        sms_price_max = _parse_int_range(self.vars["sms_price_max"].get(), "Цена за номер (до, руб.)", 1, 100)
        if sms_price_min > sms_price_max:
            raise ValueError("Минимальная цена за номер не может быть больше максимальной.")
        sms_country = self.vars["sms_country"].get().strip()
        if sms_country not in SMS_COUNTRIES:
            raise ValueError("Выберите страну номера из списка.")

        captcha_service = self.vars["captcha_service"].get().strip()
        if captcha_service not in CAPTCHA_SERVICES:
            raise ValueError("Выберите сервис капчи из списка.")
        captcha_api_key = self.vars["captcha_api_key"].get().strip()

        api_key = self.vars["api_key"].get().strip()
        need_octo_key = not (autonomous_mode == "да" and panel_mode == "brand" and panel_txt_only == "да")
        if need_octo_key and not api_key:
            raise ValueError("Укажите Api Octo Browser.")

        hide_profiles = self.vars["hide_profiles"].get().strip().lower()
        if hide_profiles not in HIDE_PROFILES_OPTIONS:
            raise ValueError("В поле «Скрыть профиля» выберите «да» или «нет».")
        manual_wait_sec = _parse_int_range(self.vars["manual_wait_sec"].get(), "Ожидание ручных действий (сек)", 5, 600)

        claim_start_mode = self.vars["claim_start_mode"].get().strip().lower()
        claim_start_mode = _STAGE_ALIASES.get(claim_start_mode, claim_start_mode)
        if claim_start_mode not in CLAIM_START_MODES:
            claim_start_mode = "claim"

        eff_admin_enabled = "да" if (mode == "claim" and claim_start_mode == "parse") else "нет"
        start_stage = claim_start_mode if mode == "claim" else "старт"

        test_profile_id = self.vars["test_profile_id"].get().strip() or DEFAULTS["test_profile_id"]
        test_profile_email = self.vars["test_profile_email"].get().strip() or DEFAULTS["test_profile_email"]

        return {
            "autonomous_mode": autonomous_mode,
            "panel_mode": panel_mode,
            "panel_txt_only": panel_txt_only,
            "panel_api_key": panel_api_key,
            "test_profile_id": test_profile_id,
            "test_profile_email": test_profile_email,
            "threads": threads,
            "mode": mode,
            "rotate_wait": rotate_wait,
            "proxy_attempts": proxy_attempts,
            "template_profile_id": template_profile_id,
            "web": web,
            "cookie_tabs": cookie_tabs,
            "claim": claim,
            "sms_service": sms_service,
            "sms_api_key_greedy": sms_api_key_greedy,
            "sms_api_key_onlinesim": sms_api_key_onlinesim,
            "sms_api_key": sms_api_key,
            "sms_code_wait": sms_code_wait,
            "sms_price_min": sms_price_min,
            "sms_price_max": sms_price_max,
            "sms_country": sms_country,
            "captcha_service": captcha_service,
            "captcha_api_key": captcha_api_key,
            "api_key": api_key,
            "hide_profiles": hide_profiles,
            "manual_wait_sec": manual_wait_sec,
            "manual_work_enabled": manual_work_enabled,
            "manual_work_mode": manual_work_mode,
            "admin_enabled": eff_admin_enabled,
            "start_stage": start_stage,
            "claim_start_mode": claim_start_mode,
        }

    def _sync_excel_set(self, cfg: dict):
        if not EXCEL_FILE.exists():
            return
        try:
            wb = load_workbook(EXCEL_FILE)
            if "set" not in wb.sheetnames:
                return
            ws = wb["set"]
            key_map = {
                "autonomous_mode": cfg["autonomous_mode"],
                "panel_mode": cfg["panel_mode"],
                "panel_txt_only": cfg["panel_txt_only"],
                "panel_api_key": cfg["panel_api_key"],
                "threads": cfg["threads"],
                "mode": cfg["mode"],
                "rotate_wait": cfg["rotate_wait"],
                "proxy_attempts": cfg["proxy_attempts"],
                "template_profile_id": cfg["template_profile_id"],
                "web": cfg["web"],
                "cookie_tabs": cfg["cookie_tabs"],
                "claim": cfg["claim"],
                "sms_service": cfg["sms_service"],
                "sms_api_key_greedy": cfg["sms_api_key_greedy"],
                "sms_api_key_onlinesim": cfg["sms_api_key_onlinesim"],
                "sms_api_key": cfg["sms_api_key"],
                "sms_code_wait": cfg["sms_code_wait"],
                "sms_price_min": cfg["sms_price_min"],
                "sms_price_max": cfg["sms_price_max"],
                "sms_country": cfg["sms_country"],
                "captcha_service": cfg["captcha_service"],
                "captcha_api_key": cfg["captcha_api_key"],
                "api_key": cfg["api_key"],
                "hide_profiles": cfg["hide_profiles"],
                "manual_wait_sec": cfg["manual_wait_sec"],
                "admin_enabled": cfg["admin_enabled"],
                "start_stage": cfg["start_stage"],
                "claim_start_mode": cfg["claim_start_mode"],
            }
            for r in range(1, ws.max_row + 1):
                k = str(ws.cell(r, 1).value or "").strip().lower()
                if k in key_map:
                    ws.cell(r, 2, value=key_map[k])
            wb.save(EXCEL_FILE)
        except PermissionError:
            pass

    def _save_log_font_size(self):
        try:
            SOFT_DIR.mkdir(parents=True, exist_ok=True)
            payload = {}
            if GUI_SETTINGS_FILE.exists():
                try:
                    existing = json.loads(GUI_SETTINGS_FILE.read_text(encoding="utf-8"))
                    if isinstance(existing, dict):
                        payload.update(existing)
                except Exception:
                    pass
            payload["log_font_size"] = self._log_font_size
            GUI_SETTINGS_FILE.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass

    def _save_settings_silent(self) -> dict:
        cfg = self.collect_and_validate()
        SOFT_DIR.mkdir(parents=True, exist_ok=True)
        payload = dict(cfg)
        payload["log_font_size"] = self._log_font_size
        GUI_SETTINGS_FILE.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        self._sync_excel_set(cfg)
        return cfg

    def on_save(self) -> bool:
        try:
            self._save_settings_silent()
        except Exception as e:
            messagebox.showerror("Ошибка настроек", str(e))
            return False

        self.status_lbl.config(text="Настройки сохранены.", fg="#15803d")
        messagebox.showinfo("Сохранено", "Настройки сохранены.")
        return True

    def _apply_log_font_size(self, new_size: int):
        size = _clamp_font_size(new_size)
        self._log_font_size = size
        if self._log_font is not None:
            try:
                self._log_font.configure(size=size)
            except Exception:
                pass
        if getattr(self, "_log_font_bold", None) is not None:
            try:
                self._log_font_bold.configure(size=size)
            except Exception:
                pass
        if self._log_size_lbl is not None:
            try:
                self._log_size_lbl.config(text=f"{size} pt")
            except Exception:
                pass
        self._save_log_font_size()

    def _zoom_log(self, delta: int):
        self._apply_log_font_size(self._log_font_size + delta)

    def _on_log_mousewheel(self, event):
        delta = getattr(event, "delta", 0)
        num = getattr(event, "num", None)
        if delta > 0 or num == 4:
            self._zoom_log(1)
        elif delta < 0 or num == 5:
            self._zoom_log(-1)
        return "break"

    def _on_log_ctrl_key(self, event):
        ks = str(getattr(event, "keysym", "") or "")
        kc = getattr(event, "keycode", None)
        if ks in ("plus", "equal", "KP_Add") or (os.name == "nt" and kc in (187, 107)):
            self._zoom_log(1)
            return "break"
        if ks in ("minus", "underscore", "KP_Subtract") or (os.name == "nt" and kc in (189, 109)):
            self._zoom_log(-1)
            return "break"
        if ks in ("0", "KP_0") or (os.name == "nt" and kc in (48, 96)):
            self._apply_log_font_size(DEFAULT_LOG_FONT_SIZE)
            return "break"
        return None

    def _place_log_window(self, win):
        try:
            self.root.update_idletasks()
            rx = int(self.root.winfo_x())
            ry = int(self.root.winfo_y())
            rw = int(self.root.winfo_width())
            sw = int(self.root.winfo_screenwidth())
            sh = int(self.root.winfo_screenheight())
            win_w = min(980, max(640, sw - 60))
            win_h = min(560, max(400, sh - 100))
            gap = 14
            avail_right = sw - (rx + rw + gap) - 16
            if avail_right >= 640:
                win_w = min(win_w, avail_right)
                lx = rx + rw + gap
                ly = max(10, min(ry, sh - win_h - 60))
            else:
                lx = max(10, sw - win_w - 20)
                ly = max(10, min(ry + 30, sh - win_h - 60))
            win.geometry(f"{win_w}x{win_h}+{lx}+{ly}")
        except Exception:
            win.geometry("920x520")

    def _on_log_close(self):
        if self._log_refresh_job is not None:
            try:
                self.root.after_cancel(self._log_refresh_job)
            except Exception:
                pass
            self._log_refresh_job = None
        win = self.log_win
        self.log_win = None
        self.log_text = None
        self._log_font = None
        self._log_size_lbl = None
        if win is not None:
            try:
                win.destroy()
            except Exception:
                pass

    def _open_log_window(self):
        try:
            LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
            if not LOG_FILE.exists():
                LOG_FILE.write_text("", encoding="utf-8")
        except Exception:
            pass

        if self.log_win is not None and self.log_win.winfo_exists():
            try:
                self.log_win.lift()
                self.log_win.focus_force()
                return
            except Exception:
                pass

        win = tk.Toplevel(self.root)
        win.title("Лог действий — Octo Browser Automation")
        self._place_log_window(win)
        win.configure(bg="#0f172a")
        win.protocol("WM_DELETE_WINDOW", self._on_log_close)

        top = tk.Frame(win, bg="#1e293b", padx=10, pady=6)
        top.pack(fill="x")
        tk.Label(top, text="Живой лог (soft/log.txt)", bg="#1e293b", fg="#f8fafc", font=("Segoe UI", 10, "bold")).pack(side="left")
        tk.Button(
            top,
            text="Очистить лог",
            bg="#b91c1c",
            fg="#ffffff",
            activebackground="#dc2626",
            activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=2,
            relief="flat",
            cursor="hand2",
            command=self._clear_log,
        ).pack(side="left", padx=(12, 0))

        zoom_bar = tk.Frame(top, bg="#1e293b")
        zoom_bar.pack(side="right")
        tk.Label(zoom_bar, text="Масштаб (Ctrl + колесо):", bg="#1e293b", fg="#94a3b8", font=("Segoe UI", 9)).pack(side="left", padx=(0, 6))
        tk.Button(zoom_bar, text="−", bg="#334155", fg="#f8fafc", activebackground="#475569", activeforeground="#ffffff", font=("Segoe UI", 10, "bold"), width=3, pady=1, relief="flat", cursor="hand2", command=lambda: self._zoom_log(-1)).pack(side="left", padx=2)
        self._log_size_lbl = tk.Label(zoom_bar, text=f"{self._log_font_size} pt", bg="#1e293b", fg="#f8fafc", font=("Segoe UI", 9, "bold"), width=6)
        self._log_size_lbl.pack(side="left", padx=2)
        tk.Button(zoom_bar, text="+", bg="#334155", fg="#f8fafc", activebackground="#475569", activeforeground="#ffffff", font=("Segoe UI", 10, "bold"), width=3, pady=1, relief="flat", cursor="hand2", command=lambda: self._zoom_log(1)).pack(side="left", padx=2)
        tk.Button(zoom_bar, text="Сброс", bg="#334155", fg="#e2e8f0", activebackground="#475569", activeforeground="#ffffff", font=("Segoe UI", 9), padx=8, pady=2, relief="flat", cursor="hand2", command=lambda: self._apply_log_font_size(DEFAULT_LOG_FONT_SIZE)).pack(side="left", padx=(6, 0))

        self._log_font = tkfont.Font(root=win, family="Consolas", size=self._log_font_size)
        self._log_font_bold = tkfont.Font(root=win, family="Consolas", size=self._log_font_size, weight="bold")
        txt = tk.Text(win, bg="#0b1120", fg="#e2e8f0", insertbackground="#e2e8f0", font=self._log_font, wrap="none", state="disabled")
        txt.tag_configure("log_ok", foreground="#4ade80", font=self._log_font_bold)
        txt.tag_configure("log_err", foreground="#f87171", font=self._log_font_bold)
        txt.tag_configure("log_warn", foreground="#fbbf24")
        txt.tag_configure("log_header", foreground="#38bdf8", font=self._log_font_bold)
        sb_y = ttk.Scrollbar(win, orient="vertical", command=txt.yview)
        sb_x = ttk.Scrollbar(win, orient="horizontal", command=txt.xview)
        txt.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        sb_y.pack(side="right", fill="y")
        sb_x.pack(side="bottom", fill="x")
        txt.pack(fill="both", expand=True)

        for target_w in (win, top, txt):
            target_w.bind("<Control-MouseWheel>", self._on_log_mousewheel)
            target_w.bind("<Control-Button-4>", self._on_log_mousewheel)
            target_w.bind("<Control-Button-5>", self._on_log_mousewheel)
            target_w.bind("<Control-Key>", self._on_log_ctrl_key)

        self.log_win = win
        self.log_text = txt
        self._log_pos = 0
        self._update_log_view()
        self._schedule_log_refresh()

    def _schedule_log_refresh(self):
        if self._log_refresh_job is not None:
            try:
                self.root.after_cancel(self._log_refresh_job)
            except Exception:
                pass
            self._log_refresh_job = None
        if self.log_win is None or not self.log_win.winfo_exists():
            return
        self._update_log_view()
        self._log_refresh_job = self.root.after(400, self._schedule_log_refresh)

    def _clear_log(self):
        with _GUI_LOG_LOCK:
            try:
                LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
                LOG_FILE.write_text("", encoding="utf-8")
            except Exception as exc:
                messagebox.showerror("Очистка лога", f"Не удалось очистить soft/log.txt:\n{exc}")
                return
        self._log_pos = 0
        if self.log_text is not None and self.log_win is not None and self.log_win.winfo_exists():
            try:
                self.log_text.configure(state="normal")
                self.log_text.delete("1.0", "end")
                self.log_text.configure(state="disabled")
            except Exception:
                pass

    def _insert_colored_log_chunk(self, chunk: str):
        if self.log_text is None or not chunk:
            return
        for line in chunk.splitlines(keepends=True):
            low = line.lower()
            # Особая раскраска итоговой строки: Успешно (зелёным) и Не успешно (красным при >0)
            if "=== итого |" in low or "=== готово |" in low or "проход завершён | успешно:" in low:
                if "не успешно:" in low and "не успешно: 0" not in low:
                    parts = line.split("Не успешно:", 1)
                    self.log_text.insert("end", parts[0], "log_ok")
                    self.log_text.insert("end", "Не успешно:" + parts[1], "log_err")
                elif "с ошибкой:" in low and "с ошибкой: 0" not in low:
                    parts = line.split("С ошибкой:", 1)
                    self.log_text.insert("end", parts[0], "log_ok")
                    self.log_text.insert("end", "С ошибкой:" + parts[1], "log_err")
                else:
                    self.log_text.insert("end", line, "log_ok")
                continue

            # Итоговый список профилей после выполнения потоков
            if " |   [+] " in line:
                self.log_text.insert("end", line, "log_ok")
                continue
            if " |   [-] " in line:
                self.log_text.insert("end", line, "log_err")
                continue
            if " |   [~] " in line:
                self.log_text.insert("end", line, "log_warn")
                continue

            if any(k in low for k in (
                "успешная авторизация",
                "успешная добыча",
                "успешный нагул куки",
                "успешная выдача",
                "успешная передача",
                "успешная смена ip",
                "поток успешно завершён",
                "status = good",
            )):
                self.log_text.insert("end", line, "log_ok")
            elif any(k in low for k in (
                "ошибка:",
                "ошибка смены ip",
                "критическая ошибка",
                "status = bad",
                "status = no account",
                "authqrerror",
                "traceback",
            )):
                self.log_text.insert("end", line, "log_err")
            elif any(k in low for k in (
                "жду ",
                "ожидание",
                "ожидаю",
                "пауза",
                "лимит 429",
                "повтор ",
                "повторн",
                "не удалось обновить тег",
                "ошибка при запросе api_link",
                "ip остался прежним",
                "[ручной перехват]",
                "предупреждение",
            )):
                self.log_text.insert("end", line, "log_warn")
            elif "=== старт " in low:
                self.log_text.insert("end", line, "log_header")
            else:
                self.log_text.insert("end", line)

    def _update_log_view(self):
        if self.log_text is None or self.log_win is None or not self.log_win.winfo_exists():
            return
        try:
            if LOG_FILE.exists():
                data = LOG_FILE.read_text(encoding="utf-8", errors="replace")
                if len(data) < self._log_pos:
                    self.log_text.configure(state="normal")
                    self.log_text.delete("1.0", "end")
                    self._log_pos = 0
                    if data:
                        self._insert_colored_log_chunk(data)
                        self.log_text.see("end")
                        self._log_pos = len(data)
                    self.log_text.configure(state="disabled")
                elif len(data) > self._log_pos:
                    self.log_text.configure(state="normal")
                    self._insert_colored_log_chunk(data[self._log_pos:])
                    self.log_text.see("end")
                    self._log_pos = len(data)
                    self.log_text.configure(state="disabled")
        except Exception:
            pass

    def _poll_process(self):
        self._poll_job = None
        self._update_log_view()
        self._sync_stop_recording_button()

        if self.proc is not None:
            rc = self.proc.poll()
            if rc is not None:
                self._on_process_finished(returncode=rc)
                return
            self._poll_job = self.root.after(500, self._poll_process)

    def _set_running_buttons(self, running: bool):
        if running:
            self.btn_run.configure(state="disabled", text="Выполняется...")
            self.btn_stop.pack_forget()
            self.btn_run.pack_forget()
            self.btn_run.pack(side="right")
            self.btn_stop.pack(side="right", padx=(0, 8))
        else:
            self.btn_stop.pack_forget()
            self.btn_run.configure(state="normal", text="Запустить")

    def _on_process_finished(self, returncode: int | None = None, stopped_by_user: bool = False):
        if self._poll_job is not None:
            try:
                self.root.after_cancel(self._poll_job)
            except Exception:
                pass
            self._poll_job = None
        self.proc = None
        self._set_running_buttons(False)
        self._sync_stop_recording_button()
        if stopped_by_user:
            self.status_lbl.config(text="Процесс остановлен.", fg="#b91c1c")
        elif returncode not in (None, 0):
            self.status_lbl.config(text=f"Процесс завершился с ошибкой (код {returncode}). См. лог.", fg="#b91c1c")
        else:
            self.status_lbl.config(text="Процесс завершён.", fg="#15803d")

    def on_stop(self):
        p = self.proc
        if p is not None and p.poll() is None:
            # Даём автономному процессу до 3 сек на корректную отправку heartbeat(stopped=true)
            try:
                STOP_FLAG_FILE.write_text("stop", encoding="utf-8")
                p.wait(timeout=3.0)
            except Exception:
                pass
            if p.poll() is None:
                try:
                    if os.name == "nt":
                        no_win = getattr(subprocess, "CREATE_NO_WINDOW", 0)
                        subprocess.run(
                            ["taskkill", "/F", "/T", "/PID", str(p.pid)],
                            capture_output=True,
                            timeout=10,
                            creationflags=no_win,
                        )
                    else:
                        p.terminate()
                        try:
                            p.wait(timeout=3)
                        except subprocess.TimeoutExpired:
                            p.kill()
                except Exception:
                    try:
                        p.kill()
                    except Exception:
                        pass
            try:
                if STOP_FLAG_FILE.exists():
                    STOP_FLAG_FILE.unlink()
            except Exception:
                pass
        self._on_process_finished(stopped_by_user=True)

    def on_run(self):
        if self.proc is not None and self.proc.poll() is None:
            self._open_log_window()
            return
        try:
            cfg = self._save_settings_silent()
        except Exception as e:
            messagebox.showerror("Ошибка настроек", str(e))
            return

        if STOP_FLAG_FILE.exists():
            try:
                STOP_FLAG_FILE.unlink()
            except Exception:
                pass

        python_exe = _find_python_console()
        env = os.environ.copy()
        env["PYTHONPATH"] = str(SOFT_DIR) + (os.pathsep + env["PYTHONPATH"] if env.get("PYTHONPATH") else "")
        env["PYTHONUNBUFFERED"] = "1"
        env["PYTHONIOENCODING"] = "utf-8"
        creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
        stderr_fh = None
        try:
            LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
            stderr_fh = open(LOG_FILE, "a", encoding="utf-8", errors="replace")
            self.proc = subprocess.Popen(
                [python_exe, str(MAIN_PY)],
                cwd=str(ROOT),
                env=env,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=stderr_fh,
                creationflags=creation_flags,
            )
            self._set_running_buttons(True)
            if cfg.get("autonomous_mode") == "да":
                self.status_lbl.config(
                    text=f"Автономный режим запущен (панель: {cfg.get('panel_mode')}).",
                    fg="#1d4ed8",
                )
            else:
                self.status_lbl.config(text="Процесс запущен.", fg="#1d4ed8")
            self._open_log_window()
            self._poll_job = self.root.after(400, self._poll_process)
        except Exception as e:
            self._on_process_finished(returncode=-1)
            messagebox.showerror("Ошибка запуска", f"Не удалось запустить программу: {e}")
        finally:
            if stderr_fh is not None:
                try:
                    stderr_fh.close()
                except Exception:
                    pass


def _enable_hidpi():
    """Включает чёткое масштабирование шрифтов и интерфейса (HiDPI) в Windows."""
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


def main():
    _enable_hidpi()
    root = tk.Tk()
    try:
        root.tk.call("tk", "scaling", 1.25)
    except Exception:
        pass
    OctoGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
