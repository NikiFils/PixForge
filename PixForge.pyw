# -*- coding: utf-8 -*-
# ВАЖНО: первая строка файла не должна быть Unix-shebang (#!/usr/bin/env python3).
# Python Launcher из Windows читает shebang и пытается запустить «python3.exe»,
# а в PATH первым идёт Store-alias из %LOCALAPPDATA%\Microsoft\WindowsApps,
# который указывает в C:\Program Files\WindowsApps\...PythonManager\python3.exe
# и падает с «Отказано в доступе» (окно «Python Launcher is sorry to say ...»).
"""
PixForge — универсальный конвертер изображений и PSD.

Возможности:
  • Пакетная обработка изображений с пошаговым превью
  • Входные форматы: PSD, PSB, TIFF, TGA, BMP, WebP, GIF, ICO,
                     PNG, JPEG, PDF, AI, HEIC/HEIF
  • Выходные форматы: PNG (прозр./бел.), JPG, WEBP, TIFF, BMP, PDF, AVIF
  • Фильтры по артикулам, папкам и датам
  • Импорт списка артикулов из TXT / CSV / XLSX / DOCX и Google Sheets
  • Автоматические отчёты по завершении
  • Тёмная / светлая / системная тема, адаптивная раскладка

Репозиторий:  https://github.com/NikiFils/PixForge
Автор:        NikiFils
Лицензия:     MIT

Зависимости:  ставятся отдельным файлом PixForge_launcher.pyw — он читает
              список REQUIRED_PACKAGES прямо из этого файла. Сам PixForge
              только проверяет библиотеки и, если их нет, просит запустить
              лончер (окно — через user32.MessageBoxW, без tkinter и pip).
"""

import sys, os, io, re, csv, json, datetime, fnmatch, traceback, zipfile
import importlib, importlib.util, threading, time, unicodedata
import base64, xml.etree.ElementTree as ET
from pathlib import Path

# ============================================================================
#  МЕТАДАННЫЕ ПРИЛОЖЕНИЯ
# ============================================================================
APP_NAME    = "PixForge"
APP_VERSION = "1.0"          # версия зафиксирована; больше не меняется
APP_TAGLINE = "Универсальный конвертер изображений и PSD"
APP_AUTHOR  = "NikiFils"
APP_YEAR    = "2026"
APP_LICENSE = "MIT"
APP_REPO    = "https://github.com/NikiFils/PixForge"

__version__ = APP_VERSION
__author__  = APP_AUTHOR
__license__ = APP_LICENSE

# Образец для полей «Префикс»/«Суффикс» и для подсказки-примера под ними
# (`render.png → web_render_ps.png`). Один источник правды на весь UI.
NAME_PLACEHOLDER_PREFIX = "web_"
NAME_PLACEHOLDER_SUFFIX = "_ps"
NAME_SAMPLE_STEM = "render"

# Подпись блока «Изменять имена файлов при сохранении». Одна константа на
# чекбокс и на самопроверку вёрстки: второй такой блок в интерфейсе
# появиться не должен — это ловится в _verify_name_block().
NAME_BLOCK_LABEL = "Изменять имена файлов при сохранении"

# Подписи НАД полями ввода префикса и суффикса. Раньше два поля выглядели
# одинаково и было непонятно, где префикс, а где суффикс — теперь над каждым
# полем стоит своя маленькая подпись (HINT_SIZE).
NAME_PREFIX_LABEL = "Префикс"
NAME_SUFFIX_LABEL = "Суффикс"

# ============================================================================
#  ПУТИ И ФАЙЛЫ
# ============================================================================
def _user_data_dir():
    """Папка данных приложения: %APPDATA%\\PixForge (A30).

    Раньше настройки лежали в `~/.pixforge_settings.json` — нестандартно для
    Windows и недоступно при перенаправленных профилях. Теперь используется
    %APPDATA%, фолбэки — %LOCALAPPDATA% и домашняя папка.
    """
    try:
        base = os.getenv("APPDATA") or os.getenv("LOCALAPPDATA")
    except Exception:
        base = None
    root = Path(base) if base else Path.home()
    return root / APP_NAME

DATA_DIR      = _user_data_dir()
LOG_PATH      = DATA_DIR / "pixforge_error.log"
SETTINGS_FILE = DATA_DIR / "settings.json"
# Пакеты, которые лончер уже пытался поставить и не смог. Файл пишет
# PixForge_launcher.pyw, приложение только читает (см. _install_skipped).
SKIP_INSTALL_FILE = Path(__file__).parent / ".pixforge_skip_install.json"
# Старые файлы настроек (для миграции с предыдущих версий)
_LEGACY_SETTINGS_FILES = [
    Path.home() / ".pixforge_settings.json",
    Path.home() / ".psd_converter_gui.json",
]
# Отладочный режим: в лог пишется всё, что раньше молча отбрасывалось (A22).
DEBUG = str(os.getenv("PIXFORGE_DEBUG", "")).strip().lower() not in ("", "0", "false", "no")

# ============================================================================
#  ЗАВИСИМОСТИ  (здесь только ПРОВЕРКА — устанавливает PixForge_launcher.pyw)
# ============================================================================
# Список ниже читает лончер (PixForge_launcher.pyw) через ast.literal_eval,
# поэтому новую библиотеку достаточно добавить сюда — лончер подхватит её сам.
# Формат: (имя для import, имя пакета для pip, описание, обязательность)
REQUIRED_PACKAGES = [
    ("flet","flet","UI",True),
    # Flet 1.x поднимает локальный сервер из отдельного пакета flet_web
    # (flet/fastapi/__init__.py импортирует flet_web.fastapi). Без него
    # приложение не стартует вовсе — поэтому пакет обязательный. В сборке
    # его упаковывает build_exe.py (`--collect-all flet_web`).
    ("flet_web","flet-web","сервер Flet",True),
    ("PIL","pillow","Изображения",True),
    ("psd_tools","psd-tools","PSD",True),
    ("openpyxl","openpyxl","Excel",False),
    ("gspread","gspread","Sheets",False),("google.auth","google-auth","Google",False),
    ("fitz","pymupdf","PDF/AI",False),
    ("pillow_heif","pillow-heif","HEIC",False),
    ("pillow_avif","pillow-avif-plugin","AVIF",False),
]

# Имя лончера показывается в окне, если библиотек не хватает.
LAUNCHER_NAME = "PixForge_launcher.pyw"

def _log_text(text, level="INFO"):
    """Записать строку в pixforge_error.log (вместо print под pythonw.exe — A19)."""
    try:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        with LOG_PATH.open("a", encoding="utf-8") as f:
            stamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            for line in str(text).splitlines() or [""]:
                f.write(f"[{stamp}] {level}: {line}\n")
    except Exception:
        pass

def _log_exc(t, v, tb):
    """Трейсбек в лог. Никогда не бросает исключение наружу."""
    try:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        with LOG_PATH.open("a", encoding="utf-8") as f:
            f.write(f"\n--- {datetime.datetime.now():%Y-%m-%d %H:%M:%S} ---\n")
            traceback.print_exception(t, v, tb, file=f)
    except Exception:
        pass

def _log_thread_exc(args):
    """Ошибки фоновых потоков тоже должны попадать в лог (A18).

    `sys.excepthook` перехватывает только главный поток; под pythonw.exe у
    `threading.Thread` нет консоли, и трейсбек исчезал полностью.
    """
    _log_exc(getattr(args, "exc_type", Exception),
             getattr(args, "exc_value", None),
             getattr(args, "exc_traceback", None))

sys.excepthook = _log_exc
try:
    threading.excepthook = _log_thread_exc          # Python 3.8+
except Exception:
    pass

def _is_installed(n):
    """True, если модуль n доступен текущему интерпретатору."""
    try:
        return importlib.util.find_spec(n) is not None
    except Exception:
        return False

def _install_skipped():
    """Пакеты, которые лончер уже пытался поставить и не смог.

    Файл `.pixforge_skip_install.json` пишет PixForge_launcher.pyw, приложение
    только читает его — чтобы не показывать окно про один и тот же пакет при
    каждом запуске (например, pillow-avif-plugin под Python 3.15).
    """
    try:
        return set(json.loads(SKIP_INSTALL_FILE.read_text(encoding="utf-8")))
    except Exception:
        return set()

def _missing_packages():
    """Недостающие пакеты: [{'import_name','pip_name','description','critical'}].

    В собранном `.exe` (sys.frozen == True) необязательные пакеты не проверяются
    вовсе: их отсутствие — штатная ситуация (у `pillow-avif-plugin` под Python
    3.15 нет ни одного wheel), а модальное окно «неполный набор библиотек» при
    каждом старте только мешает. Обязательные пакеты проверяются как раньше.

    Функциональность формата при этом не теряется: выбор AVIF проверяется в
    `_start_work` по `OUTPUT_REQUIRED_LIB` и пользователь получает подсказку,
    какой пакет поставить.
    """
    skip = _install_skipped()
    frozen = bool(getattr(sys, "frozen", False))
    return [{"import_name":i,"pip_name":p,"description":d,"critical":c}
            for i,p,d,c in REQUIRED_PACKAGES
            if not _is_installed(i) and p not in skip
            and not (frozen and not c)]

def _msgbox(text, title=APP_NAME, icon=0x40):
    """Окно сообщения средствами Windows API — без сторонних библиотек.

    Нужен именно ctypes, а не tkinter/flet: окно показывается ДО импорта Flet,
    когда ни одна графическая библиотека проекта ещё не загружена.
    """
    try:
        import ctypes
        MB_SETFOREGROUND = 0x00010000
        ctypes.windll.user32.MessageBoxW(None, text, title, icon | MB_SETFOREGROUND)
        return True
    except Exception:
        pass
    try:                                   # фолбэк для не-Windows
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk(); root.withdraw()
        try:
            (messagebox.showerror if icon == 0x10 else messagebox.showinfo)(
                title, text, parent=root)
        finally:
            root.destroy()
        return True
    except Exception:
        return False

def _dependency_text(miss):
    """Текст окна про недостающие библиотеки."""
    crit = [p for p in miss if p["critical"]]
    opt  = [p for p in miss if not p["critical"]]
    lines = []
    if crit:
        lines.append("Не хватает библиотек: " + ", ".join(p["pip_name"] for p in crit))
    if opt:
        lines.append("Не установлены необязательные: " +
                     ", ".join(f'{p["pip_name"]} ({p["description"]})' for p in opt))
    lines.append("")
    lines.append(f"Запустите {LAUNCHER_NAME} — он установит недостающее.")
    return "\n".join(lines)

def _ensure_dependencies():
    """Обязательных нет — показываем окно и выходим; необязательных — предупреждаем."""
    miss = _missing_packages()
    if not miss:
        return
    text = _dependency_text(miss)
    if any(p["critical"] for p in miss):
        _msgbox(text + "\n\nБез обязательных библиотек PixForge не запустится.",
                f"{APP_NAME} — не хватает библиотек", 0x10)
        raise SystemExit(1)
    _msgbox(text, f"{APP_NAME} — неполный набор библиотек", 0x30)

# Проверка выполняется только при запуске файла (не при импорте) и ДО import flet:
# иначе вместо понятного окна пользователь получит голый ImportError без консоли.
if __name__ == "__main__":
    _ensure_dependencies()

import flet as ft
from PIL import Image
from psd_tools import PSDImage

# ============================================================================
#  КОНСТАНТЫ ИНТЕРФЕЙСА
# ============================================================================
GAP        = 10
GAP_FIELD  = 6
PAD        = 12
ROW_H      = 40
ROW_H_MAIN = 48
BTN_RADIUS = 8
LBL_SIZE   = 12
LBL_WEIGHT = ft.FontWeight.W_600
TXT_SIZE   = 11
HINT_SIZE  = 10
SPACER     = 10

LEFT_MIN       = 260
RIGHT_MIN      = 280
SASH_W         = 10
WIN_MIN_WIDTH  = 640
WIN_MIN_HEIGHT = 500

NARROW_W      = 420
VERY_NARROW_W = 320
RIGHT_NARROW  = 420

def _safe(cls, **kw):
    """Создать контрол Flet, отбросив несовместимые параметры.

    Неизвестный параметр раньше исчезал молча (A22). Теперь при
    PIXFORGE_DEBUG=1 каждый отброшенный параметр пишется в лог — чтобы
    «тихая потеря настроек» была видна.
    """
    name = getattr(cls, "__name__", str(cls))
    for _ in range(30):
        try:
            return cls(**kw)
        except TypeError as e:
            msg = str(e)
            m = re.search(r"unexpected keyword argument '(\w+)'", msg)
            if m and m.group(1) in kw:
                dropped = m.group(1)
                kw.pop(dropped)
                if DEBUG:
                    _log_text(f"_safe: {name} — отброшен параметр {dropped}", "DEBUG")
                continue
            names = re.findall(r"'(\w+)'", msg)
            rem = False
            for k in names:
                if k in kw:
                    kw.pop(k)
                    rem = True
                    if DEBUG:
                        _log_text(f"_safe: {name} — отброшен параметр {k}", "DEBUG")
                    break
            if rem:
                continue
            raise

def _dd(**kw):
    cb = kw.pop("on_change",None) or kw.pop("on_select",None)
    kw.setdefault("text_size", TXT_SIZE)
    kw.setdefault("border_radius", BTN_RADIUS)
    try:
        kw.setdefault("text_style", ft.TextStyle(size=TXT_SIZE, weight=ft.FontWeight.NORMAL))
    except Exception:
        pass
    try:
        kw.setdefault("hint_style", ft.TextStyle(size=TXT_SIZE, weight=ft.FontWeight.NORMAL))
    except Exception:
        pass
    try:
        kw.setdefault("bgcolor", C_SURF_HIGH)
    except Exception:
        pass
    try:
        kw.setdefault("fill_color", C_SURF_HIGHEST)
    except Exception:
        pass
    if cb is not None:
        for key in ("on_select","on_change"):
            try:
                return _safe(ft.Dropdown, **kw, **{key:cb})
            except TypeError:
                continue
    return _safe(ft.Dropdown, **kw)

def _cb(**kw):
    # В Flet 1.x параметров checkbox_width / checkbox_height больше нет,
    # поэтому размеры чекбокса не задаём (стандартный размер контрола).
    return _safe(ft.Checkbox, **kw)

def _tf(**kw):
    kw.setdefault("text_size", TXT_SIZE)
    kw.setdefault("border_radius", BTN_RADIUS)
    kw.setdefault("min_lines", 1)
    try:
        kw.setdefault("text_style", ft.TextStyle(size=TXT_SIZE, weight=ft.FontWeight.NORMAL))
    except Exception:
        pass
    return _safe(ft.TextField, **kw)

def _tf_multi(**kw):
    kw.setdefault("text_size", TXT_SIZE)
    kw.setdefault("border_radius", BTN_RADIUS)
    kw.setdefault("multiline", True)
    kw.setdefault("min_lines", 1)
    kw.setdefault("max_lines", 6)
    try:
        kw.setdefault("text_style", ft.TextStyle(size=TXT_SIZE, weight=ft.FontWeight.NORMAL))
    except Exception:
        pass
    return _safe(ft.TextField, **kw)

def _btn_style(**kw):
    r = kw.pop("_radius", BTN_RADIUS)
    b = getattr(ft,"RoundedRectangleBorder",None)
    if b:
        try:
            kw["shape"] = b(radius=r)
        except Exception:
            pass
    return _safe(ft.ButtonStyle, **kw)

def _ev(e, default=None):
    if e is None:
        return default
    c = getattr(e,"control",None)
    if c is not None:
        v = getattr(c,"value",None)
        if v is not None:
            return v
    d = getattr(e,"data",None)
    return d if d is not None else default

def _pad_only(**kw):
    for cls_name in ("Padding","padding"):
        cls = getattr(ft, cls_name, None)
        if cls is None:
            continue
        fn = getattr(cls, "only", None)
        if fn is None:
            continue
        try:
            return fn(**kw)
        except Exception:
            pass
    vals = [v for v in kw.values() if isinstance(v,(int,float))]
    return max(vals) if vals else 0

def _pad_sym(h=0, v=0):
    for cls_name in ("Padding","padding"):
        cls = getattr(ft, cls_name, None)
        if cls is None:
            continue
        fn = getattr(cls, "symmetric", None)
        if fn is None:
            continue
        try:
            return fn(horizontal=h, vertical=v)
        except Exception:
            pass
    return max(h, v)

def _align(name):
    for n in ("Alignment","alignment"):
        c = getattr(ft,n,None)
        if c is None:
            continue
        a = getattr(c,name.upper(),None) or getattr(c,name.lower(),None)
        if a:
            return a

CENTER      = _align("center")
TOP_CENTER  = _align("top_center")
TOP_LEFT    = _align("top_left")

def _fit(name):
    for n in ("BoxFit","ImageFit"):
        c = getattr(ft,n,None)
        if c is None:
            continue
        a = getattr(c,name.upper(),None) or getattr(c,name.lower(),None)
        if a:
            return a

BOX_CONTAIN = _fit("contain")

def _border_all(w, c):
    for cls_name in ("Border","border"):
        cls = getattr(ft, cls_name, None)
        if cls is None:
            continue
        fn = getattr(cls, "all", None)
        if fn is None:
            continue
        try:
            return fn(w, c)
        except Exception:
            pass
    return None

def _col(name, fallback):
    try:
        c = getattr(ft.Colors,name,None)
        if c is not None:
            return c
    except Exception:
        pass
    return fallback

C_SURF_HIGH    = _col("SURFACE_CONTAINER_HIGH", _col("SURFACE_VARIANT","#e8e8e8"))
C_SURF_HIGHEST = _col("SURFACE_CONTAINER_HIGHEST", _col("SURFACE","#f0f0f0"))
C_ON_VAR       = _col("ON_SURFACE_VARIANT", _col("ON_SURFACE","#888"))
C_ON_SURF      = _col("ON_SURFACE", "#e8e8e8")
C_OUT_VAR      = _col("OUTLINE_VARIANT", _col("OUTLINE","#ccc"))
BG_APP         = _col("SURFACE", "#f7f7f7")
C_WARN         = _col("ERROR", "#c62828")

# A28: всё, что зависит от темы, — в одном месте.
# A31 (08.12.2026): цвета фона страницы и фона превью заданы явно, по теме.
#   Было: `preview_dark_bg` = "#000000" в ОБЕИХ темах (на чёрном не видно теней
#   на картинке), в тёмной теме `preview_bg` стоял светлый "#e8e8e8", а
#   `page.bgcolor` не задавался вовсе — фон страницы оставался от прежней темы.
#   Стало: в светлой теме фон превью светло-серый, в тёмной — тёмно-серый;
#   чёрного нет ни в одном состоянии, поэтому тени видны всегда.
PALETTES = {
    "light": {
        "page_bg":         "#ffffff",   # фон страницы
        "surface_high":    "#ededed",   # карточки и секции (surfacecontainerhigh)
        "surface_highest": "#f7f7f7",   # полоса подсказок, чипы
        "outline_var":     "#c4c7c5",   # линии-разделители
        "on_var":          "#44474e",   # второстепенный текст
        "on_surf":         "#1b1b1f",   # основной текст
        "preview_bg":      "#f0f2f4",   # превью, положение «Светлый» — светло-серый
        "preview_dark_bg": "#d5dae0",   # превью, положение «Тёмный» — но не чёрный
        "preview_hint":    "#5f6368",
        "thumb":           "#ffffff",
        "track_off":       "#d6d9dd",
    },
    "dark": {
        "page_bg":         "#121212",
        "surface_high":    "#292929",
        "surface_highest": "#1f1f1f",
        "outline_var":     "#3a3d42",
        "on_var":          "#c4c7cf",
        "on_surf":         "#e6e1e9",
        "preview_bg":      "#33383f",   # приглушённый серый, «Светлый»
        "preview_dark_bg": "#262a30",   # тёмно-серый, НЕ чёрный — тени видны
        "preview_hint":    "#9aa0a6",
        "thumb":           "#ffffff",
        "track_off":       "#3a3d42",
    },
}

def _run_thread(page, fn):
    try:
        page.run_thread(fn)
        return
    except Exception:
        pass
    try:
        page.run_task(fn)
        return
    except Exception:
        pass
    threading.Thread(target=fn,daemon=True).start()

# ============================================================================
#  ФОРМАТЫ ФАЙЛОВ
# ============================================================================
INPUT_EXT_INFO = {
    ".psd":"Photoshop",".psb":"Photoshop (большой)",
    ".tif":"TIFF",".tiff":"TIFF",".tga":"TGA",".bmp":"BMP",
    ".webp":"WebP",".gif":"GIF",".ico":"ICO",
    ".png":"PNG",".jpg":"JPEG",".jpeg":"JPEG",
    ".pdf":"PDF",".ai":"Adobe Illustrator",
    ".heic":"HEIC",".heif":"HEIF",
}
INPUT_PRESETS = {
    "Только PSD":[".psd",".psb"],
    "PSD + растровые":[".psd",".psb",".tif",".tiff",".tga",".bmp",
                       ".webp",".gif",".ico",".png",".jpg",".jpeg"],
    "Всё поддерживаемое":list(INPUT_EXT_INFO.keys()),
}
INPUT_PRESET_CUSTOM = "Свой"
PRESET_ICONS = {
    "Только PSD": "PHOTO_SIZE_SELECT_ACTUAL",
    "PSD + растровые": "COLLECTIONS",
    "Всё поддерживаемое": "ALL_INCLUSIVE",
}
OUTPUT_FORMATS = [
    ("png_t","PNG-прозр",True),("png_o","PNG-бел",False),
    ("jpg","JPG",False),("webp","WEBP",False),("tiff","TIFF",False),
    ("bmp","BMP",False),("pdf","PDF",False),("avif","AVIF",False),
]
OUTPUT_REQUIRED_LIB = {"avif":("pillow_avif","pillow-avif-plugin")}
# Текст предупреждения рядом с форматом, для которого не установлен пакет.
# Показывается в интерфейсе сразу при старте: модальное окно «неполный набор
# библиотек» при запуске .exe убрано, но пользователь должен видеть, что
# формат пока недоступен, — ещё до нажатия СТАРТ.
OUTPUT_LIB_MISSING_TEXT = "⚠ Пакет не установлен"
# Входные расширения, которым нужна отдельная библиотека (A26).
INPUT_EXT_LIB = {
    ".pdf":("fitz","pymupdf"),
    ".ai":("fitz","pymupdf"),
    ".heic":("pillow_heif","pillow-heif"),
    ".heif":("pillow_heif","pillow-heif"),
}

# ============================================================================
#  НАСТРОЙКИ ПО УМОЛЧАНИЮ
# ============================================================================
DEFAULT_SETTINGS = {
    "theme":"system","left_panel_width":520,"dark_preview":False,
    "input_exts":list(INPUT_PRESETS["Только PSD"]),
    "overwrite_mode":"overwrite","match_mode":"partial",
    "articles":"","include_folders":"","exclude_folders":"",
    "date_mode":"all","date_kind":"modified",
    "date_from":"","date_to":"",
    "last_folder":"","save_stats":False,"report_dir":"",
    "last_xlsx_column":"","gsheet_url":"","gsheet_method":"public",
    "gsheet_creds":"","gsheet_column":"",
    "sec_open_formats":True,"sec_open_articles":True,
    "sec_open_filters":True,"sec_open_stats":True,
    "show_tooltips":True,
    # Изменение имён при сохранении (по умолчанию ВЫКЛЮЧЕНО — файлы
    # перезаписываются под оригинальными именами).
    "rename_enabled":False,"name_prefix":"","name_suffix":"",
    **{f"fmt_{fid}":d for fid,_,d in OUTPUT_FORMATS},
}

def load_settings():
    # Автомиграция со старых файлов настроек (включая ~/.pixforge_settings.json).
    try:
        if not SETTINGS_FILE.exists():
            for legacy in _LEGACY_SETTINGS_FILES:
                try:
                    if legacy.exists():
                        DATA_DIR.mkdir(parents=True, exist_ok=True)
                        SETTINGS_FILE.write_text(
                            legacy.read_text(encoding="utf-8"),
                            encoding="utf-8")
                        _log_text(f"настройки перенесены из {legacy} в {SETTINGS_FILE}")
                        break
                except Exception:
                    continue
    except Exception:
        pass
    try:
        d = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
        s = DEFAULT_SETTINGS.copy()
        s.update(d)
        return s
    except Exception:
        return DEFAULT_SETTINGS.copy()

def save_settings(s):
    """Сохранить настройки. Ошибка не гасится молча — она попадает в лог (A30)."""
    try:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        tmp = SETTINGS_FILE.with_suffix(".json.tmp")
        tmp.write_text(json.dumps(s, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(str(tmp), str(SETTINGS_FILE))
        return True
    except Exception as ex:
        _log_exc(type(ex), ex, ex.__traceback__)
        return False

# ============================================================================
#  ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ============================================================================
def parse_lines(t):
    if not t:
        return []
    parts = re.split(r"[,\n\r;]+", t)
    return [p.strip() for p in parts if p and p.strip()]

def app_dir():
    if getattr(sys,"frozen",False):
        return Path(sys.executable).parent
    return Path(__file__).parent

def default_report_dir():
    """Папка отчётов по умолчанию: %LOCALAPPDATA%\\PixForge\\отчет (A15).

    Раньше отчёты писались в `отчет\\` рядом со скриптом: если программа лежит
    в Program Files или в read-only сетевой папке, `mkdir` падал, папка
    подменялась на текущую, а исключение гасилось в `_finish`.
    """
    try:
        base = os.getenv("LOCALAPPDATA") or os.getenv("APPDATA")
    except Exception:
        base = None
    root = Path(base) if base else Path.home()
    return root / APP_NAME / "отчет"

def scan_files(root, exts, progress_cb=None, cancel_check=None):
    """Рекурсивный обход папки. Возвращает (пути, метаданные).

    В метаданных сохраняются `st_dev`/`st_ino`: по ним потом делается
    дедупликация без `Path.resolve()` на каждый файл (A14).
    """
    paths, meta, stack, n = [], {}, [root], 0
    while stack:
        if cancel_check and cancel_check():
            break
        cur = stack.pop()
        try:
            with os.scandir(cur) as it:
                for e in it:
                    try:
                        if e.is_dir(follow_symlinks=False):
                            stack.append(Path(e.path))
                        elif e.is_file(follow_symlinks=False):
                            if os.path.splitext(e.name)[1].lower() in exts:
                                p = Path(e.path)
                                try:
                                    st = e.stat(follow_symlinks=False)
                                    meta[p] = {"mtime":st.st_mtime,"ctime":st.st_ctime,
                                               "dev":st.st_dev,"ino":st.st_ino}
                                except OSError:
                                    meta[p] = {"mtime":0.0,"ctime":0.0,
                                               "dev":0,"ino":0}
                                paths.append(p)
                    except OSError:
                        continue
        except OSError:
            continue
        n += 1
        if progress_cb and n % 30 == 0:
            progress_cb(n,len(paths))
    return paths, meta

def load_image_any(path, pdf_page=0):
    ext = path.suffix.lower()
    if ext in (".psd",".psb"):
        psd = PSDImage.open(path)
        img = psd.composite()
        if img is None:
            raise ValueError("Пустой PSD")
        return img.convert("RGBA")
    if ext in (".pdf",".ai"):
        try:
            import fitz
        except ImportError:
            try:
                import pymupdf as fitz
            except Exception:
                raise RuntimeError("Нужна pymupdf")
        doc = fitz.open(str(path))
        try:
            if len(doc) == 0:
                raise ValueError("Пустой документ")
            idx = min(max(0,pdf_page),len(doc)-1)
            pix = doc.load_page(idx).get_pixmap(alpha=True)
            return Image.frombytes("RGBA",(pix.width,pix.height),pix.samples)
        finally:
            doc.close()
    if ext in (".heic",".heif"):
        try:
            from pillow_heif import register_heif_opener
            register_heif_opener()
        except ImportError:
            raise RuntimeError("Нужна pillow-heif")
    img = Image.open(path)
    try:
        img.seek(0)
    except Exception:
        pass
    return img.convert("RGBA")

def save_image_in_format(img,out_path,kind):
    if kind == "png_t":
        img.save(out_path,"PNG")
    elif kind == "png_o":
        bg = Image.new("RGB",img.size,(255,255,255))
        m = img.split()[-1] if img.mode == "RGBA" else None
        bg.paste(img,mask=m)
        bg.save(out_path,"PNG")
    elif kind == "jpg":
        if img.mode == "RGBA":
            bg = Image.new("RGB",img.size,(255,255,255))
            bg.paste(img,mask=img.split()[-1])
            j = bg
        else:
            j = img.convert("RGB")
        j.save(out_path,"JPEG",quality=92)
    elif kind == "webp":
        img.save(out_path,"WEBP",quality=92,method=6)
    elif kind == "tiff":
        img.save(out_path,"TIFF",compression="tiff_lzw")
    elif kind == "bmp":
        if img.mode == "RGBA":
            bg = Image.new("RGB",img.size,(255,255,255))
            bg.paste(img,mask=img.split()[-1])
            b = bg
        else:
            b = img.convert("RGB")
        b.save(out_path,"BMP")
    elif kind == "pdf":
        if img.mode != "RGBA":
            img = img.convert("RGBA")
        img.save(out_path,"PDF",resolution=150.0)
    elif kind == "avif":
        try:
            import pillow_avif  # noqa
        except ImportError:
            raise RuntimeError("pip install pillow-avif-plugin")
        img.save(out_path,"AVIF",quality=80)

def pil_to_data_uri(img,mw=1400,mh=1400):
    c = img.copy()
    c.thumbnail((mw,mh),Image.LANCZOS)
    if c.mode not in ("RGB","RGBA"):
        c = c.convert("RGBA")
    buf = io.BytesIO()
    c.save(buf,format="PNG",optimize=True)
    b64 = base64.b64encode(buf.getvalue()).decode()
    return f"data:image/png;base64,{b64}"

def _wildcard(pat):
    if not pat:
        return pat
    if "*" in pat or "?" in pat:
        return pat.lower()
    return f"*{pat.lower()}*"

# Символы, недопустимые в именах файлов Windows (A17).
_BAD_NAME_CHARS = '<>:"/\\|?*\0'
_RESERVED_NAMES = ({"CON","PRN","AUX","NUL"} |
                   {f"COM{i}" for i in range(1,10)} |
                   {f"LPT{i}" for i in range(1,10)})

def _sanitize_name(stem):
    """Привести основу имени выходного файла к допустимой в Windows (A17).

    Раньше имена не проверялись: символы `:`/`*`/`?` в имени исходника
    (например, с сетевого диска) роняли запись с OSError.
    """
    s = "".join("_" if (ch in _BAD_NAME_CHARS or ord(ch) < 32) else ch
                for ch in str(stem))
    s = s.strip().rstrip(". ")
    if not s:
        return "file"
    if s.split(".")[0].upper() in _RESERVED_NAMES:
        s = f"_{s}"
    return s[:150]

def _has_control_chars(text):
    """True, если в тексте есть управляющие символы (признак «не той» кодировки)."""
    for ch in text:
        if ch in "\t\r\n":
            continue
        try:
            if unicodedata.category(ch) in ("Cc","Cn","Co"):
                return True
        except Exception:
            continue
    return False

# ============================================================================
#  ЧТЕНИЕ СПИСКОВ ИЗ ФАЙЛОВ
# ============================================================================
def _cell_to_text(value):
    """Значение ячейки Excel → строка без артефактов float (A5).

    `openpyxl` отдаёт число как float: `str(12345.0)` = «12345.0», и артикул
    никогда не совпадал с именем файла `12345.psd`. Штрихкоды превращались
    в «1.23456789012e+11». Даты выводим в привычном ДД.ММ.ГГГГ.
    """
    if isinstance(value, bool):
        return "да" if value else "нет"
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return repr(value)
    if isinstance(value, int):
        return str(value)
    if isinstance(value, datetime.datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, datetime.date):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, datetime.time):
        return value.strftime("%H:%M")
    return str(value).strip()

def read_xlsx(path):
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise RuntimeError("Нужен openpyxl")
    wb = load_workbook(filename=str(path),read_only=True,data_only=True)
    cols = {}
    try:
        ws = wb.active
        for row in ws.iter_rows(values_only=False):
            for c in row:
                if c.value is None:
                    continue
                v = _cell_to_text(c.value).strip()
                if not v:
                    continue
                cols.setdefault(c.column_letter,[]).append(v)
    finally:
        try:
            wb.close()
        except Exception:
            pass
    o = sorted(cols.keys(),key=lambda x:(len(x),x))
    return o,{k:cols[k] for k in o}

def read_docx(path):
    try:
        with zipfile.ZipFile(path,"r") as z:
            if "word/document.xml" not in z.namelist():
                raise ValueError("нет document.xml")
            with z.open("word/document.xml") as f:
                tree = ET.parse(f)
    except Exception as e:
        raise RuntimeError(f"docx: {e}")
    lines = []
    for t in tree.getroot().iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"):
        if t.text and t.text.strip():
            lines.append(t.text.strip())
    return lines

# ============================================================================
#  GOOGLE SHEETS
# ============================================================================
def parse_gsheet_url(url):
    m = re.search(r"/spreadsheets/d/([a-zA-Z0-9\-_]+)",url.strip())
    if not m:
        raise ValueError("Не найден ID")
    sid = m.group(1)
    gm = re.search(r"[#&?]gid=(\d+)",url)
    gid = int(gm.group(1)) if gm else None
    return sid,gid

def _csv_letter(i):
    r,i = "",i+1
    while i > 0:
        i,rem = divmod(i-1,26)
        r = chr(65+rem)+r
    return r

def _rows_to_columns(rows):
    if not rows:
        return [],{}
    mc = max(len(r) for r in rows)
    cols = {}
    for ci in range(mc):
        letter = _csv_letter(ci)
        vals = []
        for r in rows:
            if ci < len(r):
                v = str(r[ci]).strip()
                if v:
                    vals.append(v)
        if vals:
            cols[letter] = vals
    o = sorted(cols.keys(),key=lambda x:(len(x),x))
    return o,{k:cols[k] for k in o}

def read_gsheet_public(url):
    sid,gid = parse_gsheet_url(url)
    u = f"https://docs.google.com/spreadsheets/d/{sid}/export?format=csv"
    if gid is not None:
        u += f"&gid={gid}"
    import urllib.request, urllib.error
    try:
        with urllib.request.urlopen(urllib.request.Request(u,headers={"User-Agent":"Mozilla/5.0"}),timeout=30) as r:
            raw = r.read()
    except urllib.error.HTTPError as e:
        if e.code in (401,403):
            raise RuntimeError("Таблица не публичная")
        raise RuntimeError(f"HTTP {e.code}")
    except urllib.error.URLError as e:
        raise RuntimeError(f"Сеть: {e.reason}")
    return _rows_to_columns(list(csv.reader(io.StringIO(raw.decode("utf-8",errors="replace")))))

def read_gsheet_private(url, creds_path):
    try:
        import gspread
        from google.oauth2.service_account import Credentials
    except ImportError:
        raise RuntimeError("pip install gspread google-auth")
    cf = Path(creds_path)
    if not cf.is_file():
        raise RuntimeError(f"Файл ключа не найден: {cf}")
    scopes = ["https://www.googleapis.com/auth/spreadsheets.readonly",
              "https://www.googleapis.com/auth/drive.readonly"]
    creds = Credentials.from_service_account_file(str(cf),scopes=scopes)
    gc = gspread.authorize(creds)
    sid,gid = parse_gsheet_url(url)
    sh = gc.open_by_key(sid)
    try:
        ws = sh.get_worksheet_by_id(gid) if gid is not None else sh.get_worksheet(0)
    except Exception:
        ws = sh.get_worksheet(0)
    if ws is None:
        raise RuntimeError("Лист не найден")
    return _rows_to_columns(ws.get_all_values())

# ============================================================================
#  UI-КОМПОНЕНТЫ
# ============================================================================
class Section(ft.Container):
    def __init__(self, title, body_controls, key, app, initially_open=True):
        super().__init__()
        self._key = key
        self._app = app
        self._open = bool(initially_open)
        self._title_text = ft.Text(title, size=13, weight=ft.FontWeight.BOLD,
                                    no_wrap=True, overflow=ft.TextOverflow.ELLIPSIS,
                                    expand=True)
        self._summary_text = ft.Text("", size=HINT_SIZE, color=C_ON_VAR, italic=True,
                                       no_wrap=True, overflow=ft.TextOverflow.ELLIPSIS)
        self._body = ft.Container(content=ft.Column(body_controls, spacing=GAP_FIELD, tight=True),
                                   padding=PAD, visible=self._open)
        self._chevron = ft.Text("▾" if self._open else "▸",
                                 size=14, weight=ft.FontWeight.BOLD, color=ft.Colors.PRIMARY)
        self._header = ft.Container(
            content=ft.Row([self._chevron,
                self._title_text,
                self._summary_text], spacing=GAP,
                vertical_alignment=ft.CrossAxisAlignment.CENTER),
            padding=_pad_sym(PAD, GAP), on_click=self._toggle, border_radius=12)
        self.bgcolor = C_SURF_HIGH
        self.border_radius = 14
        self.content = ft.Column([self._header, self._body], spacing=0, tight=True)

    def _toggle(self, e):
        self._open = not self._open
        self._body.visible = self._open
        self._chevron.value = "▾" if self._open else "▸"
        try:
            self._app.settings[self._key] = self._open
            save_settings(self._app.settings)
        except Exception:
            pass
        try:
            self.update()
        except Exception:
            pass

    def set_summary(self, text):
        self._summary_text.value = text or ""

    def set_compact(self, compact):
        try:
            self._summary_text.visible = not compact
            self._summary_text.update()
        except Exception:
            pass

    def set_title(self, text):
        try:
            self._title_text.value = text
            self._title_text.update()
        except Exception:
            pass

    def set_body_padding(self, value):
        try:
            self._body.padding = value
            self._body.update()
        except Exception:
            pass

class ThemeToggle(ft.Container):
    def __init__(self, value=False, on_change=None, **kwargs):
        self.value = bool(value)
        self._cb = on_change
        self._track_w = 48
        self._track_h = 26
        self._thumb_size = 20
        self._pad = 3
        self._thumb_bg = kwargs.pop("thumb_color", None) or "#ffffff"
        self._thumb = ft.Container(
            width=self._thumb_size, height=self._thumb_size,
            border_radius=self._thumb_size // 2,
            bgcolor=self._thumb_bg,
            left=self._pad if not self.value else (self._track_w - self._thumb_size - self._pad),
            top=self._pad,
        )
        self._track = ft.Container(
            width=self._track_w, height=self._track_h,
            border_radius=self._track_h // 2,
            bgcolor=ft.Colors.PRIMARY if self.value else C_SURF_HIGHEST,
            content=ft.Stack([self._thumb], width=self._track_w, height=self._track_h),
            on_click=self._toggle, ink=False,
        )
        super().__init__(content=self._track, **kwargs)

    def set_colors(self, thumb=None, track_off=None):
        """Перекрасить переключатель при смене темы (A28)."""
        if thumb:
            self._thumb_bg = thumb
        if track_off:
            self._track_off = track_off
        try:
            self._thumb.bgcolor = self._thumb_bg
            self._track.bgcolor = ft.Colors.PRIMARY if self.value else getattr(self, "_track_off", None) or C_SURF_HIGHEST
            self._thumb.update()
            self._track.update()
        except Exception:
            pass

    def set_thumb_color(self, color):
        """Обратная совместимость с _apply_palette()."""
        self.set_colors(thumb=color)

    def _toggle(self, e):
        self.value = not self.value
        new_left = self._pad if not self.value else (self._track_w - self._thumb_size - self._pad)
        try:
            self._thumb.left = new_left
            self._track.bgcolor = ft.Colors.PRIMARY if self.value else getattr(self, "_track_off", None) or C_SURF_HIGHEST
            self._thumb.update()
            self._track.update()
        except Exception:
            pass
        if self._cb:
            try:
                class _FakeEv:
                    pass
                fe = _FakeEv()
                fe.control = self
                fe.data = str(self.value).lower()
                self._cb(fe)
            except Exception:
                pass

# ============================================================================
#  ОСНОВНОЕ ПРИЛОЖЕНИЕ
# ============================================================================
class ConverterApp:
    def __init__(self, page: ft.Page):
        self.page = page
        page.title = APP_NAME
        try:
            page.window.width = 1280
            page.window.height = 900
            page.window.min_width = WIN_MIN_WIDTH
            page.window.min_height = WIN_MIN_HEIGHT
        except Exception:
            pass
        page.padding = PAD
        page.spacing = 0
        self.settings = load_settings()
        # A28/A31: палитра одним словарём, пересчитывается при смене темы.
        # Важно: поле создаётся ДО `_apply_theme()` — раньше его обнуляли ниже
        # по коду, и палитра терялась сразу после применения темы.
        self.palette = {}
        self._apply_theme(self.settings.get("theme","system"))

        self.picker = ft.FilePicker()
        # Flet 1.x: FilePicker — сервис страницы (page.services). Ветки для
        # page.overlay из Flet 0.x удалены (A23), но регистрация не критична.
        registered = False
        for attr in ("services","overlay"):
            lst = getattr(page, attr, None)
            if lst is None:
                continue
            try:
                lst.append(self.picker)
                registered = True
                break
            except Exception:
                continue
        if not registered:
            _log_text("FilePicker не удалось зарегистрировать на странице", "WARN")

        self.files = []
        self.idx = 0
        self.converted = 0
        self.skipped = 0
        self.errors = 0
        self.full_image = None
        self.full_image_path = None
        self.current_folder = None
        self.all_found_count = 0
        self.all_after_folder_filter = 0
        self.all_after_date_filter = 0
        self.finished = True
        self.log_entries = []
        self.processed = set()
        self._file_cache = None
        self._file_meta = {}
        self._scan_should_stop = False
        self._scanning = False
        self._left_panel_width = self.settings.get("left_panel_width",520)
        # A26: входные форматы, для которых нет библиотеки, отключаем сразу —
        # иначе каждый такой файл падал при чтении уже в процессе обработки.
        _exts_raw = [str(x).lower() for x in
                     self.settings.get("input_exts", INPUT_PRESETS["Только PSD"])]
        _exts_ok, _exts_missing = self._exts_available(_exts_raw)
        if _exts_missing:
            _log_text("входные форматы без библиотек отключены: "
                      + ", ".join(_exts_missing), "WARN")
        self._input_exts = set(_exts_ok) or set(INPUT_PRESETS["Только PSD"])
        self.out_vars = {fid:self.settings.get(f"fmt_{fid}",d) for fid,_,d in OUTPUT_FORMATS}
        self._debounce_timer = None
        self._sash_start_w = 520
        self._sash_last_gx = None
        self._left_scroll_max = 0.0
        self._left_scroll_pos = 0.0
        self._scroll_drag_start = None
        self._sash_mouse_start_x = None
        self._out_containers = []
        self._folder_pair_stacked = None
        self._resize_timer = None
        self._resize_event_width = None
        self._last_applied_width = None
        self._save_timer = None
        # A3: пока идёт «Да для всех», ручные Y/N/A/F5 игнорируются.
        self.batch_mode = False
        self._active_dialog = None
        self._tooltip_targets = []
        self._top_row_alignment = None

        self._build_ui()
        try:
            page.on_keyboard_event = self._on_key
        except Exception:
            pass
        try:
            page.on_resize = self._on_resize
        except Exception:
            pass
        self._refresh_section_summaries()
        self._register_tooltips()
        self._apply_tooltips()
        page.update()

        win_w = self._read_page_width_safe()
        self._apply_width(win_w, force=True)
        self._apply_palette()

    # ---------- ЧТЕНИЕ ШИРИНЫ СТРАНИЦЫ ----------
    def _read_page_width_safe(self):
        candidates = []
        try:
            v = getattr(self.page, "width", None)
            if v and float(v) > 100:
                return float(v)
        except Exception:
            pass
        try:
            v = self.page.window.width
            if v and float(v) > 100:
                candidates.append(float(v))
        except Exception:
            pass
        if candidates:
            return min(candidates)
        return 1280.0

    @staticmethod
    def _extract_width_from_event(e):
        if e is None:
            return None
        for attr in ("width","w","page_width","client_width"):
            v = getattr(e, attr, None)
            if v is not None:
                try:
                    f = float(v)
                    if f > 100:
                        return f
                except Exception:
                    pass
        data = getattr(e, "data", None)
        if data is None:
            return None
        try:
            if isinstance(data, dict):
                for k in ("width","w","page_width"):
                    if data.get(k):
                        return float(data[k])
        except Exception:
            pass
        s = str(data).strip()
        if not s:
            return None
        try:
            d = json.loads(s)
            if isinstance(d, dict):
                for k in ("width","w","page_width"):
                    if d.get(k):
                        return float(d[k])
            elif isinstance(d, list) and d:
                return float(d[0])
        except Exception:
            pass
        for sep in (",","x",";"," "):
            if sep in s:
                try:
                    w = float(s.split(sep)[0].strip())
                    if w > 100:
                        return w
                except Exception:
                    pass
        return None

    def _apply_width(self, w, force=False):
        try:
            w = float(w)
            if w < 200:
                return
            if self._last_applied_width is not None and not force:
                if w >= self._last_applied_width - 1 and abs(w - self._last_applied_width) < 2:
                    return
            self._last_applied_width = w

            max_left = max(LEFT_MIN, w - SASH_W - RIGHT_MIN)
            changed = False
            if self._left_panel_width > max_left:
                self._left_panel_width = max_left
                try:
                    self._left_box.width = max_left
                except Exception:
                    pass
                self.settings["left_panel_width"] = max_left
                changed = True
            if force or changed:
                try:
                    self._left_box.update()
                except Exception:
                    pass
            self._apply_adaptive(self._left_panel_width)
            self._apply_right_adaptive(w - self._left_panel_width - SASH_W)
        except Exception:
            pass

    # A21: вечный `_width_watcher` (опрос ширины каждые 0.4 с) удалён.
    # Остался `page.on_resize` (`_on_resize` → `_apply_width`), который клиент
    # присылает при изменении размера окна. Раньше фоновый поток жил до выхода
    # процесса и будил UI даже после закрытия окна.

    def _apply_theme(self, mode):
        """Сменить тему и пересчитать палитру (A28, A31).

        Меняется и тема Flet (`page.theme_mode` — от неё зависят кнопки, поля,
        диалоги), и явные цвета из словаря `PALETTES`: фон страницы, карточки,
        фон превью. Раньше цвета были размазаны по коду и при смене темы не
        пересчитывались — интерфейс оставался от прежней темы.
        """
        try:
            if mode == "dark":
                self.page.theme_mode = ft.ThemeMode.DARK
            elif mode == "light":
                self.page.theme_mode = ft.ThemeMode.LIGHT
            else:
                self.page.theme_mode = ft.ThemeMode.SYSTEM
        except Exception:
            pass
        # Палитра берётся по НАСТОЯЩЕЙ теме (в режиме «Системная» — по
        # яркости платформы), иначе в тёмной системе интерфейс получал
        # светлые цвета превью.
        self.palette = dict(PALETTES.get(self._resolve_theme_mode(),
                                         PALETTES["light"]))
        self._apply_palette()

    def _resolve_theme_mode(self):
        """Какая палитра реально активна: light/dark (system → по платформе)."""
        mode = str(self.settings.get("theme", "system")).lower()
        if mode in ("light", "dark"):
            return mode
        try:
            pb = str(getattr(self.page, "platform_brightness", "") or "").lower()
            if "dark" in pb:
                return "dark"
            if "light" in pb:
                return "light"
        except Exception:
            pass
        # «Системная»: яркость платформы не пришла — смотрим на фактическую
        # тему Flet, иначе в тёмной системе оставалась светлая палитра.
        try:
            if self.page.theme_mode == ft.ThemeMode.DARK:
                return "dark"
        except Exception:
            pass
        return "light"

    def _palette(self):
        """Активная палитра (с подстраховкой, если поля ещё нет)."""
        pal = getattr(self, "palette", None)
        if not pal:
            pal = PALETTES.get(self._resolve_theme_mode(), PALETTES["light"])
            self.palette = dict(pal)
        return pal

    def _apply_palette(self):
        """Перерисовать всё, что зависит от палитры (A28, A31).

        Крупные поверхности (страница, карточки, секции, полоса подсказок)
        получают ЯВНЫЙ цвет из палитры: символические цвета Flet
        (`surfacecontainerhigh` и т. п.) тоже меняются с темой, но фон
        страницы и фон превью заданы жёстко — иначе после переключения темы
        оставался цвет прежней темы.
        """
        pal = self._palette()
        # 1) фон страницы
        try:
            self.page.bgcolor = pal["page_bg"]
        except Exception:
            pass
        # 2) переключатель фона превью
        try:
            sw = getattr(self, "dark_switch", None)
            if sw is not None:
                sw.set_colors(thumb=pal["thumb"], track_off=pal["track_off"])
        except Exception:
            pass
        # 3) карточки и секции — один цвет поверхности
        cards = [getattr(self, name, None) for name in
                 ("_top_card", "_folder_card", "sec_formats", "sec_articles",
                  "sec_filters", "sec_stats")]
        for ctrl in cards:
            if ctrl is None:
                continue
            try:
                ctrl.bgcolor = pal["surface_high"]
                ctrl.update()
            except Exception:
                pass
        # 4) полоса подсказок горячих клавиш
        for ctrl, role in ((getattr(self, "hot_bar", None), "surface_highest"),
                           (getattr(self, "sash_inner", None), "outline_var")):
            if ctrl is None:
                continue
            try:
                ctrl.bgcolor = pal[role]
                ctrl.update()
            except Exception:
                pass
        # 5) фон превью и подсказка в нём
        if hasattr(self, "preview_container"):
            self._apply_preview_bg()

    def _on_theme_change(self, e):
        v = _ev(e, "system")
        mp = {"light":"light","dark":"dark","system":"system",
              "Светлая":"light","Тёмная":"dark","Системная":"system"}
        mode = mp.get(v, "system")
        self.settings["theme"] = mode
        save_settings(self.settings)
        self._apply_theme(mode)
        try:
            self.page.update()
        except Exception:
            pass

    def _snack(self, msg):
        """Показать всплывающее сообщение (единственный путь — show_dialog).

        Фолбэк `page.overlay` из Flet 0.x удалён (A23): в Flet 1.x его нет, и
        ветка могла только молча падать. Показ идёт в UI-цикле (A20), поэтому
        `_snack` безопасно вызывать из фоновых потоков. Если показать не
        удалось — сообщение уходит в лог, а не в несуществующую консоль (A19).
        """
        try:
            sb = ft.SnackBar(ft.Text(msg), duration=4000)
        except Exception as ex:
            _log_exc(type(ex), ex, ex.__traceback__)
            _log_text(msg, "SNACK")
            return

        def show_it():
            show = getattr(self.page, "show_dialog", None)
            if show is None:
                _log_text(msg, "SNACK")
                return
            try:
                show(sb)
            except Exception as ex:
                _log_exc(type(ex), ex, ex.__traceback__)
                _log_text(msg, "SNACK")
        self._ui(show_it)

    def _open_dlg(self, dlg):
        """Открыть диалог: page.show_dialog (Flet 1.x), один путь (A23).

        Показ планируется в UI-цикле — диалоги часто создаются из фоновых
        потоков (выбор столбца, папки, Google Sheets) — A20.
        """
        self._active_dialog = dlg

        def show_it():
            show = getattr(self.page, "show_dialog", None)
            if show is not None:
                try:
                    show(dlg)
                    return
                except Exception as ex:
                    _log_exc(type(ex), ex, ex.__traceback__)
            try:
                dlg.open = True
                self.page.update()
            except Exception as ex:
                _log_exc(type(ex), ex, ex.__traceback__)
        self._ui(show_it)

    def _close_dlg(self, dlg):
        """Закрыть именно переданный диалог, а не верхний в стеке (A12).

        `pop_dialog()` снимает последний диалог стека: если открыто два
        («Google Sheets» и поверх него «Выбор столбца»), закрытие нижнего
        снимало верхний.
        """
        if dlg is None:
            return
        was_active = self._active_dialog is dlg
        if was_active:
            self._active_dialog = None
        pop = getattr(self.page, "pop_dialog", None)
        if pop is not None and was_active:
            try:
                pop()
                return
            except Exception as ex:
                _log_exc(type(ex), ex, ex.__traceback__)
        try:
            dlg.open = False
            self.page.update()
        except Exception as ex:
            _log_exc(type(ex), ex, ex.__traceback__)

    # ---------- ОБНОВЛЕНИЕ UI ИЗ ФОНОВЫХ ПОТОКОВ (A20) ----------
    def _ui(self, fn):
        """Выполнить fn в UI-цикле Flet.

        В Flet контролы можно менять только из UI-потока, а почти вся работа
        (чтение превью, сканирование, «Да для всех») идёт в фоновых потоках.
        Раньше обновления шли напрямую — гонки давали «пропавшие» изменения.
        """
        async def _wrapper():
            try:
                fn()
            except Exception as ex:
                _log_exc(type(ex), ex, ex.__traceback__)
        run_task = getattr(self.page, "run_task", None)
        if run_task is not None:
            try:
                run_task(_wrapper)
                return
            except Exception as ex:
                _log_exc(type(ex), ex, ex.__traceback__)
        try:
            fn()
        except Exception as ex:
            _log_exc(type(ex), ex, ex.__traceback__)

    def _card(self,*ctrls,spacing=GAP,pad=PAD):
        return ft.Container(content=ft.Column(list(ctrls),spacing=spacing,tight=True),
                             padding=pad, bgcolor=C_SURF_HIGH, border_radius=14)

    def _chip(self, icon_name, text, on_click, selected=False):
        icon = getattr(ft.Icons, icon_name, None) or ft.Icons.CIRCLE
        bg = ft.Colors.PRIMARY if selected else C_SURF_HIGHEST
        fg = ft.Colors.WHITE if selected else C_ON_VAR
        return ft.Container(
            content=ft.Row([
                ft.Icon(icon, size=14, color=fg),
                ft.Text(text, size=TXT_SIZE, weight=ft.FontWeight.W_500, color=fg),
            ], spacing=5, tight=True, alignment=ft.MainAxisAlignment.CENTER),
            padding=_pad_sym(11, 7), border_radius=16,
            bgcolor=bg, on_click=on_click, ink=True,
        )

    def _kbd(self, key):
        return ft.Container(
            content=ft.Text(key, size=HINT_SIZE, weight=ft.FontWeight.W_600,
                             color=C_ON_SURF, font_family="Consolas"),
            padding=_pad_sym(7, 3),
            bgcolor=C_SURF_HIGH, border_radius=5,
        )

    def _hk(self, key, desc):
        return ft.Row([self._kbd(key), ft.Text(desc, size=HINT_SIZE, color=C_ON_VAR)],
                       spacing=4, tight=True)

    def _field(self, label, control, hint=None):
        ctrls = []
        if label:
            ctrls.append(ft.Text(label, size=LBL_SIZE, weight=LBL_WEIGHT, color=C_ON_SURF,
                                   no_wrap=False))
        ctrls.append(control)
        if hint:
            ctrls.append(ft.Container(content=ft.Text(hint, size=HINT_SIZE,
                                                       color=C_ON_VAR, italic=True,
                                                       no_wrap=False),
                                       padding=_pad_only(top=2)))
        return ft.Column(ctrls, spacing=GAP_FIELD, tight=True)

    def _spacer(self, h=SPACER):
        return ft.Container(height=h)

    def _set_folder_pair_stacked(self, stacked):
        if stacked == self._folder_pair_stacked:
            return
        self._folder_pair_stacked = stacked
        try:
            if stacked:
                self.folder_path.expand = None
                self.btn_choose_folder.expand = None
                self._folder_pair.content = ft.Column(
                    [self.btn_choose_folder, self.folder_path],
                    spacing=GAP_FIELD, tight=True,
                    horizontal_alignment=ft.CrossAxisAlignment.STRETCH,
                )
            else:
                self.folder_path.expand = True
                self.btn_choose_folder.expand = None
                self._folder_pair.content = ft.Row(
                    [self.btn_choose_folder, self.folder_path],
                    spacing=GAP,
                    vertical_alignment=ft.CrossAxisAlignment.CENTER,
                )
            self._folder_pair.update()
        except Exception:
            pass

    def _set_top_row_alignment(self, alignment):
        if alignment == self._top_row_alignment:
            return
        self._top_row_alignment = alignment
        try:
            self._top_row.alignment = alignment
            self._top_row.update()
        except Exception:
            pass

    # ---------- TOOLTIPS ----------
    def _register_tooltips(self):
        items = [
            (self.folder_path,         "Путь к папке с исходниками (можно вставить вручную)"),
            (self.btn_choose_folder,   "Выбрать папку с исходными файлами"),
            (self.btn_rescan,          "Пересканировать текущую папку"),
            (self.btn_cancel_scan,     "Прервать сканирование"),
            (self.preset_dd,           "Набор входных расширений"),
            (self.btn_setup,           "Настроить список входных форматов"),
            (self.btn_settings,        "Общие настройки программы"),
            (self.btn_help,            "Открыть справку"),
            (self.btn_about,           "О программе"),
            (self.overwrite_dd,        "Что делать, если выходной файл уже существует"),
            (self.rename_cb,           "Добавлять префикс/суффикс к именам сохраняемых файлов"),
            (self.prefix_field,        f"Префикс: добавляется в начало имени "
                                       f"(например, {NAME_PLACEHOLDER_PREFIX})"),
            (self.suffix_field,        f"Суффикс: добавляется в конец имени перед "
                                       f"расширением (например, {NAME_PLACEHOLDER_SUFFIX})"),
            (self.match_dd,            "Как сравнивать артикулы с именами файлов"),
            (self.btn_from_file,       "Загрузить список артикулов из файла"),
            (self.btn_from_gsheet,     "Загрузить артикулы из Google Sheets"),
            (self.btn_clear_search,    "Очистить список артикулов"),
            (self.btn_apply_filter,    "Применить фильтр артикулов сейчас"),
            (self.date_dd,             "Период по дате файла"),
            (self.date_kind_dd,        "Что считать датой: изменение или создание"),
            (self.date_from_field,     "Начало периода"),
            (self.date_to_field,       "Конец периода"),
            (self.btn_scan_folders,    "Открыть диалог выбора подпапок"),
            (self.btn_clear_folders,   "Очистить фильтры папок"),
            (self.save_stats_cb,       "Сохранять отчёт по итогам обработки"),
            (self.report_dir_field,    "Папка для сохранения отчётов"),
            (self.btn_reset_report,    "Сбросить папку отчётов"),
            (self.start_btn,           "Начать обработку (F5)"),
            (self.btn_no,              "Пропустить текущий файл (N / ←)"),
            (self.btn_yes,             "Сохранить текущий файл (Y / →)"),
            (self.btn_stop,            "Завершить и показать итоги (Esc)"),
            (self.btn_all,             "Сохранить все оставшиеся файлы (A)"),
        ]
        self._tooltip_targets = [(c, t) for c, t in items if c is not None]

    def _apply_tooltips(self):
        enabled = bool(self.settings.get("show_tooltips", True))
        for ctrl, txt in self._tooltip_targets:
            try:
                ctrl.tooltip = txt if enabled else None
                ctrl.update()
            except Exception:
                pass

    def _on_show_tooltips(self, value):
        self.settings["show_tooltips"] = bool(value)
        save_settings(self.settings)
        self._apply_tooltips()

    # ---------- НАСТРОЙКИ / СПРАВКА / О ПРОГРАММЕ ----------
    def _open_settings_dialog(self, e=None):
        theme_dd = _dd(
            value=self.settings.get("theme","system"),
            options=[
                ft.dropdown.Option(key="light", text="Светлая"),
                ft.dropdown.Option(key="dark", text="Тёмная"),
                ft.dropdown.Option(key="system", text="Системная"),
            ],
            on_change=self._on_theme_change,
            expand=True,
        )

        cb_tooltips = _cb(
            label="Показывать всплывающие подсказки",
            value=self.settings.get("show_tooltips", True),
            on_change=lambda ev: self._on_show_tooltips(_ev(ev)),
        )

        def ok(ev):
            self._close_dlg(dlg)

        content = ft.Container(
            content=ft.Column([
                ft.Text("Оформление", size=12, weight=ft.FontWeight.BOLD),
                ft.Container(content=theme_dd, padding=_pad_only(left=4, right=4)),
                self._spacer(),
                ft.Text("Поведение интерфейса", size=12, weight=ft.FontWeight.BOLD),
                ft.Container(content=cb_tooltips, padding=_pad_only(left=4)),
                ft.Container(content=ft.Text(
                    "Подсказки появляются при наведении мыши на элементы управления.",
                    size=HINT_SIZE, color=C_ON_VAR, italic=True),
                    padding=_pad_only(left=28, top=2)),
            ], spacing=GAP_FIELD, tight=True,
               horizontal_alignment=ft.CrossAxisAlignment.STRETCH),
            width=460, padding=4,
        )

        dlg = ft.AlertDialog(
            modal=True,
            title=ft.Row([
                ft.Icon(getattr(ft.Icons,"SETTINGS",None) or ft.Icons.SETTINGS,
                        color=ft.Colors.PRIMARY, size=20),
                ft.Text("Настройки", size=15, weight=ft.FontWeight.BOLD),
            ], spacing=8, tight=True),
            content=content,
            actions=[ft.FilledButton("OK", autofocus=True, on_click=ok)],
        )
        self._open_dlg(dlg)

    def _help_text(self):
        return (
            "КАК ПОЛЬЗОВАТЬСЯ\n"
            "════════════════════════════════════════════════════\n\n"
            "1. ВЫБЕРИТЕ ПАПКУ\n"
            "   • Нажмите «Выбрать папку» и укажите каталог с файлами, либо\n"
            "     вставьте путь в поле вручную и нажмите Enter.\n"
            "   • Подпапки сканируются автоматически.\n\n"
            "2. НАСТРОЙТЕ ФОРМАТЫ\n"
            "   • Выберите набор входных расширений (Только PSD, растровые,\n"
            "     всё поддерживаемое) или нажмите «Настроить» и отметьте вручную.\n"
            "   • Отметьте форматы вывода: PNG (прозрачный/белый), JPG, WEBP,\n"
            "     TIFF, BMP, PDF, AVIF. Можно выбрать несколько одновременно.\n"
            "   • Определите поведение, если файл уже существует:\n"
            "     перезаписывать или пропускать.\n"
            "   • «Изменять имена файлов при сохранении» — по умолчанию ВЫКЛЮЧЕНО.\n"
            "     Если включить, к имени добавляются префикс и суффикс:\n"
            "     render.png  →  web_render_ps.png. По умолчанию имена не меняются\n"
            "     и файл сохраняется рядом с исходником под своим именем.\n\n"
            "3. ФИЛЬТРЫ (необязательно)\n"
            "   • Поиск по артикулам:\n"
            "     – «Совпадение»: полное (имя файла = артикул) или частичное.\n"
            "     – Артикулы можно ввести списком, загрузить из TXT/CSV/XLSX/DOCX\n"
            "       или из Google Sheets.\n"
            "   • Фильтр папок: маски через запятую, исключения для ненужных.\n"
            "   • Фильтр по дате: за сутки / неделю / месяц / год / свой период.\n"
            "   • Изменение фильтров обновляет превью сразу, но не запускает\n"
            "     и не завершает обработку. Для обработки нажмите СТАРТ.\n\n"
            "4. СТАРТ\n"
            "   • Нажмите «СТАРТ» (F5) — начнётся обработка по очереди.\n"
            "   • Управление: Y / → — сохранить, N / ← — пропустить,\n"
            "     A — сохранить все оставшиеся, Esc — завершить и показать итог.\n"
            "   • После последнего файла итоги показываются автоматически.\n"
            "     «Стоп / Итог» (Esc) завершает обработку досрочно.\n\n"
            "5. ОТЧЁТЫ\n"
            "   • Галочка «Сохранять отчёт» создаёт TXT-отчёт при завершении.\n"
            "   • Папка по умолчанию: %LOCALAPPDATA%\\PixForge\\отчет\n"
            "     (меняется в разделе «Статистика и отчёты»).\n\n"
            "ОБЩИЕ НАСТРОЙКИ\n"
            "────────────────────────────────────────────────────\n"
            "   Кнопка «Настройки» открывает диалог с выбором темы\n"
            "   оформления и переключателем всплывающих подсказок.\n\n"
            "СОКРАЩЕНИЯ\n"
            "────────────────────────────────────────────────────\n"
            "   F5 — старт\n"
            "   Y / → — сохранить\n"
            "   N / ← — пропустить\n"
            "   A — сохранить все\n"
            "   Esc — завершить\n"
        )

    def _open_help_dialog(self, e=None):
        tf = ft.Text(self._help_text(), size=12,
                      font_family="Consolas", selectable=True)
        body = ft.Container(content=ft.Column([tf], scroll=ft.ScrollMode.AUTO,
                                                tight=True),
                             height=480, width=640, padding=6)
        dlg = ft.AlertDialog(
            modal=True,
            title=ft.Row([
                ft.Icon(getattr(ft.Icons,"HELP_OUTLINE",None) or ft.Icons.HELP,
                        color=ft.Colors.PRIMARY, size=20),
                ft.Text("Справка", size=15, weight=ft.FontWeight.BOLD),
            ], spacing=8, tight=True),
            content=body,
            actions=[ft.FilledButton("OK",
                     on_click=lambda ev: self._close_dlg(dlg))],
        )
        self._open_dlg(dlg)

    def _open_about_dialog(self, e=None):
        def li(txt):
            return ft.Row([
                ft.Text("•", color=ft.Colors.PRIMARY, weight=ft.FontWeight.BOLD),
                ft.Text(txt, size=12, selectable=False),
            ], spacing=8, tight=True)

        header = ft.Column([
            ft.Text(APP_NAME, size=22, weight=ft.FontWeight.BOLD,
                     color=ft.Colors.PRIMARY),
            ft.Text(f"Версия {APP_VERSION}", size=11, color=C_ON_VAR),
            ft.Text(APP_TAGLINE, size=12, italic=True),
        ], spacing=2, tight=True)

        features = ft.Column([
            ft.Text("Возможности:", size=12, weight=ft.FontWeight.BOLD),
            li("Поддержка PSD, PSB, TIFF, TGA, BMP, WebP, GIF, ICO, PNG, JPEG"),
            li("Импорт PDF и Adobe Illustrator (первая страница)"),
            li("HEIC / HEIF через pillow-heif"),
            li("Экспорт: PNG (прозр./бел.), JPG, WEBP, TIFF, BMP, PDF, AVIF"),
            li("Пакетная обработка с пошаговым превью"),
            li("Фильтры по артикулам, папкам и датам"),
            li("Импорт артикулов из TXT / CSV / XLSX / DOCX и Google Sheets"),
            li("Отчёты по завершении работы"),
            li("Тёмная и светлая тема, адаптивная раскладка"),
        ], spacing=3, tight=True)

        footer_items = [
            ft.Divider(height=1),
            ft.Row([
                ft.Icon(getattr(ft.Icons,"LINK",None) or ft.Icons.LINK,
                        size=14, color=C_ON_VAR),
                ft.Text(APP_REPO, size=11, color=ft.Colors.PRIMARY,
                         selectable=True),
            ], spacing=6, tight=True),
            ft.Text(f"Лицензия: {APP_LICENSE}",
                     size=11, italic=True, color=C_ON_VAR),
            ft.Text(f"© {APP_YEAR} {APP_AUTHOR}",
                     size=11, italic=True, color=C_ON_VAR),
        ]
        footer = ft.Column(footer_items, spacing=6, tight=True)

        content = ft.Container(
            content=ft.Column([header, ft.Divider(height=1), features, footer],
                                spacing=GAP, tight=True),
            width=520, padding=4,
        )

        dlg = ft.AlertDialog(
            modal=True,
            title=ft.Row([
                ft.Icon(getattr(ft.Icons,"INFO_OUTLINE",None) or ft.Icons.INFO,
                        color=ft.Colors.PRIMARY, size=20),
                ft.Text("О программе", size=15, weight=ft.FontWeight.BOLD),
            ], spacing=8, tight=True),
            content=content,
            actions=[
                ft.FilledButton("OK", autofocus=True,
                                 on_click=lambda ev: self._close_dlg(dlg)),
            ],
        )
        self._open_dlg(dlg)

    def _build_ui(self):
        self._left_scroll_indicator = ft.Container(
            width=4, bgcolor=ft.Colors.PRIMARY, border_radius=2,
            height=0, visible=False,
        )
        self._left_scroll_grip = ft.GestureDetector(
            content=ft.Container(
                content=self._left_scroll_indicator,
                padding=_pad_sym(3, 0),
                bgcolor="transparent",
            ),
            mouse_cursor=ft.MouseCursor.CLICK,
            on_pan_start=self._on_scroll_drag_start,
            on_pan_update=self._on_scroll_drag,
        )
        self._left_scroll_indicator_holder = ft.Container(
            content=self._left_scroll_grip,
            width=10, bgcolor="transparent",
            alignment=TOP_CENTER,
        )

        left_col = _safe(
            ft.Column,
            spacing=GAP,
            scroll=ft.ScrollMode.HIDDEN,
            expand=True,
            on_scroll=self._on_left_scroll,
            horizontal_alignment=ft.CrossAxisAlignment.STRETCH,
        )
        self._left_col = left_col

        left_inner = ft.Container(
            content=ft.Row(
                [ft.Container(content=left_col, expand=True, padding=_pad_only(right=4)),
                 self._left_scroll_indicator_holder],
                spacing=0, expand=True,
                vertical_alignment=ft.CrossAxisAlignment.STRETCH,
            ),
            padding=0,
            expand=True,
        )

        self._left_box = ft.Container(
            content=left_inner,
            width=self._left_panel_width,
            padding=_pad_only(left=2, top=2, bottom=2, right=2),
        )

        # ---- Кнопки верхней панели "Общие настройки" ----
        self.btn_settings = ft.OutlinedButton(
            "Настройки",
            icon=getattr(ft.Icons,"SETTINGS",None) or ft.Icons.SETTINGS,
            height=34, on_click=self._open_settings_dialog,
            style=_btn_style())
        self.btn_help = ft.OutlinedButton(
            "Справка", icon=getattr(ft.Icons,"HELP_OUTLINE",ft.Icons.HELP),
            height=34, on_click=self._open_help_dialog,
            style=_btn_style())
        self.btn_about = ft.OutlinedButton(
            "О программе", icon=getattr(ft.Icons,"INFO_OUTLINE",ft.Icons.INFO),
            height=34, on_click=self._open_about_dialog,
            style=_btn_style())

        self._top_row = ft.Row(
            [self.btn_settings, self.btn_help, self.btn_about],
            spacing=GAP_FIELD, wrap=True, run_spacing=GAP_FIELD,
            alignment=ft.MainAxisAlignment.START,
            run_alignment=ft.MainAxisAlignment.START,
            vertical_alignment=ft.CrossAxisAlignment.CENTER,
        )

        self._top_card = ft.Container(
            content=ft.Column([
                ft.Text("Общие настройки программы", size=12, weight=ft.FontWeight.BOLD),
                self._top_row,
            ], spacing=GAP_FIELD, tight=True,
               horizontal_alignment=ft.CrossAxisAlignment.STRETCH),
            padding=8,
            bgcolor=C_SURF_HIGH, border_radius=14,
        )

        # ---- Карточка "Папка с исходниками" ----
        self.folder_path = _tf(value=self.settings.get("last_folder") or "",
                                on_submit=self._commit_typed_path,
                                on_blur=self._commit_typed_path, expand=True)
        if self.settings.get("last_folder"):
            p = Path(self.settings["last_folder"])
            if p.is_dir():
                self.current_folder = self._resolve_folder(p)

        self.btn_choose_folder = ft.FilledButton(
            "Выбрать папку", icon=ft.Icons.FOLDER_OPEN,
            height=ROW_H, on_click=self._choose_folder,
            style=_btn_style())
        self.btn_rescan = ft.OutlinedButton(
            "Пересканировать", icon=ft.Icons.REFRESH,
            height=ROW_H, on_click=self._rescan,
            style=_btn_style())
        self.btn_cancel_scan = ft.OutlinedButton(
            "Прервать скан", icon=ft.Icons.STOP,
            height=ROW_H, on_click=self._cancel_scan,
            style=_btn_style(), disabled=True)

        self._folder_title = ft.Text("Папка с исходниками", size=13, weight=ft.FontWeight.BOLD,
                                       no_wrap=True, overflow=ft.TextOverflow.ELLIPSIS)

        self._folder_pair = ft.Container(
            content=ft.Row(
                [self.btn_choose_folder, self.folder_path],
                spacing=GAP,
                vertical_alignment=ft.CrossAxisAlignment.CENTER,
            ),
        )

        folder_card = self._card(
            ft.Row([self._folder_title], spacing=GAP,
                   vertical_alignment=ft.CrossAxisAlignment.CENTER),
            self._folder_pair,
            ft.Row([self.btn_rescan, self.btn_cancel_scan],
                   spacing=GAP, wrap=True, run_spacing=GAP,
                   run_alignment=ft.MainAxisAlignment.START,
                   vertical_alignment=ft.CrossAxisAlignment.CENTER),
        )
        # A31: ссылка нужна, чтобы перекрашивать карточку при смене темы.
        self._folder_card = folder_card

        # ---- Карточка "Форматы и поведение" ----
        self.preset_dd = _dd(value=self._current_preset(),
                              options=[ft.dropdown.Option(k) for k in INPUT_PRESETS]+
                                      [ft.dropdown.Option(INPUT_PRESET_CUSTOM)],
                              on_change=self._on_preset_change, expand=True)
        self.btn_setup = ft.OutlinedButton("Настроить", height=ROW_H,
                                            on_click=self._open_exts_dialog,
                                            style=_btn_style())
        self.exts_summary = ft.Text(self._exts_summary(), size=HINT_SIZE, color=C_ON_VAR,
                                      no_wrap=True, overflow=ft.TextOverflow.ELLIPSIS)

        out_boxes = []
        self._out_containers = []
        # Тексты «⚠ Пакет не установлен» по формату вывода (сейчас — AVIF).
        # Создаются всегда, видимы только если нужной библиотеки нет: раньше
        # про отсутствующий pillow-avif-plugin сообщалось лишь при нажатии
        # СТАРТ, а модальное окно на старте .exe убрано совсем.
        self.out_warn_texts = {}
        for fid,label,_ in OUTPUT_FORMATS:
            cb = _cb(value=self.out_vars[fid],
                      on_change=lambda e,fid=fid: self._on_output_toggle(fid,_ev(e)))
            lbl = ft.Text(label, size=TXT_SIZE, color=C_ON_SURF,
                           no_wrap=False, max_lines=2, expand=True)
            body = lbl
            req = OUTPUT_REQUIRED_LIB.get(fid)
            if req:
                imp, pip = req
                warn = ft.Text(OUTPUT_LIB_MISSING_TEXT, size=HINT_SIZE,
                               color=C_WARN, italic=True, no_wrap=False,
                               tooltip=f"нужен пакет: {pip}")
                warn.visible = not _is_installed(imp)
                self.out_warn_texts[fid] = warn
                body = ft.Column([lbl, warn], spacing=0, tight=True, expand=True)
            cont = ft.Container(
                content=ft.Row([cb, body], spacing=4, tight=True,
                                vertical_alignment=ft.CrossAxisAlignment.CENTER),
                col={"xs": 12, "sm": 6, "md": 4, "lg": 3, "xl": 3})
            self._out_containers.append(cont)
            out_boxes.append(cont)
        self.out_grid = ft.ResponsiveRow(
            out_boxes, spacing=GAP, run_spacing=GAP_FIELD)

        self.overwrite_dd = _dd(
            value="Перезаписывать" if self.settings.get("overwrite_mode") == "overwrite" else "Пропускать",
            options=[ft.dropdown.Option("Перезаписывать"),ft.dropdown.Option("Пропускать")],
            on_change=self._on_overwrite_change, expand=True)

        # ---- Единственный блок «Изменять имена файлов при сохранении» ----
        # (по умолчанию ВЫКЛЮЧЕНО). Чекбокс и поля префикса/суффикса живут
        # в одном контейнере `self._name_block`: раньше это были два отдельных
        # элемента формы, и включённая опция выглядела как второй такой же блок.
        self.rename_cb = _cb(
            label=NAME_BLOCK_LABEL,
            value=bool(self.settings.get("rename_enabled", False)),
            on_change=lambda e: self._on_rename_toggle(_ev(e)))
        self.prefix_field = _tf(
            value=self.settings.get("name_prefix",""),
            hint_text=f"например, {NAME_PLACEHOLDER_PREFIX}",
            on_change=lambda e: self._on_name_affix_change())
        self.suffix_field = _tf(
            value=self.settings.get("name_suffix",""),
            hint_text=f"например, {NAME_PLACEHOLDER_SUFFIX}",
            on_change=lambda e: self._on_name_affix_change())
        # Подписи НАД полями. Два поля выглядели одинаково — теперь над левым
        # написано «Префикс», над правым «Суффикс» (мелкий приглушённый текст).
        self.prefix_label = ft.Text(NAME_PREFIX_LABEL, size=HINT_SIZE,
                                     weight=LBL_WEIGHT, color=C_ON_VAR,
                                     no_wrap=True)
        self.suffix_label = ft.Text(NAME_SUFFIX_LABEL, size=HINT_SIZE,
                                     weight=LBL_WEIGHT, color=C_ON_VAR,
                                     no_wrap=True)
        self.name_preview = ft.Text("", size=HINT_SIZE, color=C_ON_VAR,
                                     italic=True, no_wrap=False)
        self._affix_box = ft.Container(
            content=ft.Column([
                # Каждое поле — в своей колонке, ПОД своей подписью:
                #   Префикс           Суффикс
                #   [web_        ]    [_ps         ]
                ft.Row([
                    ft.Column([self.prefix_label, self.prefix_field],
                              spacing=2, tight=True, expand=True,
                              horizontal_alignment=ft.CrossAxisAlignment.STRETCH),
                    ft.Column([self.suffix_label, self.suffix_field],
                              spacing=2, tight=True, expand=True,
                              horizontal_alignment=ft.CrossAxisAlignment.STRETCH),
                ], spacing=GAP),
                self.name_preview,
            ], spacing=GAP_FIELD, tight=True),
            visible=bool(self.settings.get("rename_enabled", False)),
        )
        # Один визуальный блок: чекбокс + (при включении) поля префикса и
        # суффикса. В форму добавляется ТОЛЬКО он — второй копии нет.
        self._name_block = ft.Container(
            content=ft.Column([self.rename_cb, self._affix_box],
                              spacing=GAP_FIELD, tight=True),
            padding=_pad_only(left=8, right=8, top=6, bottom=6),
            border_radius=10,
            border=_border_all(1, C_OUT_VAR),
        )

        formats_body = [
            ft.Row([self.preset_dd, self.btn_setup],
                   spacing=GAP, vertical_alignment=ft.CrossAxisAlignment.CENTER),
            self.exts_summary,
            self._spacer(),
            ft.Text("Форматы вывода:", size=LBL_SIZE, weight=LBL_WEIGHT, color=C_ON_SURF),
            self.out_grid,
            self._spacer(),
            self._field("Если файл уже есть:", self.overwrite_dd),
            self._spacer(),
            self._name_block,
        ]
        # Инвариант: блок имён в форме ровно один.
        # Раньше `rename_cb` и
        # `_affix_box` лежали в этом списке отдельно, и включённая опция
        # выглядела как второй такой же блок. Если кто-то снова добавит их
        # сюда поодиночке — сразу пишем предупреждение в лог, а не ловим
        # это глазами на скриншоте.
        _name_parts = [c for c in formats_body
                       if c is self._name_block or c is self.rename_cb
                       or c is self._affix_box]
        if _name_parts != [self._name_block]:
            _log_text("ВНИМАНИЕ: блок «Изменять имена файлов» в форме собран "
                      f"неверно ({len(_name_parts)} элементов) — ожидался один "
                      "_name_block", "WARN")
        self.sec_formats = Section("Форматы и поведение", formats_body,
                                    "sec_open_formats",self,
                                    initially_open=self.settings.get("sec_open_formats",True))

        # ---- Карточка "Поиск по артикулам" ----
        self.articles_text = _tf_multi(value=self.settings.get("articles",""),
                                        hint_text="По одному в строке или через запятую",
                                        on_change=self._on_articles_change)
        self.match_dd = _dd(value="Частичное" if self.settings.get("match_mode") == "partial" else "Полное",
                             options=[ft.dropdown.Option("Частичное"),ft.dropdown.Option("Полное")],
                             on_change=self._on_match_change, expand=True)

        self.btn_from_file = ft.OutlinedButton(
            "Из файла…", icon=ft.Icons.UPLOAD_FILE,
            height=ROW_H, on_click=self._load_articles_from_file,
            style=_btn_style())
        self.btn_from_gsheet = ft.OutlinedButton(
            "Google Sheets…", icon=ft.Icons.CLOUD_DOWNLOAD,
            height=ROW_H, on_click=self._load_articles_from_gsheet,
            style=_btn_style())
        self.btn_clear_search = ft.OutlinedButton(
            "Очистить", height=ROW_H, on_click=self._clear_search,
            style=_btn_style())
        self.btn_apply_filter = ft.FilledButton(
            "Применить", height=ROW_H, on_click=self._apply_filter_now,
            style=_btn_style())

        articles_body = [
            self._field("Совпадение:", self.match_dd),
            self._spacer(),
            self._field("Артикулы (пусто — без фильтра):", self.articles_text),
            self._spacer(),
            ft.Row([
                self.btn_from_file, self.btn_from_gsheet,
                self.btn_clear_search, self.btn_apply_filter,
            ], spacing=GAP, wrap=True, run_spacing=GAP,
               run_alignment=ft.MainAxisAlignment.START,
               vertical_alignment=ft.CrossAxisAlignment.CENTER),
        ]
        self.sec_articles = Section("Поиск по артикулам", articles_body,
                                     "sec_open_articles",self,
                                     initially_open=self.settings.get("sec_open_articles",True))

        # ---- Карточка "Фильтр папок и даты" ----
        self.include_text = _tf_multi(
            value=self.settings.get("include_folders",""),
            hint_text="Render, PSD*  —  через запятую или в столбик",
            on_change=self._on_filters_change)
        self.exclude_text = _tf_multi(
            value=self.settings.get("exclude_folders",""),
            hint_text="old, backup  —  через запятую или в столбик",
            on_change=self._on_filters_change)
        date_names = {"all":"Все","day":"За сутки","week":"За неделю",
                      "month":"За месяц","year":"За год","custom":"Свой период"}
        self.date_dd = _dd(value=date_names.get(self.settings.get("date_mode","all"),"Все"),
                            options=[ft.dropdown.Option(x) for x in date_names.values()],
                            on_change=self._on_date_mode_change, expand=True)
        self.date_kind_dd = _dd(value="Изменения файла" if self.settings.get("date_kind") == "modified" else "Создания файла",
                                 options=[ft.dropdown.Option("Изменения файла"),ft.dropdown.Option("Создания файла")],
                                 on_change=self._on_date_kind_change, expand=True)
        self.date_from_field = _tf(value=self.settings.get("date_from",""),
                                    hint_text="ДД.ММ.ГГГГ",
                                    on_change=self._on_filters_change)
        self.date_to_field = _tf(value=self.settings.get("date_to",""),
                                  hint_text="ДД.ММ.ГГГГ",
                                  on_change=self._on_filters_change)

        self.btn_scan_folders = ft.FilledButton(
            "Отметить подпапки…", height=ROW_H,
            on_click=self._scan_folders_dialog,
            style=_btn_style())
        self.btn_clear_folders = ft.OutlinedButton(
            "Очистить", height=ROW_H,
            on_click=self._clear_folder_filter,
            style=_btn_style())

        filters_body = [
            self._field("Искать только в папках:", self.include_text,
                        hint="Пусто — поиск во всех"),
            self._spacer(),
            self._field("Не искать в папках:", self.exclude_text,
                        hint="Маски: Render, *_final, *backup*"),
            self._spacer(),
            ft.Row([self.btn_scan_folders, self.btn_clear_folders],
                   spacing=GAP, wrap=True, run_spacing=GAP,
                   run_alignment=ft.MainAxisAlignment.START,
                   vertical_alignment=ft.CrossAxisAlignment.CENTER),
            self._spacer(),
            ft.Divider(height=1),
            ft.Text("Дата", size=LBL_SIZE, weight=LBL_WEIGHT, color=C_ON_SURF),
            self._field("Период:", self.date_dd),
            self._field("Считать:", self.date_kind_dd),
            self._field(
                "Свой период:",
                ft.ResponsiveRow([
                    ft.Container(
                        content=ft.Column([
                            ft.Text("с", size=HINT_SIZE, color=C_ON_VAR),
                            self.date_from_field,
                        ], spacing=2, tight=True),
                        col={"xs": 12, "sm": 6, "md": 6, "lg": 6},
                    ),
                    ft.Container(
                        content=ft.Column([
                            ft.Text("по", size=HINT_SIZE, color=C_ON_VAR),
                            self.date_to_field,
                        ], spacing=2, tight=True),
                        col={"xs": 12, "sm": 6, "md": 6, "lg": 6},
                    ),
                ], spacing=GAP, run_spacing=GAP_FIELD)
            ),
        ]
        self.sec_filters = Section("Фильтр папок и даты", filters_body,
                                    "sec_open_filters",self,
                                    initially_open=self.settings.get("sec_open_filters",True))

        # ---- Карточка "Статистика и отчёты" ----
        self.save_stats_cb = _cb(label="Сохранять отчёт",
                                  value=self.settings.get("save_stats",False),
                                  on_change=lambda e: self._on_save_stats(_ev(e)))
        self.report_dir_field = _tf(value=self.settings.get("report_dir",""),
                                     on_change=self._on_report_dir_change,
                                     on_blur=self._commit_report_dir,
                                     on_submit=self._commit_report_dir,
                                     expand=True)
        self.report_hint = ft.Text(self._report_hint_text(), size=HINT_SIZE, color=C_ON_VAR,
                                     italic=True, no_wrap=False)
        self.btn_reset_report = ft.OutlinedButton(
            "По умолчанию", height=ROW_H,
            on_click=self._reset_report_dir,
            style=_btn_style())
        stats_body = [
            self.save_stats_cb,
            self._spacer(),
            self._field("Папка для отчётов:",
                        ft.Row([self.report_dir_field,
                                ft.IconButton(icon=ft.Icons.FOLDER_OPEN, icon_size=20,
                                               on_click=self._choose_report_dir,
                                               tooltip="Выбрать папку")],
                               spacing=GAP, vertical_alignment=ft.CrossAxisAlignment.CENTER)),
            ft.Row([self.btn_reset_report], spacing=GAP, wrap=True),
            self.report_hint,
        ]
        self.sec_stats = Section("Статистика и отчёты", stats_body,
                                  "sec_open_stats",self,
                                  initially_open=self.settings.get("sec_open_stats",True))

        left_col.controls.extend([
            self._top_card, folder_card, self.sec_formats, self.sec_articles,
            self.sec_filters, self.sec_stats,
        ])

        self.sash_inner = ft.Container(
            width=3, bgcolor=ft.Colors.OUTLINE_VARIANT, border_radius=2, expand=True,
        )
        self.sash = ft.GestureDetector(
            content=ft.Container(
                content=self.sash_inner,
                padding=_pad_sym(5, 0),
                bgcolor="transparent",
                expand=True,
            ),
            mouse_cursor=ft.MouseCursor.RESIZE_LEFT_RIGHT,
            on_pan_start=self._on_sash_start,
            on_pan_update=self._on_sash_drag,
            on_pan_end=self._on_sash_end,
            on_hover=self._on_sash_hover,
        )

        self.dark_switch = ThemeToggle(
            value=self.settings.get("dark_preview",False),
            on_change=self._on_preview_bg_change,
        )
        self.counter_top = ft.Text("", size=TXT_SIZE, color=ft.Colors.PRIMARY,
                                     weight=ft.FontWeight.BOLD)

        self.start_btn = ft.FilledButton(
            "СТАРТ   (F5)", icon=ft.Icons.PLAY_ARROW, height=ROW_H_MAIN,
            on_click=self._start_work,
            style=_btn_style(bgcolor=ft.Colors.GREEN_600, color=ft.Colors.WHITE,
                              text_style=ft.TextStyle(size=16,weight=ft.FontWeight.BOLD)))
        self.start_box = ft.Container(content=ft.Row([self.start_btn],
                                                       alignment=ft.MainAxisAlignment.CENTER))

        self.preview_img = ft.Image(src="", fit=BOX_CONTAIN, expand=True, visible=False)
        self.preview_hint = ft.Text("Превью появится здесь", size=12, color=C_ON_VAR)
        self.preview_hint_box = ft.Container(content=self.preview_hint,
                                              alignment=CENTER, expand=True)
        self.preview_container = ft.Container(
            content=ft.Stack([
                self.preview_hint_box,
                ft.Container(content=self.preview_img, alignment=CENTER, expand=True),
            ], expand=True),
            expand=True, bgcolor=C_SURF_HIGH, border_radius=14, padding=PAD,
        )
        self.preview_bg = C_SURF_HIGH

        self.btn_no = ft.FilledButton("Нет   (N / ←)", height=54,
            on_click=self._reject, disabled=True,
            style=_btn_style(bgcolor=ft.Colors.RED, color=ft.Colors.WHITE,
                              text_style=ft.TextStyle(size=14,weight=ft.FontWeight.BOLD)))
        self.btn_yes = ft.FilledButton("Да   (Y / →)", height=54,
            on_click=self._accept, disabled=True,
            style=_btn_style(bgcolor=ft.Colors.GREEN, color=ft.Colors.WHITE,
                              text_style=ft.TextStyle(size=14,weight=ft.FontWeight.BOLD)))
        self.btn_stop = ft.OutlinedButton("Стоп / Итог   (Esc)", height=ROW_H_MAIN,
            on_click=self._finish, disabled=True,
            style=_btn_style(text_style=ft.TextStyle(size=TXT_SIZE)))
        self.btn_all = ft.OutlinedButton("Да для всех   (A)", height=ROW_H_MAIN,
            on_click=self._accept_all, disabled=True,
            style=_btn_style(text_style=ft.TextStyle(size=TXT_SIZE)))

        self.status_text = ft.Text("", size=TXT_SIZE, color=C_ON_VAR, text_align=ft.TextAlign.CENTER)
        self.name_text = ft.Text("", size=12, weight=ft.FontWeight.BOLD,
                                  text_align=ft.TextAlign.CENTER,
                                  max_lines=2, overflow=ft.TextOverflow.ELLIPSIS)

        sep = ft.Text("·", size=HINT_SIZE, color=C_ON_VAR)
        self.hot_bar = ft.Container(
            content=ft.Row([
                self._hk("N / ←", "Нет"),
                sep,
                self._hk("Y / →", "Да"),
                sep,
                self._hk("A", "Для всех"),
                sep,
                self._hk("Esc", "Стоп"),
                sep,
                self._hk("F5", "Старт"),
            ], spacing=6, wrap=True, run_spacing=4,
               alignment=ft.MainAxisAlignment.CENTER,
               run_alignment=ft.MainAxisAlignment.CENTER),
            padding=6, bgcolor=C_SURF_HIGHEST, border_radius=8,
        )

        self.preview_toggle_row = ft.Row([
            ft.Text("Светлый", size=TXT_SIZE, color=C_ON_VAR),
            self.dark_switch,
            ft.Text("Тёмный", size=TXT_SIZE, color=C_ON_VAR),
            ft.Container(expand=True),
            self.counter_top,
        ], spacing=GAP, vertical_alignment=ft.CrossAxisAlignment.CENTER)

        self.btn_row_main = ft.Row([self.btn_no, self.btn_yes],
                                    spacing=GAP,
                                    wrap=True, run_spacing=GAP,
                                    alignment=ft.MainAxisAlignment.CENTER,
                                    run_alignment=ft.MainAxisAlignment.CENTER,
                                    vertical_alignment=ft.CrossAxisAlignment.CENTER)
        self.btn_row_extra = ft.Row([self.btn_stop, self.btn_all],
                                     spacing=GAP,
                                     wrap=True, run_spacing=GAP,
                                     alignment=ft.MainAxisAlignment.CENTER,
                                     run_alignment=ft.MainAxisAlignment.CENTER,
                                     vertical_alignment=ft.CrossAxisAlignment.CENTER)

        self.right_col = ft.Column([
            self.preview_toggle_row,
            self.start_box,
            self.preview_container,
            self.btn_row_main,
            self.btn_row_extra,
            ft.Row([self.status_text], alignment=ft.MainAxisAlignment.CENTER),
            ft.Row([self.name_text], alignment=ft.MainAxisAlignment.CENTER),
            self.hot_bar,
        ], spacing=GAP, expand=True,
           horizontal_alignment=ft.CrossAxisAlignment.STRETCH)
        self._right_box = ft.Container(content=self.right_col, expand=True,
                                        padding=_pad_only(left=2))

        layout = ft.Row(
            [self._left_box, self.sash, self._right_box],
            expand=True, spacing=0,
            vertical_alignment=ft.CrossAxisAlignment.STRETCH,
        )
        self.page.add(layout)
        self._apply_preview_bg()
        # Самопроверка вёрстки: блок имён в дереве контролов ровно один.
        self._verify_name_block(layout)

    # ------- САМОПРОВЕРКА ВЁРСТКИ -------
    def _walk_controls(self, root):
        """Обойти дерево контролов от `root` (для _verify_name_block)."""
        stack, seen = [root], set()
        while stack:
            ctrl = stack.pop()
            if ctrl is None or id(ctrl) in seen:
                continue
            seen.add(id(ctrl))
            yield ctrl
            try:
                kids = []
                for attr in ("controls", "content", "actions"):
                    value = getattr(ctrl, attr, None)
                    if isinstance(value, (list, tuple)):
                        kids.extend(value)
                    elif value is not None:
                        kids.append(value)
                stack.extend(kids)
            except Exception:
                continue

    def _verify_name_block(self, root):
        """Самопроверка: блок «Изменять имена файлов» в дереве ровно один.

        Это замена удалённому внешнему check_ui.py: считаем вхождения самого
        чекбокса, полей префикса/суффикса, контейнера-рамки и подписи блока.
        Если кто-то снова добавит чекбокс или поля отдельным элементом формы
        (исторически это давало «два блока»), в pixforge_error.log появится
        WARN — сразу, а не после разбора скриншота.
        """
        try:
            counts = {"checkbox": 0, "affix": 0, "block": 0, "label": 0}
            for ctrl in self._walk_controls(root):
                if ctrl is self.rename_cb:
                    counts["checkbox"] += 1
                if ctrl is self._affix_box:
                    counts["affix"] += 1
                if ctrl is self._name_block:
                    counts["block"] += 1
                if getattr(ctrl, "label", None) == NAME_BLOCK_LABEL:
                    counts["label"] += 1
            self.name_block_counts = counts
            if [v for v in counts.values() if v != 1]:
                _log_text("ВНИМАНИЕ: блок «Изменять имена файлов при сохранении» "
                          f"в дереве контролов не один: {counts} "
                          "(ожидалось по 1). Чекбокс или поля снова добавлены "
                          "в форму отдельно от _name_block.", "WARN")
        except Exception as ex:
            _log_text(f"самопроверка вёрстки не выполнена: {ex}", "WARN")

    # ------- АДАПТИВНОСТЬ ЛЕВОЙ ПАНЕЛИ -------
    def _set_out_cols(self, cols):
        for c in self._out_containers:
            try:
                c.col = cols
                c.update()
            except Exception:
                pass

    def _apply_adaptive(self, left_w):
        narrow       = left_w < NARROW_W
        very_narrow  = left_w < VERY_NARROW_W
        ultra_narrow = left_w < 290

        try:
            self._set_folder_pair_stacked(very_narrow)
        except Exception:
            pass

        try:
            if narrow:
                self._set_top_row_alignment(ft.MainAxisAlignment.START)
            else:
                self._set_top_row_alignment(ft.MainAxisAlignment.END)
        except Exception:
            pass

        try:
            if ultra_narrow:
                self.btn_choose_folder.text = ""
                self.btn_choose_folder.width = 44
            else:
                self.btn_choose_folder.text = "Выбрать папку"
                self.btn_choose_folder.width = None
            self.btn_choose_folder.update()
        except Exception:
            pass

        try:
            if ultra_narrow:
                self.btn_rescan.text = ""
                self.btn_cancel_scan.text = ""
            elif narrow:
                self.btn_rescan.text = "Скан"
                self.btn_cancel_scan.text = "Стоп"
            else:
                self.btn_rescan.text = "Пересканировать"
                self.btn_cancel_scan.text = "Прервать скан"
            self.btn_rescan.update()
            self.btn_cancel_scan.update()
        except Exception:
            pass

        try:
            if very_narrow:
                self.btn_setup.text = "…"
            elif narrow:
                self.btn_setup.text = "Настр."
            else:
                self.btn_setup.text = "Настроить"
            self.btn_setup.update()
        except Exception:
            pass

        try:
            if ultra_narrow:
                self.btn_settings.text = ""
                self.btn_help.text = ""
                self.btn_about.text = ""
            elif very_narrow:
                self.btn_settings.text = "⚙"
                self.btn_help.text = "?"
                self.btn_about.text = "i"
            elif narrow:
                self.btn_settings.text = "Настр."
                self.btn_help.text = "Справка"
                self.btn_about.text = "О прогр."
            else:
                self.btn_settings.text = "Настройки"
                self.btn_help.text = "Справка"
                self.btn_about.text = "О программе"
            self.btn_settings.update()
            self.btn_help.update()
            self.btn_about.update()
        except Exception:
            pass

        try:
            self.exts_summary.visible = not narrow
            self.exts_summary.update()
        except Exception:
            pass

        try:
            if very_narrow:
                self._set_out_cols({"xs": 12, "sm": 12, "md": 12, "lg": 12, "xl": 12})
            elif narrow:
                self._set_out_cols({"xs": 6, "sm": 6, "md": 6, "lg": 6, "xl": 6})
            else:
                self._set_out_cols({"xs": 12, "sm": 6, "md": 4, "lg": 3, "xl": 3})
        except Exception:
            pass

        try:
            if ultra_narrow:
                self.btn_from_file.text = ""
                self.btn_from_gsheet.text = ""
            elif very_narrow:
                self.btn_from_file.text = "Файл"
                self.btn_from_gsheet.text = "Sheets"
            elif narrow:
                self.btn_from_file.text = "Файл…"
                self.btn_from_gsheet.text = "Sheets…"
            else:
                self.btn_from_file.text = "Из файла…"
                self.btn_from_gsheet.text = "Google Sheets…"
            self.btn_from_file.update()
            self.btn_from_gsheet.update()
        except Exception:
            pass

        try:
            if ultra_narrow:
                self.btn_clear_search.text = "✕"
                self.btn_apply_filter.text = "ОК"
            elif narrow:
                self.btn_clear_search.text = "Сброс"
                self.btn_apply_filter.text = "ОК"
            else:
                self.btn_clear_search.text = "Очистить"
                self.btn_apply_filter.text = "Применить"
            self.btn_clear_search.update()
            self.btn_apply_filter.update()
        except Exception:
            pass

        try:
            if ultra_narrow:
                self.btn_scan_folders.text = "Папки"
                self.btn_clear_folders.text = "✕"
            elif very_narrow:
                self.btn_scan_folders.text = "Подпапки"
                self.btn_clear_folders.text = "Сброс"
            elif narrow:
                self.btn_scan_folders.text = "Подпапки…"
                self.btn_clear_folders.text = "Сброс"
            else:
                self.btn_scan_folders.text = "Отметить подпапки…"
                self.btn_clear_folders.text = "Очистить"
            self.btn_scan_folders.update()
            self.btn_clear_folders.update()
        except Exception:
            pass

        try:
            if very_narrow:
                self.btn_reset_report.text = "↺"
            elif narrow:
                self.btn_reset_report.text = "Сброс"
            else:
                self.btn_reset_report.text = "По умолчанию"
            self.btn_reset_report.update()
        except Exception:
            pass

        try:
            self.report_hint.visible = not narrow
            self.report_hint.update()
        except Exception:
            pass

        try:
            for sec in (self.sec_formats, self.sec_articles,
                        self.sec_filters, self.sec_stats):
                sec.set_compact(narrow)
        except Exception:
            pass

        try:
            new_pad = 8 if very_narrow else (10 if narrow else PAD)
            for sec in (self.sec_formats, self.sec_articles,
                        self.sec_filters, self.sec_stats):
                sec.set_body_padding(new_pad)
        except Exception:
            pass

        try:
            if narrow:
                self.sec_formats.set_title("Форматы")
                self.sec_articles.set_title("Артикулы")
                self.sec_filters.set_title("Фильтр папок")
                self.sec_stats.set_title("Отчёты")
            else:
                self.sec_formats.set_title("Форматы и поведение")
                self.sec_articles.set_title("Поиск по артикулам")
                self.sec_filters.set_title("Фильтр папок и даты")
                self.sec_stats.set_title("Статистика и отчёты")
        except Exception:
            pass

        try:
            self.page.update()
        except Exception:
            pass

    def _apply_right_adaptive(self, right_w):
        try:
            self.hot_bar.visible = right_w >= RIGHT_NARROW
            self.hot_bar.update()
        except Exception:
            pass

        try:
            if right_w < 340:
                self.btn_no.text = "Нет"
                self.btn_yes.text = "Да"
                self.btn_stop.text = "Стоп"
                self.btn_all.text = "Все"
            elif right_w < 480:
                self.btn_no.text = "Нет"
                self.btn_yes.text = "Да"
                self.btn_stop.text = "Стоп / Итог"
                self.btn_all.text = "Для всех"
            else:
                self.btn_no.text = "Нет   (N / ←)"
                self.btn_yes.text = "Да   (Y / →)"
                self.btn_stop.text = "Стоп / Итог   (Esc)"
                self.btn_all.text = "Да для всех   (A)"
            self.btn_no.update()
            self.btn_yes.update()
            self.btn_stop.update()
            self.btn_all.update()
        except Exception:
            pass

    def _on_left_scroll(self, e):
        try:
            pos = float(getattr(e, "pixels", 0) or 0)
            mx = float(getattr(e, "max_scroll_extent", 0) or 0)
            self._left_scroll_pos = pos
            self._left_scroll_max = mx
            self._update_left_scroll_indicator()
        except Exception:
            pass

    def _on_scroll_drag_start(self, e):
        try:
            self._scroll_drag_start = float(getattr(e, "global_y", 0) or 0)
        except Exception:
            self._scroll_drag_start = None

    def _on_scroll_drag(self, e):
        try:
            gy = getattr(e, "global_y", None)
            if gy is None or self._scroll_drag_start is None:
                return
            if self._left_scroll_max <= 0:
                return
            holder_h = self._left_scroll_indicator_holder.height or 600
            delta_px = float(gy) - self._scroll_drag_start
            self._scroll_drag_start = float(gy)
            ratio = self._left_scroll_max / max(1.0, holder_h)
            new_pos = self._left_scroll_pos + delta_px * ratio
            new_pos = max(0.0, min(self._left_scroll_max, new_pos))
            self._left_scroll_pos = new_pos
            try:
                self._left_col.scroll_to(offset=int(new_pos))
            except Exception:
                pass
            self._update_left_scroll_indicator()
        except Exception:
            pass

    def _update_left_scroll_indicator(self):
        try:
            holder_h = self._left_scroll_indicator_holder.height or 0
            if holder_h <= 0:
                holder_h = (self.page.window.height or 900) - 40
            visible_h = max(40, int(holder_h * 0.25))
            if self._left_scroll_max > 0:
                travel = max(0, holder_h - visible_h)
                ratio = min(1.0, max(0.0, self._left_scroll_pos / self._left_scroll_max))
                top = int(travel * ratio)
            else:
                top = 0
            self._left_scroll_indicator.height = visible_h
            self._left_scroll_indicator.visible = self._left_scroll_max > 0
            self._left_scroll_indicator_holder.alignment = TOP_CENTER
            self._left_scroll_indicator_holder.content = ft.Container(
                content=self._left_scroll_grip,
                padding=_pad_only(top=top),
                width=10, bgcolor="transparent",
            )
            self._left_scroll_indicator_holder.update()
        except Exception:
            pass

    def _get_global_x(self, e):
        for attr in ("global_x", "local_x"):
            v = getattr(e, attr, None)
            if v is not None:
                try:
                    return float(v)
                except Exception:
                    pass
        for attr in ("global_position", "local_position", "position"):
            p = getattr(e, attr, None)
            if p is not None:
                x = getattr(p, "x", None)
                if x is not None:
                    try:
                        return float(x)
                    except Exception:
                        pass
        return None

    def _on_sash_start(self, e):
        self._sash_start_w = self._left_panel_width
        self._sash_mouse_start_x = self._get_global_x(e)
        self._sash_last_gx = self._sash_mouse_start_x

    def _on_sash_end(self, e):
        self._sash_mouse_start_x = None
        self._sash_last_gx = None

    def _on_sash_drag(self, e):
        try:
            gx = self._get_global_x(e)
            dx = 0
            if gx is not None:
                if self._sash_mouse_start_x is not None:
                    dx = int(gx - self._sash_mouse_start_x)
                    self._sash_mouse_start_x = gx
            else:
                for attr in ("delta_x", "local_delta_x", "primary_delta_x"):
                    v = getattr(e, attr, None)
                    if v:
                        try:
                            dx = int(v)
                        except Exception:
                            dx = 0
                        break
            if dx == 0:
                return
            win_w = self._read_page_width_safe()
            max_left = win_w - SASH_W - RIGHT_MIN
            new_w = max(LEFT_MIN, min(max_left, self._left_panel_width + dx))
            if new_w != self._left_panel_width:
                self._left_panel_width = new_w
                self._left_box.width = new_w
                self.settings["left_panel_width"] = new_w
                try:
                    self._left_box.update()
                except Exception:
                    pass
                self._apply_adaptive(new_w)
                self._apply_right_adaptive(win_w - new_w - SASH_W)
        except Exception:
            pass

    def _on_sash_hover(self, e):
        try:
            is_hover = str(getattr(e,"data","")).lower() == "true"
            self.sash_inner.bgcolor = (ft.Colors.PRIMARY if is_hover
                                        else ft.Colors.OUTLINE_VARIANT)
            self.sash_inner.update()
        except Exception:
            pass

    def _on_resize(self, e):
        w = self._extract_width_from_event(e)
        if w:
            self._resize_event_width = w
            self._apply_width(w, force=True)
        else:
            self._apply_width(self._read_page_width_safe(), force=True)
        try:
            if self._resize_timer is not None:
                self._resize_timer.cancel()
        except Exception:
            pass
        self._resize_timer = threading.Timer(0.15, self._process_resize_delayed)
        self._resize_timer.daemon = True
        self._resize_timer.start()

    def _process_resize_delayed(self):
        try:
            self._resize_timer = None
        except Exception:
            pass
        try:
            w = self._resize_event_width
            if not w:
                w = self._read_page_width_safe()
            self._last_applied_width = None
            self._apply_width(w, force=True)
        except Exception:
            pass

    def _exts_summary(self):
        """Короткая подпись под селектором форматов (A27).

        Раньше здесь было «Выбрано: 15 — Photoshop, TIFF, TGA, BMP, WebP…»:
        обрезанная подсказка не давала понять, что реально включено. Теперь
        число форматов, а полный список — в тултипе.
        """
        n = len(self._input_exts)
        if not n:
            return "Не выбран ни один входной формат ⚠"
        return f"Выбрано форматов: {n}"

    def _exts_full_list(self):
        """Полный список выбранных расширений (для тултипа)."""
        labels, seen = [], set()
        for ext in sorted(self._input_exts):
            g = INPUT_EXT_INFO.get(ext)
            if g and g not in seen:
                labels.append(f"{ext} {g}")
                seen.add(g)
            elif not g:
                labels.append(ext)
        return ", ".join(labels) if labels else "—"

    def _refresh_exts_summary(self):
        """Обновить подпись и тултип списка входных форматов (A27)."""
        try:
            self.exts_summary.value = self._exts_summary()
            self.exts_summary.tooltip = self._exts_full_list()
            self.exts_summary.update()
        except Exception:
            pass

    @staticmethod
    def _exts_available(exts):
        """Разделить расширения на «есть библиотека» и «нет» (A26).

        Возвращает (доступные, [описание отсутствующих]).
        """
        out, missing = [], []
        for ext in exts:
            lib = INPUT_EXT_LIB.get(str(ext).lower())
            if lib and not _is_installed(lib[0]):
                missing.append(f"{ext} ({lib[1]})")
                continue
            out.append(str(ext).lower())
        return out, missing

    def _current_preset(self):
        cur = sorted(self._input_exts)
        for name,lst in INPUT_PRESETS.items():
            if sorted(set(x.lower() for x in lst)) == cur:
                return name
        return INPUT_PRESET_CUSTOM

    def _report_hint_text(self):
        d = self.settings.get("report_dir","").strip()
        return f"Сохраняется в: {d}" if d else f"По умолчанию: {default_report_dir()}"

    def _refresh_section_summaries(self):
        try:
            fmts = [l for fid,l,_ in OUTPUT_FORMATS if self.out_vars.get(fid)]
            ow = "перезапись" if self.settings.get("overwrite_mode") == "overwrite" else "пропуск"
            if self.settings.get("rename_enabled"):
                ow += f" · имена: {self._affixed_stem('*')}"
            if not fmts:
                self.sec_formats.set_summary("форматы не выбраны ⚠")
            else:
                s = fmts[0] if len(fmts) == 1 else f"{len(fmts)} формата"
                self.sec_formats.set_summary(f"{s} · {ow}")
            n = len(parse_lines(self.settings.get("articles","")))
            self.sec_articles.set_summary(f"{n} артикулов" if n else "не задано")
            inc = parse_lines(self.settings.get("include_folders",""))
            exc = parse_lines(self.settings.get("exclude_folders",""))
            parts = []
            if inc:
                parts.append(f"Включено папок: {len(inc)}")
            if exc:
                parts.append(f"Исключено папок: {len(exc)}")
            dm = {"all":"всё время","day":"за сутки","week":"за неделю",
                  "month":"за месяц","year":"за год","custom":"свой период"}.get(
                      self.settings.get("date_mode","all"), "")
            if self.settings.get("date_mode","all") != "all":
                parts.append(f"Период: {dm}")
            self.sec_filters.set_summary(" · ".join(parts) if parts else "без фильтра")
            self.sec_stats.set_summary("отчёт вкл" if self.settings.get("save_stats") else "выкл")
        except Exception:
            pass
        try:
            self._refresh_exts_summary()
        except Exception:
            pass
        try:
            self._update_name_preview()
        except Exception:
            pass
        try:
            self._refresh_start_state()
        except Exception:
            pass
        try:
            self.page.update()
        except Exception:
            pass

    @staticmethod
    def _resolve_folder(p):
        """Корень папки разрешаем один раз (A6/A14), а не для каждого файла."""
        try:
            return Path(p).resolve()
        except Exception:
            return Path(p)

    def _commit_typed_path(self, e=None):
        if self._scanning:
            return
        raw = (self.folder_path.value or "").strip().strip('"').strip("'")
        if not raw:
            return
        p = Path(raw).expanduser()
        if p.is_dir():
            self.current_folder = self._resolve_folder(p)
            self.settings["last_folder"] = str(self.current_folder)
            save_settings(self.settings)
            self._file_cache = None
            self._start_work(None)
        else:
            self._snack("Такой папки не существует")

    def _set_path_editable(self, v):
        try:
            self.folder_path.read_only = not v
            self.folder_path.update()
        except Exception:
            pass

    def _on_preset_change(self, e):
        name = _ev(e)
        if name == INPUT_PRESET_CUSTOM:
            prev = self._current_preset()
            try:
                self.preset_dd.value = prev
                self.preset_dd.update()
            except Exception:
                pass
            self._open_exts_dialog(None)
            return
        lst = INPUT_PRESETS.get(name)
        if lst:
            # A26: не включаем форматы, для которых нет библиотеки.
            ok_exts, missing = self._exts_available([x.lower() for x in lst])
            if missing:
                self._snack("Пропущены форматы без библиотек: " + ", ".join(missing)
                            + f"  ·  установите через {LAUNCHER_NAME}")
            self._input_exts = set(ok_exts)
            self.settings["input_exts"] = sorted(self._input_exts)
            save_settings(self.settings)
            self._refresh_exts_summary()
            self._file_cache = None
            self._refresh_section_summaries()
            self._schedule_rebuild()

    def _build_exts_chips(self, cbs, ext_list, apply_preset, check_all, clear_all):
        active_exts = {ext for ext,cb in zip(ext_list,cbs) if cb.value}
        cur = INPUT_PRESET_CUSTOM
        for name,lst in INPUT_PRESETS.items():
            if sorted(set(x.lower() for x in lst)) == sorted(active_exts):
                cur = name
                break
        chips = []
        for name in INPUT_PRESETS:
            icon_name = PRESET_ICONS.get(name, "CIRCLE")
            chips.append(self._chip(icon_name, name,
                                     on_click=lambda e,n=name: apply_preset(n),
                                     selected=(name == cur)))
        return chips

    def _open_exts_dialog(self, e):
        ext_list = list(INPUT_EXT_INFO.keys())
        cbs = []
        for ext,label in INPUT_EXT_INFO.items():
            lib = INPUT_EXT_LIB.get(ext)
            unavailable = bool(lib) and not _is_installed(lib[0])
            text = f"{ext}   {label}"
            if unavailable:
                text += f"   — нет библиотеки {lib[1]}"
            cb = _cb(label=text, value=(ext in self._input_exts) and not unavailable,
                     disabled=unavailable)
            cbs.append(cb)

        state = {"chips_row": None}

        def refresh_chips():
            try:
                state["chips_row"].controls.clear()
                for chip in self._build_exts_chips(cbs, ext_list, apply_preset,
                                                     check_all, clear_all):
                    state["chips_row"].controls.append(chip)
                self.page.update()
            except Exception:
                pass

        def apply_preset(name):
            lst = INPUT_PRESETS.get(name) or []
            for ext,cb in zip(ext_list,cbs):
                cb.value = ext in lst
            refresh_chips()

        def check_all(ev):
            for cb in cbs:
                cb.value = True
            refresh_chips()

        def clear_all(ev):
            for cb in cbs:
                cb.value = False
            refresh_chips()

        def save(ev):
            new = {ext for ext,cb in zip(ext_list,cbs) if cb.value}
            if not new:
                self._snack("Не выбрано ни одного расширения")
                return
            ok_exts, missing = self._exts_available(sorted(new))
            if missing:
                self._snack("Пропущены форматы без библиотек: " + ", ".join(missing))
            if not ok_exts:
                self._snack("Не выбрано ни одного доступного расширения")
                return
            self._input_exts = set(ok_exts)
            self.settings["input_exts"] = sorted(self._input_exts)
            save_settings(self.settings)
            self._refresh_exts_summary()
            self._file_cache = None
            self.preset_dd.value = self._current_preset()
            self._close_dlg(dlg)
            self._refresh_section_summaries()
            self._schedule_rebuild()

        chips_row = ft.Row(self._build_exts_chips(cbs, ext_list, apply_preset,
                                                   check_all, clear_all),
                            spacing=GAP, wrap=True, run_spacing=GAP,
                            run_alignment=ft.MainAxisAlignment.START)
        state["chips_row"] = chips_row

        actions_row = ft.Row([
            self._chip("CHECK_BOX", "Включить все", on_click=check_all),
            self._chip("FILTER_ALT_OFF", "Снять всё", on_click=clear_all),
        ], spacing=GAP, wrap=True)

        cbs_wrapped = []
        for cb in cbs:
            cbs_wrapped.append(ft.Container(content=cb, padding=_pad_sym(0, 6), height=30))

        cbs_list = ft.Column(cbs_wrapped, spacing=0, tight=True)
        cbs_holder = ft.Column([
            cbs_list,
            ft.Divider(height=1),
            ft.Container(height=30),
        ], spacing=GAP, tight=True)

        dlg = ft.AlertDialog(
            modal=True,
            content=ft.Container(
                content=ft.Column([
                    ft.Text("Входные форматы файлов", size=14,
                             weight=ft.FontWeight.BOLD),
                    chips_row,
                    actions_row,
                    ft.Divider(height=1),
                    cbs_holder,
                ], spacing=GAP, tight=True), width=560),
            actions=[
                ft.TextButton("Отмена", on_click=lambda e: self._close_dlg(dlg)),
                ft.FilledButton("Сохранить", on_click=save),
            ])
        self._open_dlg(dlg)

    def _on_output_toggle(self, fid, value):
        self.out_vars[fid] = bool(value)
        self.settings[f"fmt_{fid}"] = bool(value)
        save_settings(self.settings)
        self._refresh_section_summaries()
        self._refresh_start_state()

    def _refresh_start_state(self):
        """A7: кнопка СТАРТ активна только когда выбран хотя бы один формат."""
        has_fmt = bool(self._format_names())
        try:
            self.start_btn.disabled = not has_fmt
            self.start_btn.update()
        except Exception:
            pass

    def _on_overwrite_change(self, e):
        v = _ev(e,"")
        self.settings["overwrite_mode"] = "overwrite" if v == "Перезаписывать" else "skip"
        save_settings(self.settings)
        self._refresh_section_summaries()
        self._refresh_status_hint()

    # ---------- ИМЕНА ВЫХОДНЫХ ФАЙЛОВ: ПРЕФИКС / СУФФИКС ----------
    def _affixed_stem(self, stem):
        """Основа имени выходного файла с учётом новой опции.

        Опция ВЫКЛЮЧЕНА (по умолчанию) — имя не меняется, файл сохраняется
        рядом с исходником и может быть перезаписан.
        Опция ВКЛЮЧЕНА — к имени добавляется префикс в начало и суффикс в конец
        (перед расширением): `render.png` → `web_render_ps.png`.
        """
        stem = str(stem)
        if self.settings.get("rename_enabled"):
            stem = (f"{self.settings.get('name_prefix','')}"
                    f"{stem}{self.settings.get('name_suffix','')}")
        return _sanitize_name(stem)

    def _on_rename_toggle(self, value):
        self.settings["rename_enabled"] = bool(value)
        save_settings(self.settings)
        try:
            self._affix_box.visible = bool(value)
            self._affix_box.update()
        except Exception:
            pass
        self._update_name_preview()
        self._refresh_section_summaries()
        self._refresh_status_hint()

    def _on_name_affix_change(self):
        self.settings["name_prefix"] = self.prefix_field.value or ""
        self.settings["name_suffix"] = self.suffix_field.value or ""
        self._schedule_save()                 # A24: не пишем файл на каждый символ
        self._update_name_preview()
        self._refresh_status_hint()

    def _update_name_preview(self):
        """Живой пример под полями префикса/суффикса.

        Пример считается по тому, что реально введено в поля: если префикс
        «web_», а суффикс «_ps», подсказка будет `render.png → web_render_ps.png`.
        Пока поля пустые — показываем образец (`web_render_ps.png`), а не
        бессмысленное `render.png → render.png`.
        """
        try:
            if self.settings.get("rename_enabled"):
                prefix = str(self.settings.get("name_prefix", "") or "")
                suffix = str(self.settings.get("name_suffix", "") or "")
                if not (prefix.strip() or suffix.strip()):
                    self.name_preview.value = (
                        f"Пример: {NAME_SAMPLE_STEM}.png  →  "
                        f"{NAME_PLACEHOLDER_PREFIX}{NAME_SAMPLE_STEM}"
                        f"{NAME_PLACEHOLDER_SUFFIX}.png — впишите префикс и/или суффикс. "
                        "Пока оба поля пустые, имя не меняется.")
                else:
                    new = self._affixed_stem(NAME_SAMPLE_STEM)
                    self.name_preview.value = (f"Пример: {NAME_SAMPLE_STEM}.png  →  {new}.png "
                                               f"(а также {new}.jpg, {new}.webp …)")
            else:
                self.name_preview.value = ("Имена не меняются: результат сохраняется рядом "
                                           "с исходником под своим именем.")
            self.name_preview.update()
        except Exception:
            pass

    def _schedule_save(self):
        """Отложенное сохранение настроек — A24."""
        if self._save_timer is not None:
            try:
                self._save_timer.cancel()
            except Exception:
                pass
        self._save_timer = threading.Timer(0.6, self._save_now)
        self._save_timer.daemon = True
        self._save_timer.start()

    def _save_now(self):
        self._save_timer = None
        save_settings(self.settings)

    def _flush_save(self):
        """Записать настройки немедленно (перед стартом и итогами)."""
        pending = self._save_timer is not None
        if pending:
            try:
                self._save_timer.cancel()
            except Exception:
                pass
            self._save_timer = None
        if pending:
            save_settings(self.settings)

    def _on_articles_change(self, e):
        self.settings["articles"] = self.articles_text.value or ""
        self._schedule_save()
        self._refresh_section_summaries()
        self._schedule_rebuild()

    def _on_match_change(self, e):
        v = _ev(e,"")
        self.settings["match_mode"] = "partial" if v == "Частичное" else "exact"
        save_settings(self.settings)
        self._schedule_rebuild()

    def _on_filters_change(self, e):
        self.settings["include_folders"] = self.include_text.value or ""
        self.settings["exclude_folders"] = self.exclude_text.value or ""
        self.settings["date_from"] = self.date_from_field.value or ""
        self.settings["date_to"] = self.date_to_field.value or ""
        self._schedule_save()                 # A24
        self._refresh_section_summaries()
        self._schedule_rebuild()

    def _on_date_mode_change(self, e):
        v = _ev(e,"Все")
        mp = {"Все":"all","За сутки":"day","За неделю":"week",
              "За месяц":"month","За год":"year","Свой период":"custom"}
        self.settings["date_mode"] = mp.get(v,"all")
        save_settings(self.settings)
        self._refresh_section_summaries()
        self._schedule_rebuild()

    def _on_date_kind_change(self, e):
        v = _ev(e,"")
        self.settings["date_kind"] = "modified" if v == "Изменения файла" else "created"
        save_settings(self.settings)
        self._schedule_rebuild()

    def _on_save_stats(self, value):
        self.settings["save_stats"] = bool(value)
        save_settings(self.settings)
        self._refresh_section_summaries()

    def _on_report_dir_change(self, e):
        """Живое обновление подсказки; проверка пути — при уходе из поля (A25/A16)."""
        self.settings["report_dir"] = (self.report_dir_field.value or "").strip()
        self._schedule_save()
        self._update_report_hint()

    def _update_report_hint(self):
        """Обновить И перерисовать подсказку (A25: раньше не было update())."""
        try:
            self.report_hint.value = self._report_hint_text()
            self.report_hint.color = C_ON_VAR
            self.report_hint.update()
        except Exception:
            pass

    def _commit_report_dir(self, e=None):
        """Проверить и создать папку отчётов при вводе (A16).

        Раньше проверялась только папка с исходниками: можно было вписать
        несуществующий путь, и это выяснялось при завершении обработки.
        """
        raw = (self.report_dir_field.value or "").strip().strip('"').strip("'")
        if not raw:
            self.settings["report_dir"] = ""
            save_settings(self.settings)
            self._update_report_hint()
            return
        try:
            p = Path(raw).expanduser()
            p.mkdir(parents=True, exist_ok=True)
            if not p.is_dir():
                raise OSError("это не папка")
        except Exception as ex:
            _log_text(f"папка отчётов недоступна: {raw} — {ex}", "WARN")
            self._snack("Папка для отчётов недоступна — вернул значение по умолчанию.")
            self.report_dir_field.value = ""
            self.settings["report_dir"] = ""
            save_settings(self.settings)
            try:
                self.report_dir_field.update()
            except Exception:
                pass
            self._update_report_hint()
            return
        self.settings["report_dir"] = str(p)
        save_settings(self.settings)
        self._update_report_hint()

    def _on_preview_bg_change(self, e):
        self.settings["dark_preview"] = bool(self.dark_switch.value)
        save_settings(self.settings)
        self._apply_preview_bg()

    def _apply_preview_bg(self):
        """Фон превью и цвет подсказки берутся из палитры темы (A28, A31).

        Чёрного фона здесь нет ни в одной теме: на абсолютно чёрном не видно
        теней на картинке. В светлой теме — светло-серый, в тёмной — тёмно-серый,
        а переключатель «Светлый / Тёмный» выбирает более светлый или более
        тёмный оттенок В ПРЕДЕЛАХ текущей темы.
        """
        pal = self._palette()
        if self.settings.get("dark_preview"):
            self.preview_bg = pal.get("preview_dark_bg") or "#262a30"
        else:
            self.preview_bg = pal.get("preview_bg") or "#f0f2f4"
        hint = pal.get("preview_hint") or C_ON_VAR
        try:
            self.preview_hint.color = hint
            self.preview_hint.update()
        except Exception:
            pass
        try:
            self.preview_container.bgcolor = self.preview_bg
            self.preview_container.update()
        except Exception:
            pass

    async def _choose_folder(self, e):
        try:
            path = await self.picker.get_directory_path(dialog_title="Выберите папку")
        except Exception as ex:
            self._snack(f"Диалог: {ex}")
            return
        if not path:
            return
        self.current_folder = self._resolve_folder(path)
        self.folder_path.value = str(self.current_folder)
        self.settings["last_folder"] = str(self.current_folder)
        save_settings(self.settings)
        self._file_cache = None
        self._file_meta = {}
        self.processed = set()
        self.finished = False
        try:
            self.folder_path.update()
        except Exception:
            pass
        self._start_work(None)

    def _rescan(self, e):
        if not self.current_folder or not self.current_folder.is_dir():
            self._snack("Сначала выберите папку.")
            return
        self._file_cache = None
        self._file_meta = {}
        self.processed = set()
        self.finished = False
        self._start_work(None)

    def _cancel_scan(self, e):
        self._scan_should_stop = True
        self._snack("Останавливаю сканирование…")

    def _set_scanning(self, v):
        self._scanning = v
        try:
            self.btn_cancel_scan.disabled = not v
            self.btn_rescan.disabled = v
            self.btn_cancel_scan.update()
            self.btn_rescan.update()
        except Exception:
            pass
        self._set_path_editable(not v)

    def _get_psd_list(self, folder, force=False):
        if self._file_cache is not None and not force:
            return self._file_cache
        exts = set(self._input_exts)
        if not exts:
            self._snack("Не выбрано ни одного входного формата.")
            self._file_cache = []
            return []
        self._scan_should_stop = False
        self._set_scanning(True)
        try:
            paths, meta = scan_files(folder, exts,
                                      progress_cb=lambda n,c: self._set_status(f"Сканирую… папок: {n}, файлов: {c}"),
                                      cancel_check=lambda: self._scan_should_stop)
        finally:
            self._set_scanning(False)
        if self._scan_should_stop:
            self._set_status("Сканирование прервано.")
            self._file_cache = None
            self._file_meta = {}
            return None
        # A14: дедупликация по (st_dev, st_ino) из уже полученного stat вместо
        # Path.resolve() на каждый файл. На сетевой папке resolve() — отдельный
        # системный вызов на файл, а для путей длиннее MAX_PATH он падает.
        seen, unique, um = set(), [], {}
        for p in paths:
            m = meta.get(p) or {"mtime":0.0,"ctime":0.0,"dev":0,"ino":0}
            key = (m.get("dev",0), m.get("ino",0))
            if key == (0,0):
                key = ("path", os.path.normcase(str(p)))
            if key in seen:
                continue
            seen.add(key)
            unique.append(p)
            um[p] = m
        unique.sort()
        self._file_cache = unique
        self._file_meta = um
        return unique

    def _matches_article(self, path, articles, mode):
        """Сравнение артикула с именем файла (A5: casefold вместо lower)."""
        if not articles:
            return True
        s = path.stem.casefold()
        if mode == "exact":
            return any(s == a.casefold() for a in articles)
        return any(a.casefold() in s for a in articles)

    def _matches_folders(self, path, root):
        """Фильтр по папкам: маска по относительному пути целиком и по частям (A6).

        Раньше `fnmatch` применялся только к отдельным компонентам пути, поэтому
        маска `Render/PSD*` не срабатывала никогда. При `ValueError` (файл вне
        корня: junction, симлинк, другой диск) фильтр молча отключался — теперь
        такой файл считается неподходящим, если фильтры вообще заданы.
        """
        inc_raw = parse_lines(self.settings.get("include_folders",""))
        exc_raw = parse_lines(self.settings.get("exclude_folders",""))
        if not inc_raw and not exc_raw:
            return True
        try:
            rel = path.relative_to(root)
        except ValueError:
            try:
                rel = Path(os.path.relpath(str(path), str(root)))
            except Exception:
                _log_text(f"фильтр папок: путь вне корня — {path}", "WARN")
                return False
        parts = [p.lower() for p in rel.parts[:-1]]
        rel_posix = rel.as_posix().lower()
        inc = [_wildcard(p) for p in inc_raw]
        exc = [_wildcard(p) for p in exc_raw]

        def hit(pat):
            if fnmatch.fnmatch(rel_posix, pat):
                return True
            return any(fnmatch.fnmatch(part, pat) for part in parts)

        for pat in exc:
            if hit(pat):
                return False
        if not inc:
            return True
        for pat in inc:
            if hit(pat):
                return True
        return False

    def _matches_date(self, path):
        mode = self.settings.get("date_mode","all")
        if mode == "all":
            return True
        meta = self._file_meta.get(path)
        if meta is None:
            try:
                st = path.stat()
                meta = {"mtime":st.st_mtime,"ctime":st.st_ctime}
                self._file_meta[path] = meta
            except OSError:
                return True
        kind = self.settings.get("date_kind","modified")
        ts = meta.get("ctime" if kind == "created" else "mtime",0.0)
        now = datetime.datetime.now().timestamp()
        if mode == "day":
            return ts >= now - 24*3600
        if mode == "week":
            return ts >= now - 7*24*3600
        if mode == "month":
            return ts >= now - 30*24*3600
        if mode == "year":
            return ts >= now - 365*24*3600
        if mode == "custom":
            s = 0.0
            e = float("inf")
            tf = (self.date_from_field.value or "").strip()
            tt = (self.date_to_field.value or "").strip()
            if tf:
                try:
                    s = datetime.datetime.strptime(tf,"%d.%m.%Y").timestamp()
                except Exception:
                    pass
            if tt:
                try:
                    e = (datetime.datetime.strptime(tt,"%d.%m.%Y")+
                          datetime.timedelta(days=1)).timestamp()
                except Exception:
                    pass
            return s <= ts < e
        return True

    def _apply_filter_now(self, e=None):
        self.settings["articles"] = self.articles_text.value or ""
        save_settings(self.settings)
        self._file_cache = None
        self.processed = set()
        self.finished = False
        self._start_work(None)

    def _clear_search(self, e=None):
        self.articles_text.value = ""
        self.settings["articles"] = ""
        save_settings(self.settings)
        self._refresh_section_summaries()
        try:
            self.articles_text.update()
        except Exception:
            pass
        self._schedule_rebuild()

    def _clear_folder_filter(self, e=None):
        self.include_text.value = ""
        self.exclude_text.value = ""
        self.settings["include_folders"] = ""
        self.settings["exclude_folders"] = ""
        save_settings(self.settings)
        self._refresh_section_summaries()
        self._schedule_rebuild()

    def _schedule_rebuild(self):
        if self._debounce_timer is not None:
            try:
                self._debounce_timer.cancel()
            except Exception:
                pass
        self._debounce_timer = threading.Timer(0.7, self._rebuild_now)
        self._debounce_timer.daemon = True
        self._debounce_timer.start()

    def _rebuild_now(self):
        try:
            self._debounce_timer = None
            if self._scanning:
                return
            if not self.current_folder:
                return
            if self._file_cache is None:
                def job():
                    all_files = self._get_psd_list(self.current_folder, force=False)
                    if all_files is None:
                        return
                    self._apply_filters_live()
                _run_thread(self.page, job)
            else:
                _run_thread(self.page, self._apply_filters_live)
        except Exception:
            pass

    def _apply_filters_live(self):
        """Пересобрать список по фильтрам (в фоне) и обновить UI (A20).

        Раньше метод менял контролы прямо из фонового потока, а ошибку писал
        через `print` — под pythonw.exe он уходил в пустоту (A19).
        """
        try:
            folder = self.current_folder
            all_files = self._file_cache or []
            found = len(all_files)
            af = [p for p in all_files if self._matches_folders(p, folder)]
            n_folder = len(af)
            ad = [p for p in af if self._matches_date(p)]
            n_date = len(ad)
            arts = parse_lines(self.settings.get("articles",""))
            mode = self.settings.get("match_mode","partial")
            files = [p for p in ad if self._matches_article(p, arts, mode)]
            if not self.finished:
                files = [p for p in files if p not in self.processed]
        except Exception as ex:
            _log_exc(type(ex), ex, ex.__traceback__)
            return

        def apply():
            self.all_found_count = found
            self.all_after_folder_filter = n_folder
            self.all_after_date_filter = n_date
            self.files = files
            self.idx = 0

            if self.finished:
                if files:
                    self._set_status(
                        f"Найдено {len(files)} из {found} файлов. Нажмите СТАРТ (F5).")
                    self._load_current()
                else:
                    self._set_status(
                        f"Найдено {found} файлов, под фильтр ничего не подошло.")
                    self._clear_preview("Под фильтр ничего не подошло")
                    self.counter_top.value = ""
                try:
                    self.page.update()
                except Exception:
                    pass
                return

            if not files:
                self._clear_preview("Все файлы отфильтрованы. "
                                    "Нажмите «Стоп» (Esc) для завершения.")
                self.counter_top.value = "0 / 0"
                try:
                    self.btn_no.disabled = True
                    self.btn_yes.disabled = True
                    self.btn_all.disabled = True
                    self.btn_stop.disabled = False
                except Exception:
                    pass
                try:
                    self.page.update()
                except Exception:
                    pass
                return
            self._load_current()
        self._ui(apply)

    def _clear_preview(self, hint_text):
        """Сбросить превью и показать подсказку (UI-поток)."""
        self.full_image = None
        self.full_image_path = None
        self.preview_img.visible = False
        try:
            self.preview_img.src = ""
        except Exception:
            pass
        self.preview_hint_box.visible = True
        self.preview_hint.value = hint_text
        self.name_text.value = ""

    def _scan_folders_dialog(self, e):
        folder = self.current_folder
        if not folder or not folder.is_dir():
            self._snack("Сначала выберите папку.")
            return

        def job():
            all_files = self._get_psd_list(folder)
            if not all_files:
                self._snack("Файлов не найдено.")
                return
            names = set()
            for p in all_files:
                try:
                    rel = p.relative_to(folder)
                except ValueError:
                    continue
                for part in rel.parts[:-1]:
                    names.add(part)
            names = sorted(names, key=str.lower)
            if not names:
                self._snack("Подпапок не найдено.")
                return
            inc_cur = {x.lower() for x in parse_lines(self.settings.get("include_folders",""))}
            exc_cur = {x.lower() for x in parse_lines(self.settings.get("exclude_folders",""))}
            vi, ve = {}, {}
            rows = []
            for name in names:
                a = _cb(value=name.lower() in inc_cur)
                b = _cb(value=name.lower() in exc_cur)
                vi[name], ve[name] = a, b
                rows.append(ft.Container(
                    content=ft.Row([
                        ft.Container(content=a, width=60, alignment=CENTER),
                        ft.Container(content=b, width=70, alignment=CENTER),
                        ft.Text(name, size=TXT_SIZE, expand=True,
                                 overflow=ft.TextOverflow.ELLIPSIS),
                    ], spacing=GAP, vertical_alignment=ft.CrossAxisAlignment.CENTER),
                    padding=_pad_sym(PAD, 4),
                    border_radius=6,
                    bgcolor=C_SURF_HIGHEST,
                ))

            def ok(ev):
                inc = [n for n in names if vi[n].value]
                exc = [n for n in names if ve[n].value]
                both = set(inc) & set(exc)
                if both:
                    self._snack("Одна папка и в «Искать», и в «Пропуск»: " + ", ".join(sorted(both)))
                    return
                self.include_text.value = "\n".join(inc)
                self.exclude_text.value = "\n".join(exc)
                self.settings["include_folders"] = self.include_text.value
                self.settings["exclude_folders"] = self.exclude_text.value
                save_settings(self.settings)
                self._close_dlg(dlg)
                self._refresh_section_summaries()
                try:
                    self.include_text.update()
                    self.exclude_text.update()
                except Exception:
                    pass
                self._schedule_rebuild()

            def check_all_incl(ev):
                for cb in vi.values():
                    cb.value = True
                self.page.update()

            def check_all_excl(ev):
                for cb in ve.values():
                    cb.value = True
                self.page.update()

            def clear_all(ev):
                for cb in vi.values():
                    cb.value = False
                for cb in ve.values():
                    cb.value = False
                self.page.update()

            btn_left_col = ft.Column([
                ft.OutlinedButton("Искать все", on_click=check_all_incl,
                                   height=ROW_H, expand=True,
                                   style=_btn_style()),
                ft.OutlinedButton("Отмена", on_click=lambda ev: self._close_dlg(dlg),
                                   height=ROW_H, expand=True,
                                   style=_btn_style()),
            ], spacing=GAP, expand=True, horizontal_alignment=ft.CrossAxisAlignment.STRETCH)
            btn_right_col = ft.Column([
                ft.OutlinedButton("Пропускать все", on_click=check_all_excl,
                                   height=ROW_H, expand=True,
                                   style=_btn_style()),
                ft.FilledButton("ОК", on_click=ok,
                                 height=ROW_H, expand=True,
                                 style=_btn_style()),
            ], spacing=GAP, expand=True, horizontal_alignment=ft.CrossAxisAlignment.STRETCH)

            buttons_row = ft.Row([btn_left_col, btn_right_col], spacing=GAP)

            clear_row = ft.Row([
                ft.OutlinedButton("Снять все отметки", on_click=clear_all,
                                   height=ROW_H, style=_btn_style()),
                ft.Container(expand=True),
                ft.Text(f"Всего папок: {len(names)}", size=HINT_SIZE, color=C_ON_VAR, italic=True),
            ], spacing=GAP, vertical_alignment=ft.CrossAxisAlignment.CENTER)

            list_box = ft.Container(
                content=ft.Column(rows, spacing=4, tight=True, scroll=ft.ScrollMode.AUTO),
                height=340, padding=6, border_radius=8,
                bgcolor=C_SURF_HIGH,
                border=_border_all(1, C_OUT_VAR),
            )

            header_row = ft.Row([
                ft.Container(content=ft.Text("Искать", size=LBL_SIZE, weight=ft.FontWeight.BOLD),
                              width=60, alignment=CENTER),
                ft.Container(content=ft.Text("Пропуск", size=LBL_SIZE, weight=ft.FontWeight.BOLD),
                              width=70, alignment=CENTER),
                ft.Text("Папка", size=LBL_SIZE, weight=ft.FontWeight.BOLD, expand=True),
            ], spacing=GAP)

            body_col = ft.Column([
                ft.Text("Отметьте «Искать» для нужных папок и «Пропуск» — для ненужных.",
                        size=HINT_SIZE, color=C_ON_VAR, italic=True),
                ft.Divider(height=1),
                header_row,
                list_box,
                clear_row,
                ft.Divider(height=1),
                buttons_row,
            ], spacing=GAP, tight=True)

            dlg = ft.AlertDialog(
                modal=True,
                title=ft.Text("Какие папки искать, а какие — пропускать", size=14,
                               weight=ft.FontWeight.BOLD),
                content=ft.Container(content=body_col, width=600),
            )
            self._open_dlg(dlg)
        _run_thread(self.page, job)

    async def _load_articles_from_file(self, e):
        try:
            files = await self.picker.pick_files(
                dialog_title="Файл со списком артикулов",
                allowed_extensions=["txt","csv","list","xlsx","xlsm","docx"],
                allow_multiple=False)
        except Exception as ex:
            self._snack(f"Диалог: {ex}")
            return
        if not files:
            return
        path = Path(files[0].path)

        def job():
            ext = path.suffix.lower()
            if ext in (".xlsx",".xlsm"):
                # Выбор столбца — отдельный неблокирующий диалог (A4).
                self._load_from_xlsx(path)
                return
            try:
                if ext == ".docx":
                    lines = self._clean_lines(read_docx(path))
                else:
                    lines = self._clean_lines(self._read_text_file(path))
            except Exception as ex:
                self._snack(f"Ошибка: {ex}")
                return
            if not lines:
                self._snack("Не найдено артикулов.")
                return
            self._apply_loaded_articles(lines, path.name)
        _run_thread(self.page, job)

    @staticmethod
    def _read_text_file(p):
        """Прочитать текстовый список, определяя кодировку (A13).

        `latin-1` удалён: он не бросает UnicodeDecodeError НИКОГДА, поэтому
        проверка была бессмысленной, а utf-16/koi8-r молча превращались в
        мусорные артикулы. Добавлено распознавание BOM и проверка на
        управляющие символы после cp1251.
        """
        raw = p.read_bytes()
        if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
            try:
                return raw.decode("utf-16")
            except UnicodeDecodeError:
                pass
        for enc in ("utf-8-sig","utf-8","cp1251"):
            try:
                text = raw.decode(enc)
            except UnicodeDecodeError:
                continue
            if enc == "cp1251" and _has_control_chars(text):
                continue
            return text
        raise ValueError("Кодировка не распознана — сохраните список "
                         "в UTF-8 или CP1251")

    @staticmethod
    def _clean_lines(raw):
        if isinstance(raw,str):
            raw = raw.splitlines()
        return [str(x).strip().lstrip("\ufeff") for x in raw if str(x).strip()]

    def _load_from_xlsx(self, path):
        """Прочитать столбец XLSX; выбор столбца — неблокирующий диалог (A4)."""
        try:
            order, data = read_xlsx(path)
        except RuntimeError as e:
            self._snack(str(e))
            return
        if not order:
            self._snack("В файле нет данных.")
            return
        if len(order) == 1:
            self._apply_loaded_articles(data[order[0]], path.name)
            return

        def apply(chosen):
            if not chosen:
                return
            self.settings["last_xlsx_column"] = chosen
            save_settings(self.settings)
            lines = data.get(chosen, [])
            if not lines:
                self._snack("Столбец пуст.")
                return
            self._apply_loaded_articles(lines, f"{path.name} ({chosen})")
        self._ask_xlsx_column_dialog(order, data, apply)

    def _ask_xlsx_column_dialog(self, order, data, on_done):
        """Выбор столбца — без `Event.wait(timeout=120)` (A4).

        Раньше обработчик висел в UI-потоке Flet до 120 секунд: диалог
        отрисовывался, но кнопки в нём не нажимались. Теперь результат
        передаётся в функцию-продолжение `on_done`.
        """
        default = self.settings.get("last_xlsx_column","")
        rows = []
        for col in order:
            vals = data[col]
            prev = ", ".join(vals[:5])
            if len(vals) > 5:
                prev += f", … (+{len(vals)-5})"
            rd = ft.Radio(value=col, label="")
            rows.append(ft.Row([
                ft.Container(content=rd, width=30),
                ft.Text(f"Столбец {col} ({len(vals)}):", size=LBL_SIZE, weight=ft.FontWeight.BOLD),
                ft.Text(prev, size=HINT_SIZE, color=C_ON_VAR, expand=True),
            ], spacing=GAP))
        rg = ft.RadioGroup(content=ft.Column(rows, spacing=4,
                                              scroll=ft.ScrollMode.AUTO, height=400),
                            value=default if default in order else order[0])

        def finish(chosen):
            try:
                on_done(chosen)
            except Exception as ex:
                _log_exc(type(ex), ex, ex.__traceback__)

        def ok(ev):
            self._close_dlg(dlg)
            finish(rg.value)

        def cancel(ev):
            self._close_dlg(dlg)
            finish(None)

        dlg = ft.AlertDialog(
            modal=True,
            title=ft.Text("Выбор столбца"),
            content=ft.Container(content=ft.Column([
                ft.Text("Первые 5 непустых значений каждого столбца.", size=HINT_SIZE),
                rg,
            ], spacing=GAP, tight=True), width=620),
            actions=[ft.TextButton("Отмена", on_click=cancel),
                     ft.FilledButton("Загрузить", on_click=ok)])
        self._open_dlg(dlg)

    def _apply_loaded_articles(self, lines, source):
        self.articles_text.value = "\n".join(lines)
        self.settings["articles"] = self.articles_text.value
        save_settings(self.settings)
        self._snack(f"Загружено {len(lines)} из {source}")
        self._refresh_section_summaries()
        try:
            self.articles_text.update()
        except Exception:
            pass
        self._schedule_rebuild()

    def _load_articles_from_gsheet(self, e):
        url_tf = _tf(value=self.settings.get("gsheet_url",""), hint_text="Ссылка")
        method_dd = _dd(value="Публичная таблица" if self.settings.get("gsheet_method","public") == "public" else "Service Account",
                         options=[ft.dropdown.Option("Публичная таблица"),
                                  ft.dropdown.Option("Service Account")])
        creds_tf = _tf(value=self.settings.get("gsheet_creds",""), hint_text="JSON-ключ")

        def do(ev):
            url = url_tf.value.strip()
            if not url:
                self._snack("Вставьте ссылку.")
                return
            method = "public" if method_dd.value == "Публичная таблица" else "private"
            self.settings["gsheet_url"] = url
            self.settings["gsheet_method"] = method
            self.settings["gsheet_creds"] = creds_tf.value.strip()
            save_settings(self.settings)
            self._close_dlg(dlg)

            def job():
                try:
                    if method == "public":
                        order,data = read_gsheet_public(url)
                    else:
                        order,data = read_gsheet_private(url, creds_tf.value.strip())
                except Exception as ex:
                    self._snack(f"Ошибка: {ex}")
                    return
                if not order:
                    self._snack("Нет данных.")
                    return
                def apply(chosen=None):
                    if not chosen:
                        return
                    self.settings["gsheet_column"] = chosen
                    save_settings(self.settings)
                    lines = data.get(chosen, [])
                    if not lines:
                        self._snack("Столбец пуст.")
                        return
                    self._apply_loaded_articles(lines, f"Sheets ({chosen})")

                if len(order) == 1:
                    apply(order[0])
                else:
                    # A4: диалог выбора столбца не блокирует UI-поток.
                    self._ask_xlsx_column_dialog(order, data, apply)
            _run_thread(self.page, job)

        dlg = ft.AlertDialog(
            modal=True,
            title=ft.Text("Загрузить из Google Sheets"),
            content=ft.Container(content=ft.Column([
                self._field("Ссылка:", url_tf),
                self._spacer(),
                self._field("Метод доступа:", method_dd),
                self._spacer(),
                self._field("JSON-ключ (для Service Account):", creds_tf,
                            hint="Для публичной таблицы не нужно"),
            ], spacing=GAP_FIELD, tight=True), width=560),
            actions=[ft.TextButton("Отмена", on_click=lambda e: self._close_dlg(dlg)),
                     ft.FilledButton("Загрузить", on_click=do)])
        self._open_dlg(dlg)

    def _choose_report_dir(self, e):
        async def job():
            try:
                path = await self.picker.get_directory_path(dialog_title="Папка отчётов")
            except Exception as ex:
                self._snack(f"Диалог: {ex}")
                return
            if not path:
                return
            self.report_dir_field.value = path
            self.settings["report_dir"] = path
            save_settings(self.settings)
            self.report_hint.value = self._report_hint_text()
            try:
                self.report_dir_field.update()
                self.report_hint.update()
            except Exception:
                pass
        try:
            self.page.run_task(job)
        except Exception:
            _run_thread(self.page, lambda: None)

    def _reset_report_dir(self, e):
        self.report_dir_field.value = ""
        self.settings["report_dir"] = ""
        save_settings(self.settings)
        self.report_hint.value = self._report_hint_text()
        try:
            self.report_dir_field.update()
            self.report_hint.update()
        except Exception:
            pass

    def _report_dir(self):
        """Папка отчётов: выбранная пользователем или %LOCALAPPDATA% (A15)."""
        c = self.settings.get("report_dir","").strip()
        if c:
            try:
                return Path(c).expanduser()
            except Exception:
                pass
        return default_report_dir()

    def _write_stats_file(self):
        """Записать TXT-отчёт. Ошибки не гасятся — их показывает `_finish` (A8/A15)."""
        now = datetime.datetime.now()
        d = self._report_dir()
        try:
            d.mkdir(parents=True, exist_ok=True)
            if not d.is_dir():
                raise OSError("это не папка")
        except Exception as ex:
            raise RuntimeError(f"{d} — {ex}. Выберите другую папку отчётов.")
        out = d / f"_pixforge_stats_{now:%Y-%m-%d_%H-%M-%S}.txt"
        names_info = (f"  Имена файлов: префикс «{self.settings.get('name_prefix','')}», "
                      f"суффикс «{self.settings.get('name_suffix','')}»"
                      if self.settings.get("rename_enabled")
                      else "  Имена файлов: не меняются (перезапись исходника возможна)")
        L = ["="*70,f"{APP_NAME} — отчёт","="*70,
             f"Версия: {APP_VERSION}",
             f"Дата и время: {now:%Y-%m-%d %H:%M:%S}",
             f"Папка обработки: {self.current_folder}",
             f"Папка отчёта: {d}","",
             "Настройки:",
             f"  Входные: {', '.join(sorted(self._input_exts))}",
             f"  Выходные: {', '.join(l for fid,l,_ in OUTPUT_FORMATS if self.out_vars.get(fid)) or '(нет)'}",
             f"  Режим: {'перезапись' if self.settings.get('overwrite_mode') == 'overwrite' else 'пропуск'}",
             names_info,
             f"  Совпадение: {'полное' if self.settings.get('match_mode') == 'exact' else 'частичное'}",
             f"  Артикулов: {len(parse_lines(self.settings.get('articles','')))}",
             f"  Включ. папки: {', '.join(parse_lines(self.settings.get('include_folders',''))) or '(все)'}",
             f"  Исключ. папки: {', '.join(parse_lines(self.settings.get('exclude_folders',''))) or '(нет)'}",
             f"  Фильтр по дате: {self.settings.get('date_mode')}",
             "", "Итоги:",
             f"  Всего файлов: {self.all_found_count}",
             f"  После папок: {self.all_after_folder_filter}",
             f"  После даты: {self.all_after_date_filter}",
             f"  Подошло: {len(self.files)}",
             f"  Сконвертировано: {self.converted}",
             f"  Пропущено: {self.skipped}",
             f"  Ошибок: {self.errors}",
             "", "="*70, "Детали:", "="*70]
        for e in self.log_entries:
            p = e["path"]
            try:
                rel = p.relative_to(self.current_folder)
            except Exception:
                rel = p
            a = e["action"]
            if a == "converted":
                w = ", ".join(e.get("written",[])) or "—"
                L.append(f"[OK]    {rel}   →   {w}")
            elif a == "partial":
                # A9: часть файлов записалась, часть — нет.
                w = ", ".join(e.get("written",[])) or "—"
                er = "; ".join(e.get("errors",[])) or "—"
                L.append(f"[PART]  {rel}   →   записано: {w}; ошибки: {er}")
            elif a == "skipped_existing":
                L.append(f"[SKIP]  {rel}   уже есть")
            elif a == "skipped_manual":
                L.append(f"[SKIP]  {rel}   вручную")
            elif a == "error":
                L.append(f"[ERR]   {rel}   {e.get('error','')}")
        try:
            out.write_text("\n".join(L),encoding="utf-8")
        except Exception as ex:
            raise RuntimeError(f"{out} — {ex}. Выберите другую папку отчётов.")
        return out

    def _set_status(self, text):
        """Статус можно менять из любого потока — обновление идёт в UI-цикле (A20).

        Раньше `_set_status` вызывался из `scan_files` и других фоновых задач
        и менял контрол напрямую.
        """
        def apply():
            try:
                self.status_text.value = text
                self.status_text.update()
            except Exception:
                pass
        self._ui(apply)

    def _refresh_status_hint(self):
        if self.finished or self.idx >= len(self.files):
            return
        path = self.files[self.idx]
        fmts = self._format_names()
        hint = "Форматы: " + (", ".join(fmts) if fmts else "не выбраны ⚠")
        ex = self._existing_outputs(path)
        if ex:
            if self.settings.get("overwrite_mode") == "skip":
                hint += f"  ·  пропустится: {', '.join(ex)}"
            else:
                hint += f"  ·  перезапишется: {', '.join(ex)}"
        else:
            hint += "  ·  Y / → сохранить, N / ← пропустить"
        if self.settings.get("rename_enabled"):
            hint += f"  ·  имена: {self._affixed_stem('*')}"
        self._set_status(hint)

    def _start_work(self, e=None):
        # A3: пока идёт «Да для всех», повторный старт не нужен.
        if self.batch_mode:
            return
        if not self.current_folder or not self.current_folder.is_dir():
            self._snack("Сначала выберите папку.")
            return
        # A7: без выбранных форматов вывода запуск бессмысленен — каждый файл
        # падал с «Не выбран формат вывода», и это попадало в отчёт как ошибка.
        if not self._format_names():
            self._snack("Не выбран ни один формат вывода.")
            self._refresh_start_state()
            return
        miss = []
        for fid,(imp,pip) in OUTPUT_REQUIRED_LIB.items():
            if self.out_vars.get(fid) and not _is_installed(imp):
                lbl = next((l for f,l,_ in OUTPUT_FORMATS if f == fid),fid)
                miss.append((lbl,pip))
        if miss:
            self._snack("Не хватает: " + ", ".join(m[0] for m in miss) +
                        "  ·  нужен пакет: " + ", ".join(m[1] for m in miss) +
                        f"  ·  запустите {LAUNCHER_NAME}")
            return
        self._flush_save()
        self.finished = False
        self.processed = set()
        self._set_status("Сканирую и применяю фильтры…")

        def job():
            folder = self.current_folder
            all_files = self._get_psd_list(folder, force=True)
            if all_files is None:
                return
            af = [p for p in all_files if self._matches_folders(p,folder)]
            ad = [p for p in af if self._matches_date(p)]
            arts = parse_lines(self.settings.get("articles",""))
            mode = self.settings.get("match_mode","partial")
            files = [p for p in ad if self._matches_article(p,arts,mode)]
            self._ui(lambda: self._apply_scan_result(len(all_files), len(af),
                                                     len(ad), files))
        _run_thread(self.page, job)

    def _apply_scan_result(self, found, after_folder, after_date, files):
        """Применить результат сканирования — только в UI-потоке (A20)."""
        self.all_found_count = found
        self.all_after_folder_filter = after_folder
        self.all_after_date_filter = after_date
        self.files = files
        self.idx = 0
        self.converted = 0
        self.skipped = 0
        self.errors = 0
        self.log_entries = []
        self.full_image = None
        self.full_image_path = None
        if not files:
            self._set_status(f"Найдено {found}, но по фильтрам ничего не подошло.")
            self.finished = True
            return
        self.start_box.visible = False
        self._set_actions(True)
        try:
            self.start_box.update()
        except Exception:
            pass
        # A29: явно сообщаем, что это новый прогон и счётчики обнулены.
        self._set_status(f"Новый прогон · подошло {len(files)} из {found}  ·  "
                         f"Y — сохранить, N — пропустить, A — все")
        self._load_current()

    def _set_actions(self, v):
        for b in (self.btn_yes,self.btn_no,self.btn_all,self.btn_stop):
            b.disabled = not v
        try:
            self.page.update()
        except Exception:
            pass

    def _update_counter(self):
        total = len(self.files)
        done = len(self.processed)
        if total:
            base = f"{self.idx+1} / {total}"
            if done:
                base += f"  ·  обработано: {done}"
        else:
            base = "0 / 0"
        self.counter_top.value = base
        try:
            self.counter_top.update()
        except Exception:
            pass

    def _load_current(self):
        """Показать текущий файл: сброс превью здесь, чтение — в фоне."""
        self.full_image = None
        self.full_image_path = None
        self.preview_img.visible = False
        try:
            self.preview_img.src = ""
        except Exception:
            pass
        if self.idx >= len(self.files):
            self._show_finished_state()
            return
        path = self.files[self.idx]
        self._update_counter()
        try:
            rel = path.relative_to(self.current_folder)
        except Exception:
            rel = path
        self.name_text.value = f"{path.name}  —  {rel.parent}"
        if not self.finished:
            self._set_status("Загрузка превью…")
        try:
            self.page.update()
        except Exception:
            pass
        self._update_name_preview()
        self._load_preview_async(path)

    def _show_finished_state(self):
        """Все файлы пройдены: погасить превью и показать итоги (A10).

        Раньше программа просила нажать Esc — пользователь думал, что процесс
        завис. Теперь итоговый диалог открывается сам.
        """
        self.preview_img.visible = False
        self.preview_hint_box.visible = True
        self.preview_hint.value = "Обработка завершена."
        self.name_text.value = ""
        self.counter_top.value = (f"{self.idx} / {self.idx}" if self.idx else "0 / 0")
        try:
            self.btn_no.disabled = True
            self.btn_yes.disabled = True
            self.btn_all.disabled = True
            self.btn_stop.disabled = False
        except Exception:
            pass
        try:
            self.page.update()
        except Exception:
            pass
        if not self.finished and self.files:
            self._finish(None, force=True)

    def _load_preview_async(self, path):
        """Прочитать изображение в фоне и показать его, если файл всё ещё текущий.

        A2: поток захватывает путь и перед записью результата сверяет его с
        текущим — иначе после быстрых Y/→ под именем следующего файла могло
        сохраниться изображение предыдущего.
        """
        def job():
            try:
                img = load_image_any(path)
            except Exception as ex:
                def show_err(ex=ex):
                    if self.idx >= len(self.files) or self.files[self.idx] != path:
                        return
                    self.preview_hint_box.visible = True
                    self.preview_hint.value = f"⚠ Не удалось открыть файл:\n{ex}"
                    if not self.finished:
                        self._set_status("Ошибка чтения. N / ← — пропустить.")
                    try:
                        self.page.update()
                    except Exception:
                        pass
                self._ui(show_err)
                return
            data_uri = None
            try:
                data_uri = pil_to_data_uri(img)
            except Exception as ex:
                _log_exc(type(ex), ex, ex.__traceback__)

            def apply():
                if self.idx >= len(self.files) or self.files[self.idx] != path:
                    return                  # пока читали, переключились на другой файл
                self.full_image = img
                self.full_image_path = path
                if data_uri:
                    self.preview_img.src = data_uri
                    self.preview_img.visible = True
                    self.preview_hint_box.visible = False
                if not self.finished:
                    self._refresh_status_hint()
                try:
                    self.page.update()
                except Exception:
                    pass
            self._ui(apply)
        _run_thread(self.page, job)

    def _format_names(self):
        return [l for fid,l,_ in OUTPUT_FORMATS if self.out_vars.get(fid)]

    def _target_paths(self, path):
        """Куда сохранять выбранные форматы.

        A1 (перезапись исходника при совпадении имени) — согласованное
        поведение по умолчанию и НЕ меняется.
        A17: основа имени санитизируется; новая опция добавляет префикс/суффикс.
        """
        stem, parent = self._affixed_stem(path.stem), path.parent
        wt = self.out_vars["png_t"]
        out = []
        for fid,_,_ in OUTPUT_FORMATS:
            if not self.out_vars[fid]:
                continue
            if fid == "png_t":
                out.append((parent/f"{stem}.png","png_t"))
            elif fid == "png_o":
                name = f"{stem}_white.png" if wt else f"{stem}.png"
                out.append((parent/name,"png_o"))
            elif fid == "jpg":
                out.append((parent/f"{stem}.jpg","jpg"))
            elif fid == "webp":
                out.append((parent/f"{stem}.webp","webp"))
            elif fid == "tiff":
                out.append((parent/f"{stem}.tiff","tiff"))
            elif fid == "bmp":
                out.append((parent/f"{stem}.bmp","bmp"))
            elif fid == "pdf":
                out.append((parent/f"{stem}.pdf","pdf"))
            elif fid == "avif":
                out.append((parent/f"{stem}.avif","avif"))
        return out

    def _existing_outputs(self, path):
        return [p.name for p,_ in self._target_paths(path) if p.exists()]

    def _save_image(self, img, path):
        """Сохранить все выбранные форматы: (записано, пропущено, ошибки).

        A9: раньше исключение на втором формате уходило наверх, и файл
        попадал в отчёт как полная ошибка, хотя первый формат уже записался.
        """
        targets = self._target_paths(path)
        if not targets:
            raise ValueError("Не выбран формат вывода")
        ow = self.settings.get("overwrite_mode") == "overwrite"
        written, skipped, errors = [], [], []
        for out,kind in targets:
            if out.exists() and not ow:
                skipped.append(out.name)
                continue
            try:
                save_image_in_format(img, out, kind)
                written.append(out.name)
            except Exception as ex:
                errors.append(f"{out.name}: {ex}")
                _log_text(f"не удалось записать {out}: {ex}", "ERROR")
        return written, skipped, errors

    def _accept(self, e=None):
        if self.batch_mode:                        # A3
            return
        if self.finished or self.idx >= len(self.files):
            return
        path = self.files[self.idx]
        img = self.full_image if self.full_image_path == path else None
        if img is None:
            # A2: превью ещё не дочиталось (или это другой файл) — читаем сами,
            # иначе под именем текущего файла сохранилось бы чужое изображение.
            try:
                img = load_image_any(path)
            except Exception as ex:
                self.errors += 1
                self.log_entries.append({"path":path,"action":"error","error":str(ex)})
                self._snack(f"Ошибка: {ex}")
                self.processed.add(path)
                self.idx += 1
                self._load_current()
                return
        try:
            w, sk, errs = self._save_image(img, path)
            if w and errs:
                self.converted += 1
                self.log_entries.append({"path":path,"action":"partial","written":w,
                                         "skipped":sk,"errors":errs})
                self._snack("Сохранено частично: " + "; ".join(errs))
            elif w:
                self.converted += 1
                self.log_entries.append({"path":path,"action":"converted","written":w,"skipped":sk})
            elif errs:
                self.errors += 1
                self.log_entries.append({"path":path,"action":"error","error":"; ".join(errs)})
                self._snack("Ошибка: " + "; ".join(errs))
            elif sk:
                self.skipped += 1
                self.log_entries.append({"path":path,"action":"skipped_existing","written":[],"skipped":sk})
        except Exception as ex:
            self.errors += 1
            self.log_entries.append({"path":path,"action":"error","error":str(ex)})
            self._snack(f"Ошибка: {ex}")
        self.processed.add(path)
        self.idx += 1
        self._load_current()

    def _reject(self, e=None):
        if self.batch_mode:                        # A3
            return
        if self.finished or self.idx >= len(self.files):
            return
        path = self.files[self.idx]
        self.skipped += 1
        self.log_entries.append({"path":path,"action":"skipped_manual"})
        self.processed.add(path)
        self.idx += 1
        self._load_current()

    def _accept_all(self, e=None):
        """Сохранить все оставшиеся файлы.

        A3: на время пакетной обработки ручные кнопки блокируются и
        `batch_mode` не даёт `_accept`/`_reject`/`_start_work` вмешаться —
        раньше быстрое нажатие Y или F5 давало двойную обработку и сдвиг idx.
        """
        if self.finished or self.batch_mode:
            return
        if not self.files:
            return
        self.batch_mode = True
        self._set_actions(False)
        self._set_status("Сохраняю все оставшиеся файлы…")

        def job():
            try:
                while self.idx < len(self.files):
                    path = self.files[self.idx]
                    try:
                        img = self.full_image if self.full_image_path == path else None
                        if img is None:
                            img = load_image_any(path)
                        w, sk, errs = self._save_image(img, path)
                        if w and errs:
                            self.converted += 1
                            self.log_entries.append({"path":path,"action":"partial",
                                                     "written":w,"skipped":sk,"errors":errs})
                        elif w:
                            self.converted += 1
                            self.log_entries.append({"path":path,"action":"converted",
                                                     "written":w,"skipped":sk})
                        elif errs:
                            self.errors += 1
                            self.log_entries.append({"path":path,"action":"error",
                                                     "error":"; ".join(errs)})
                        elif sk:
                            self.skipped += 1
                            self.log_entries.append({"path":path,"action":"skipped_existing",
                                                     "written":[],"skipped":sk})
                    except Exception as ex:
                        self.errors += 1
                        self.log_entries.append({"path":path,"action":"error","error":str(ex)})
                    self.processed.add(path)
                    self.full_image = None
                    self.full_image_path = None
                    self.idx += 1
            except Exception as ex:
                _log_exc(type(ex), ex, ex.__traceback__)
            finally:
                self._ui(self._finish_batch)
        _run_thread(self.page, job)

    def _finish_batch(self):
        """Завершение «Да для всех» — в UI-потоке (A3/A20) и сразу с итогами (A10)."""
        self.batch_mode = False
        self.full_image = None
        self.full_image_path = None
        self._show_finished_state()

    def _finish(self, e=None, force=False):
        if self.finished:
            return
        if e is None and not force and not self.log_entries:
            return
        self.finished = True
        self.batch_mode = False
        self._flush_save()
        # A8: если отчёт не записался, пользователь должен это увидеть, а не
        # «Обработка завершена» без причины.
        stats, stats_err = None, None
        if self.settings.get("save_stats"):
            try:
                stats = self._write_stats_file()
            except Exception as ex:
                stats_err = str(ex)
                _log_exc(type(ex), ex, ex.__traceback__)
        msg = (f"Обработка завершена.\n\n"
               f"Всего файлов: {self.all_found_count}\n"
               f"После папок: {self.all_after_folder_filter}\n"
               f"После даты: {self.all_after_date_filter}\n"
               f"Подошло под артикулы: {len(self.files)}\n"
               f"Сконвертировано: {self.converted}\n"
               f"Пропущено: {self.skipped}\n"
               f"Ошибок: {self.errors}")
        if stats:
            msg += f"\n\nОтчёт: {stats}"
        if stats_err:
            msg += f"\n\n⚠ Отчёт не сохранён: {stats_err}"

        def close_dlg(ev):
            self._close_dlg(dlg)

        dlg = ft.AlertDialog(
            modal=True,
            title=ft.Text("Итог"),
            content=ft.Text(msg),
            actions=[ft.FilledButton("OK", autofocus=True,
                                       on_click=close_dlg)])
        self._open_dlg(dlg)
        self.start_box.visible = True
        self.preview_img.visible = False
        self.preview_hint_box.visible = True
        self.preview_hint.value = "Готово. Нажмите СТАРТ (F5)."
        self._set_actions(False)
        self.counter_top.value = ""
        self.name_text.value = ""
        self.status_text.value = ""
        try:
            self.page.update()
        except Exception:
            pass

    def _on_key(self, e):
        try:
            key = (e.key or "").lower()
        except Exception:
            return
        # A11: пока открыт модальный диалог, работает только Esc.
        if self._active_dialog is not None and key != "escape":
            return
        if key == "escape" and self._active_dialog is not None:
            try:
                self._close_dlg(self._active_dialog)
            except Exception:
                pass
            return
        if key == "f5":
            self._start_work(None)
            return
        if self.finished or self.batch_mode:       # A3
            return
        if key in ("n","arrow left"):
            self._reject()
        elif key in ("y","arrow right"):
            self._accept()
        elif key == "a":
            self._accept_all()
        elif key == "escape":
            self._finish()

# ============================================================================
#  ТОЧКА ВХОДА
# ============================================================================
def _start_app():
    """Универсальный запуск: ft.run() для Flet >= 1.0, ft.app() для Flet 0.2x—0.8x."""
    run = getattr(ft, "run", None)
    if run is not None:                     # Flet 1.x
        run(ConverterApp)
        return
    app = getattr(ft, "app", None)
    if app is not None:                     # Flet 0.2x—0.8x
        app(target=ConverterApp)
        return
    raise RuntimeError("В этой версии Flet нет ни ft.run(), ни ft.app()")

if __name__ == "__main__":
    try:
        _start_app()
    except Exception as e:
        tb = traceback.format_exc()
        try:
            with LOG_PATH.open("a",encoding="utf-8") as f:
                f.write(f"\n--- {datetime.datetime.now():%Y-%m-%d %H:%M:%S} ---\n{tb}")
        except Exception:
            pass
        # input() здесь убран: под pythonw.exe консоли нет, и он падал
        # с RuntimeError: lost sys.stdin, маскируя настоящую ошибку.
        try:
            if sys.stdout is not None and sys.stderr is not None:
                print(f"Ошибка: {e}\n\n{tb}")
        except Exception:
            pass