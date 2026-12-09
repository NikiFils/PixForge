# -*- coding: utf-8 -*-
# ВАЖНО: первая строка файла не должна быть Unix-shebang (#!/usr/bin/env python3).
# Причина та же, что и в PixForge.pyw: Windows-лаунчер читает shebang и уходит
# на Store-alias python3.exe, который падает с «Отказано в доступе».
"""
PixForge_launcher — установщик зависимостей для PixForge (версия 1.0).

Что делает:
  • читает список зависимостей ПРЯМО ИЗ PixForge.pyw (ast → REQUIRED_PACKAGES),
    поэтому новая библиотека в коде подхватывается лончером автоматически;
  • ищет PixForge.pyw (и PixForge.exe) сначала в своей папке, а если там нет —
    в родительской: собранный OUT\\PixForge_launcher.exe лежит в OUT\\, а
    исходники — в корне проекта; если файла нет нигде, список берётся из
    встроенного FALLBACK_PACKAGES;
  • проверяет, что уже установлено: обычный запуск — importlib.util.find_spec,
    собранный .exe — запрос к внешнему Python (внутри PyInstaller ничего не видно);
  • ставит недостающее через «pip install --user --upgrade»;
  • пишет лог установки в pixforge_pip.log рядом с собой;
  • запоминает пакеты, которые поставить не удалось (.pixforge_skip_install.json),
    чтобы не пытаться ставить их при каждом запуске (например,
    pillow-avif-plugin под Python 3.15 — под него нет ни одного wheel);
  • по кнопке запускает PixForge.pyw.

Режимы командной строки (нужны для проверки из консоли):
  python PixForge_launcher.pyw --check               проверить, код возврата 0/1
  python PixForge_launcher.pyw --install             установить без окна
  python PixForge_launcher.pyw --write-requirements  создать requirements.txt по коду
  python PixForge_launcher.pyw --check --retry-all   игнорировать список «неустановимых»
  python PixForge_launcher.pyw --force               перезаписать requirements.txt

Двойной клик по файлу открывает окно лончера.
Кроме стандартной библиотеки Python ничего не требуется (tkinter входит в Python
для Windows и используется только здесь, а не в самом PixForge).
"""

import ast
import datetime
import importlib
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import queue
from pathlib import Path


def _base_dir():
    """Папка лончера. В собранном .exe (PyInstaller) — папка самого exe."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


BASE       = _base_dir()
APP_VERSION     = "1.0"              # версия PixForge; больше не меняется
TARGET_NAME     = "PixForge.pyw"     # вариант «из исходников»
TARGET_EXE_NAME = "PixForge.exe"     # вариант «собранный рядом»
TARGET     = BASE / TARGET_NAME      # первый кандидат — папка лончера
TARGET_EXE = BASE / TARGET_EXE_NAME
REQ_TXT    = BASE / "requirements.txt"
PIP_LOG    = BASE / "pixforge_pip.log"
SKIP_FILE  = BASE / ".pixforge_skip_install.json"
LAUNCHER   = Path(sys.argv[0]).name or "PixForge_launcher"
REQ_VAR    = "REQUIRED_PACKAGES"      # имя списка в PixForge.pyw
REQ_FORMAT = "(import_name, pip_name, описание, обязательность)"


def search_dirs():
    """Где искать PixForge: сначала папка лончера, затем её родитель.

    Собранный `OUT\\PixForge_launcher.exe` лежит в `OUT\\`, а исходник
    `PixForge.pyw` остаётся в корне проекта. Раньше лончер смотрел только
    рядом с собой и не находил файл (в логе — «PixForge.pyw не найден»),
    поэтому список зависимостей приходилось брать встроенный.
    """
    dirs = []
    for d in (BASE, BASE.parent):
        try:
            d = Path(d)
        except Exception:
            continue
        if d not in dirs:
            dirs.append(d)
    return dirs


def find_file(name):
    """Первое найденное совпадение по папкам поиска (BASE → родитель)."""
    for d in search_dirs():
        try:
            p = d / name
            if p.is_file():
                return p
        except Exception:
            continue
    return None


def source_path():
    """Путь к PixForge.pyw (папка лончера или родительская). None — если нет."""
    return find_file(TARGET_NAME)


def exe_path():
    """Путь к собранному PixForge.exe (папка лончера или родительская)."""
    return find_file(TARGET_EXE_NAME)


# Откуда реально прочитан список пакетов в последний раз (для сообщений в UI).
LAST_READ = {"path": None, "fallback": False}

# Список зависимостей на случай, когда рядом нет ни PixForge.pyw, ни
# requirements.txt (например, собранный OUT\PixForge_launcher.exe).
# Держать в синхроне с REQUIRED_PACKAGES в PixForge.pyw.
FALLBACK_PACKAGES = [
    ("flet", "flet", "UI", True),
    # Flet 1.x без пакета flet_web не стартует (он поднимает локальный сервер).
    ("flet_web", "flet-web", "сервер Flet", True),
    ("PIL", "pillow", "Изображения", True),
    ("psd_tools", "psd-tools", "PSD", True),
    ("openpyxl", "openpyxl", "Excel", False),
    ("gspread", "gspread", "Sheets", False),
    ("google.auth", "google-auth", "Google", False),
    ("fitz", "pymupdf", "PDF/AI", False),
    ("pillow_heif", "pillow-heif", "HEIC", False),
    ("pillow_avif", "pillow-avif-plugin", "AVIF", False),
]

# Соответствие «имя пакета в pip» → «имя модуля для import».
PIP_TO_IMPORT = {
    "pillow": "PIL",
    "psd-tools": "psd_tools",
    "pymupdf": "fitz",
    "pillow-heif": "pillow_heif",
    "pillow-avif-plugin": "pillow_avif",
    "google-auth": "google.auth",
    "flet-desktop": "flet_desktop",
    "flet-web": "flet_web",
}
# Эти пакеты нужны программе всегда (для фолбэка через requirements.txt).
CRITICAL_NAMES = {"flet", "flet-web", "pillow", "psd-tools"}


# ---------------------------------------------------------------- журнал ----
def log_line(text):
    """Дописать строку в pixforge_pip.log (с датой). Ошибки записи игнорируются."""
    try:
        with PIP_LOG.open("a", encoding="utf-8") as f:
            f.write(f"[{datetime.datetime.now():%Y-%m-%d %H:%M:%S}] {text}\n")
    except Exception:
        pass


def say(text):
    """Вывести в консоль (если она есть) и в лог."""
    try:
        print(text)
    except Exception:
        pass
    log_line(text)


# ------------------------------------------------------- список пакетов ----
def read_packages(path=None):
    """Прочитать REQUIRED_PACKAGES из PixForge.pyw через ast.

    Возвращает [(import_name, pip_name, description, critical)].
    Разбор именно через ast (а не exec): файл не исполняется, а только парсится,
    поэтому лончер не тянет за собой Flet/Pillow и не сломается от их отсутствия.

    path=None — файл ищется сам: папка лончера, затем родительская (корень
    проекта). Если файла нет нигде (или он не разбирается) — встроенный
    FALLBACK_PACKAGES, чтобы лончер в любом случае показывал список пакетов.
    """
    auto = path is None
    path = Path(path) if path is not None else source_path()
    if path is None:
        log_line(f"{TARGET_NAME} не найден ни в {BASE}, ни в {BASE.parent} — "
                 "встроенный список зависимостей")
        LAST_READ["path"] = None
        LAST_READ["fallback"] = True
        return list(FALLBACK_PACKAGES)
    try:
        src = path.read_text(encoding="utf-8")
    except Exception as ex:
        if auto:
            # Собранный лончер (OUT\PixForge_launcher.exe) может лежать без
            # исходников рядом — тогда берём встроенный список.
            log_line(f"{path} не читается ({ex}) — встроенный список зависимостей")
            LAST_READ["path"] = None
            LAST_READ["fallback"] = True
            return list(FALLBACK_PACKAGES)
        log_line(f"не удалось прочитать {path.name}: {ex}")
        return []
    try:
        tree = ast.parse(src)
    except Exception as ex:
        log_line(f"не удалось разобрать {path.name}: {ex}")
        if auto:
            LAST_READ["path"] = None
            LAST_READ["fallback"] = True
            return list(FALLBACK_PACKAGES)
        return []
    for node in ast.walk(tree):
        value = None
        if isinstance(node, ast.Assign):
            names = [t.id for t in node.targets if isinstance(t, ast.Name)]
            if REQ_VAR in names:
                value = node.value
        elif isinstance(node, ast.AnnAssign):
            if isinstance(node.target, ast.Name) and node.target.id == REQ_VAR:
                value = node.value
        if value is None:
            continue
        try:
            data = ast.literal_eval(value)
        except Exception as ex:
            log_line(f"{REQ_VAR} в {path.name} не является литералом: {ex}")
            if auto:
                LAST_READ["path"] = None
                LAST_READ["fallback"] = True
                return list(FALLBACK_PACKAGES)
            return []
        out = []
        for item in data:
            if not isinstance(item, (tuple, list)) or len(item) < 4:
                log_line(f"пропущен элемент {REQ_VAR}: {item!r} — ожидается {REQ_FORMAT}")
                continue
            out.append((str(item[0]).strip(), str(item[1]).strip(),
                        str(item[2]).strip(), bool(item[3])))
        LAST_READ["path"] = path
        LAST_READ["fallback"] = False
        log_line(f"список зависимостей прочитан из {path} ({len(out)} пакетов)")
        return out
    log_line(f"в {path.name} не найден список {REQ_VAR}")
    if auto:
        LAST_READ["path"] = None
        LAST_READ["fallback"] = True
        return list(FALLBACK_PACKAGES)
    return []


def read_requirements_txt(path=None):
    """Фолбэк: взять пакеты из requirements.txt, если код разобрать не удалось.

    path=None — файл ищется сам: папка лончера, затем родительская.
    """
    if path is None:
        path = find_file("requirements.txt") or REQ_TXT
    path = Path(path)
    out = []
    try:
        lines = path.read_text(encoding="utf-8").splitlines()
    except Exception:
        return out
    for raw in lines:
        line = raw.split("#", 1)[0].strip()
        if not line or line.startswith("-"):
            continue
        name = re.split(r"[<>=!~\[;,\s]", line, maxsplit=1)[0].strip()
        if not name:
            continue
        low = name.lower()
        imp = PIP_TO_IMPORT.get(low, low.replace("-", "_"))
        out.append((imp, name, "из requirements.txt", low in CRITICAL_NAMES))
    if out:
        log_line(f"список зависимостей прочитан из {path} ({len(out)} пакетов)")
    return out


def package_source():
    """Откуда берётся список: 'code' | 'txt' | 'embedded' | None."""
    if read_packages():
        return "embedded" if LAST_READ["fallback"] else "code"
    if read_requirements_txt():
        return "txt"
    return None


def is_installed(import_name):
    """True, если модуль доступен текущему интерпретатору."""
    try:
        return importlib.util.find_spec(import_name) is not None
    except Exception:
        return False


def installed_version(pip_name):
    """Версия установленного пакета (пустая строка, если узнать не удалось)."""
    try:
        from importlib import metadata
        return metadata.version(pip_name)
    except Exception:
        return ""


# Проверка установленных пакетов «настоящим» Python — см. installed_state().
PROBE_MARK = "@@PROBE@@"
PROBE_CODE = r"""
import json
import sys
import importlib.util
from importlib import metadata

pairs = json.loads(sys.argv[1])
out = {}
for imp, pip_name in pairs:
    try:
        found = importlib.util.find_spec(imp) is not None
    except Exception:
        found = False
    ver = ""
    if found:
        try:
            ver = metadata.version(pip_name)
        except Exception:
            ver = ""
    out[imp] = ver if found else None
print("@@PROBE@@" + json.dumps(out))
"""


def _no_window_flag():
    return getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0


def probe_installed(pairs):
    """Спросить у внешнего Python, какие модули установлены.

    В собранном `.exe` (PyInstaller) `importlib.util.find_spec` смотрит внутрь
    архива PyInstaller, а не в пакеты, установленные пользователю. Поэтому
    раньше лончер писал «flet=нет, pillow=нет …», даже когда всё стояло.
    Возвращает {import_name: версия | None} или None, если спросить не удалось.
    """
    py = python_executable()
    if not py:
        return None
    payload = json.dumps([[imp, pip_name] for imp, pip_name in pairs])
    try:
        proc = subprocess.run(
            [py, "-c", PROBE_CODE, payload],
            stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            stdin=subprocess.DEVNULL, text=True, encoding="utf-8",
            errors="replace", timeout=180, creationflags=_no_window_flag(),
        )
    except Exception as ex:
        log_line(f"проверка пакетов внешним Python не удалась: {ex}")
        return None
    for line in (proc.stdout or "").splitlines():
        if not line.startswith(PROBE_MARK):
            continue
        try:
            data = json.loads(line[len(PROBE_MARK):])
        except Exception as ex:
            log_line(f"ответ проверки не разобран: {ex}")
            return None
        if isinstance(data, dict):
            return data
    log_line("внешний Python не вернул состояние пакетов")
    return None


def installed_state(pkgs):
    """{import_name: версия | None}; None — пакет не установлен.

    В собранном `.exe` состояние спрашивается у внешнего Python (см.
    probe_installed), в обычном запуске — у текущего интерпретатора.
    """
    pairs = [(imp, pip_name) for imp, pip_name, _desc, _crit in pkgs]
    if getattr(sys, "frozen", False) and pairs:
        state = probe_installed(pairs)
        if state:
            return state
    state = {}
    for imp, pip_name in pairs:
        state[imp] = installed_version(pip_name) if is_installed(imp) else None
    return state


# ------------------------------------------- «неустановимые» пакеты ----
def load_skip():
    """Пакеты, которые уже пробовали ставить и не смогли."""
    try:
        return set(json.loads(SKIP_FILE.read_text(encoding="utf-8")))
    except Exception:
        return set()


def save_skip(names):
    try:
        SKIP_FILE.write_text(json.dumps(sorted(set(names)), ensure_ascii=False),
                             encoding="utf-8")
    except Exception:
        pass


# --------------------------------------------------------------- pip ----
def python_executable():
    """python.exe вместо pythonw.exe — так pip работает предсказуемее.

    В собранном .exe (PyInstaller) `sys.executable` — это сам лончер, поэтому
    для pip ищем настоящий Python в PATH (или лаунчер `py`).
    """
    if getattr(sys, "frozen", False):
        for name in ("python.exe", "python", "py"):
            found = shutil.which(name)
            if found:
                return found
        return ""
    exe = sys.executable or "python"
    p = Path(exe)
    if p.name.lower() == "pythonw.exe":
        cand = p.with_name("python.exe")
        if cand.is_file():
            return str(cand)
    return exe


def pip_install(pip_name, on_line=None):
    """«pip install --user --upgrade <pkg>». True — если код возврата 0."""
    py = python_executable()
    if not py:
        msg = ("Python не найден в PATH — pip недоступен. "
               "Установите Python 3 и повторите.")
        log_line(msg)
        if on_line:
            on_line(msg)
        return False
    cmd = [py, "-m", "pip", "install",
           "--user", "--upgrade", "--no-input", pip_name]
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
    log_line("=== pip install --user --upgrade " + pip_name + " ===")
    try:
        proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                stdin=subprocess.DEVNULL, text=True, encoding="utf-8",
                                errors="replace", bufsize=1, creationflags=flags)
    except Exception as ex:
        msg = f"не удалось запустить pip: {ex}"
        log_line(msg)
        if on_line:
            on_line(msg)
        return False
    try:
        for line in proc.stdout:
            line = line.rstrip()
            if not line:
                continue
            log_line("  " + line)
            if on_line:
                on_line(line)
    except Exception as ex:
        log_line(f"ошибка чтения вывода pip: {ex}")
    try:
        proc.wait(timeout=1800)
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass
    importlib.invalidate_caches()
    ok = proc.returncode == 0
    log_line(f"[{'OK' if ok else 'FAIL'}] {pip_name} (код {proc.returncode})")
    if on_line:
        on_line(f"[{'OK' if ok else 'FAIL'}] {pip_name}")
    return ok


def collect(retry_all=False):
    """Состояние всех зависимостей — список словарей.

    retry_all=True — не учитывать .pixforge_skip_install.json (попробовать снова).
    """
    pkgs = read_packages() or read_requirements_txt()
    skip = load_skip() if not retry_all else set()
    state = installed_state(pkgs)
    items = []
    for imp, pip_name, desc, crit in pkgs:
        ver = state.get(imp, None)
        ok = ver is not None
        items.append({
            "import_name": imp,
            "pip_name": pip_name,
            "description": desc,
            "critical": crit,
            "installed": ok,
            "version": (ver or "") if ok else "",
            "skipped": (not ok) and (pip_name in skip),
        })
    return items


def missing_items(items):
    """Что нужно поставить: не установлено и не помечено как неустановимое."""
    return [p for p in items if not p["installed"] and not p["skipped"]]


def install_all(items, on_line=None, on_status=None):
    """Поставить все недостающие пакеты. Возвращает список провалившихся имён."""
    todo = missing_items(items)
    total = len(todo)
    for i, p in enumerate(todo, 1):
        if on_status:
            on_status(f"[{i}/{total}] {p['pip_name']}…")
        pip_install(p["pip_name"], on_line)
    # Фактическое состояние проверяем одним запросом: в собранном .exe
    # in-process find_spec смотрит внутрь PyInstaller и всегда даёт «нет».
    state = (installed_state([(p["import_name"], p["pip_name"],
                               p["description"], p["critical"]) for p in todo])
             if todo else {})
    failed = [p["pip_name"] for p in todo if state.get(p["import_name"], None) is None]
    for name in failed:
        log_line(f"[FAIL] {name} — после установки модуль не найден")
    # Провалы запоминаем, чтобы не предлагать их при каждом запуске.
    if failed:
        save_skip(load_skip() | set(failed))
    # Успешно поставленные — убираем из «неустановимых».
    good = {p["pip_name"] for p in todo} - set(failed)
    if good:
        save_skip(load_skip() - good)
    return failed


# ------------------------------------------------------ requirements ----
def write_requirements(force=False):
    """Сгенерировать requirements.txt по REQUIRED_PACKAGES из PixForge.pyw.

    Возвращает (путь | None, сообщение).
    """
    src = source_path()
    if src is None:
        return None, (f"{TARGET_NAME} не найден ни в {BASE}, "
                      f"ни в родительской папке — список взять неоткуда")
    pkgs = read_packages(src)
    if not pkgs:
        return None, f"не удалось прочитать {REQ_VAR} из {src}"
    if REQ_TXT.exists() and not force:
        return None, f"{REQ_TXT.name} уже существует (перезаписать: --force)"
    lines = [
        "# Сгенерировано PixForge_launcher.pyw из REQUIRED_PACKAGES",
        f"# {datetime.datetime.now():%Y-%m-%d %H:%M:%S}",
        "# Версии не зафиксированы: pip поставит актуальные, совместимые с Python.",
        "",
    ]
    for _imp, pip_name, desc, crit in pkgs:
        mark = "" if crit else "  (необязательный)"
        lines.append(f"{pip_name}    # {desc}{mark}")
    try:
        REQ_TXT.write_text("\n".join(lines) + "\n", encoding="utf-8")
    except Exception as ex:
        return None, f"не удалось записать {REQ_TXT.name}: {ex}"
    log_line(f"создан {REQ_TXT} ({len(pkgs)} пакетов)")
    return REQ_TXT, f"создан {REQ_TXT}"


# ------------------------------------------------------------- запуск ----
def launch_target():
    """Запустить PixForge: сначала .pyw из исходников, затем PixForge.exe.

    И `PixForge.pyw`, и `PixForge.exe` ищутся в папке лончера, а если там их
    нет — в родительской папке (корень проекта, когда лончер лежит в `OUT\\`).
    Возвращает (ok, сообщение).
    """
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
    src = source_path()
    if src is not None:
        exe = python_executable()
        if not exe:
            return False, (f"Python не найден в PATH, поэтому {src.name} "
                           f"запустить нечем. Соберите {TARGET_EXE_NAME} или "
                           f"установите Python 3.")
        pw = Path(exe).with_name("pythonw.exe")
        if pw.is_file():
            exe = str(pw)
        try:
            subprocess.Popen([exe, str(src)], cwd=str(src.parent),
                             close_fds=False, creationflags=flags)
        except Exception as ex:
            return False, f"не удалось запустить {src.name}: {ex}"
        log_line(f"запуск: {exe} {src}")
        return True, ""
    built = exe_path()
    if built is not None:
        try:
            subprocess.Popen([str(built)], cwd=str(built.parent),
                             close_fds=False, creationflags=flags)
        except Exception as ex:
            return False, f"не удалось запустить {built.name}: {ex}"
        log_line(f"запуск: {built}")
        return True, ""
    return False, (f"ни {TARGET_NAME}, ни {TARGET_EXE_NAME} не найдены "
                   f"в {BASE} и в родительской папке {BASE.parent}")


# ----------------------------------------------------------------- GUI ----
class LauncherWindow:
    """Окно лончера: таблица зависимостей, журнал, кнопки."""

    def __init__(self):
        import tkinter as tk
        from tkinter import messagebox, scrolledtext, ttk
        self.tk = tk
        self.ttk = ttk
        self.messagebox = messagebox

        self.root = tk.Tk()
        self.root.title("PixForge — установка зависимостей")
        self.root.geometry("880x700")
        self.root.minsize(720, 520)
        try:
            self.root.update_idletasks()
        except Exception:
            pass

        self.q = queue.Queue()
        self.worker = None
        self.retry_all = tk.BooleanVar(value=False)
        self.busy = False

        pad = 10
        top = ttk.Frame(self.root, padding=(pad, pad, pad, 0))
        top.pack(fill="x")
        ttk.Label(top, text=f"PixForge_launcher — версия {APP_VERSION}",
                  font=("Segoe UI", 14, "bold")).pack(anchor="w")

        src = package_source()
        src_file = source_path()
        built = exe_path()
        if src == "code" and src_file is not None:
            src_text = (f"Список зависимостей прочитан из {src_file} "
                        f"(переменная {REQ_VAR}) — новые библиотеки подхватываются сами.")
        elif src == "txt":
            src_text = (f"{TARGET_NAME} разобрать не удалось — список взят "
                        f"из requirements.txt.")
        elif src == "embedded":
            launch = (f"Запуск: {built}" if built is not None
                      else f"Запуск: {TARGET_EXE_NAME} (его тоже нет рядом)")
            src_text = ("Список зависимостей встроен в лончер"
                        f" (нет {TARGET_NAME} ни в {BASE}, ни в родительской папке). "
                        f"{launch}.")
        else:
            src_text = (f"Нет ни {TARGET_NAME}, ни requirements.txt. "
                        f"Положите лончер в папку с PixForge.")
        ttk.Label(top, text=src_text, foreground="#555",
                  wraplength=830).pack(anchor="w", pady=(3, 0))
        ttk.Label(top, text=(f"Лог: {PIP_LOG.name}   ·   Python {sys.version.split()[0]}   ·   "
                             f"{python_executable() or 'не найден в PATH'}"),
                  foreground="#777", wraplength=830).pack(anchor="w", pady=(2, 0))

        mid = ttk.Frame(self.root, padding=(pad, pad, pad, 0))
        mid.pack(fill="both", expand=False)
        # height=10 — все 10 пакетов из REQUIRED_PACKAGES видны без прокрутки
        # (при height=9 последняя строка, часто именно отсутствующая, уходила вниз).
        self.tree = ttk.Treeview(mid, columns=("pkg", "desc", "ver", "state"),
                                 show="headings", height=10)
        for col, title, width in (("pkg", "Пакет", 220), ("desc", "Назначение", 150),
                                  ("ver", "Версия", 110), ("state", "Состояние", 190)):
            self.tree.heading(col, text=title)
            self.tree.column(col, width=width, anchor="w", stretch=(col in ("desc", "state")))
        vsb = ttk.Scrollbar(mid, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.tree.tag_configure("ok", foreground="#15803d")
        self.tree.tag_configure("miss", foreground="#b91c1c")
        self.tree.tag_configure("skip", foreground="#a16207")

        bar = ttk.Frame(self.root, padding=(pad, pad, pad, 0))
        bar.pack(fill="x")
        self.b_check = ttk.Button(bar, text="Проверить снова", command=self.refresh)
        self.b_install = ttk.Button(bar, text="Установить недостающие",
                                    command=self.start_install)
        self.b_req = ttk.Button(bar, text="Создать requirements.txt",
                                command=self.make_requirements)
        self.b_run = ttk.Button(bar, text="Запустить PixForge", command=self.run_app)
        self.b_close = ttk.Button(bar, text="Закрыть", command=self.root.destroy)
        for b in (self.b_check, self.b_install, self.b_req):
            b.pack(side="left", padx=(0, 6))
        self.b_run.pack(side="right")
        self.b_close.pack(side="right", padx=(0, 6))
        ttk.Checkbutton(bar, text="Повторить и «неустановимые»",
                        variable=self.retry_all,
                        command=self.refresh).pack(side="left", padx=(10, 0))

        low = ttk.Frame(self.root, padding=(pad, pad, pad, 0))
        low.pack(fill="both", expand=True)
        ttk.Label(low, text="Журнал:").pack(anchor="w")
        self.log = scrolledtext.ScrolledText(low, height=9, wrap="word",
                                             font=("Consolas", 9), state="disabled")
        self.log.pack(fill="both", expand=True, pady=(2, 0))
        self.status = tk.StringVar(value="")
        ttk.Label(self.root, textvariable=self.status,
                  padding=(pad, 4, pad, pad)).pack(fill="x")

    # ---- вспомогательное ----
    def write_log(self, text):
        """Добавить строку в журнал (только из главного потока)."""
        try:
            self.log.configure(state="normal")
            self.log.insert("end", text + "\n")
            self.log.see("end")
            self.log.configure(state="disabled")
        except Exception:
            pass

    def set_status(self, text):
        try:
            self.status.set(text)
        except Exception:
            pass

    def set_busy(self, busy):
        self.busy = busy
        for b in (self.b_check, self.b_install, self.b_req):
            try:
                b.configure(state="disabled" if busy else "normal")
            except Exception:
                pass

    # ---- проверка ----
    def refresh(self):
        items = collect(self.retry_all.get())
        try:
            for iid in self.tree.get_children():
                self.tree.delete(iid)
        except Exception:
            pass
        for p in items:
            if p["installed"]:
                state, tag = "✔ установлен", "ok"
            elif p["skipped"]:
                state, tag = "— пропущен (не ставится)", "skip"
            elif p["critical"]:
                state, tag = "✗ НЕТ (обязательный)", "miss"
            else:
                state, tag = "✗ нет (необязательный)", "miss"
            try:
                self.tree.insert("", "end", tags=(tag,),
                                 values=(p["pip_name"], p["description"],
                                         p["version"] or "—", state))
            except Exception:
                pass
        todo = missing_items(items)
        crit_missing = [p for p in items if p["critical"] and not p["installed"]]
        if not todo:
            self.set_status("Все зависимости на месте — можно запускать PixForge.")
        else:
            self.set_status(f"Не хватает пакетов: {len(todo)}"
                            + ("  ·  без обязательных программа не запустится!"
                               if crit_missing else "  (все необязательные)"))
        try:
            self.b_install.configure(state="normal" if todo and not self.busy else "disabled")
        except Exception:
            pass
        try:
            self.b_run.configure(state="disabled" if crit_missing else "normal")
        except Exception:
            pass
        log_line("проверка: " + ", ".join(
            f"{p['pip_name']}="
            f"{'ok' if p['installed'] else ('skip' if p['skipped'] else 'нет')}"
            for p in items))
        return items

    # ---- установка ----
    def start_install(self):
        if self.busy:
            return
        self.set_busy(True)
        self.write_log("--- установка недостающих пакетов ---")

        def work():
            failed = []
            try:
                items = collect(self.retry_all.get())
                failed = install_all(items,
                                     on_line=lambda s: self.q.put(("log", s)),
                                     on_status=lambda s: self.q.put(("status", s)))
            except Exception as ex:
                failed = [f"ошибка лончера: {ex}"]
                self.q.put(("log", f"ошибка лончера: {ex}"))
            self.q.put(("done", failed))

        self.worker = threading.Thread(target=work, daemon=True)
        self.worker.start()

    def poll(self):
        try:
            while True:
                kind, payload = self.q.get_nowait()
                if kind == "log":
                    self.write_log(payload)
                elif kind == "status":
                    self.set_status(payload)
                elif kind == "done":
                    self.set_busy(False)
                    items = self.refresh()
                    crit = [p for p in items if p["critical"] and not p["installed"]]
                    if crit:
                        self.messagebox.showerror(
                            "Не удалось установить",
                            "Не установились обязательные пакеты: "
                            + ", ".join(p["pip_name"] for p in crit)
                            + "\n\nПодробности — в " + PIP_LOG.name,
                            parent=self.root)
                    elif payload:
                        self.messagebox.showwarning(
                            "Установлено не всё",
                            "Не удалось поставить: " + ", ".join(payload)
                            + "\n\nЭти пакеты помечены как неустановимые ("
                            + SKIP_FILE.name + ").\nPixForge запустится, но "
                            "соответствующие форматы и источники будут недоступны.",
                            parent=self.root)
                    else:
                        self.messagebox.showinfo(
                            "Готово",
                            "Все зависимости установлены. Можно запускать PixForge.",
                            parent=self.root)
        except queue.Empty:
            pass
        except Exception as ex:
            log_line(f"ошибка в poll(): {ex}")
        try:
            self.root.after(120, self.poll)
        except Exception:
            pass

    # ---- прочие действия ----
    def make_requirements(self):
        path, msg = write_requirements(force=False)
        self.write_log(f"requirements.txt: {msg}")
        self.messagebox.showinfo("requirements.txt", msg, parent=self.root)

    def run_app(self):
        items = collect(self.retry_all.get())
        crit = [p for p in items if p["critical"] and not p["installed"]]
        if crit:
            self.messagebox.showerror(
                "Нельзя запустить",
                "Сначала установите: " + ", ".join(p["pip_name"] for p in crit),
                parent=self.root)
            return
        ok, err = launch_target()
        if ok:
            started = source_path() or exe_path()
            self.write_log(f"PixForge запущен ({started.name if started else '?'})")
            self.root.destroy()
        else:
            self.messagebox.showerror("Ошибка запуска", err, parent=self.root)

    def run(self):
        self.refresh()
        self.write_log(f"PixForge_launcher · Python {sys.version.split()[0]}")
        self.write_log(f"лог пишется в {PIP_LOG}")
        self.root.after(120, self.poll)
        self.root.mainloop()


# ------------------------------------------------------- консоль / main ----
def fmt_table(items):
    """Текстовое состояние пакетов (для --check / --install)."""
    lines = [f"{'ПАКЕТ':<24}{'СОСТОЯНИЕ':<26}ВЕРСИЯ"]
    for p in items:
        if p["installed"]:
            state = "установлен"
        elif p["skipped"]:
            state = "пропущен (не ставится)"
        elif p["critical"]:
            state = "НЕТ (обязательный)"
        else:
            state = "нет (необязательный)"
        lines.append(f"{p['pip_name']:<24}{state:<26}{p['version'] or '-'}")
    return "\n".join(lines)


def console_check(retry_all=False):
    """Только проверить. Код возврата 0 — обязательные пакеты на месте."""
    items = collect(retry_all)
    if not items:
        say(f"Не удалось получить список зависимостей (нет {TARGET_NAME} "
            f"и requirements.txt).")
        return 1
    say(fmt_table(items))
    need = [p for p in missing_items(items) if p["critical"]]
    say("ИТОГ: " + ("обязательные пакеты на месте" if not need
                    else "не хватает обязательных: " + ", ".join(p["pip_name"] for p in need)))
    return 0 if not need else 1


def console_install(retry_all=False):
    """Поставить недостающее без окна. Код возврата 0 — обязательные на месте."""
    items = collect(retry_all)
    todo = missing_items(items)
    if not todo:
        say("Все зависимости уже установлены.")
        return 0
    say("Будут установлены: " + ", ".join(p["pip_name"] for p in todo))
    failed = install_all(items, on_line=say, on_status=say)
    if failed:
        say("Не установились: " + ", ".join(failed)
            + f" (запомнено в {SKIP_FILE.name})")
    items = collect(retry_all)
    say(fmt_table(items))
    crit = [p for p in items if p["critical"] and not p["installed"]]
    return 1 if crit else 0


def _fallback_message(text, error=False):
    """Окно сообщения без tkinter — на случай, если GUI не поднялся."""
    try:
        import ctypes
        flags = (0x10 if error else 0x40) | 0x00010000
        ctypes.windll.user32.MessageBoxW(None, text, "PixForge_launcher", flags)
        return True
    except Exception:
        return False


def main(argv=None):
    aset = {a.lower() for a in (sys.argv[1:] if argv is None else argv)}
    retry_all = "--retry-all" in aset or "--all" in aset

    if aset & {"--help", "-h", "/?", "help"}:
        say(__doc__ or LAUNCHER)
        return 0
    if "--check" in aset:
        return console_check(retry_all)
    if "--install" in aset or "--no-gui" in aset:
        return console_install(retry_all)
    if "--write-requirements" in aset:
        path, msg = write_requirements(force="--force" in aset)
        say(msg)
        return 0 if path else 1

    try:
        LauncherWindow().run()
        return 0
    except Exception as ex:
        log_line(f"GUI не запустился: {ex}")
        items = collect(retry_all)
        todo = missing_items(items)
        text = ("Окно лончера не открылось: " + str(ex) + "\n\n"
                + (f'Установить недостающее из консоли:\n  python "{LAUNCHER}" --install'
                   if todo else "Все зависимости на месте."))
        if not _fallback_message(text, error=True):
            say(text)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())




