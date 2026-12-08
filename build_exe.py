# -*- coding: utf-8 -*-
"""build_exe.py — единственный сборщик PixForge в EXE (версия 1.0).

Что собирается:
    PixForge.pyw          -> OUT\\PixForge.exe
    PixForge_launcher.pyw -> OUT\\PixForge_launcher.exe

Главное правило: **внутри сборщика нет ни одного `pip install`**. Раньше скрипт
сам доставлял PyInstaller / flet-web / flet-desktop. Именно этот шаг и подвисал
на Python 3.14: pip ждёт ввода, качает пакеты, иногда открывает диалог — и
непонятно, сборка ещё идёт или уже умерла. Теперь сборщик только собирает:
все пакеты должны быть установлены заранее (requirements.txt).

Python 3.15 обязателен
----------------------
Сборка идёт только на Python 3.15. Если скрипт запущен другим интерпретатором
(например, 3.14, с которым связан .py в Проводнике), он сам находит 3.15
(`py -3.15 -c "import sys; print(sys.executable)"`) и перезапускает себя уже на
нём — те же аргументы, то же окно консоли. Если Python 3.15 не установлен,
печатается «Для сборки нужен Python 3.15» и работа завершается.

Flet 1.x и пакет `flet_web`
---------------------------
Начиная с Flet 1.0 приложение поднимает локальный сервер из отдельного пакета
`flet_web`. Если его нет в интерпретаторе 3.15, PyInstaller собирает .exe без
сервера, и приложение умирает при старте (код 3221225786 / 0xC0000142) —
именно поэтому в команду передаются `--collect-all flet_web` и
`--hidden-import flet.fastapi`. Сборщик версии пакетов только **проверяет**
и предупреждает, но ничего не устанавливает.

Как запускать:
    двойной клик по build_exe.py   (в конце ждёт Enter, чтобы окно не закрылось)
    python build_exe.py
    python build_exe.py --clean-all      # удалить build\\temp и build\\spec перед сборкой
    python build_exe.py --dry-run        # показать план, ничего не собирать
    python build_exe.py --only app       # только PixForge.exe
    python build_exe.py --only launcher  # только PixForge_launcher.exe
    python build_exe.py --no-pause       # не ждать Enter в конце (для CI)
    python build_exe.py --icon icon.ico  # иконка для .exe (можно не указывать)

Иконка
------
Если `--icon` не задан, сборщик ищет её сам: сначала в корне проекта
(`<Имя>.ico`, `icon.ico`, `app.ico`, `logo.ico`), затем в папке `icon\\`.
Не нашёл — собирает без иконки и молчит. Предупреждение печатается только
тогда, когда `--icon` указан явно, а файла по этому пути нет. ИИ иконки не
рисует: `.ico` кладёт заказчик (правила — `icon\\README.md`).

`--dry-run` не создаёт ни одной папки и ни одного файла: ни `OUT\\`, ни
`build\\temp`, ни `OUT\\build.log` — только печатает план.

Логи:
    OUT\\build.log        полный вывод PyInstaller (UTF-8, перезаписывается)
    консоль               короткие шаги [1/5] … [5/5]

Первая строка — `# -*- coding: utf-8 -*-`, без shebang: правило проекта (§11.1).
"""
import argparse
import datetime
import importlib.metadata
import importlib.util
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
OUT_DIR = ROOT / "OUT"
WORK_DIR = ROOT / "build" / "temp"
SPEC_DIR = ROOT / "build" / "spec"
LOG_FILE = OUT_DIR / "build.log"

PY = sys.executable or "python"
SCRIPT_PATH = Path(__file__).resolve()

# Сборка разрешена только на этой версии Python (см. шапку файла).
REQUIRED_PYTHON = (3, 15)
REQUIRED_PYTHON_TEXT = "3.15"

# Метка «этот процесс уже перезапускали». Защита от бесконечного цикла, если
# `py -3.15` найдётся, но поднимет не тот интерпретатор.
RELAUNCH_ENV = "PIXFORGE_BUILD_RELAUNCHED"

APP_SCRIPT = "PixForge.pyw"
APP_NAME = "PixForge"
LAUNCHER_SCRIPT = "PixForge_launcher.pyw"
LAUNCHER_NAME = "PixForge_launcher"

# 3221225786 == 0xC0000142 == STATUS_DLL_INIT_FAILED: процесс PyInstaller
# (или его изолированный подпроцесс) не смог инициализироваться.
EXIT_DLL_INIT_FAILED = 3221225786

# Пакеты Flet, которые обязаны совпадать по версии с самим `flet`.
# module (для импорта) -> dist (для pip).
FLET_SIDECARS = (
    ("flet_desktop", "flet-desktop"),
    ("flet_web", "flet-web"),
)

# `--hidden-import`, которые PyInstaller не всегда выводит из кода сам.
APP_HIDDEN_IMPORTS = (
    "flet.fastapi",     # локальный сервер Flet 1.x (внутри — пакет flet_web)
    "pillow_heif",
    "pillow_avif",
    "openpyxl",
    "fitz",
    "gspread",
)

LAUNCHER_HIDDEN_IMPORTS = ("tkinter",)

# Иконка для .exe. Явный `--icon` — первый вариант; иначе поиск идёт по двум
# местам: корень проекта, затем папка `icon\` (туда файл кладёт заказчик).
# Имена: `<Имя>.ico` для каждой цели, имя папки проекта и общие варианты.
ICON_CANDIDATES = ("icon.ico", "app.ico", "logo.ico")
ICON_DIR = ROOT / "icon"



def _fix_console_encoding():
    """UTF-8 в консоли и в перенаправленном выводе (иначе кракозябры)."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def say(text="", log=None):
    print(text, flush=True)
    if log is not None:
        log.write(text + "\n")
        log.flush()


def find_python_315():
    """Путь к интерпретатору Python 3.15 (через лончер `py -3.15`) или None.

    Команда ровно та, что в задаче: `py -3.15 -c "import sys; print(sys.executable)"`.
    Всё, что не удалось (нет `py`, нет 3.15, мусор в выводе) — просто None.
    """
    cmd = ["py", f"-{REQUIRED_PYTHON_TEXT}", "-c",
           "import sys; print(sys.executable)"]
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    except Exception:
        return None
    if r.returncode != 0:
        return None
    for line in (r.stdout or "").splitlines():
        candidate = line.strip().strip('"')
        if candidate and Path(candidate).exists():
            return candidate
    return None


def relaunch_on_python_315(argv):
    """Проверка интерпретатора САМЫМ первым делом.

    None  — мы уже на Python 3.15, работаем в этом процессе;
    число — код выхода: либо скрипт перезапущен на 3.15 (возвращаем код
             дочернего процесса), либо 3.15 не найден (возвращаем 1).
    """
    _fix_console_encoding()
    if sys.version_info[:2] == REQUIRED_PYTHON:
        return None

    running = sys.version.split()[0]
    if os.environ.get(RELAUNCH_ENV) == "1":
        # Перезапуск уже был, а версия всё равно другая — не зацикливаемся.
        print(f"Для сборки нужен Python {REQUIRED_PYTHON_TEXT}.")
        print(f"Перезапуск не помог: сейчас запущен Python {running} "
              f"({sys.executable}).")
        pause_if_interactive("--no-pause" in argv)
        return 1

    exe = find_python_315()
    if not exe:
        print(f"Для сборки нужен Python {REQUIRED_PYTHON_TEXT}.")
        print(f"Сейчас запущен Python {running} ({sys.executable}).")
        print(f"Python {REQUIRED_PYTHON_TEXT} не найден: "
              f"`py -{REQUIRED_PYTHON_TEXT} -V` не отвечает.")
        print(f"Установите Python {REQUIRED_PYTHON_TEXT} и запустите скрипт снова.")
        pause_if_interactive("--no-pause" in argv)
        return 1

    print(f"Запущен Python {running}, а для сборки нужен "
          f"Python {REQUIRED_PYTHON_TEXT}.")
    print(f"Перезапускаю этот же скрипт через Python {REQUIRED_PYTHON_TEXT}: {exe}")
    print("", flush=True)
    env = child_env()
    env[RELAUNCH_ENV] = "1"
    try:
        return subprocess.call([exe, str(SCRIPT_PATH), *argv], env=env)
    except Exception as ex:
        print(f"Для сборки нужен Python {REQUIRED_PYTHON_TEXT}.")
        print(f"Перезапуск через {exe} не удался: {ex}")
        pause_if_interactive("--no-pause" in argv)
        return 1


def pyinstaller_available():
    try:
        r = subprocess.run([PY, "-c", "import PyInstaller"],
                           capture_output=True, text=True)
        return r.returncode == 0
    except Exception:
        return False


def dist_version(dist):
    """Версия установленного пакета или None."""
    try:
        return importlib.metadata.version(dist)
    except Exception:
        return None


def module_installed(name):
    """Есть ли модуль (без его импорта)."""
    try:
        return importlib.util.find_spec(name) is not None
    except Exception:
        return False


def child_env():
    """Окружение для дочерних процессов.

    Унаследованные PYTHONHOME / PYTHONPATH ломают изолированные подпроцессы
    PyInstaller: те не стартуют и возвращают 3221225786 (0xC0000142,
    STATUS_DLL_INIT_FAILED). Поэтому они снимаются, а кодировка фиксируется.
    """
    env = {k: v for k, v in os.environ.items()
           if k not in ("PYTHONHOME", "PYTHONPATH", "PYTHONSTARTUP")}
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    return env


def report_flet_versions(log):
    """Показать версии flet / flet-desktop / flet-web. Ничего НЕ устанавливает.

    Flet 1.x при старте сравнивает версии этих пакетов и при расхождении сам
    запускает `pip install`; в замороженном .exe pip нет. Поэтому расхождение
    видно здесь, до сборки, — но лечится оно вручную (`pip install` запускает
    человек, а не сборщик: именно этот шаг раньше и подвисал).
    Возвращает True, если сам `flet` в этом интерпретаторе есть.
    """
    flet_ver = dist_version("flet")
    if not flet_ver:
        say("[ОШИБКА] Пакет flet не найден в этом интерпретаторе. Сборщик "
            "ничего не устанавливает — поставьте зависимости заранее "
            "(requirements.txt / PixForge_launcher.pyw).", log)
        return False

    say(f"        flet {flet_ver}", log)
    for module, dist in FLET_SIDECARS:
        have = dist_version(dist)
        if have is None:
            say(f"[!] {dist} не установлен — .exe соберётся без него и, "
                f"скорее всего, не запустится. Нужен {dist}=={flet_ver}.", log)
        elif have != flet_ver:
            say(f"[!] {dist} {have} не совпадает с flet {flet_ver}: Flet может "
                f"полезть в pip уже внутри .exe, а там pip нет. "
                f"Нужен {dist}=={flet_ver}.", log)
        elif not module_installed(module):
            say(f"[!] {dist} {have} установлен, но модуль {module} не "
                f"импортируется.", log)
        else:
            say(f"        {dist} {have} — совпадает с flet {flet_ver}", log)
    return True


def check_pyinstaller(log):
    """Есть ли PyInstaller в текущем интерпретаторе. Ничего НЕ устанавливает."""
    if pyinstaller_available():
        say(f"[3/5] {pyinstaller_version()} уже установлен", log)
        return True
    say("[ОШИБКА] PyInstaller не установлен в этом интерпретаторе — собирать "
        "нечем. Сборщик сам ничего не ставит; установите вручную:", log)
    say(f'        "{PY}" -m pip install pyinstaller', log)
    return False


def collect_all_args(*modules):
    """`--collect-all` для тех пакетов, которые реально установлены."""
    args = []
    for module in modules:
        if module_installed(module):
            args += ["--collect-all", module]
    return args


def icon_names(name):
    """Имена файлов иконки по приоритету: под конкретный `.exe`, под проект,
    затем общие (`icon.ico`, `app.ico`, `logo.ico`)."""
    stems = [name, ROOT.name, "_".join(ROOT.name.split())]
    names = []
    for stem in stems:
        candidate = (stem or "").strip() + ".ico"
        if stem and candidate not in names:
            names.append(candidate)
    for candidate in ICON_CANDIDATES:
        if candidate not in names:
            names.append(candidate)
    return names


def find_icon(name, explicit=None, log=None):
    """Иконка для `.exe` в два этапа (как в наборе `_Project-kit`).

    1. явный `--icon` (путь относительно корня проекта) — если файла нет,
       это ошибка пользователя: предупреждаем и собираем без иконки;
    2. корень проекта: `<Имя>.ico`, `<ИмяПапки>.ico`, `icon.ico`, `app.ico`,
       `logo.ico`;
    3. папка `icon\\` с теми же именами.

    Иконки нет и `--icon` не передан — обычный сценарий: собираем без иконки
    молча. Заглушки и «нарисованные» иконки не создаются.
    """
    if explicit:
        raw = Path(explicit).expanduser()
        path = raw if raw.is_absolute() else ROOT / raw
        if path.is_file():
            return path
        say(f"[!] Иконка не найдена: указан --icon {explicit}, проверен путь "
            f"{path}. Сборка будет выполнена без иконки.", log)
        return None
    for directory in (ROOT, ICON_DIR):
        for candidate in icon_names(name):
            path = directory / candidate
            if path.is_file():
                return path
    return None


def base_args(name, hidden_imports, collect_modules, icon=None):
    """Общие аргументы PyInstaller: onefile + windowed + сбор ресурсов."""
    args = ["--noconfirm", "--clean", "--onefile", "--windowed",
            "--name", name]
    args += collect_all_args(*collect_modules)
    for module in hidden_imports:
        args += ["--hidden-import", module]
    if icon is not None:
        args += ["--icon", str(icon)]
    return args


def app_args(icon_arg=None, log=None):
    """Аргументы для OUT\\\\PixForge.exe.

    `flet_web` собирается целиком (`--collect-all`): именно его отсутствие
    давало `No module named 'flet_web'` в логе и мёртвый .exe.
    """
    modules = ["flet", "flet_desktop", "flet_web"]
    hidden = list(APP_HIDDEN_IMPORTS)
    if not module_installed("flet_web"):
        say("[!] Пакет flet_web не найден — .exe соберётся без локального "
            "сервера Flet и, скорее всего, не запустится.")
    else:
        hidden.append("flet_web")
    return base_args(APP_NAME, hidden, modules,
                     find_icon(APP_NAME, icon_arg, log))


def launcher_args(icon_arg=None, log=None):
    """Аргументы для OUT\\\\PixForge_launcher.exe (tkinter-лончер)."""
    return base_args(LAUNCHER_NAME, LAUNCHER_HIDDEN_IMPORTS, (),
                     find_icon(LAUNCHER_NAME, icon_arg, log))



def ensure_dirs():
    for d in (OUT_DIR, WORK_DIR, SPEC_DIR):
        d.mkdir(parents=True, exist_ok=True)


def pyinstaller_version():
    try:
        r = subprocess.run([PY, "-m", "PyInstaller", "--version"],
                           capture_output=True, text=True)
        return "PyInstaller " + (r.stdout or r.stderr).strip()
    except Exception:
        return "PyInstaller (версию не определить)"


def _run_pyinstaller(cmd, log):
    """Запустить PyInstaller, дописав его вывод в OUT\\build.log."""
    started = time.time()
    with open(LOG_FILE, "a", encoding="utf-8", errors="replace") as raw:
        raw.write("\n" + "=" * 78 + "\n")
        raw.write(f"$ {' '.join(cmd)}\n")
        raw.write("=" * 78 + "\n")
        raw.flush()
        r = subprocess.run(cmd, stdout=raw, stderr=subprocess.STDOUT,
                           cwd=str(ROOT), env=child_env())
    return r.returncode, time.time() - started


def build_one(label, script, name, extra_args, log):
    src = ROOT / script
    target = OUT_DIR / (name + ".exe")
    if not src.exists():
        say(f"[ОШИБКА] Нет файла {src}", log)
        return False
    cmd = [PY, "-m", "PyInstaller", *extra_args,
           "--distpath", str(OUT_DIR),
           "--workpath", str(WORK_DIR),
           "--specpath", str(SPEC_DIR),
           str(src)]
    say(f"[+] {label}: {script}  ->  OUT\\{name}.exe", log)
    say("    команда: " + " ".join(f'"{c}"' if " " in c else c for c in cmd), log)
    if name == APP_NAME:
        say(f"    flet_web в сборке: "
            f"{'да' if '--collect-all flet_web' in ' '.join(cmd) else 'НЕТ'}", log)
    code, spent = _run_pyinstaller(cmd, log)
    if code == EXIT_DLL_INIT_FAILED:
        # 0xC0000142: процесс PyInstaller (или его изолированный подпроцесс)
        # не инициализировался. Один повтор на чистом окружении.
        say(f"[!] PyInstaller упал с кодом 3221225786 (0xC0000142, "
            f"STATUS_DLL_INIT_FAILED) за {spent:.0f} с. Повторяю с чистым "
            f"окружением (без PYTHONHOME/PYTHONPATH, UTF-8)…", log)
        code, spent = _run_pyinstaller(cmd, log)
    if code != 0:
        hint = ""
        if code == EXIT_DLL_INIT_FAILED:
            hint = (" Код 3221225786 = 0xC0000142: не стартует процесс. "
                    "Проверьте, что сборка не запускается из другой копии "
                    "Python (PYTHONHOME/PYTHONPATH) и что антивирус не "
                    "блокирует build\\temp\\*.")
        say(f"[ОШИБКА] PyInstaller вернул код {code} ({spent:.0f} с).{hint} "
            f"Подробности: {LOG_FILE}", log)
        return False
    if not target.exists():
        say(f"[ОШИБКА] {target.name} не появился в OUT. Подробности: {LOG_FILE}", log)

        return False
    size = target.stat().st_size
    say(f"    готово за {spent:.0f} с: OUT\\{target.name} — {size:,} байт".replace(",", " "), log)
    return True

def parse_args(argv):
    p = argparse.ArgumentParser(
        description="Сборка PixForge в EXE (единственный сборщик проекта).",
        add_help=True)
    p.add_argument("--no-install", action="store_true",
                   help="устарело и ни на что не влияет: сборщик больше "
                        "ничего не устанавливает (оставлено для старых команд)")
    p.add_argument("--clean-all", action="store_true",
                   help="удалить build\\temp и build\\spec перед сборкой")
    p.add_argument("--dry-run", action="store_true",
                   help="показать план и выйти, ничего не собирая")
    p.add_argument("--only", choices=("app", "launcher", "both"), default="both",
                   help="что собирать (по умолчанию оба exe)")
    p.add_argument("--no-pause", action="store_true",
                   help="не ждать Enter в конце")
    p.add_argument("--icon", metavar="ФАЙЛ.ico", default=None,
                   help="иконка для .exe; без ключа сборщик ищет её сам — "
                        "сначала в корне проекта, затем в папке icon\\")
    return p.parse_args(argv)



def pause_if_interactive(no_pause):
    if no_pause:
        return
    try:
        if sys.stdin is not None and sys.stdin.isatty():
            input("\nГотово. Нажмите Enter, чтобы закрыть окно…")
    except Exception:
        pass


def print_header(log=None):
    """Шапка сборки: корень, вывод, лог, дата."""
    say("=" * 60, log)
    say(" PixForge — сборка EXE (build_exe.py), версия 1.0", log)
    say(f" Корень : {ROOT}", log)
    say(f" Вывод  : {OUT_DIR}", log)
    say(f" Лог    : {LOG_FILE}", log)
    say(f" Дата   : {datetime.datetime.now():%d.%m.%Y %H:%M:%S}", log)
    say("=" * 60, log)


def main(argv=None):
    _fix_console_encoding()
    args = parse_args(argv if argv is not None else sys.argv[1:])

    # --dry-run идёт ПЕРЕД ensure_dirs(): сухой прогон не создаёт ни одной
    # папки и ни одного файла — ни OUT\, ни build\temp, ни OUT\build.log.
    if args.dry_run:
        print_header()
        say("[dry-run] ничего не собирается и не создаётся. План:")
        if args.only in ("app", "both"):
            say(f"        [проверка] flet / flet-desktop / flet-web — версии должны "
                f"совпадать (flet {dist_version('flet')}, "
                f"flet-desktop {dist_version('flet-desktop')}, "
                f"flet-web {dist_version('flet-web')})")
            say(f"        {APP_SCRIPT} -> OUT\\{APP_NAME}.exe  "
                f"({' + '.join(app_args(args.icon))})")
            icon = find_icon(APP_NAME, args.icon)
            say(f"        иконка: {icon if icon else 'нет (сборка без иконки)'}")
        if args.only in ("launcher", "both"):
            say(f"        {LAUNCHER_SCRIPT} -> OUT\\{LAUNCHER_NAME}.exe  "
                f"({' + '.join(launcher_args(args.icon))})")
        pause_if_interactive(args.no_pause)
        return 0

    ensure_dirs()
    log = open(LOG_FILE, "w", encoding="utf-8", errors="replace")

    print_header(log)

    # Сюда мы попадаем уже на Python 3.15 (иначе скрипт перезапустил бы себя
    # в relaunch_on_python_315). pip внутри сборщика не вызывается вообще.
    say(f"[1/5] Python {sys.version.split()[0]}  ({PY})", log)

    if args.clean_all:
        for d in (WORK_DIR, SPEC_DIR):
            if d.exists():
                say(f"        удаляю {d}", log)
                shutil.rmtree(d, ignore_errors=True)
        ensure_dirs()

    say("[2/5] Проверяю пакеты Flet (flet, flet-desktop, flet-web)…", log)

    if not report_flet_versions(log) and args.only in ("app", "both"):
        say("[ОШИБКА] Flet не установлен в этом интерпретаторе — собирать "
            "нечего. Поставьте зависимости вручную и запустите снова.", log)
        log.close()
        pause_if_interactive(args.no_pause)
        return 1

    if not check_pyinstaller(log):
        log.close()
        pause_if_interactive(args.no_pause)
        return 1

    ok = True
    if args.only in ("app", "both"):
        say("[4/5] Собираю OUT\\PixForge.exe (это долго, 1–5 минут)…", log)
        ok = build_one("PixForge", APP_SCRIPT, APP_NAME,
                       app_args(args.icon, log), log) and ok
    else:
        say("[4/5] Сборка PixForge.exe пропущена (--only launcher)", log)

    if args.only in ("launcher", "both"):
        say("[5/5] Собираю OUT\\PixForge_launcher.exe…", log)
        ok = build_one("Лончер", LAUNCHER_SCRIPT, LAUNCHER_NAME,
                       launcher_args(args.icon, log), log) and ok

    else:
        say("[5/5] Сборка PixForge_launcher.exe пропущена (--only app)", log)

    say("", log)
    if ok:
        say("Готово. Файлы в папке OUT:", log)
        for name in (APP_NAME, LAUNCHER_NAME):
            f = OUT_DIR / (name + ".exe")
            if f.exists():
                say("      " + f.name + f" — {f.stat().st_size:,} байт".replace(",", " "), log)
        say("", log)
        say(f"Лог сборки: {LOG_FILE}", log)
        say("Запуск: OUT\\PixForge_launcher.exe (проверит зависимости) "
            "или OUT\\PixForge.exe", log)
    else:
        say("[ОШИБКА] Сборка завершилась с ошибкой. Смотрите лог:", log)
        say(f"        {LOG_FILE}", log)

    log.close()
    pause_if_interactive(args.no_pause)
    return 0 if ok else 1


if __name__ == "__main__":
    # Самая первая проверка: Python 3.15. Если интерпретатор другой (например,
    # 3.14, с которым связан .py в Проводнике), скрипт сам перезапустит себя
    # на 3.15 и вернёт код уже дочернего процесса. pip не вызывается нигде.
    _exit_code = relaunch_on_python_315(sys.argv[1:])
    if _exit_code is None:
        sys.exit(main())
    sys.exit(_exit_code)

