# -*- coding: utf-8 -*-
"""Проверка стартовой проверки зависимостей PixForge (окно AVIF в .exe).

Что проверяется:

1. В собранном `.exe` (sys.frozen == True) необязательные пакеты не мешают
   старту: окна «неполный набор библиотек» нет, даже если `pillow-avif-plugin`
   не установлен.
2. Обязательные пакеты в `.exe` проверяются по-прежнему: без `flet` приложение
   показывает окно «не хватает библиотек» и выходит с кодом 1.
3. Из исходников (`PixForge.pyw`, sys.frozen нет) поведение прежнее: про
   отсутствующий AVIF окно-предупреждение показывается.
4. Файл `.pixforge_skip_install.json` (список «ставили и не смогли») уважается.

Flet не загружается: из PixForge.pyw исполняется только блок «ЗАВИСИМОСТИ»
(всё до строки `import flet as ft`), а `_msgbox` подменён заглушкой — ни одного
реального диалога скрипт не открывает.
"""
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
SRC = ROOT / "PixForge.pyw"

source = SRC.read_text(encoding="utf-8")
DEPS_BLOCK = source[:source.index("import flet as ft")]
CODE = compile(DEPS_BLOCK, str(SRC), "exec")


def namespace(frozen, installed, skipped, calls):
    """Пространство имён: блок зависимостей + подменённые проверки и окно."""
    ns = {"__name__": "pixforge_dep_check", "__file__": str(SRC)}
    exec(CODE, ns)
    if frozen:
        sys.frozen = True
    else:
        try:
            del sys.frozen
        except AttributeError:
            pass
    ns["_is_installed"] = lambda name: name in installed
    ns["_install_skipped"] = lambda: set(skipped)
    ns["_msgbox"] = lambda text, title="", icon=0x40: calls.append(
        {"title": title, "text": text, "icon": icon}) or True
    return ns


PROBE = namespace(True, set(), (), [])
REQUIRED = [row[0] for row in PROBE["REQUIRED_PACKAGES"]]
CRITICAL = [row[0] for row in PROBE["REQUIRED_PACKAGES"] if row[3]]
OPTIONAL = [row[0] for row in PROBE["REQUIRED_PACKAGES"] if not row[3]]

results = []


def check(scenario, expect_exit, expect_msgbox, expect_optional_missing,
          frozen, installed, skipped=()):
    """Один сценарий: запустить _ensure_dependencies и сверить поведение."""
    calls = []
    ns = namespace(frozen, installed, skipped, calls)
    missed = ns["_missing_packages"]()
    missed_optional = [m for m in missed if not m["critical"]]
    exited = None
    try:
        ns["_ensure_dependencies"]()
    except SystemExit as exit_:
        exited = exit_.code

    problems = []
    if exited != expect_exit:
        problems.append(f"код выхода {exited!r}, ожидался {expect_exit!r}")
    if len(calls) != expect_msgbox:
        problems.append(f"окон {len(calls)}, ожидалось {expect_msgbox}")
    if len(missed_optional) != expect_optional_missing:
        problems.append(f"необязательных в списке {len(missed_optional)}, "
                        f"ожидалось {expect_optional_missing}")
    if calls and expect_msgbox:
        title = calls[0]["title"]
        if expect_exit == 1 and "не хватает библиотек" not in title:
            problems.append(f"заголовок окна {title!r} (ожидался про нехватку)")
        if expect_exit != 1 and "неполный набор" not in title:
            problems.append(f"заголовок окна {title!r} (ожидался про неполный набор)")

    results.append((scenario, problems))
    print(("  OK   " if not problems else "  FAIL ") + scenario)
    for problem in problems:
        print("         " + problem)
    if calls:
        print("         окно: "
              + calls[0]["text"].replace(chr(10), " | ")[:160])


print(f"PixForge: {SRC}")
print(f"обязательные: {', '.join(CRITICAL)}")
print(f"необязательные: {', '.join(OPTIONAL)}")
print("")

everything = set(REQUIRED)
critical_only = set(CRITICAL)
without_avif = everything - {"pillow_avif"}

print("Сценарии:")
# 1. .exe, все обязательные на месте, AVIF нет — старт без окна.
check("exe (sys.frozen): обязательные есть, pillow_avif нет — окна нет",
      expect_exit=None, expect_msgbox=0, expect_optional_missing=0,
      frozen=True, installed=critical_only)
# 2. .exe, на месте вообще только обязательные — тоже тишина.
check("exe (sys.frozen): из необязательных нет ничего — окна нет",
      expect_exit=None, expect_msgbox=0, expect_optional_missing=0,
      frozen=True, installed=critical_only)
# 3. .exe без обязательного пакета — окно и выход с кодом 1, как раньше.
check("exe (sys.frozen): нет обязательного flet — окно и выход с кодом 1",
      expect_exit=1, expect_msgbox=1, expect_optional_missing=0,
      frozen=True, installed=critical_only - {"flet"})
# 4. Исходники: про отсутствующий AVIF предупреждаем, как раньше.
check("исходники (не frozen): pillow_avif нет — окно-предупреждение",
      expect_exit=None, expect_msgbox=1, expect_optional_missing=1,
      frozen=False, installed=without_avif)
# 5. Исходники: пакет в .pixforge_skip_install.json — окна нет.
check("исходники (не frozen): pillow-avif-plugin в skip-файле — окна нет",
      expect_exit=None, expect_msgbox=0, expect_optional_missing=0,
      frozen=False, installed=without_avif,
      skipped=("pillow-avif-plugin",))

print("")
print("Статическая проверка механизма отказа формата:")
static = {
    "OUTPUT_REQUIRED_LIB объявлен": 'OUTPUT_REQUIRED_LIB = {"avif"' in source,
    "формат проверяется в _start_work": "_is_installed(imp)" in source,
    "подсказка про пакет в _start_work": "нужен пакет: " in source,
}
for key, value in static.items():
    print(("  OK   " if value else "  FAIL ") + key)
    results.append((key, [] if value else ["не найдено в исходнике"]))

failed = [name for name, problems in results if problems]
print("")
print("ИТОГ:", "OK — в .exe окна про необязательные библиотеки нет, "
               "обязательные проверяются"
      if not failed else "ПРОБЛЕМА: " + "; ".join(failed))
sys.exit(0 if not failed else 1)
