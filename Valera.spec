# -*- coding: utf-8 -*-
"""Спецификация PyInstaller для «Фотоукладчик Валера».

    pyinstaller --noconfirm --clean Valera.spec
    (или двойной щелчок по build_exe.bat)

Результат — dist/Valera.exe: один файл, оконное приложение без консоли, с логотипом
и версией в свойствах. Внутри только то, что программа реально загружает: Tcl/Tk
(библиотека интерфейса, входит в состав Python), Pillow без AVIF, стандартная
библиотека без setuptools, pydoc и multiprocessing.

Переменные окружения для отладочных сборок:
    VALERA_SPEC_NAME     другое имя файла
    VALERA_SPEC_CONSOLE  1 — с консолью (видны печать и трассировки)
    VALERA_SPEC_ONEDIR   1 — папка dist/<имя>/ вместо одного файла
"""
import os
import sys

# PyInstaller выполняет этот файл как скрипт и подставляет свои имена: каталог со
# spec-файлом, рабочий каталог сборки и классы, которыми описывается приложение.
BUILD = globals()
PROJECT_DIR = BUILD["SPECPATH"]
WORK_DIR = BUILD["workpath"]
Analysis, PYZ, EXE, COLLECT = BUILD["Analysis"], BUILD["PYZ"], BUILD["EXE"], BUILD["COLLECT"]

IS_WIN = sys.platform == "win32"
EXE_NAME = os.environ.get("VALERA_SPEC_NAME") or "Valera"
WITH_CONSOLE = os.environ.get("VALERA_SPEC_CONSOLE") == "1"
ONEDIR = os.environ.get("VALERA_SPEC_ONEDIR") == "1"

# Попадают в сборку из-за условных импортов внутри самих библиотек, программе не нужны.
# PDF программа не открывает, а интерфейс работает на встроенном tkinter: PyMuPDF и Qt
# исключены, чтобы в exe не попало ничего из того, что могло остаться в окружении сборки.
EXCLUDES = [
    "pymupdf", "fitz", "PySide6", "shiboken6", "PyQt5", "PyQt6", "PySide2",
    "setuptools", "pkg_resources", "_distutils_hack",
    "pydoc", "pydoc_data",
    "multiprocessing", "concurrent.futures.process", "concurrent.futures.interpreter",
    "PIL._avif", "PIL.AvifImagePlugin", "PIL._imagingtk", "PIL.ImageTk", "PIL.ImageShow",
    "tkinter.tix", "unittest", "test", "lib2to3",
]


def build_icon():
    """Иконка exe — valera.png во всех размерах, которые показывает Проводник, панель задач
    и Alt-Tab (16…128 px)."""
    try:
        from PIL import Image
        with Image.open(os.path.join(PROJECT_DIR, "valera.png")) as source:
            logo = source.convert("RGBA")
        sizes = {(s, s) for s in (16, 20, 24, 32, 40, 48, 64, 128) if s <= min(logo.size)}
        if max(logo.size) <= 256:
            sizes.add(tuple(logo.size))
        os.makedirs(WORK_DIR, exist_ok=True)
        target = os.path.join(WORK_DIR, "valera.ico")
        with logo:
            logo.save(target, format="ICO", sizes=sorted(sizes))
        return target
    except Exception as exc:
        print(f"Valera.spec: иконка не получилась ({exc!r}), exe будет без своей иконки")
        return None


a = Analysis(
    [os.path.join(PROJECT_DIR, "valera.py")],
    pathex=[PROJECT_DIR],
    binaries=[],
    datas=[(os.path.join(PROJECT_DIR, "valera.png"), ".")],
    hiddenimports=["xlrd", "PIL.JpegImagePlugin", "PIL.PngImagePlugin", "PIL.WebPImagePlugin"],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=EXCLUDES,
    noarchive=False,
)

options = dict(name=EXE_NAME, debug=False, bootloader_ignore_signals=False, strip=False, upx=False,
               console=WITH_CONSOLE)
if IS_WIN:
    icon = build_icon()
    if icon:
        options.update(icon=icon)
    options.update(version=os.path.join(PROJECT_DIR, "version_info.txt"))

pyz = PYZ(a.pure)
if ONEDIR:
    exe = EXE(pyz, a.scripts, exclude_binaries=True, **options)
    coll = COLLECT(exe, a.binaries, a.datas, strip=False, upx=False, name=EXE_NAME)
else:
    exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], **options)
