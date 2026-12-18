"""Запуск приложения: пути к ресурсам, логирование, crash-отчёты. Модулю не нужен графический интерфейс."""
import logging
import os
import platform
import sys
import threading
import time
import traceback
from logging.handlers import RotatingFileHandler

from valera_app import APP_DIR_NAME, APP_NAME, ORG_NAME, __version__
from valera_app.config import Defaults

IS_FROZEN = bool(getattr(sys, "frozen", False))

# Ресурсы (valera.png) лежат в корне проекта; в собранном exe PyInstaller кладёт их
# в каталог распаковки — это тот же родительский каталог пакета.
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

LOGGER = logging.getLogger("Valera")
LOGGER.setLevel(logging.DEBUG)


def resource_path(*parts: str) -> str:
    return os.path.join(BASE_DIR, *parts)


def exe_dir() -> str:
    """Каталог, откуда запущена программа; в него пишутся crash-отчёты."""
    if IS_FROZEN:
        return os.path.dirname(os.path.abspath(sys.executable))
    return BASE_DIR


def prepare_frozen_paths() -> None:
    """В режиме PyInstaller-exe добавляет каталог распаковки (sys._MEIPASS)
    в пути поиска DLL: там лежат библиотеки Python, Tcl/Tk и Pillow."""
    if IS_FROZEN:
        base = getattr(sys, "_MEIPASS", "") or os.path.dirname(os.path.abspath(sys.executable))
        os.environ["PATH"] = base + os.pathsep + os.environ.get("PATH", "")
        if sys.platform == "win32":
            try:
                os.add_dll_directory(base)
            except Exception:
                pass


def fatal_startup_error(text: str) -> None:
    """Показывает ошибку запуска, когда собственного окна ещё нет: системное окно
    (у оконного exe нет даже консоли) и, если консоль есть, печать в stderr."""
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, text, f"{APP_NAME} — ошибка запуска", 0x10)
        except Exception:
            pass
    # В оконном exe потоков вывода нет (None); print(file=None) ушёл бы в stdout
    if sys.stderr is not None:
        try:
            print(text, file=sys.stderr)
        except Exception:
            pass


def startup_failure_text(exc: BaseException, report: str) -> str:
    """Текст для fatal_startup_error(): что случилось, где подробности и что проверить."""
    lines = ["Программа не смогла запуститься.", "", f"Ошибка: {exc.__class__.__name__}: {exc}"]
    if isinstance(exc, ImportError):
        lines += [
            "",
            "Если ошибка про tkinter, Tk или DLL: проверьте, что антивирус не удалил часть файлов программы. "
            "При запуске из исходников переустановите Python — в установщике должна быть включена "
            "галочка «tcl/tk and IDLE».",
        ]
    if report:
        lines += ["", f"Подробности: {report}"]
    try:
        lines += ["", f"Журнал запуска: {startup_log_path()}"]
    except Exception:
        pass
    return "\n".join(lines)


def startup_log_path() -> str:
    return os.path.join(log_dir(), "startup.log")


def trace_startup(step: str) -> None:
    """Журнал запуска: отмечает пройденные шаги. Если программа молча закрылась,
    последняя запись показывает, на каком шаге это произошло."""
    try:
        directory = log_dir()
        os.makedirs(directory, exist_ok=True)
        with open(os.path.join(directory, "startup.log"), "a", encoding="utf-8") as f:
            f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')}  {step}\n")
    except Exception:
        pass


def log_dir() -> str:
    if sys.platform == "win32":
        base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Roaming")
    elif sys.platform == "darwin":
        base = os.path.join(os.path.expanduser("~"), "Library", "Application Support")
    else:
        base = os.environ.get("XDG_DATA_HOME") or os.path.join(os.path.expanduser("~"), ".local", "share")
    return os.path.join(base, ORG_NAME, APP_DIR_NAME, "logs")


def setup_logging() -> None:
    """Подключает ротацию лог-файла; недоступный каталог не должен мешать запуску."""
    try:
        directory = log_dir()
        os.makedirs(directory, exist_ok=True)
        if not any(isinstance(h, RotatingFileHandler) for h in LOGGER.handlers):
            handler = RotatingFileHandler(
                os.path.join(directory, "valera.log"),
                maxBytes=Defaults.LOG_MAX_BYTES, backupCount=Defaults.LOG_BACKUP_COUNT, encoding="utf-8"
            )
            handler.setFormatter(logging.Formatter(
                "%(asctime)s [%(levelname)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S"
            ))
            LOGGER.addHandler(handler)
        LOGGER.info("Валера %s запущен: python %s, frozen=%s", __version__, sys.version.split()[0], IS_FROZEN)
    except Exception as e:
        LOGGER.warning("Лог-файл недоступен: %s", e)


def log_thread_exception(args: threading.ExceptHookArgs) -> None:
    """threading.excepthook: ошибка в фоновом потоке попадает в лог, а не теряется."""
    LOGGER.error(
        "Uncaught exception in thread %s", getattr(args.thread, "name", "?"),
        exc_info=(args.exc_type, args.exc_value, args.exc_traceback),
    )


def write_crash_report(exc_info=None, context: str = "") -> str:
    """Записывает подробный crash-отчёт в текстовый файл рядом с программой
    (если каталог не доступен на запись — в домашний каталог)."""
    try:
        report_dir = exe_dir()
        try:
            test_path = os.path.join(report_dir, "_test_write.tmp")
            with open(test_path, "w") as f:
                f.write("test")
            os.remove(test_path)
        except Exception:
            report_dir = os.path.expanduser("~")

        report_path = os.path.join(report_dir, f"valera_crash_{time.strftime('%Y%m%d_%H%M%S')}.txt")

        lines = [
            "=" * 70,
            "VALERA CRASH REPORT",
            "=" * 70,
            f"Версия:          {__version__}",
            f"Время:           {time.strftime('%Y-%m-%d %H:%M:%S')}",
            f"Контекст:        {context or '(не указан)'}",
            f"Python:          {sys.version}",
            f"Платформа:       {sys.platform}",
        ]
        try:
            lines.append(f"ОС:              {platform.platform()}")
            lines.append(f"Архитектура:     {platform.machine()}")
        except Exception:
            pass
        try:
            import tkinter
            lines.append(f"Tk:              {tkinter.TkVersion}")
        except Exception:
            pass

        lines += ["", "-" * 70, "ТЕКУЩАЯ РАБОТА", "-" * 70]
        try:
            lines.append(f"cwd:             {os.getcwd()}")
        except Exception:
            pass

        lines += ["", "-" * 70, "TRACEBACK", "-" * 70]
        if exc_info is not None:
            exc_type, exc_value, tb = exc_info
            lines.append("".join(traceback.format_exception(exc_type, exc_value, tb)))
        else:
            lines.append(traceback.format_exc())
        lines += ["", "-" * 70, "ЗАВЕРШЕНО", "-" * 70]

        with open(report_path, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))

        LOGGER.critical("Crash report written to: %s", report_path)
        return report_path
    except Exception as e:
        LOGGER.critical("Failed to write crash report: %s", e)
        return ""
