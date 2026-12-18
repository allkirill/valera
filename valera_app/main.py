"""Точка входа: создаёт окно tkinter и запускает цикл событий."""
import gc
import sys
import threading
import traceback

from valera_app import __version__
from valera_app import runtime
from valera_app.runtime import LOGGER


def global_exception_handler(exc_type, exc_value, exc_traceback) -> None:
    """sys.excepthook: показывает ошибку пользователю и пишет её в лог."""
    try:
        message = "".join(traceback.format_exception(exc_type, exc_value, exc_traceback))
        LOGGER.critical(message)
        from tkinter import messagebox
        shown = message if len(message) <= 1500 else "…" + message[-1500:]
        messagebox.showerror("Критическая ошибка", f"Произошла ошибка:\n\n{shown}\n\nПодробности в логе.")
    except Exception as e:
        print(f"Exception in global exception handler: {e}")


def run_app() -> int:
    import tkinter as tk

    from valera_app.ui import MainWindow, enable_dpi_awareness
    runtime.trace_startup("tkinter импортирован")

    threading.excepthook = runtime.log_thread_exception
    sys.excepthook = global_exception_handler
    runtime.setup_logging()
    enable_dpi_awareness()
    root = tk.Tk()
    # Ошибка в обработчике щелчка или таймера иначе уходит только в консоль, которой у exe нет
    root.report_callback_exception = global_exception_handler
    runtime.trace_startup("окно создано")
    window = MainWindow(root)
    runtime.trace_startup("окно показано")
    root.mainloop()
    del window, root
    # Окно связано циклом ссылок со своими элементами. Tcl-интерпретатор должен умереть в потоке,
    # который его создал: собранный сборщиком мусора в ещё живом потоке загрузок, он роняет процесс
    gc.collect()
    return 0


def main() -> int:
    runtime.prepare_frozen_paths()
    runtime.trace_startup(f"старт: версия {__version__}, python {sys.version.split()[0]}, frozen={runtime.IS_FROZEN}")

    # Окно и сообщения об ошибках показывает Tk, консоль не нужна; при запуске из исходников
    # она остаётся — по ней видны печать и трассировки
    if sys.platform == "win32" and runtime.IS_FROZEN:
        try:
            import ctypes
            ctypes.windll.kernel32.FreeConsole()
        except Exception:
            pass

    try:
        return run_app()
    except Exception as exc:
        # Сбой до появления окна иначе никто не увидит: у оконного exe нет консоли
        LOGGER.critical("Startup failure", exc_info=True)
        runtime.fatal_startup_error(runtime.startup_failure_text(exc, runtime.write_crash_report()))
        return 1
