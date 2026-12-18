"""Интерфейс: тема и шрифты, логотип, элементы окна, полоса прогресса, диалоги,
перетаскивание файлов и главное окно. Всё на встроенном в Python tkinter/ttk."""
import ctypes
import io
import os
import queue
import re
import sys
import tkinter as tk
import webbrowser
from tkinter import filedialog, font as tkfont, messagebox, ttk

from PIL import Image as PILImage, ImageDraw

from valera_app import APP_NAME
from valera_app import settings as settings_store
from valera_app.config import (
    ALIGN_HEIGHT,
    Defaults,
    FOLDER_SORT_ALPHABET,
    FOLDER_SORT_EXCEL,
    LOG_ERROR,
    LOG_INFO,
    LOG_OK,
    LOG_SYSTEM,
    LOG_WARN,
    RENAME_BY_ARTICLE,
    RENAME_ORIGINAL,
    SOURCE_EXCEL,
    SOURCE_FOLDER,
    AppSettings,
)
from valera_app.runtime import log_dir, resource_path
from valera_app.utils import generate_columns, is_excel_locked
from valera_app.worker import Worker

# ============================================================================
# Вид окна: системная тема, шрифты и размеры с учётом масштаба экрана
# ============================================================================
WINDOW_BG = "#F0F0F0"            # фон окна — как у стандартных окон Windows
START_BUTTON = "#4CA3E0"
START_BUTTON_HOVER = "#3C93D0"
CANCEL_BUTTON = "#E74C3C"
LINK = "#4CA3E0"
HELP = "blue"
PLACEHOLDER = "gray"
TOOLTIP_BG = "#FFFFDC"

BASE_SCALING = 96 / 72           # «tk scaling» при обычном масштабе экрана (100 %)
_scale = [1.0]


def enable_dpi_awareness() -> None:
    """На Windows с масштабированием (125 %, 150 % …) окно останется чётким, а не размытым:
    процесс заявляет, что сам учитывает масштаб системного монитора."""
    if sys.platform != "win32":
        return
    try:
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)     # Windows 8.1 и новее
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()          # Windows Vista и новее
    except Exception:
        pass


def apply_theme(root: tk.Misc) -> None:
    """Родная тема Windows (vista): элементы выглядят как в остальных программах системы."""
    style = ttk.Style(root)
    preferred = ("vista",) if sys.platform == "win32" else ()
    for name in preferred + ("clam", "default"):
        if name in style.theme_names():
            style.theme_use(name)
            break
    if sys.platform != "win32":  # на Windows фон задаёт сама тема
        for item in (".", "TFrame", "TLabel", "TLabelframe", "TLabelframe.Label", "TCheckbutton"):
            style.configure(item, background=WINDOW_BG)
    _scale[0] = float(root.tk.call("tk", "scaling")) / BASE_SCALING


def px(value: float) -> int:
    """Размер в пикселях при масштабе 100 % — в пиксели экрана с его масштабом."""
    return round(value * _scale[0])


def fonts(root: tk.Misc) -> dict:
    """Шрифты окна: обычный (Segoe UI 9 на Windows) и производные от него."""
    base = tkfont.nametofont("TkDefaultFont", root=root)
    bold = base.copy()
    bold.configure(weight="bold")
    return {"base": base, "bold": bold}


# ============================================================================
# Логотип Валеры: берётся из valera.png, а если файла нет — рисуется примитивами
# ============================================================================
LOGO_FILE = "valera.png"


def load_logo(size: int) -> PILImage.Image:
    """Квадратный логотип заданного размера в пикселях (RGBA)."""
    size = max(1, int(size))
    try:
        with PILImage.open(resource_path(LOGO_FILE)) as source:
            logo = source.convert("RGBA")
    except Exception:
        logo = _draw_fallback(size)
    if logo.size != (size, size):
        logo = logo.resize((size, size), PILImage.LANCZOS)
    return logo


def logo_png(size: int) -> bytes:
    """Логотип в PNG — так его принимает tkinter.PhotoImage."""
    buffer = io.BytesIO()
    load_logo(size).save(buffer, format="PNG")
    return buffer.getvalue()


def create_valera_photo(master, size: int):
    """Логотип для окна; масштаб экрана учитывается автоматически."""
    from tkinter import PhotoImage
    return PhotoImage(data=logo_png(px(size)), master=master)


def set_window_icon(root) -> None:
    """Значок в заголовке и на панели задач во всех размерах, которые запросит система."""
    from tkinter import PhotoImage
    photos = [PhotoImage(data=logo_png(px(size)), master=root) for size in (16, 24, 32, 48, 64)]
    root.iconphoto(True, *photos)
    root.valera_icon_photos = photos  # Tk показывает картинку, только пока жив её объект PhotoImage


def _draw_fallback(size: int) -> PILImage.Image:
    s = size / 50.0
    pen = lambda width: max(1, int(width * s))
    image = PILImage.new("RGBA", (size, int(size * 1.1)), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)

    def box(kind, coords, fill, outline=None, radius=0):
        coords = [int(value * s) for value in coords]
        outline = outline and {"outline": outline, "width": pen(outline[1])}
        if kind == "rect":
            draw.rounded_rectangle(coords[:4], radius=radius and int(radius * s), fill=fill, **(outline or {}))
        else:
            draw.ellipse(coords[:4], fill=fill, **(outline or {}))

    box("rect", (10, 1, 40, 13), (255, 193, 7), (230, 160, 0), 4)          # коробка на спине
    box("rect", (7, 10, 43, 14), (255, 193, 7), (230, 160, 0))
    box("ellipse", (14, 12, 36, 32), (255, 224, 189), (210, 180, 150))     # голова
    for x in (19, 28):                                                       # глаза
        box("ellipse", (x, 20, x + 3, 23), (50, 50, 50))
        box("ellipse", (x + 1, 20, x + 2.5, 21.5), (255, 255, 255))
    draw.arc([int(20 * s), int(25 * s), int(30 * s), int(31 * s)], 0, 180,
             fill=(180, 100, 80), width=pen(1.5))                            # улыбка
    box("rect", (16, 32, 34, 47), (76, 163, 224), (50, 130, 190), 2)       # рубашка
    box("rect", (8, 34, 16, 39), (76, 163, 224), (50, 130, 190))           # руки
    box("rect", (34, 34, 42, 39), (76, 163, 224), (50, 130, 190))
    box("ellipse", (6, 33, 12, 39), (255, 224, 189), (210, 180, 150))      # кисти
    box("ellipse", (38, 33, 44, 39), (255, 224, 189), (210, 180, 150))
    box("rect", (17, 46, 24, 53), (90, 90, 90), (60, 60, 60))              # ботинки
    box("rect", (26, 46, 33, 53), (90, 90, 90), (60, 60, 60))
    box("rect", (15, 51, 24, 55), (70, 50, 30), radius=2)
    box("rect", (26, 51, 35, 55), (70, 50, 30), radius=2)
    return image


# ============================================================================
# Элементы окна: метка с сокращением длинного текста, подсказки, ссылки, поля
# ============================================================================
LETTERS_ONLY = re.compile(r"[A-Za-z]{0,3}")


def entry_text(entry) -> str:
    return entry.get()


def set_entry(entry, text: str) -> None:
    entry.delete(0, "end")
    entry.insert(0, text)
    entry.icursor("end")


def digits_only(value: str) -> bool:
    return value == "" or value.isdecimal()


def column_combo(master, values, default: str, width: int) -> ttk.Combobox:
    """Колонка Excel: в поле допускаются только латинские буквы (до трёх), иначе индекс сломается."""
    combo = ttk.Combobox(master, values=values, width=width)
    combo.set(default)
    combo.configure(validate="key", validatecommand=(master.register(lambda text: LETTERS_ONLY.fullmatch(text) is not None), "%P"))
    return combo


def number_entry(master, text: str, width: int) -> ttk.Entry:
    entry = ttk.Entry(master, width=width, justify="right", validate="key")
    entry.configure(validatecommand=(master.register(digits_only), "%P"))
    entry.insert(0, text)
    return entry


def set_checked(checkbox: ttk.Checkbutton, checked: bool) -> None:
    checkbox.state(["!alternate", "selected"] if checked else ["!alternate", "!selected"])


def is_checked(checkbox: ttk.Checkbutton) -> bool:
    return bool(checkbox.instate(["selected"]))


class ElidedLabel(ttk.Label):
    """Однострочная метка: не поместившийся текст сокращается в середине, полное — в подсказке."""

    def __init__(self, master, text: str = "", **kwargs):
        kwargs.setdefault("width", 1)      # метка не должна растягивать окно: место ей даёт колонка
        kwargs.setdefault("anchor", "w")
        super().__init__(master, **kwargs)
        self._text = ""
        self._shown = None
        self._font = tkfont.Font(root=master, font=kwargs.get("font", "TkDefaultFont"))
        self._tooltip = ToolTip(self, self.text)
        self.bind("<Configure>", self._on_resize, add="+")
        self.set_text(text)

    def set_text(self, text: str) -> None:
        self._text = text
        self._elide()

    def text(self) -> str:
        return self._text

    def set_placeholder(self, text: str) -> None:
        self.configure(foreground=PLACEHOLDER)
        self.set_text(text)

    def set_value(self, text: str) -> None:
        self.configure(foreground="")
        self.set_text(text)

    def _on_resize(self, _event=None) -> None:
        self._elide()

    def _elide(self) -> None:
        text = self._text
        width = self.winfo_width()
        if width > 1 and self._font.measure(text) > width:
            kept = self._fitting_length(text, width)
            head = kept // 2
            text = text[:head] + "…" + text[len(text) - (kept - head):]
        if text != self._shown:
            self._shown = text
            self.configure(text=text)

    def _fitting_length(self, text: str, width: int) -> int:
        """Сколько символов исходного текста (плюс «…» в середине) помещается в ширину width."""
        low, high = 0, len(text)
        while low < high:
            middle = (low + high + 1) // 2
            head = middle // 2
            candidate = text[:head] + "…" + text[len(text) - (middle - head):]
            if self._font.measure(candidate) <= width:
                low = middle
            else:
                high = middle - 1
        return low


class ToolTip:
    """Подсказка: появляется через полсекунды после наведения и остаётся, пока курсор на элементе."""

    def __init__(self, widget, text):
        self.widget = widget
        self.text = text                      # строка или функция, возвращающая строку
        self._after = None
        self._window = None
        widget.bind("<Enter>", self._schedule, add="+")
        widget.bind("<Leave>", self._hide, add="+")
        widget.bind("<ButtonPress>", self._hide, add="+")

    def _schedule(self, _event=None) -> None:
        self._hide()
        self._after = self.widget.after(500, self._show)

    def _show(self) -> None:
        self._after = None
        text = self.text() if callable(self.text) else self.text
        if not text:
            return
        widget = self.widget
        x = widget.winfo_rootx() + px(12)
        y = widget.winfo_rooty() + widget.winfo_height() + px(4)
        self._window = window = tk.Toplevel(widget)
        window.wm_overrideredirect(True)
        window.wm_geometry(f"+{x}+{y}")
        label = tk.Label(window, text=text, justify="left", background=TOOLTIP_BG, relief="solid",
                         borderwidth=1, font=fonts(widget)["base"])
        label.pack(ipadx=px(6), ipady=px(2))

    def _hide(self, _event=None) -> None:
        if self._after is not None:
            self.widget.after_cancel(self._after)
            self._after = None
        if self._window is not None:
            self._window.destroy()
            self._window = None


class LinkLabel(ttk.Label):
    """Надпись-ссылка: по щелчку открывает адрес в браузере или делает действие command."""

    def __init__(self, master, text: str, url: str = "", command=None, **kwargs):
        kwargs.setdefault("foreground", LINK)
        kwargs.setdefault("cursor", "hand2")
        super().__init__(master, text=text, **kwargs)
        self.url = url
        self.command = command
        self.bind("<Button-1>", self._activate)

    def _activate(self, _event=None) -> None:
        try:
            if self.command is not None:
                self.command()
            elif self.url:
                webbrowser.open(self.url)
        except Exception:
            pass


class HelpLabel(ttk.Label):
    """Синяя буква «i»: по щелчку показывает справку."""

    def __init__(self, master, on_click, **kwargs):
        kwargs.setdefault("foreground", HELP)
        kwargs.setdefault("cursor", "hand2")
        super().__init__(master, text="i", **kwargs)
        bold = fonts(master)["bold"].copy()
        bold.configure(size=-px(16))
        self.configure(font=bold)
        self.bind("<Button-1>", lambda _event: on_click())


# ============================================================================
# Полоса прогресса, которую «тащит» Валера
# ============================================================================
TRACK_TOP = 28
TRACK_HEIGHT = 18
TRACK_MARGIN = 55
VALERA_HALF = Defaults.PROGRESS_VALERA_SIZE // 2
VALERA_BOTTOM_OFFSET = 28   # на столько пикселей Валера заезжает ниже верха полосы
TRACK_FILL = "#4CA3E0"
TRACK_FILL_LIGHT = "#82D2FF"
TRACK_EMPTY = "#DCDCDC"
TRACK_EDGE = "#C8C8C8"


class ValeraProgressWidget(tk.Canvas):
    def __init__(self, master):
        super().__init__(master, height=px(70), highlightthickness=0, background=WINDOW_BG)
        self._value = 0
        self._valera = create_valera_photo(self, Defaults.PROGRESS_VALERA_SIZE)
        self.bind("<Configure>", lambda _event: self._redraw(), add="+")

    def set_value(self, value: int) -> None:
        self._value = max(0, min(100, value))
        self._redraw()

    def _redraw(self) -> None:
        self.delete("all")
        width = self.winfo_width()
        if width <= 1:
            return
        top, height, margin = px(TRACK_TOP), px(TRACK_HEIGHT), px(TRACK_MARGIN)
        left, right = margin, width - margin
        half = self._valera.width() // 2

        self._rounded_rectangle(left, top, right, top + height, fill=TRACK_EMPTY, outline=TRACK_EDGE)
        if self._value > 0:
            fill_right = min(right, left + max(int((right - left) * (self._value / 100.0)), height))
            self._rounded_rectangle(left, top, fill_right, top + height, fill=TRACK_FILL, outline=TRACK_FILL)
            self._rounded_rectangle(left + 2, top + 2, fill_right - 2, top + height // 2,
                                    fill=TRACK_FILL_LIGHT, outline=TRACK_FILL_LIGHT)

        valera_x = max(left - half, min(left + int((right - left) * (self._value / 100.0)) - half, right - half))
        self.create_image(valera_x, top - px(VALERA_BOTTOM_OFFSET), image=self._valera, anchor="nw")
        bold = fonts(self)["bold"].copy()
        bold.configure(size=-px(13))
        self.create_text(width // 2, top + height + px(14), text=f"Валера тащит: {self._value}%",
                         fill="#505050", font=bold)

    def _rounded_rectangle(self, x1, y1, x2, y2, **kwargs) -> None:
        """Прямоугольник со скруглёнными углами: восьмиугольник со сглаженными сторонами."""
        radius = (y2 - y1) / 2
        points = (x1 + radius, y1, x2 - radius, y1, x2, y1, x2, y1 + radius, x2, y2 - radius, x2, y2,
                  x2 - radius, y2, x1 + radius, y2, x1, y2, x1, y2 - radius, x1, y1 + radius, x1, y1)
        self.create_polygon(points, smooth=True, **kwargs)


# ============================================================================
# Вспомогательные окна: справка и сведения об авторе
# ============================================================================
AUTHOR_LINKS = (
    ("Гитхаб автора", "https://github.com/allkirill"),
    ("Еще несколько решений", "https://metamarked.ru"),
)
AUTHOR_SLOGAN = "Фотоукладчик Валера всегда на связи"


def show_instruction(parent, text: str) -> None:
    messagebox.showinfo("Инструкция", text, parent=parent)


def create_author_dialog(parent) -> tk.Toplevel:
    dialog = tk.Toplevel(parent)
    dialog.withdraw()
    dialog.title("Автор")
    dialog.resizable(False, False)
    dialog.transient(parent)
    column = ttk.Frame(dialog, padding=(px(20), px(20), px(20), px(15)))
    column.pack(fill="both", expand=True)
    bold = fonts(dialog)["bold"]

    logo = ttk.Label(column)
    logo.valera_photo = create_valera_photo(dialog, 40)
    logo.configure(image=logo.valera_photo, anchor="center")
    logo.pack(pady=(0, px(12)))
    for text, url in AUTHOR_LINKS:
        LinkLabel(column, text=f"{text}: {url.removeprefix('https://')}", url=url).pack(pady=px(2))
    ttk.Label(column, text=AUTHOR_SLOGAN, foreground=START_BUTTON, font=bold).pack(pady=(px(6), px(12)))
    close = ttk.Button(column, text="Закрыть", command=dialog.destroy, width=12)
    close.pack()

    dialog.update_idletasks()
    width, height = dialog.winfo_reqwidth(), max(dialog.winfo_reqheight(), px(220))
    left = parent.winfo_rootx() + (parent.winfo_width() - width) // 2
    top = parent.winfo_rooty() + (parent.winfo_height() - height) // 2
    dialog.geometry(f"{max(width, px(380))}x{height}+{left}+{top}")
    dialog.deiconify()
    return dialog


def show_author(parent) -> None:
    dialog = create_author_dialog(parent)
    dialog.grab_set()
    dialog.bind("<Escape>", lambda _event: dialog.destroy())
    dialog.focus_set()
    parent.wait_window(dialog)


# ============================================================================
# Перетаскивание файла на окно в Windows (Drag and Drop через WinAPI)
# ============================================================================
WM_DROPFILES = 0x0233
GA_ROOT = 2
GWLP_WNDPROC = -4

_keep_alive = {}   # ссылка на процедуру окна должна жить, пока жив окно, иначе Python её удалит


def dropped_paths(shell, hdrop) -> list:
    """Пути сброшенных файлов по дескриптору WM_DROPFILES."""
    count = shell.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
    paths = []
    for index in range(count):
        length = shell.DragQueryFileW(hdrop, index, None, 0)
        buffer = ctypes.create_unicode_buffer(length + 1)
        shell.DragQueryFileW(hdrop, index, buffer, length + 1)
        paths.append(buffer.value)
    shell.DragFinish(hdrop)
    return paths


def enable_drop(root, callback) -> bool:
    """Файл, брошенный на окно, передаётся в callback(пути). True, если перетаскивание работает.
    Работает только в 64-битном Python на Windows; в остальных случаях просто отключено."""
    if sys.platform != "win32" or ctypes.sizeof(ctypes.c_void_p) != 8:
        return False
    try:
        from ctypes import wintypes

        lresult = ctypes.c_ssize_t
        hwnd_type = ctypes.c_void_p
        wndproc = ctypes.WINFUNCTYPE(lresult, hwnd_type, ctypes.c_uint, ctypes.c_size_t, ctypes.c_ssize_t)
        user, shell = ctypes.windll.user32, ctypes.windll.shell32
        # Типы аргументов WinAPI: с неверными размерами аргументов программа падала бы
        user.GetAncestor.argtypes, user.GetAncestor.restype = [hwnd_type, ctypes.c_uint], hwnd_type
        user.SetWindowLongPtrW.argtypes, user.SetWindowLongPtrW.restype = [hwnd_type, ctypes.c_int, lresult], lresult
        user.CallWindowProcW.argtypes, user.CallWindowProcW.restype = (
            [wndproc, hwnd_type, ctypes.c_uint, ctypes.c_size_t, ctypes.c_ssize_t], lresult)
        user.DefWindowProcW.argtypes, user.DefWindowProcW.restype = (
            [hwnd_type, ctypes.c_uint, ctypes.c_size_t, ctypes.c_ssize_t], lresult)
        shell.DragAcceptFiles.argtypes = [hwnd_type, wintypes.BOOL]
        shell.DragQueryFileW.argtypes, shell.DragQueryFileW.restype = (
            [wintypes.HANDLE, ctypes.c_uint, wintypes.LPWSTR, ctypes.c_uint], ctypes.c_uint)
        shell.DragFinish.argtypes = [wintypes.HANDLE]

        window = user.GetAncestor(root.winfo_id(), GA_ROOT)
        if not window:
            return False
        previous = [None]   # прежняя процедура окна: Tk продолжает получать все остальные сообщения

        def window_proc(handle, message, wparam, lparam):
            if message == WM_DROPFILES:
                paths = dropped_paths(shell, wparam)
                root.after(0, lambda: callback(paths))   # Tk обработает в своём цикле, не внутри процедуры окна
                return 0
            if previous[0] is None:
                return user.DefWindowProcW(handle, message, wparam, lparam)
            return user.CallWindowProcW(wndproc(previous[0]), handle, message, wparam, lparam)

        procedure = wndproc(window_proc)
        previous[0] = user.SetWindowLongPtrW(window, GWLP_WNDPROC, ctypes.cast(procedure, ctypes.c_ssize_t))
        shell.DragAcceptFiles(window, True)
        _keep_alive[window] = (procedure, root)

        def forget(event):
            if event.widget is root:   # событие приходит и для каждого дочернего элемента
                _keep_alive.pop(window, None)
        root.bind("<Destroy>", forget)
        return True
    except Exception:
        return False


# ============================================================================
# Главное окно: источник, размер и формат, бегущая строка, прогресс и запуск
# ============================================================================
EXCEL_FILTER = [("Excel", ("*.xlsx", "*.xls"))]
WATERMARK_FILTER = [("Изображения", ("*.png", "*.jpg", "*.jpeg", "*.webp"))]
STATUS_COLORS = {LOG_INFO: "#444444", LOG_OK: "#1E7B34", LOG_WARN: "#9A6200", LOG_ERROR: "#C62828", LOG_SYSTEM: "#1A4F7A"}
WINDOW_SIZE = (760, 460)
MIN_WINDOW_SIZE = (720, 400)
POLL_MS = 40             # как часто окно забирает события из потока обработки
START_TEXT, PAUSE_TEXT, RESUME_TEXT, CANCEL_TEXT = "ЗАПУСТИТЬ", "ПАУЗА", "ПРОДОЛЖИТЬ", "Отменить"
SSL_HELP = "Отключите, если ошибки SSL в корпоративной сети."


def instruction_text() -> str:
    """Текст кнопки «i»: как пользоваться и где искать подробности."""
    return (
        "1. Выберите источник: Excel со ссылками на фото или папку с фото.\n"
        "2. Укажите, куда сохранить результат (по умолчанию — Рабочий стол).\n"
        "3. Задайте размер и формат и нажмите ЗАПУСТИТЬ.\n"
        "\n"
        "По Excel программа скачает ссылки из заданных колонок видимых листов (скрытые листы\n"
        "пропускаются) и сложит готовые фото в папку с именем прайса: внутри папки листов,\n"
        "в них папки артикулов. Скачанные исходники — временные, они удаляются.\n"
        "Отчёт записывается в сам прайс: зелёная ячейка — готово, жёлтая — фото пришлось\n"
        "увеличить сильнее заданного предела, красная — ошибка. Прайс, который нельзя\n"
        "переписать без потерь (старый .xls, диаграммы, картинки, макросы) или который занят\n"
        "другой программой, не меняется — отчёт ложится рядом копией «Отчет_<имя>.xlsx».\n"
        "\n"
        "По папке фото приводятся к размеру и формату и складываются в «Готово»\n"
        "с той же структурой подпапок.\n"
        "\n"
        "Все события, включая причины ошибок, сохраняются в файл:\n"
        f"{os.path.join(log_dir(), 'valera.log')}"
    )


AGGRESSIVE_HELP = (
    "Когда включено:\n"
    "• Ссылка на папку Яндекс.Диска, Google Drive или Облака Mail.ru — из неё и её\n"
    "  подпапок будут скачаны фото (JPG, PNG, WebP), не больше 100 штук.\n"
    "• Ссылка на страницу-обёртку с превью (HTML вместо картинки) — программа найдёт\n"
    "  прямую ссылку на файл по og:image, meta-refresh и другим подсказкам.\n"
    "\n"
    "Когда выключено: скачивается только то, что лежит по прямой ссылке на файл."
)
SIZE_HELP = (
    "Выбранная сторона (высота или ширина) приводится в диапазон «от — до»:\n"
    "• больше максимума — фото уменьшается;\n"
    "• меньше минимума — увеличивается (0 — не увеличивать);\n"
    "• пропорции сохраняются.\n"
    "Жёлтая заливка в отчёте означает, что фото увеличено сильнее заданного предела —\n"
    "качество могло пострадать, источник стоит заменить."
)
UPSCALE_HELP = (
    "Фото меньше минимума увеличивается до него всегда. Если для этого нужно больше\n"
    "этого процента, фото помечается в отчёте и журнале."
)
WM_HELP = "Полупрозрачная картинка в правом нижнем углу каждого фото."


def default_output_dir() -> str:
    """Рабочий стол (учитывает перенос OneDrive), а если его нет — домашний каталог."""
    desktop = None
    if sys.platform == "win32":
        try:
            buffer = ctypes.create_unicode_buffer(260)
            CSIDL_DESKTOP = 0x0010
            if ctypes.windll.shell32.SHGetFolderPathW(None, CSIDL_DESKTOP, None, 0, buffer) == 0:
                desktop = buffer.value
        except Exception:
            desktop = None
    if not desktop or not os.path.isdir(desktop):
        desktop = os.path.join(os.path.expanduser("~"), "Desktop")
    if not os.path.isdir(desktop):
        desktop = os.path.expanduser("~")
    return os.path.normpath(desktop)


def _labelled(row, column: int, caption: str, widget, before: int = 0, after: int = 10) -> int:
    """Подпись и элемент управления в очередную колонку строки; возвращает номер следующей."""
    if caption:
        ttk.Label(row, text=caption).grid(row=0, column=column, padx=(px(before), px(3)))
        column += 1
    widget.grid(row=0, column=column, padx=(0, px(after)))
    return column + 1


class MainWindow:
    def __init__(self, root: tk.Tk):
        self.root = root
        apply_theme(root)
        self.fonts = fonts(root)
        root.title(APP_NAME)
        set_window_icon(root)

        self.source_path = None
        self.output_dir = None
        self.worker = None
        self.watermark_path = ""
        self._events = queue.Queue()
        self._poll_id = None
        self._row = 0

        body = ttk.Frame(root, padding=px(8))
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1)
        self.body = body
        self._build_source_section()
        self.w_excel_options = self._excel_options()
        self.w_excel_flags = self._excel_flags()
        self._build_processing_section()
        self._build_dest_section()
        self._build_status_section()
        self.progress = ValeraProgressWidget(body)
        self.progress.grid(row=self._row, column=0, sticky="ew", pady=(0, px(6)))
        self.progress.grid_remove()
        self._row += 1
        body.rowconfigure(self._row, weight=1)   # свободная высота окна остаётся над кнопкой запуска
        self._row += 1
        self._build_buttons_section()
        self._build_author_section()
        self._fit_window(body)

        root.protocol("WM_DELETE_WINDOW", self.close)
        enable_drop(root, self.handle_drop)
        self.load_settings()

    def _fit_window(self, body) -> None:
        """Окно нельзя сжать ниже, чем занимает всё содержимое вместе с полосой прогресса:
        иначе при показе прогресса нижние строки обрезались бы. Высота считается по факту,
        поэтому при любом масштабе экрана (100 %, 125 %, 150 %) всё помещается."""
        self.progress.grid()
        self.root.update_idletasks()
        needed = body.winfo_reqheight()
        self.progress.grid_remove()
        width = px(MIN_WINDOW_SIZE[0])
        self.root.minsize(width, max(px(MIN_WINDOW_SIZE[1]), needed))
        self.root.geometry(f"{px(WINDOW_SIZE[0])}x{max(px(WINDOW_SIZE[1]), needed)}")

    # ------------------------------------------------------------
    # Построение интерфейса
    # ------------------------------------------------------------
    def _section(self) -> ttk.Frame:
        """Очередная строка окна: тянется на всю ширину, содержимое прижато влево."""
        row = ttk.Frame(self.body)
        row.grid(row=self._row, column=0, sticky="ew", pady=(0, px(6)))
        self._row += 1
        return row

    def _choice(self, master, values, width: int) -> ttk.Combobox:
        combo = ttk.Combobox(master, values=values, state="readonly", width=width)
        combo.set(values[0])
        return combo

    def _build_source_section(self) -> None:
        row = self._section()
        row.columnconfigure(3, weight=1)
        HelpLabel(row, lambda: show_instruction(self.root, instruction_text())).grid(row=0, column=0, padx=(0, px(6)))
        self.cmb_source_type = ttk.Combobox(row, values=[SOURCE_EXCEL, SOURCE_FOLDER], state="readonly", width=8)
        self.cmb_source_type.set(SOURCE_EXCEL)
        self.cmb_source_type.bind("<<ComboboxSelected>>", lambda _event: self.on_source_type_changed())
        self.cmb_source_type.grid(row=0, column=1, padx=(0, px(6)))
        self.btn_pick_source = ttk.Button(row, text="Выбрать…", command=self.pick_source, width=10)
        self.btn_pick_source.grid(row=0, column=2, padx=(0, px(6)))
        self.lbl_source = ElidedLabel(row)
        self.lbl_source.grid(row=0, column=3, sticky="ew")
        self.lbl_source.set_placeholder("Не выбран")

    def _excel_options(self) -> ttk.Frame:
        """Артикул, диапазон колонок со ссылками, имена файлов и папок — только для Excel."""
        row = self._section()
        columns = generate_columns()
        self.cmb_article_col = column_combo(row, columns, "A", 3)
        self.cmb_url_from = column_combo(row, columns, "B", 3)
        self.cmb_url_to = column_combo(row, columns, "P", 3)
        self.cmb_rename = self._choice(row, ["По артикулу", "Оригинальное"], 12)
        ToolTip(self.cmb_rename, "По артикулу: ART1_1.jpg. Исходное: raw_1.jpg.")
        self.cmb_folder_sort = self._choice(row, [FOLDER_SORT_EXCEL, FOLDER_SORT_ALPHABET], 15)
        ToolTip(self.cmb_folder_sort, "«В порядке Excel»: папки вида «003 - ART1», по порядку строк прайса.")
        column = _labelled(row, 0, "Артикул:", self.cmb_article_col, after=10)
        column = _labelled(row, column, "Ссылки: с", self.cmb_url_from, after=0)
        column = _labelled(row, column, "по", self.cmb_url_to, after=10)
        column = _labelled(row, column, "Имя:", self.cmb_rename, after=10)
        _labelled(row, column, "Папки:", self.cmb_folder_sort, after=0)
        return row

    def _excel_flags(self) -> ttk.Frame:
        """Два переключателя загрузки — только для Excel."""
        row = self._section()
        self.chk_ssl = ttk.Checkbutton(row, text="SSL")
        ToolTip(self.chk_ssl, SSL_HELP)
        self.chk_ssl.grid(row=0, column=0, padx=(0, px(14)))
        self.chk_aggressive = ttk.Checkbutton(row, text="Искать фото в папках и страницах")
        ToolTip(self.chk_aggressive, AGGRESSIVE_HELP)
        self.chk_aggressive.grid(row=0, column=1)
        set_checked(self.chk_ssl, True)
        set_checked(self.chk_aggressive, True)
        return row

    def _build_processing_section(self) -> None:
        box = ttk.LabelFrame(self.body, text="Размер и формат", padding=(px(10), px(8)))
        box.grid(row=self._row, column=0, sticky="ew", pady=(0, px(6)))
        self._row += 1
        size_row = ttk.Frame(box)
        size_row.pack(fill="x")
        self.edt_min_px = number_entry(size_row, "1080", 6)
        self.edt_max_px = number_entry(size_row, "4000", 6)
        self.cmb_align = self._choice(size_row, ["по высоте", "по ширине"], 10)
        self.cmb_format = self._choice(size_row, ["jpg", "png", "webp"], 5)
        for widget in (self.edt_min_px, self.edt_max_px, self.cmb_align):
            ToolTip(widget, SIZE_HELP)
        column = _labelled(size_row, 0, "Размер: от", self.edt_min_px, after=4)
        column = _labelled(size_row, column, "до", self.edt_max_px, after=4)
        column = _labelled(size_row, column, "px", self.cmb_align, after=24)
        _labelled(size_row, column, "Формат:", self.cmb_format, after=0)

        extra_row = ttk.Frame(box)
        extra_row.pack(fill="x", pady=(px(6), 0))
        self.edt_upscale = number_entry(extra_row, "100", 4)
        ToolTip(self.edt_upscale, UPSCALE_HELP)
        self.btn_wm = ttk.Button(extra_row, text="Водяной знак…", command=self.pick_watermark)
        ToolTip(self.btn_wm, WM_HELP)
        self.btn_wm_clear = tk.Button(extra_row, text="×", command=self.clear_watermark, foreground="red",
                                      width=2, highlightthickness=0)
        self.lbl_wm = ElidedLabel(extra_row, foreground=PLACEHOLDER)
        _labelled(extra_row, 0, "Увеличение: предел", self.edt_upscale, after=2)
        _labelled(extra_row, 2, "%", self.btn_wm, before=24, after=4)
        self.btn_wm_clear.grid(row=0, column=4, padx=(0, px(4)))
        self.btn_wm_clear.grid_remove()
        extra_row.columnconfigure(5, weight=1)
        self.lbl_wm.grid(row=0, column=5, sticky="ew")

    def _build_dest_section(self) -> None:
        row = self._section()
        row.columnconfigure(1, weight=1)
        ttk.Label(row, text="Сохранить в:").grid(row=0, column=0, padx=(0, px(6)))
        self.lbl_dest = ElidedLabel(row)
        self.lbl_dest.grid(row=0, column=1, sticky="ew")
        self.btn_pick_dest = ttk.Button(row, text="Выбрать…", command=self.pick_dest, width=10)
        self.btn_pick_dest.grid(row=0, column=2, padx=(px(6), 0))

    def _build_status_section(self) -> None:
        """Бегущая строка (что происходит сейчас) и итоги; подробный журнал — в файле valera.log."""
        self.lbl_status = ttk.Label(self.body, anchor="w")
        self.lbl_status.grid(row=self._row, column=0, sticky="ew", pady=(0, px(2)))
        self._row += 1
        self.show_status(LOG_INFO, "Готов к работе", "")
        self.lbl_stats = ttk.Label(self.body, anchor="w", font=self.fonts["bold"])
        self.lbl_stats.grid(row=self._row, column=0, sticky="ew", pady=(0, px(6)))
        self._row += 1
        self.upd_stats(0, 0, 0, 0, 0)

    def _build_buttons_section(self) -> None:
        row = self._section()
        row.columnconfigure(0, weight=3)
        row.columnconfigure(1, weight=1)
        big = self.fonts["bold"].copy()
        big.configure(size=-px(16))
        self.btn_start = tk.Button(row, text=START_TEXT, command=self.toggle, relief="flat", borderwidth=0,
                                   background=START_BUTTON, activebackground=START_BUTTON_HOVER,
                                   foreground="white", activeforeground="white", disabledforeground="white",
                                   font=big, cursor="hand2", pady=px(11))
        self.btn_start.grid(row=0, column=0, sticky="ew", padx=(0, px(4)), columnspan=2)
        self.btn_cancel = tk.Button(row, text=CANCEL_TEXT, command=self.cancel, relief="flat", borderwidth=0,
                                    background=CANCEL_BUTTON, activebackground="#D44333",
                                    foreground="white", activeforeground="white", disabledforeground="#F5B5B0",
                                    font=big, cursor="hand2", pady=px(11))
        self.btn_cancel.grid(row=0, column=1, sticky="ew")
        self.btn_cancel.grid_remove()

    def _show_cancel(self, shown: bool) -> None:
        if shown:
            self.btn_start.grid_configure(columnspan=1)
            self.btn_cancel.grid()
        else:
            self.btn_cancel.grid_remove()
            self.btn_start.grid_configure(columnspan=2)

    def _build_author_section(self) -> None:
        row = ttk.Frame(self.body)
        row.grid(row=self._row, column=0, sticky="e")
        self._row += 1
        small = self.fonts["base"].copy()
        small.configure(size=-px(10))
        LinkLabel(row, "Автор", command=self.show_author, foreground="#777777", font=small).pack()

    # ------------------------------------------------------------
    # Справка и служебные окна
    # ------------------------------------------------------------
    def show_author(self) -> None:
        show_author(self.root)

    # ------------------------------------------------------------
    # Водяной знак
    # ------------------------------------------------------------
    def pick_watermark(self) -> None:
        path = filedialog.askopenfilename(parent=self.root, title="Выбрать водяной знак", filetypes=WATERMARK_FILTER)
        if path:
            self.set_watermark(path)

    def set_watermark(self, path: str) -> None:
        self.watermark_path = path
        self.lbl_wm.set_value(os.path.basename(path))
        self.btn_wm_clear.grid()

    def clear_watermark(self) -> None:
        self.watermark_path = ""
        self.lbl_wm.set_placeholder("")
        self.btn_wm_clear.grid_remove()

    # ------------------------------------------------------------
    # Источник и назначение
    # ------------------------------------------------------------
    def on_source_type_changed(self) -> None:
        for widget in (self.w_excel_options, self.w_excel_flags):
            if self.cmb_source_type.get() == SOURCE_EXCEL:
                widget.grid()
            else:
                widget.grid_remove()
        self.source_path = None
        self.lbl_source.set_placeholder("Не выбран")
        self.btn_start.configure(text=START_TEXT)

    def set_source(self, path: str) -> None:
        self.source_path = path
        self.lbl_source.set_value(os.path.basename(path) if os.path.isfile(path) else path)

    def pick_source(self) -> None:
        if self.cmb_source_type.get() == SOURCE_EXCEL:
            path = filedialog.askopenfilename(parent=self.root, title="Excel", filetypes=EXCEL_FILTER)
        else:
            path = filedialog.askdirectory(parent=self.root, title="Папка с фото")
        if path:
            self.set_source(path)

    def pick_dest(self) -> None:
        path = filedialog.askdirectory(parent=self.root, title="Куда сохранить")
        if path:
            self.output_dir = path
            self.lbl_dest.set_value(path)

    def handle_drop(self, paths) -> None:
        """Файл, перетащенный на окно."""
        path = paths[0] if paths else ""
        if os.path.isfile(path) and path.lower().endswith((".xlsx", ".xls")):
            self.cmb_source_type.set(SOURCE_EXCEL)
            self.on_source_type_changed()
            self.set_source(path)
        elif os.path.isdir(path):
            self.cmb_source_type.set(SOURCE_FOLDER)
            self.on_source_type_changed()
            self.set_source(path)

    # ------------------------------------------------------------
    # Бегущая строка и статистика
    # ------------------------------------------------------------
    def show_status(self, status: str, source: str, message: str) -> None:
        """Очередное событие журнала одной строкой: сначала суть, потом к чему она относится."""
        text = f"{message} · {source}" if message else source
        self.lbl_status.configure(foreground=STATUS_COLORS.get(status, "#333333"), text=f"{status} {text}")

    def upd_progress(self, value: int) -> None:
        self.progress.set_value(value)

    def upd_stats(self, ok: int, upscaled: int, failures: int, nbytes: int, elapsed: float) -> None:
        minutes, seconds = int(elapsed) // 60, int(elapsed) % 60
        self.lbl_stats.configure(
            text=f"Готово: {ok} | Сильно увеличено: {upscaled} | Ошибки: {failures} | "
                 f"{nbytes / (1024 * 1024):.1f} МБ | {minutes:02d}:{seconds:02d}"
        )

    # ------------------------------------------------------------
    # Настройки
    # ------------------------------------------------------------
    @staticmethod
    def _number(edit, title: str) -> int:
        text = entry_text(edit).strip()
        if not text.isdecimal():
            raise ValueError(f"«{title}» — должно быть целое число")
        return int(text)

    def gather(self) -> AppSettings:
        min_px = self._number(self.edt_min_px, "Размер от")
        max_px = self._number(self.edt_max_px, "Размер до")
        if 0 < max_px < min_px:
            raise ValueError("Минимальный размер больше максимального")
        return AppSettings(
            source=self.source_path or "",
            source_type=self.cmb_source_type.get(),
            out_dir=self.output_dir or default_output_dir(),
            article_col=self.cmb_article_col.get().upper(),
            url_from=self.cmb_url_from.get().upper(),
            url_to=self.cmb_url_to.get().upper(),
            rename_mode=RENAME_BY_ARTICLE if self.cmb_rename.get() == "По артикулу" else RENAME_ORIGINAL,
            folder_sort=self.cmb_folder_sort.get(),
            min_px=min_px,
            max_px=max_px,
            max_upscale_pct=self._number(self.edt_upscale, "Увеличение"),
            align=ALIGN_HEIGHT if self.cmb_align.get() == "по высоте" else "width",
            fmt=self.cmb_format.get(),
            watermark_path=self.watermark_path,
            ssl_verify=is_checked(self.chk_ssl),
            aggressive_parse=is_checked(self.chk_aggressive),
        )

    def save_settings(self) -> None:
        settings_store.save_settings({
            "source": self.source_path or "",
            "out_dir": self.output_dir or "",
            "source_type": self.cmb_source_type.get(),
            "article_col": self.cmb_article_col.get(),
            "url_from": self.cmb_url_from.get(),
            "url_to": self.cmb_url_to.get(),
            "rename": self.cmb_rename.get(),
            "folder_sort": self.cmb_folder_sort.get(),
            "min_px": entry_text(self.edt_min_px),
            "max_px": entry_text(self.edt_max_px),
            "upscale": entry_text(self.edt_upscale),
            "format": self.cmb_format.get(),
            "align": self.cmb_align.get(),
            "watermark": self.watermark_path,
            "ssl": is_checked(self.chk_ssl),
            "aggressive": is_checked(self.chk_aggressive),
        })

    def load_settings(self) -> None:
        data = settings_store.load_settings()
        defaults = AppSettings()

        def text(key, fallback):
            value = data.get(key, fallback)
            return value if isinstance(value, str) else fallback

        def flag(key, fallback):
            value = data.get(key, fallback)
            return value if isinstance(value, bool) else fallback

        # on_source_type_changed() сбрасывает source_path, поэтому путь восстанавливаем после него
        self.cmb_source_type.set(text("source_type", SOURCE_EXCEL))
        self.on_source_type_changed()

        source = text("source", "")
        if source and os.path.exists(source):
            self.set_source(source)
        out_dir = text("out_dir", "")
        self.output_dir = out_dir if out_dir and os.path.isdir(out_dir) else None
        self.lbl_dest.set_value(self.output_dir or default_output_dir())

        self.cmb_article_col.set(text("article_col", defaults.article_col))
        self.cmb_url_from.set(text("url_from", defaults.url_from))
        self.cmb_url_to.set(text("url_to", defaults.url_to))
        self.cmb_rename.set(text("rename", "По артикулу"))
        self.cmb_folder_sort.set(text("folder_sort", defaults.folder_sort))
        set_entry(self.edt_min_px, text("min_px", str(defaults.min_px)))
        set_entry(self.edt_max_px, text("max_px", str(defaults.max_px)))
        set_entry(self.edt_upscale, text("upscale", str(defaults.max_upscale_pct)))
        self.cmb_format.set(text("format", defaults.fmt))
        self.cmb_align.set(text("align", "по высоте"))
        set_checked(self.chk_ssl, flag("ssl", defaults.ssl_verify))
        set_checked(self.chk_aggressive, flag("aggressive", defaults.aggressive_parse))
        watermark = text("watermark", "")
        if watermark and os.path.exists(watermark):
            self.set_watermark(watermark)

    # ------------------------------------------------------------
    # Запуск и остановка обработки
    # ------------------------------------------------------------
    def toggle(self) -> None:
        worker = self.worker
        if worker is not None and worker.isRunning():
            if worker.is_paused():
                worker.resume()
                self.btn_start.configure(text=PAUSE_TEXT)
            else:
                worker.pause()
                self.btn_start.configure(text=RESUME_TEXT)
            return
        if not self.source_path:
            messagebox.showwarning("Ошибка", "Выберите источник", parent=self.root)
            return
        if not self.output_dir:
            if not messagebox.askyesno("Внимание", "Сохранить на Рабочий стол?", parent=self.root):
                return
            self.output_dir = default_output_dir()
            self.lbl_dest.set_value(self.output_dir)
        if self.cmb_source_type.get() == SOURCE_EXCEL and is_excel_locked(self.source_path):
            messagebox.showwarning("Внимание", "Закройте Excel!", parent=self.root)
            return
        try:
            settings = self.gather()
        except ValueError as e:
            messagebox.showwarning("Ошибка", str(e), parent=self.root)
            return
        self.start_worker(settings)

    def start_worker(self, settings: AppSettings) -> None:
        self.progress.set_value(0)
        self.progress.grid()
        self._show_cancel(True)
        self.btn_cancel.configure(state="normal")
        self.btn_start.configure(text=PAUSE_TEXT)

        # Поток обработки только складывает события в очередь; окно разбирает её в своём цикле
        events = self._events
        worker = Worker(settings)
        worker.progress.connect(lambda value: events.put(("progress", value)))
        worker.stats_updated.connect(lambda *args: events.put(("stats", args)))
        worker.log_row.connect(lambda *row: events.put(("log", row)))
        worker.work_done.connect(lambda stats: events.put(("done", stats)))
        worker.error.connect(lambda message: events.put(("error", message)))
        self.worker = worker
        worker.start()
        self._start_polling()

    def _start_polling(self) -> None:
        if self._poll_id is None:
            self._poll_id = self.root.after(POLL_MS, self._poll_events)

    def _stop_polling(self) -> None:
        if self._poll_id is not None:
            self.root.after_cancel(self._poll_id)
            self._poll_id = None

    def _poll_events(self) -> None:
        """Подряд идущие события одного рода схлопываются: строк и прогресса много, рисовать нужно последнее."""
        self._poll_id = None
        events = []
        while True:
            try:
                kind, payload = self._events.get_nowait()
            except queue.Empty:
                break
            if events and events[-1][0] == kind and kind in ("log", "progress", "stats"):
                events[-1] = (kind, payload)
            else:
                events.append((kind, payload))
        for kind, payload in events:
            if kind == "progress":
                self.upd_progress(payload)
            elif kind == "stats":
                self.upd_stats(*payload)
            elif kind == "log":
                self.show_status(*payload)
            elif kind == "done":
                self.on_work_done(payload)
            elif kind == "error":
                self.on_worker_error(payload)
        if not self._events.empty() or (self.worker is not None and self.worker.isRunning()):
            self._start_polling()

    def cancel(self) -> None:
        worker = self.worker
        if worker is not None and worker.isRunning():
            worker.cancel()
            self.btn_cancel.configure(state="disabled")

    def on_work_done(self, stats: dict) -> None:
        cancelled = stats.get("cancelled", False)
        if not cancelled:
            self.progress.set_value(100)
        self.btn_start.configure(text=START_TEXT)
        self._show_cancel(False)
        self.btn_cancel.configure(state="normal")
        self.save_settings()
        if cancelled:
            self.show_status(LOG_SYSTEM, "Отменено", "Операция прервана пользователем")
        else:
            seconds = int(stats.get("time", 0))
            self.show_status(LOG_SYSTEM, "Готово", f"Время {seconds // 60:02d}:{seconds % 60:02d}")

    def on_worker_error(self, message: str) -> None:
        self.progress.grid_remove()
        self.btn_start.configure(text=START_TEXT)
        self._show_cancel(False)
        self.btn_cancel.configure(state="normal")
        # Для сбоя с трассировкой в строке остаётся последняя строка — суть ошибки
        lines = [line for line in message.splitlines() if line.strip()]
        brief = (lines[-1] if "\n" in message else message) if lines else "Неизвестная ошибка"
        self.show_status(LOG_ERROR, "Ошибка", brief[:300])
        messagebox.showerror("Ошибка", message, parent=self.root)

    def close(self) -> None:
        self.save_settings()
        worker = self.worker
        if worker is not None and worker.isRunning():
            worker.cancel()
            while not worker.wait(50):   # пока ждём, окно отвечает, чтобы не «повисло»
                self.root.update()
        self._stop_polling()
        self.root.destroy()
