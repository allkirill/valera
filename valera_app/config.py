"""Настройки приложения и общие именованные константы."""
from dataclasses import dataclass


class Defaults:
    """Числовые параметры, которые не выставываются через интерфейс."""

    LOG_MAX_BYTES = 5 * 1024 * 1024
    LOG_BACKUP_COUNT = 3
    DOWNLOAD_WORKERS = 2
    JPEG_QUALITY = 92
    WEBP_QUALITY = 90
    PROGRESS_VALERA_SIZE = 48
    MAX_PX_CAP = 16000
    MAX_UPSCALE_CAP = 1000
    WM_OPACITY = 0.5
    WM_MAX_RATIO = 4
    WM_MIN_SIZE = 50
    MAX_DOWNLOAD_MB = 300


# Тип источника. Значение сохраняется в настройках, поэтому текст менять нельзя.
SOURCE_EXCEL = "Excel"
SOURCE_FOLDER = "Папка"

FOLDER_SORT_EXCEL = "В порядке Excel"
FOLDER_SORT_ALPHABET = "По алфавиту"
RENAME_BY_ARTICLE = "article"
RENAME_ORIGINAL = "original"
ALIGN_HEIGHT = "height"
ALIGN_WIDTH = "width"

# Результат обработки: фото либо готово, либо увеличено сильнее разрешённого —
# такое помечается в отчёте и логе, чтобы его источник можно было заменить.
CAT_OK = "OK"
CAT_SIZE_WARN = "SIZE_WARN"

RAW_PREFIX = "raw_"  # скачанный файл до переименования: raw_<N>

DIR_DONE = "Готово"  # папка результата при обработке папки с фото

# Цвета ячеек отчёта Excel.
FILL_OK = "90EE90"
FILL_SIZE_WARN = "FFD700"
FILL_ERROR = "FF6347"

LOG_INFO = "[ИНФО]"
LOG_OK = "[OK]"
LOG_WARN = "[ВНИМАНИЕ]"
LOG_ERROR = "[ОШИБКА]"
LOG_SYSTEM = "[СИСТЕМА]"


@dataclass
class AppSettings:
    source: str = ""
    source_type: str = SOURCE_EXCEL
    out_dir: str = ""
    article_col: str = "A"
    url_from: str = "B"
    url_to: str = "P"
    rename_mode: str = RENAME_BY_ARTICLE
    folder_sort: str = FOLDER_SORT_EXCEL
    min_px: int = 1080
    max_px: int = 4000
    max_upscale_pct: int = 100
    align: str = ALIGN_HEIGHT
    fmt: str = "jpg"
    watermark_path: str = ""
    ssl_verify: bool = True
    aggressive_parse: bool = True


class UserError(Exception):
    """Ожидаемая ошибка пользовательских данных или окружения: показывается как есть,
    без traceback и crash-отчёта (в отличие от непредвиденных сбоев)."""
