"""Чтение Excel (.xlsx/.xlsm через openpyxl, старый .xls через xlrd) и пометки в отчёте."""
import os
import re
import zipfile
from typing import Iterable, List, Optional, Tuple

import openpyxl
from openpyxl.styles import PatternFill

from valera_app.config import UserError
from valera_app.utils import cell_urls

try:
    import xlrd
except ImportError:  # нужен только для старых .xls
    xlrd = None

REPORT_COPY_PREFIX = "Отчет_"
# Части книги .xlsx, которые openpyxl переносит при сохранении без потерь. Всё остальное
# (диаграммы, картинки, фигуры, сводные таблицы, срезы, макросы, подключения к данным…)
# при переписывании пропало бы — такой прайс программа не меняет.
SAFE_PARTS_REGEX = re.compile(
    r"(\[Content_Types\]\.xml|_rels/.*|docProps/.*|xl/_rels/.*|xl/workbook\.xml(\.rels)?|xl/styles\.xml"
    r"|xl/theme/.*|xl/sharedStrings\.xml|xl/worksheets/.*|xl/comments\d*\.xml|xl/comments/.*"
    r"|xl/drawings/[^/]+\.vml|xl/tables/.*|xl/calcChain\.xml|xl/printerSettings/.*)"
)


def report_copy_path(price: str) -> str:
    name = REPORT_COPY_PREFIX + os.path.basename(price)
    if name.lower().endswith(".xls"):  # старый формат библиотека не пишет — копия в .xlsx
        name += "x"
    return os.path.join(os.path.dirname(price), name)


def rewrite_blocker(price: str) -> Optional[str]:
    """Почему прайс нельзя переписать отчётом без потерь (текст для журнала), или None.
    Старый .xls openpyxl не пишет вовсе; в .xlsx/.xlsm при сохранении пропадают диаграммы,
    картинки, фигуры, сводные таблицы, срезы и макросы — такой прайс остаётся нетронутым."""
    lower = price.lower()
    if lower.endswith(".xls"):
        return "старый формат .xls"
    if not lower.endswith((".xlsx", ".xlsm")):
        return None
    try:
        with zipfile.ZipFile(price) as archive:
            names = archive.namelist()
    except (OSError, zipfile.BadZipFile):
        return None  # битый файл не откроется и при чтении — об ошибке скажет загрузка книги
    if any(not SAFE_PARTS_REGEX.fullmatch(name) for name in names):
        return "в нём есть объекты, которые не сохранить при переписывании (диаграммы, картинки, макросы)"
    return None


def mark_cell(cell, color: str) -> None:
    """Красит ячейку отчёта; закрытая книга или битая ячейка не должны ронять обработку."""
    try:
        cell.fill = PatternFill(start_color=color, fill_type="solid")
    except Exception:
        pass


def _cell_value(value):
    # xlrd отдаёт все числа числом с плавающей точкой: 12345.0 → 12345, как в .xlsx
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def load_workbook(path: str) -> openpyxl.Workbook:
    if not path.lower().endswith('.xls'):
        return openpyxl.load_workbook(path)

    if xlrd is None:
        raise UserError("Для чтения .xls файлов нужна библиотека xlrd (pip install xlrd)")
    book = xlrd.open_workbook(path)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # удаляем дефолтный пустой лист
    for number, sheet in enumerate(book.sheets(), start=1):
        ws = wb.create_sheet(title=sheet.name or f"Лист{number}")
        if sheet.visibility:  # xlrd: 1 — скрытый лист, 2 — очень скрытый
            ws.sheet_state = "hidden"
        for row_idx in range(sheet.nrows):
            for col_idx in range(sheet.ncols):
                ws.cell(row=row_idx + 1, column=col_idx + 1, value=_cell_value(sheet.cell_value(row_idx, col_idx)))
    return wb


class ExcelManager:
    def __init__(self, filepath: str):
        self.filepath = filepath
        self.wb = None

    def load(self) -> openpyxl.Workbook:
        self.wb = load_workbook(self.filepath)
        return self.wb

    def close(self) -> None:
        if self.wb:
            self.wb.close()
            self.wb = None

    def count_links_per_sheet(self, url_cols: Iterable[int], article_col: int) -> List[Tuple[object, int]]:
        """[(лист, сколько в нём ссылок)] по всем листам книги; считаются ссылки в указанных
        колонках строк с непустым артикулом."""
        url_cols = list(url_cols)
        counts = []
        for sheet in self.wb.worksheets:
            max_col = max(article_col, max(url_cols)) + 1
            count = 0
            for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row, max_col=max_col):
                if article_col >= len(row) or not row[article_col].value:
                    continue
                for col in url_cols:
                    if col < len(row):
                        count += len(cell_urls(row[col]))
            counts.append((sheet, count))
        return counts
