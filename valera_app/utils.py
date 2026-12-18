"""Вспомогательные функции без Qt: колонки Excel, ссылки, имена и типы файлов."""
import os
import re
from typing import List, Optional

URL_REGEX = re.compile(r'(https?://[^\s,;]+|www\.[^\s,;]+)')
FILE_EXT_REGEX = re.compile(r'\.[a-z0-9]{2,5}$', re.IGNORECASE)
SPACED_NAME_WORDS = 5
VALID_EXTENSIONS = ('.png', '.jpg', '.jpeg', '.webp')


def col_letter_to_index(letter) -> int:
    """«A» → 0, «AA» → 26; пустое значение или мусор в поле считается колонкой «A»."""
    letter = "" if letter is None else str(letter).strip().upper()
    if not letter or not letter.isascii() or not letter.isalpha():
        return 0
    index = 0
    for ch in letter:
        index = index * 26 + (ord(ch) - ord("A") + 1)
    return index - 1


def generate_columns(count: int = 120) -> List[str]:
    res = []
    for i in range(count):
        idx = i + 1
        chars = []
        while idx > 0:
            idx, rem = divmod(idx - 1, 26)
            chars.append(chr(rem + ord("A")))
        res.append("".join(reversed(chars)))
    return res


def is_excel_locked(fp: str) -> bool:
    """Открыт ли файл в Excel: проверяется попыткой открыть его на запись."""
    if not os.path.exists(fp):
        return False
    try:
        with open(fp, "r+b"):
            pass
        return False
    except PermissionError:
        # Нет прав на запись у самого файла (read-only) — это не блокировка Excel
        return os.access(fp, os.W_OK)
    except (OSError, IOError):
        return True


def is_processable_file(filename: str) -> bool:
    name = filename.lower()
    if name.startswith(("~$", ".")):
        return False
    return name.endswith(VALID_EXTENSIONS)


def is_pdf_file(filename: str) -> bool:
    """PDF программа не обрабатывает, но и молча пропустить его нельзя."""
    name = filename.lower()
    return not name.startswith(("~$", ".")) and name.endswith(".pdf")


def _ends_with_file_name(url: str) -> bool:
    """Адрес уже заканчивается именем файла с расширением (…/a.jpg) — пробел после него
    относится к следующему слову, а не к имени."""
    return bool(FILE_EXT_REGEX.search(url.rsplit("/", 1)[-1]))


def _spaced_name(text: str, start: int) -> Optional[str]:
    """Слова после пробела в конце адреса — имя файла, скопированное из браузера вместе
    с пробелами («https://site.ru/img/Фото товара (1).jpg»). Не больше пяти слов через
    пробел (перенос строки — уже не адрес), без слэшей и новых адресов; последнее слово
    должно заканчиваться расширением файла."""
    if start >= len(text) or text[start] != " ":
        return None
    name = []
    for word in text[start:].split(" ")[1:]:
        word = word.rstrip(",;)")
        if any(ch in word for ch in "/\\\n\r\t") or "://" in word:
            break
        if word:
            name.append(word)
            if FILE_EXT_REGEX.search(word):
                return " ".join(name)
            if len(name) == SPACED_NAME_WORDS:
                break
    return None


def extract_urls(value) -> List[str]:
    """HTTP(s)-ссылки из текста ячейки; «www.» дополняется до https://.
    Адрес с пробелами в имени файла («…/Фото товара (1).jpg») берётся целиком."""
    if not value:
        return []
    text = str(value).strip()
    found = []
    for match in URL_REGEX.finditer(text):
        url = match.group(1).rstrip('.,;:')
        spaced_name = _spaced_name(text, match.end())
        if spaced_name and "?" not in url and "#" not in url and not _ends_with_file_name(url):
            url += "%20" + spaced_name.replace(" ", "%20")
        if url.startswith('www.'):
            url = 'https://' + url
        if url.startswith('http'):
            found.append(url)
    return found


def cell_urls(cell) -> List[str]:
    """URL из значения ячейки + из объекта гиперссылки Excel.
    Excel хранит настоящий URL в cell.hyperlink.target, даже если
    отображаемый текст — просто «Фото товара»."""
    urls = extract_urls(cell.value)
    try:
        target = getattr(getattr(cell, "hyperlink", None), "target", None)
        if target:
            for u in extract_urls(str(target)):
                if u not in urls:
                    urls.append(u)
    except Exception:
        pass
    return urls


def sanitize_filename(name: str, max_len: int = 100) -> str:
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', name)
    return name.strip('. ')[:max_len] or "unnamed"


def detect_ext_from_bytes(data: bytes) -> Optional[str]:
    """Расширение по сигнатуре файла: сервер не всегда говорит правду в заголовках."""
    if len(data) >= 8 and data[:8] == b'\x89PNG\r\n\x1a\n':
        return ".png"
    if len(data) >= 12 and data[:4] == b'RIFF' and data[8:12] == b'WEBP':
        return ".webp"
    if len(data) >= 5 and data[:5] == b'%PDF-':
        return ".pdf"
    if len(data) >= 4 and data[:4] == b'PK\x03\x04':
        return ".zip"
    return None
