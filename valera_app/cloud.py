"""Облачные хранилища и страницы-обёртки: превращают ссылку из Excel в прямые ссылки на файлы."""
import re
import time
from typing import List, NamedTuple, Optional
from urllib.parse import quote, unquote, urljoin, urlparse

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

from valera_app.runtime import LOGGER
from valera_app.utils import is_processable_file


class Link(NamedTuple):
    url: str
    error: Optional[str] = None   # скачивать нечего — сразу сообщить об ошибке


MAIL_FOLDER_LIMIT = 500
MAIL_FOLDER_MAX_ITEMS = 20000
GDRIVE_FOLDER_LIMIT = 50
YANDEX_PAGE = 100
FOLDER_FILE_LIMIT = 100   # сколько фото максимум берётся из одной папки облака
FOLDER_MESSAGE = "Ссылка ведёт на папку. Включите «Искать фото в папках и страницах», чтобы скачать фото из неё."
YANDEX_API = "https://cloud-api.yandex.net/v1/disk/public/resources"
MAIL_API = "https://cloud.mail.ru/api/v2"

META_REFRESH_RE = re.compile(
    r'<meta[^>]+http-equiv=["\']refresh["\'][^>]+content=["\']\s*\d+\s*;\s*url=([^"\']+)["\']', re.I
)
# Подписанный адрес, с которого Облако Mail.ru отдаёт файлы публикации, лежит в HTML страницы;
# запись была списком и стала объектом — понимаем обе
MAIL_BASE_RE = re.compile(r'"weblink_get"\s*:\s*(?:\[\s*)?\{\s*"count"\s*:\s*"?\d+"?\s*,\s*"url"\s*:\s*"([^"]+)"')


def natural_key(name: str):
    """Ключ порядка «как человек»: file2 < file10."""
    return tuple(int(part) if part.isdigit() else part for part in re.split(r"(\d+)", name.lower()))


def find_file_links(html: str, base_url: str) -> List[tuple]:
    """Прямые ссылки на файлы внутри HTML-обёртки, от более правдоподобных к менее."""
    if not html or len(html) < 100:
        return []

    def absolutize(url: str) -> str:
        if not url:
            return url
        if url.startswith(('http://', 'https://')):
            return url
        if url.startswith('//'):
            return f"{urlparse(base_url).scheme or 'https'}:{url}"
        return urljoin(base_url, url)

    def score(url: str, weight: int = 0) -> int:
        lowered = url.lower()
        total = weight
        for ext, bonus in (('.jpg', 200), ('.jpeg', 200), ('.png', 200),
                           ('.webp', 200), ('.pdf', 180), ('.gif', 150), ('.bmp', 150)):
            if ext in lowered:
                total += bonus
                break
        if 'googleusercontent.com' in lowered or 'drive.google.com' in lowered:
            total += 80
        if 'yadi.sk' in lowered or 'disk.yandex' in lowered:
            total += 80
        if 'mail.ru' in lowered:
            total += 80
        return total

    results = []

    m = META_REFRESH_RE.search(html)
    if m:
        results.append((absolutize(m.group(1).replace('&amp;', '&')), 1000))

    for pattern, weight in (
        (r'<meta[^>]+property=["\']og:image:secure_url["\'][^>]+content=["\']([^"\']+)["\']', 950),
        (r'<meta[^>]+property=["\']og:image["\'][^>]+content=["\']([^"\']+)["\']', 940),
        (r'<meta[^>]+name=["\']twitter:image["\'][^>]+content=["\']([^"\']+)["\']', 935),
        (r'<link[^>]+rel=["\']image_src["\'][^>]+href=["\']([^"\']+)["\']', 930),
    ):
        for m in re.finditer(pattern, html, re.I):
            results.append((absolutize(m.group(1)), weight))

    for m in re.finditer(r'(?:href|src)\s*=\s*["\']([^"\']+\.(?:jpg|jpeg|png|webp|pdf|gif|bmp)(?:\?[^"\']*)?)["\']',
                         html, re.I):
        url = absolutize(m.group(1))
        if not any(noise in url.lower() for noise in ('sprite', 'icon', 'logo')):
            results.append((url, score(url, 700)))

    for m in re.finditer(r'"(?:image|contentUrl|downloadUrl|fileUrl|src)"\s*:\s*"([^"]+)"', html, re.I):
        url = absolutize(m.group(1).replace('\\/', '/').replace('\\u0026', '&'))
        if any(ext in url.lower() for ext in ('.jpg', '.jpeg', '.png', '.webp', '.pdf')):
            results.append((url, score(url, 600)))

    for m in re.finditer(r'data-(?:url|src|file|download)\s*=\s*"([^"]+)"', html, re.I):
        url = absolutize(m.group(1))
        results.append((url, score(url, 500)))

    for m in re.finditer(r'<img[^>]+src=["\']([^"\']+)["\']', html, re.I):
        url = absolutize(m.group(1))
        if not any(noise in url.lower() for noise in ('sprite', 'icon', 'avatar')):
            results.append((url, score(url, 300)))

    for m in re.finditer(r'data-src=["\']([^"\']+)["\']', html, re.I):
        url = absolutize(m.group(1))
        if not any(noise in url.lower() for noise in ('sprite', 'icon')):
            results.append((url, score(url, 290)))

    seen = set()
    unique = []
    for url, _ in sorted(results, key=lambda item: -item[1]):
        if url not in seen:
            seen.add(url)
            unique.append(url)
    return [(url, None) for url in unique]


class CloudResolver:
    def __init__(self, verify_ssl: bool = True):
        self.session = requests.Session()
        self.session.headers.update({
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
            "Accept-Language": "ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7",
            "Origin": "https://cloud.mail.ru",
            "Referer": "https://cloud.mail.ru/"
        })
        adapter = HTTPAdapter(
            max_retries=Retry(
                total=3,
                backoff_factor=1,
                status_forcelist=[429, 500, 502, 503, 504],
                allowed_methods=["HEAD", "GET", "OPTIONS"]
            )
        )
        self.session.mount("https://", adapter)
        self.session.mount("http://", adapter)
        self.verify = verify_ssl

    def close(self) -> None:
        self.session.close()

    # ============================================================
    # YANDEX DISK
    # ============================================================
    def _yandex_href(self, public_key: str, path: str = "") -> Optional[str]:
        """Прямая ссылка на файл публикации; для папки Диск отдаёт ссылку на ZIP-архив."""
        params = {"public_key": public_key}
        if path:
            params["path"] = path
        try:
            r = self.session.get(f"{YANDEX_API}/download", params=params, timeout=10, verify=self.verify)
            if r.status_code == 200:
                return r.json().get("href")
        except Exception as e:
            LOGGER.debug("Yandex resolve failed: %s", e)
        return None

    def _list_yandex_folder(self, public_key: str, path: str = "") -> List[Link]:
        """Фото из папки публикации и её подпапок, в порядке «как человек» (файл_2 раньше файла_10)."""
        links: List[Link] = []
        offset = 0
        try:
            while len(links) < FOLDER_FILE_LIMIT:
                params = {"public_key": public_key, "limit": YANDEX_PAGE, "offset": offset}
                if path:
                    params["path"] = path
                r = self.session.get(YANDEX_API, params=params, timeout=20, verify=self.verify)
                if r.status_code != 200:
                    break
                embedded = r.json().get("_embedded") or {}
                items = embedded.get("items") or []
                if not items:
                    break
                for item in sorted(items, key=lambda item: natural_key(str(item.get("name", "")))):
                    item_path = item.get("path") or ""
                    if item.get("type") == "dir":
                        links.extend(self._list_yandex_folder(public_key, item_path))
                    elif is_processable_file(item.get("name", "")):
                        href = self._yandex_href(public_key, item_path)
                        if href:
                            links.append(Link(href))
                    if len(links) >= FOLDER_FILE_LIMIT:
                        break
                offset += len(items)
                if offset >= (embedded.get("total") or 0):
                    break
        except Exception as e:
            LOGGER.warning("Yandex folder list error: %s", e)
        return links[:FOLDER_FILE_LIMIT]

    def resolve_yandex(self, url: str, aggressive: bool) -> List[Link]:
        """Папку Диск отдаёт архивом — его не качаем, а берём фото из папки,
        когда включён поиск по папкам."""
        href = self._yandex_href(url)
        if not href:
            return [Link(url)]
        if "/zip/" not in href:
            return [Link(href)]
        if not aggressive:
            return [Link(url, error=FOLDER_MESSAGE)]
        links = self._list_yandex_folder(url)
        return links or [Link(url, error="В папке Яндекс.Диска не найдено фото (JPG, PNG или WebP)")]

    # ============================================================
    # MAIL.RU CLOUD
    # ============================================================
    def _mail_base_url(self, weblink: str) -> Optional[str]:
        """Подписанный адрес, с которого Облако отдаёт файлы публикации: он есть только
        в HTML страницы публикации. weblink — раскодированный путь публикации.
        Иногда Облако вместо страницы отдаёт короткую заглушку — пробуем ещё раз."""
        for attempt in range(3):
            try:
                r = self.session.get(f"https://cloud.mail.ru/public{quote(weblink, safe='/')}",
                                     timeout=20, verify=self.verify)
                if r.status_code == 404:
                    return None
                if r.status_code == 200:
                    m = MAIL_BASE_RE.search(r.text)
                    if m:
                        return m.group(1).replace("\\/", "/")
            except Exception as e:
                LOGGER.debug("Mail base URL parse failed: %s", e)
            time.sleep(0.7 * (attempt + 1))
        return None

    def _mail_kind(self, weblink: str) -> Optional[str]:
        """Вид публикации — "file" или "folder": от него зависит, качать файл или перечислять папку."""
        try:
            r = self.session.get(f"{MAIL_API}/file", params={"weblink": weblink},
                                 timeout=10, verify=self.verify)
            if r.status_code == 200:
                return (r.json().get("body") or {}).get("kind")
        except Exception as e:
            LOGGER.debug("Mail file API failed: %s", e)
        return None

    @staticmethod
    def _mail_file_url(base: str, weblink: str) -> str:
        return f"{base.rstrip('/')}/{quote(weblink.lstrip('/'), safe='/')}"

    def _list_mail_folder(self, base: str, weblink: str) -> List[Link]:
        """Фото из папки публикации и её подпапок, в порядке «как человек» (файл_2 раньше файла_10)."""
        links: List[Link] = []
        offset = 0
        try:
            while offset <= MAIL_FOLDER_MAX_ITEMS and len(links) < FOLDER_FILE_LIMIT:
                r = self.session.get(f"{MAIL_API}/folder",
                                     params={"weblink": weblink, "offset": offset,
                                             "limit": MAIL_FOLDER_LIMIT, "api": 2},
                                     timeout=20, verify=self.verify)
                if r.status_code != 200:
                    break
                data = r.json()
                if data.get("status") != 200:
                    break
                body = data.get("body") or {}
                items = body.get("list") or []
                if not items:
                    break
                for item in sorted(items, key=lambda item: natural_key(str(item.get("name", "")))):
                    kind = item.get("kind") or item.get("type") or ""
                    name = item.get("name", "")
                    item_weblink = item.get("weblink", "")
                    if kind == "folder":
                        links.extend(self._list_mail_folder(base, item_weblink))
                    elif is_processable_file(name):
                        file_path = item_weblink if item_weblink.endswith("/" + name) else f"{item_weblink}/{name}"
                        links.append(Link(self._mail_file_url(base, file_path)))
                    if len(links) >= FOLDER_FILE_LIMIT:
                        break
                total = body.get("count") or {}
                if offset + len(items) >= total.get("folders", 0) + total.get("files", 0):
                    break
                offset += MAIL_FOLDER_LIMIT
        except Exception as e:
            LOGGER.warning("Mail folder list error: %s", e)
        return links[:FOLDER_FILE_LIMIT]

    def resolve_mail(self, public_key: str, aggressive: bool) -> List[Link]:
        # Путь публикации раскодируется: дальше он кодируется заново — каждый раз для своего адреса
        path = unquote(urlparse(public_key).path)
        weblink = path[len("/public"):] if path.startswith("/public/") else path
        base = self._mail_base_url(weblink)
        if not base:
            return [Link(public_key)]  # страницу не разобрать — пусть worker попробует скачать как есть
        if self._mail_kind(weblink) == "folder":
            if not aggressive:
                return [Link(public_key, error=FOLDER_MESSAGE)]
            links = self._list_mail_folder(base, weblink)
            return links or [Link(public_key, error="В папке Облака Mail.ru не найдено фото (JPG, PNG или WebP)")]
        return [Link(self._mail_file_url(base, weblink))]

    # ============================================================
    # GOOGLE DRIVE
    # ============================================================
    @staticmethod
    def parse_google_id(url: str) -> Optional[str]:
        """Извлекает file/folder ID из любой формы ссылки Google Drive."""
        if not url:
            return None
        m = re.search(r'[?&]id=([a-zA-Z0-9_\-]+)', url)
        if m:
            return m.group(1)
        m = re.search(r'/(?:file/d/|folders/|drive/folders/|drive/u/\d+/folders/)([a-zA-Z0-9_\-]+)', url)
        if m:
            return m.group(1)
        return None

    @staticmethod
    def is_google_drive_folder(url: str) -> bool:
        if not url:
            return False
        lowered = url.lower()
        return ('/folders/' in lowered or '/folderview' in lowered or 'type=folder' in lowered) and 'drive.google.com' in lowered

    def resolve_google_drive(self, url: str, aggressive: bool) -> List[Link]:
        file_id = self.parse_google_id(url)
        if not file_id:
            return [Link(url)]

        if self.is_google_drive_folder(url):
            if not aggressive:
                return [Link(url, error=FOLDER_MESSAGE)]
            files = self._list_google_drive_folder(file_id)
            return files or [Link(url, error="В папке Google Drive не найдено фото или она недоступна")]

        candidates = [
            f"https://drive.google.com/uc?export=download&id={file_id}",
            f"https://drive.google.com/uc?export=view&id={file_id}",
            f"https://drive.google.com/thumbnail?id={file_id}&sz=w2000",
            f"https://lh3.googleusercontent.com/d/{file_id}=s0",
            f"https://lh3.googleusercontent.com/d/{file_id}=w2000",
        ]
        results = []
        for candidate in candidates:
            r = None
            try:
                r = self.session.get(
                    candidate, timeout=15, verify=self.verify, allow_redirects=True, stream=True,
                    headers={"Referer": "https://drive.google.com/"}
                )
                if r.status_code != 200:
                    continue
                if "text/html" in r.headers.get("Content-Type", "").lower():
                    html = r.text  # небольшой HTML, тело читается здесь
                    m = re.search(r'href="(/uc\?export=download[^"]+)"', html)
                    if m:
                        results.append(Link("https://drive.google.com" + m.group(1).replace("&amp;", "&")))
                        continue
                    m = re.search(r'"downloadUrl"\s*:\s*"([^"]+)"', html)
                    if m:
                        results.append(Link(m.group(1).replace("\\u003d", "=").replace("\\/", "/")))
                        continue
                    m = re.search(r'<meta[^>]+property=["\']og:image["\'][^>]+content=["\']([^"\']+)["\']', html, re.I)
                    if m:
                        results.append(Link(m.group(1)))
                        continue
                    continue
                # Файл подтверждён только по заголовкам — тело не читаем,
                # его целиком скачает worker
                return [Link(candidate)]
            except Exception as e:
                LOGGER.debug("GDrive %s failed: %s", candidate, e)
            finally:
                if r is not None:
                    try:
                        r.close()
                    except Exception:
                        pass
        return results[:1] if results else [Link(url)]

    def _list_google_drive_folder(self, folder_id: str) -> List[Link]:
        links: List[Link] = []
        try:
            r = self.session.get(
                f"https://drive.google.com/drive/folders/{folder_id}",
                timeout=20, verify=self.verify, allow_redirects=True,
                headers={"Referer": "https://drive.google.com/"}
            )
            if r.status_code != 200:
                return []
            html = r.text

            def add(file_id: str) -> None:
                links.append(Link(f"https://drive.google.com/uc?export=download&id={file_id}"))

            m = re.search(r'AF_initDataCallback\(\{key:\s*[\'"](\w+)[\'"].*?data:(.*?)\}\);', html, re.DOTALL)
            if m:
                seen = set()
                for fid in re.findall(r'"([a-zA-Z0-9_\-]{20,})"', m.group(2)):
                    if fid in seen or fid == folder_id:
                        continue
                    seen.add(fid)
                    add(fid)
                    if len(links) >= GDRIVE_FOLDER_LIMIT:
                        break
            if links:
                return links

            for m in re.finditer(r'href="(/file/d/([a-zA-Z0-9_\-]+)/view[^"]*)"', html):
                add(m.group(2))
                if len(links) >= GDRIVE_FOLDER_LIMIT:
                    break
            if links:
                return links

            for m in re.finditer(r'data-id="([a-zA-Z0-9_\-]+)"', html):
                if m.group(1) == folder_id:
                    continue
                add(m.group(1))
                if len(links) >= GDRIVE_FOLDER_LIMIT:
                    break
        except Exception as e:
            LOGGER.debug("GDrive folder list failed: %s", e)
        return links

    # ============================================================
    # DROPBOX
    # ============================================================
    @staticmethod
    def is_dropbox(url: str) -> bool:
        if not url:
            return False
        lowered = url.lower()
        return ('dropbox.com' in lowered) or ('dl.dropboxusercontent.com' in lowered)

    def resolve_dropbox(self, url: str) -> List[Link]:
        try:
            if 'dl.dropboxusercontent.com' in url:
                return [Link(url)]
            if 'dl=' in url:
                return [Link(re.sub(r'dl=\d', 'dl=1', url))]
            return [Link(url + ('&dl=1' if '?' in url else '?dl=1'))]
        except Exception:
            return [Link(url)]

    # ============================================================
    # ONEDRIVE / SHAREPOINT
    # ============================================================
    @staticmethod
    def is_onedrive(url: str) -> bool:
        if not url:
            return False
        lowered = url.lower()
        return any(domain in lowered for domain in (
            'onedrive.live.com', '1drv.ms', 'sharepoint.com', 'office.com', 'skydrive.com', 'storage.live.com'
        ))

    def resolve_onedrive(self, url: str) -> List[Link]:
        try:
            if '1drv.ms' in url.lower():
                try:
                    r = self.session.get(
                        url, timeout=10, verify=self.verify, allow_redirects=True,
                        headers={"User-Agent": "Mozilla/5.0"}
                    )
                    return [Link(r.url)]
                except Exception:
                    return [Link(url)]
            if 'onedrive.live.com' in url.lower():
                return [Link(url + ('&' if '?' in url else '?') + 'download=1')]
            return [Link(url)]
        except Exception:
            return [Link(url)]

    # ============================================================
    # ROUTER — главная точка входа для распознавания URL
    # ============================================================
    def resolve(self, url: str, aggressive: bool = True) -> List[Link]:
        try:
            lowered = url.lower()
            if 'drive.google.com' in lowered:
                return self.resolve_google_drive(url, aggressive)
            if self.is_dropbox(url):
                return self.resolve_dropbox(url)
            if self.is_onedrive(url):
                return self.resolve_onedrive(url)
            if 'yadi.sk' in lowered or 'disk.yandex' in lowered or '360.yandex' in lowered:
                return self.resolve_yandex(url, aggressive)
            if 'cloud.mail.ru' in lowered:
                return self.resolve_mail(url, aggressive)
        except Exception as e:
            LOGGER.debug("resolve(%s) failed: %s", url, e)
        return [Link(url)]
