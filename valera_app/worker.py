"""Фоновая обработка: скачивание по ссылкам из Excel или обход папки, приведение фото к размеру и формату."""
import os
import re
import tempfile
import threading
import time
import traceback
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Dict, List, NamedTuple, Optional, Tuple
from urllib.parse import urljoin, urlparse

from valera_app.cloud import META_REFRESH_RE, CloudResolver, find_file_links
from valera_app.config import (
    CAT_SIZE_WARN,
    DIR_DONE,
    FILL_ERROR,
    FILL_OK,
    FILL_SIZE_WARN,
    FOLDER_SORT_EXCEL,
    LOG_ERROR,
    LOG_INFO,
    LOG_OK,
    LOG_WARN,
    RAW_PREFIX,
    RENAME_BY_ARTICLE,
    SOURCE_EXCEL,
    AppSettings,
    Defaults,
    UserError,
)
from valera_app.excel_io import ExcelManager, mark_cell, report_copy_path, rewrite_blocker
from valera_app.imaging import ImageProcessor, ProcessResult, load_image, save_image
from valera_app.runtime import LOGGER, write_crash_report
from valera_app.utils import (
    cell_urls,
    col_letter_to_index,
    detect_ext_from_bytes,
    is_pdf_file,
    is_processable_file,
    sanitize_filename,
)

# Шкала прогресса: подготовка задач 1–5 %, скачивание 5–70 %, обработка 70–100 %
SUBMIT_PROGRESS_MAX = 5
DOWNLOAD_PROGRESS_START = 5
DOWNLOAD_PROGRESS_SPAN = 65
PROCESS_PROGRESS_START = 70
PROCESS_PROGRESS_SPAN = 30
HTML_PEEK_BYTES = 65536          # сколько символов HTML-обёртки разбирается в поисках прямой ссылки
HTML_CANDIDATES_TO_TRY = 5
PDF_MESSAGE = "PDF не поддерживается — нужна ссылка на фото (JPG, PNG или WebP)"


class Signal:
    """Простая рассылка событий: обработчик подключается connect() и получает emit(*args).

    Обработчики вызываются в том потоке, где случилось событие, поэтому окно принимает
    события не напрямую, а через очередь, которую разбирает его цикл."""

    def __init__(self):
        self._handlers = []

    def connect(self, handler) -> None:
        self._handlers.append(handler)

    def disconnect(self, handler) -> None:
        if handler in self._handlers:
            self._handlers.remove(handler)

    def emit(self, *args) -> None:
        for handler in tuple(self._handlers):
            handler(*args)


class DownloadJob(NamedTuple):
    cell: object      # ячейка Excel, которая красится по результату
    url: str          # ссылка из ячейки
    fetch_url: str    # прямой адрес после resolve()
    dest: str         # папка результата относительно папки прайса: лист/артикул
    article: str      # имя артикула — для имени готового файла
    number: int       # порядковый номер фото внутри артикула


class DownloadResult(NamedTuple):
    path: Optional[str]          # имя скачанного файла во временной папке, при ошибке None
    error: Optional[str]
    size: int


class ExcelColumns(NamedTuple):
    url_cols: List[int]
    article_col: int
    max_col: int

    @classmethod
    def from_settings(cls, s: AppSettings) -> "ExcelColumns":
        first = col_letter_to_index(s.url_from)
        last = col_letter_to_index(s.url_to)
        if first > last:
            first, last = last, first
        article = col_letter_to_index(s.article_col)
        return cls(url_cols=list(range(first, last + 1)), article_col=article, max_col=max(article, last) + 1)


def _outcome(category: str):
    """Цвет ячейки отчёта, ключ счётчика и статус лога для категории результата."""
    if category == CAT_SIZE_WARN:
        return FILL_SIZE_WARN, "size_warn", LOG_WARN
    return FILL_OK, "ok", LOG_OK


class Worker:
    """Фоновая обработка в отдельном потоке. О событиях сообщает через Signal: обработчики
    вызываются в этом же потоке, поэтому интерфейс принимает события через очередь."""

    def __init__(self, settings: AppSettings):
        self.s = settings
        self.stats = self._new_stats()
        self.processor = ImageProcessor()
        self.resolver = CloudResolver(verify_ssl=settings.ssl_verify)
        self.start_time = 0.0
        self.executor: Optional[ThreadPoolExecutor] = None
        self.session_closed = False
        self._thread: Optional[threading.Thread] = None
        self._paused = False
        self._cancelled = False
        self._submitted = 0
        self._last_progress = -1
        self._last_log_time = 0.0
        self.progress = Signal()
        self.stats_updated = Signal()
        self.log_row = Signal()
        self.work_done = Signal()
        self.error = Signal()

    @staticmethod
    def _new_stats() -> dict:
        return {"ok": 0, "size_warn": 0, "fail": 0, "bytes": 0}

    # ------------------------------------------------------------
    # Управление потоком
    # ------------------------------------------------------------
    def start(self) -> None:
        self._thread = threading.Thread(target=self._thread_main, name="ValeraWorker", daemon=True)
        self._thread.start()

    def _thread_main(self) -> None:
        try:
            self.run()
        except BaseException:
            # run() сам сообщает об ошибках; сюда попадает только сбой в самом сообщении
            LOGGER.critical("Worker thread crashed", exc_info=True)
            message = traceback.format_exc()
            write_crash_report(
                context=f"source_type={self.s.source_type}, source={self.s.source}, out_dir={self.s.out_dir}"
            )
            if not self._cancelled:
                self.error.emit(message)

    def isRunning(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    def wait(self, milliseconds: Optional[int] = None) -> bool:
        """Ждёт окончания потока (не дольше заданного времени); True, если поток уже закончился."""
        thread = self._thread
        if thread is not None:
            thread.join(None if milliseconds is None else milliseconds / 1000)
        return not self.isRunning()

    def pause(self) -> None:
        self._paused = True

    def resume(self) -> None:
        self._paused = False

    def is_paused(self) -> bool:
        return self._paused

    def cancel(self) -> None:
        self._cancelled = True
        self._paused = False
        self._close_session()
        self._shutdown_executor(wait=False, cancel_pending=True)

    def check_cancel(self) -> bool:
        return self._cancelled

    def check_pause(self) -> None:
        while self._paused and not self._cancelled:
            time.sleep(0.05)

    def _close_session(self) -> None:
        if self.session_closed:
            return
        self.session_closed = True
        try:
            self.resolver.session.close()
        except Exception as e:
            LOGGER.debug("Session close failed: %s", e)

    def _shutdown_executor(self, wait: bool, cancel_pending: bool = False) -> None:
        executor, self.executor = self.executor, None
        if executor is None:
            return
        try:
            executor.shutdown(wait=wait, cancel_futures=cancel_pending)
        except Exception as e:
            LOGGER.debug("Executor shutdown failed: %s", e)

    # ------------------------------------------------------------
    # Сигналы в интерфейс
    # ------------------------------------------------------------
    def emit_stats(self) -> None:
        st = self.stats
        self.stats_updated.emit(
            st["ok"], st["size_warn"], st["fail"], st["bytes"],
            time.time() - self.start_time,
        )

    def log(self, status: str, source: str, message: str = "") -> None:
        """Строка журнала идёт бегущей строкой в окно, а целиком — в файл valera.log."""
        self.log_row.emit(status, source, message)
        LOGGER.info("%s %s: %s", status, source, message)

    # ------------------------------------------------------------
    # Запуск
    # ------------------------------------------------------------
    def run(self):
        try:
            self.start_time = time.time()
            self.stats = self._new_stats()
            if self.s.source_type == SOURCE_EXCEL:
                self.process_excel()
            else:
                self.process_folder(self.s.source, self.s.out_dir)
        except UserError as e:
            if not self._cancelled:
                LOGGER.error("Worker stopped: %s", e)
                self.error.emit(str(e))
                return
        except Exception:
            if not self._cancelled:
                LOGGER.exception("Worker crash")
                write_crash_report(
                    context=f"source_type={self.s.source_type}, source={self.s.source}, out_dir={self.s.out_dir}"
                )
                self.error.emit(traceback.format_exc())
                return
            # Прерванные отменой загрузки и пул падают с ошибками — это не сбой
            LOGGER.debug("Cancelled:\n%s", traceback.format_exc())
        finally:
            # Пока загрузки не завершены, о завершении не сообщается: файлы не появятся
            # в папках после сообщения «Готово»
            self._shutdown_executor(wait=True)
            self._close_session()

        self.stats["time"] = time.time() - self.start_time
        self.stats["cancelled"] = self._cancelled
        self.work_done.emit(self.stats)

    def _convert(self, raw_path: str) -> ProcessResult:
        return self.processor.process(load_image(raw_path), self.s)

    # ------------------------------------------------------------
    # Excel: скачать ссылки видимых листов → обработать → отчёт в прайс
    # ------------------------------------------------------------
    def process_excel(self) -> None:
        source = self.s.source
        # Результат — одна папка с именем прайса; скачанные исходники в неё не попадают
        out_dir = os.path.join(self.s.out_dir, os.path.splitext(os.path.basename(source))[0])
        self.stats["processed_dir"] = out_dir

        xl = ExcelManager(source)
        try:
            wb = xl.load()
        except Exception as e:
            raise UserError(f"Не удалось открыть файл Excel: {e}") from e
        try:
            cols = ExcelColumns.from_settings(self.s)
            sheets, total_urls = self._sheets_to_process(xl, cols)
            # Скачанное — промежуточные файлы: они живут во временной папке и удаляются всегда
            with tempfile.TemporaryDirectory(prefix="valera_", ignore_cleanup_errors=True) as dl_dir:
                executor = ThreadPoolExecutor(max_workers=Defaults.DOWNLOAD_WORKERS)
                self.executor = executor
                try:
                    jobs = self._submit_downloads(dl_dir, sheets, total_urls, cols, executor)
                    by_raw = self._collect_downloads(jobs)
                finally:
                    # Дожидаемся уже запущенных загрузок и при отмене: ожидающие отменены
                    # в cancel(), летящие обрываются проверкой флага в _read_capped()
                    executor.shutdown(wait=True)
                    self.executor = None
                self._process_downloaded(dl_dir, out_dir, by_raw)
            if self.check_cancel():
                return  # отменённый запуск прайс не переписывает
            self._save_report(wb)
        finally:
            xl.close()

    def _sheets_to_process(self, xl: ExcelManager, cols: ExcelColumns) -> Tuple[List, int]:
        """Видимые листы со ссылками и общее число ссылок в них. Скрытый лист — служебные
        данные: его ссылки не ждут в результате, поэтому он пропускается с записью в журнале."""
        counts = xl.count_links_per_sheet(cols.url_cols, cols.article_col)
        visible = [(sheet, count) for sheet, count in counts if count and sheet.sheet_state == "visible"]
        hidden = [f"{sheet.title} ({count})" for sheet, count in counts if count and sheet.sheet_state != "visible"]
        if not visible:
            if hidden:
                raise UserError("Ссылки есть только в скрытых листах: " + ", ".join(hidden)
                                + ". Сделайте лист видимым и запустите снова.")
            raise UserError("В Excel нет ссылок!")
        if hidden:
            self.log(LOG_INFO, "Листы", "Скрытые листы пропущены: " + ", ".join(hidden))
        return [sheet for sheet, _ in visible], sum(count for _, count in visible)

    def _folder_name(self, article, row_number: int) -> str:
        name = sanitize_filename(str(article))
        if self.s.folder_sort == FOLDER_SORT_EXCEL:
            return f"{row_number:03d} - {name}"
        return name

    def _submit_downloads(self, dl_dir: str, sheets: List, total_urls: int, cols: ExcelColumns,
                          executor: ThreadPoolExecutor) -> Dict:
        """Перебирает ячейки видимых листов, раскрывает ссылки в прямые и ставит загрузки в пул."""
        jobs = {}
        self._submitted = 0
        self._last_progress = -1
        self._last_log_time = 0.0
        number = 0
        self.progress.emit(1)
        self.log(LOG_INFO, "Загрузка", f"Найдено {total_urls} ссылок, готовлю задачи…")

        stopped = False
        for sheet in sheets:
            if stopped:
                break
            sheet_dir = sanitize_filename(sheet.title)
            for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row, max_col=cols.max_col):
                if stopped:
                    break
                if self.check_cancel():
                    stopped = True
                    break
                self.check_pause()
                article = row[cols.article_col].value if cols.article_col < len(row) else None
                if not article:
                    continue
                folder = self._folder_name(article, row[0].row)
                name = sanitize_filename(str(article))
                idx = 1
                for col in cols.url_cols:
                    if stopped:
                        break
                    if col >= len(row) or not row[col].value:
                        continue
                    cell = row[col]
                    for url in cell_urls(cell):
                        if stopped:
                            break
                        if self.check_cancel():
                            stopped = True
                            break
                        self.check_pause()
                        for link in self.resolver.resolve(url, aggressive=self.s.aggressive_parse):
                            if link.error:
                                self._register_download_error(cell, url, link.error)
                                continue
                            try:
                                number += 1
                                future = executor.submit(self._download_task, link.url, dl_dir, number)
                            except RuntimeError:  # пул уже закрыт отменой
                                stopped = True
                                break
                            jobs[future] = DownloadJob(cell, url, link.url, os.path.join(sheet_dir, folder), name, idx)
                            idx += 1
                            self._report_submit_progress(total_urls)

        if not stopped:
            self.log(LOG_INFO, "Загрузка", f"Все {self._submitted} задач в работе, ждём скачивания…")
        return jobs

    def _report_submit_progress(self, total_urls: int) -> None:
        self._submitted += 1
        now = time.time()
        if (now - self._last_log_time) > 5.0 or self._submitted % 25 == 1:
            self.log(LOG_INFO, "Загрузка", f"Подготовлено {self._submitted} задач…")
            self._last_log_time = now
        percent = min(SUBMIT_PROGRESS_MAX, max(1, int(self._submitted * SUBMIT_PROGRESS_MAX / max(1, total_urls))))
        if percent != self._last_progress:
            self.progress.emit(percent)
            self._last_progress = percent

    def _collect_downloads(self, jobs: Dict) -> Dict:
        """Ждёт загрузки и возвращает {имя скачанного файла: его задание}."""
        by_raw = {}
        done = 0
        for future in as_completed(jobs):
            if self.check_cancel():
                for pending in jobs:
                    pending.cancel()
                break
            self.check_pause()
            job = jobs[future]
            try:
                result = future.result()
                if result.path:
                    self.stats["bytes"] += result.size
                    by_raw[result.path] = job
                    self.log(LOG_OK, job.fetch_url, f"Скачано {result.size / (1024 * 1024):.1f} МБ")
                else:
                    self._register_download_error(job.cell, job.fetch_url, result.error)
            except Exception as e:
                self._register_download_error(job.cell, job.url, str(e))
            done += 1
            self._report_download_progress(done)
            self.emit_stats()
        return by_raw

    def _register_download_error(self, cell, url: str, error: Optional[str]) -> None:
        if self.check_cancel():
            return
        mark_cell(cell, FILL_ERROR)
        self.log(LOG_ERROR, url, error)
        self.stats["fail"] += 1

    def _report_download_progress(self, done: int) -> None:
        if self._submitted > 0:
            percent = DOWNLOAD_PROGRESS_START + min(
                DOWNLOAD_PROGRESS_SPAN, int(done * DOWNLOAD_PROGRESS_SPAN / self._submitted)
            )
        else:
            percent = DOWNLOAD_PROGRESS_START + DOWNLOAD_PROGRESS_SPAN
        if percent != self._last_progress:
            self.progress.emit(percent)
            self._last_progress = percent
        now = time.time()
        if (now - self._last_log_time) > 0.5:
            self.log(LOG_INFO, "Загрузка", f"Скачано {done}/{self._submitted}")
            self._last_log_time = now

    def _download_task(self, fetch_url: str, dl_dir: str, number: int) -> DownloadResult:
        """Работает в потоке пула: качает один файл во временную папку под именем raw_<number>."""
        try:
            content, ctype, disposition, fetch_url = self._fetch_file(fetch_url)
            if self._is_pdf(content, ctype, disposition, fetch_url):
                raise Exception(PDF_MESSAGE)
            if detect_ext_from_bytes(content) == ".zip":
                raise Exception("Получен архив ZIP вместо фото — ссылка ведёт на папку или архив")
            return self._save_image_bytes(content, ctype, fetch_url, dl_dir, number)
        except Exception as e:
            return DownloadResult(None, str(e), 0)

    @staticmethod
    def _is_pdf(content, ctype: str, disposition: str, fetch_url: str) -> bool:
        return (
            fetch_url.lower().endswith(".pdf") or "application/pdf" in ctype or ".pdf" in disposition
            or (len(content) >= 5 and content[:5] == b'%PDF-')
        )

    def _save_image_bytes(self, content, ctype: str, fetch_url: str, dl_dir: str, number: int) -> DownloadResult:
        ext = ".jpg"
        if "image/png" in ctype or fetch_url.lower().endswith(".png"):
            ext = ".png"
        elif "image/webp" in ctype or fetch_url.lower().endswith(".webp"):
            ext = ".webp"
        ext = detect_ext_from_bytes(content) or ext
        raw_name = f"{RAW_PREFIX}{number}{ext}"
        with open(os.path.join(dl_dir, raw_name), "wb") as f:
            f.write(content)
        return DownloadResult(raw_name, None, len(content))

    def _fetch_file(self, fetch_url: str):
        """GET ссылки с ограничением размера; HTML-обёртка раскручивается до самого файла.
        Возвращает (содержимое, content-type, content-disposition, итоговый адрес)."""
        parsed = urlparse(fetch_url)
        resp = self.resolver.session.get(
            fetch_url, timeout=(15, 120), stream=True,
            headers={"Referer": f"{parsed.scheme}://{parsed.netloc}/"},
            verify=self.s.ssl_verify, allow_redirects=True
        )
        try:
            if resp.status_code != 200:
                raise Exception(f"Status {resp.status_code}")
            content = self._read_capped(resp)
            ctype = resp.headers.get("Content-Type", "").lower()
            disposition = resp.headers.get("Content-Disposition", "").lower()
        finally:
            resp.close()

        if "text/html" in ctype and len(content) > 1024:
            content, ctype, disposition, fetch_url = self._unwrap_html(content, ctype, disposition, fetch_url)
        return content, ctype, disposition, fetch_url

    def _unwrap_html(self, content, ctype: str, disposition: str, fetch_url: str):
        """Вместо файла пришла HTML-страница: meta-refresh, затем (если включён умный парсинг) ссылки из разметки."""
        html = content[:HTML_PEEK_BYTES].decode('utf-8', errors='ignore')

        m = META_REFRESH_RE.search(html)
        if m:
            redirect_url = m.group(1).replace('&amp;', '&')
            if not redirect_url.startswith(('http://', 'https://')):
                redirect_url = urljoin(fetch_url, redirect_url)
            try:
                resp = self.resolver.session.get(
                    redirect_url, timeout=(15, 60), stream=True, headers={"Referer": fetch_url},
                    verify=self.s.ssl_verify, allow_redirects=True
                )
                try:
                    resp_type = resp.headers.get("Content-Type", "").lower()
                    if resp.status_code == 200 and "text/html" not in resp_type:
                        content = self._read_capped(resp)
                        ctype = resp_type
                        disposition = resp.headers.get("Content-Disposition", "").lower()
                finally:
                    resp.close()
            except Exception as e:
                LOGGER.debug("HTML meta-refresh follow failed: %s", e)

        if "text/html" in ctype and self.s.aggressive_parse:
            for candidate, _ in find_file_links(html, fetch_url)[:HTML_CANDIDATES_TO_TRY]:
                resp = None
                try:
                    resp = self.resolver.session.get(
                        candidate, timeout=(15, 60), stream=True, headers={"Referer": fetch_url},
                        verify=self.s.ssl_verify, allow_redirects=True
                    )
                    candidate_type = resp.headers.get("Content-Type", "").lower()
                    if resp.status_code != 200 or "text/html" in candidate_type:
                        continue
                    content = self._read_capped(resp)
                    ctype, disposition, fetch_url = candidate_type, resp.headers.get("Content-Disposition", "").lower(), candidate
                    break
                except Exception as e:
                    LOGGER.debug("HTML candidate %s failed: %s", candidate, e)
                finally:
                    if resp is not None:
                        resp.close()

        if "text/html" in ctype:
            raise Exception("Получена HTML-страница вместо файла. Ссылка устарела или требует авторизации.")
        return content, ctype, disposition, fetch_url

    def _read_capped(self, resp) -> bytearray:
        """Читает тело ответа порциями, ограничивая размер файла (защита от исчерпания ОЗУ).
        bytearray — без копии в bytes, пиковая память вдвое меньше."""
        max_bytes = Defaults.MAX_DOWNLOAD_MB * 1024 * 1024
        buf = bytearray()
        for chunk in resp.iter_content(chunk_size=256 * 1024):
            if not chunk:
                continue
            buf.extend(chunk)
            if len(buf) > max_bytes:
                raise Exception(f"Файл больше {Defaults.MAX_DOWNLOAD_MB} МБ — пропуск")
            if self._cancelled:
                raise Exception("Отменено")
        return buf

    def _process_downloaded(self, dl_dir: str, out_dir: str, by_raw: Dict) -> None:
        """Скачанные файлы по порядку приводятся к размеру и формату и раскладываются по папкам."""
        self.log(LOG_INFO, "Обработка", "Начинаю обработку...")
        raw_files = [name for name in os.listdir(dl_dir) if is_processable_file(name)]
        raw_files.sort(key=lambda name: int(re.sub(r"\D", "", name) or 0))
        for i, raw_name in enumerate(raw_files):
            if self.check_cancel():
                break
            self.check_pause()
            job = by_raw.get(raw_name)
            if job is None:
                continue
            ext = f".{self.s.fmt}"  # расширение у результата — заданного формата, а не у скачанного файла
            if self.s.rename_mode == RENAME_BY_ARTICLE:
                name = f"{job.article}_{job.number}{ext}"
            else:
                name = f"{RAW_PREFIX}{job.number}{ext}"
            self._process_downloaded_image(os.path.join(dl_dir, raw_name), os.path.join(out_dir, job.dest, name),
                                           name, job.cell)
            self.emit_stats()
            self.progress.emit(PROCESS_PROGRESS_START + int((i + 1) / len(raw_files) * PROCESS_PROGRESS_SPAN))

    def _process_downloaded_image(self, raw_path: str, target: str, name: str, cell) -> None:
        try:
            result = self._convert(raw_path)
            os.makedirs(os.path.dirname(target), exist_ok=True)  # папка не остаётся пустой из-за битого фото
            save_image(result.image, target, self.s.fmt)
        except Exception as e:
            mark_cell(cell, FILL_ERROR)
            self.stats["fail"] += 1
            self.log(LOG_ERROR, name, str(e))
            return
        fill, counter, status = _outcome(result.category)
        mark_cell(cell, fill)
        self._count_result(result, name)

    def _save_report(self, wb) -> None:
        """Отчёт пишется в сам прайс. Прайс, который нельзя переписать без потерь (старый .xls,
        диаграммы, картинки, макросы) или который занят другой программой, не трогается —
        отчёт ложится рядом копией «Отчет_<имя>.xlsx»."""
        source = self.s.source
        try:
            reason = rewrite_blocker(source)
            if reason is None:
                try:
                    wb.save(source)
                except PermissionError:  # прайс открыт, например, в Excel
                    reason = "файл занят другой программой"
                else:
                    self.log(LOG_INFO, "Отчёт", f"Ячейки расписаны в {os.path.basename(source)}")
                    return
            target = report_copy_path(source)
            wb.save(target)
        except Exception as e:
            raise UserError(f"Ошибка Excel: {e}") from e
        self.log(LOG_INFO, "Отчёт", f"Прайс не переписан ({reason}) — отчёт в копии {os.path.basename(target)}")

    # ------------------------------------------------------------
    # Папка с фото
    # ------------------------------------------------------------
    def process_folder(self, src: str, out: str) -> None:
        done_dir = os.path.join(out, DIR_DONE)
        self.stats["processed_dir"] = done_dir
        # В папку результата при обходе не заходим: если «Назначение» внутри исходной
        # папки, повторный запуск иначе дал бы Готово/Готово/Готово…
        done_abs = os.path.normcase(os.path.abspath(done_dir))
        files = []
        for root, dirs, names in os.walk(src):
            dirs[:] = [d for d in dirs if os.path.normcase(os.path.abspath(os.path.join(root, d))) != done_abs]
            for name in sorted(names):
                if is_processable_file(name) or is_pdf_file(name):
                    files.append(os.path.join(root, name))
        if files:
            os.makedirs(done_dir, exist_ok=True)
        for i, fp in enumerate(files):
            if self.check_cancel():
                break
            self.check_pause()
            rel = os.path.relpath(fp, src)
            try:
                if is_pdf_file(fp):
                    raise ValueError(PDF_MESSAGE)
                self._proc_img(fp, os.path.join(done_dir, os.path.splitext(rel)[0] + f".{self.s.fmt}"), rel)
            except Exception as e:
                self.stats["fail"] += 1
                self.log(LOG_ERROR, rel, str(e))
            self.emit_stats()
            self.progress.emit(int((i + 1) / max(1, len(files)) * 100))

    def _proc_img(self, fp: str, target: str, rel: str) -> None:
        result = self._convert(fp)
        os.makedirs(os.path.dirname(target), exist_ok=True)  # папка не остаётся пустой из-за битого фото
        save_image(result.image, target, self.s.fmt)
        self.stats["bytes"] += os.path.getsize(fp)
        self._count_result(result, rel)

    def _count_result(self, result: ProcessResult, name: str) -> None:
        _, counter, status = _outcome(result.category)
        self.stats[counter] += 1
        self.log(status, name, result.message or "Готово")
