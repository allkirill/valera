"""Обработка изображений: поворот по EXIF, приведение к заданному размеру, водяной знак, сохранение."""
import os
from typing import NamedTuple, Optional

from PIL import Image as PILImage, ImageOps

from valera_app.config import ALIGN_HEIGHT, CAT_OK, CAT_SIZE_WARN, AppSettings, Defaults
from valera_app.runtime import LOGGER


class ProcessResult(NamedTuple):
    image: PILImage.Image
    category: str    # CAT_OK | CAT_SIZE_WARN
    message: str     # пояснение для лога, пустое для CAT_OK


def ensure_rgb(img: PILImage.Image, bg: tuple = (255, 255, 255)) -> PILImage.Image:
    """Убирает прозрачность, подкладывая фон под пиксели с альфой."""
    if img.mode == "P" and "transparency" in img.info:
        img = img.convert("RGBA")
    if "A" in img.getbands():
        rgba = img.convert("RGBA")
        rgb = PILImage.new("RGB", rgba.size, bg)
        rgb.paste(rgba, mask=rgba.split()[3])
        return rgb
    return img.convert("RGB")


def load_image(path: str) -> PILImage.Image:
    """Читает файл в RGBA и разворачивает по EXIF Orientation — иначе фото
    с таким тегом обрабатывается «лёжа на боку»."""
    with PILImage.open(path) as src:
        return ImageOps.exif_transpose(src).convert("RGBA")


def save_image(img: PILImage.Image, path: str, fmt: Optional[str] = None) -> None:
    """Сохраняет изображение в jpg/png/webp; без fmt формат берётся из расширения пути.
    JPG не хранит прозрачность — она заменяется белым. Изображение закрывается:
    повторное сохранение того же объекта невозможно."""
    fmt = (fmt or os.path.splitext(path)[1].lstrip(".")).lower()
    if fmt not in ("jpg", "jpeg", "png", "webp"):
        raise ValueError(f"Неизвестный формат: {fmt}")
    try:
        if fmt in ("jpg", "jpeg"):
            if img.mode not in ("RGB", "L"):
                img = ensure_rgb(img)
            img.save(path, "JPEG", quality=Defaults.JPEG_QUALITY, optimize=True)
        elif fmt == "webp":
            img.save(path, "WEBP", optimize=True, quality=Defaults.WEBP_QUALITY)
        else:
            img.save(path, "PNG", optimize=True)
    finally:
        img.close()


class ImageProcessor:
    def apply_watermark(self, img: PILImage.Image, watermark_path: str) -> PILImage.Image:
        if not watermark_path or not os.path.exists(watermark_path):
            return img
        try:
            watermark = PILImage.open(watermark_path).convert("RGBA")
            iw, ih = img.size
            max_w = max(iw // Defaults.WM_MAX_RATIO, Defaults.WM_MIN_SIZE)
            max_h = max(ih // Defaults.WM_MAX_RATIO, Defaults.WM_MIN_SIZE)
            watermark.thumbnail((max_w, max_h), PILImage.LANCZOS)
            wm_w, wm_h = watermark.size
            padding = max(iw // 50, 10)
            pos = (iw - wm_w - padding, ih - wm_h - padding)
            alpha = watermark.split()[3]
            alpha = alpha.point(lambda p: int(p * Defaults.WM_OPACITY))
            watermark.putalpha(alpha)
            if img.mode != "RGBA":
                img = img.convert("RGBA")
            img.paste(watermark, pos, watermark)
            watermark.close()
            return img
        except Exception as e:
            LOGGER.error("Watermark error: %s", e)
            return img

    def process(self, img: PILImage.Image, s: AppSettings) -> ProcessResult:
        """Приводит выбранную сторону (высоту или ширину) в диапазон от min_px до max_px,
        сохраняя пропорции. Фото меньше минимума увеличивается до него всегда — даже если
        для этого нужно больше max_upscale_pct; тогда результат помечается."""
        w, h = img.size
        if w == 0 or h == 0:
            raise ValueError("Пустое изображение")

        side = h if s.align == ALIGN_HEIGHT else w
        scale = 1.0
        category, message = CAT_OK, ""
        if s.min_px > 0 and side < s.min_px:
            scale = s.min_px / side
            gained = round((scale - 1) * 100)
            if s.max_upscale_pct > 0 and gained > s.max_upscale_pct:
                category = CAT_SIZE_WARN
                message = f"Увеличено на {gained} % — больше лимита {s.max_upscale_pct} %"
        elif s.max_px > 0 and side > s.max_px:
            scale = s.max_px / side
        if scale != 1.0:
            img = img.resize((max(1, int(w * scale)), max(1, int(h * scale))), PILImage.LANCZOS)

        if s.watermark_path:
            img = self.apply_watermark(img, s.watermark_path)
        return ProcessResult(img, category, message)
