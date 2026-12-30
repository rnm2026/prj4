"""Портативный локальный OCR через Indra (datalab-to/indra, ONNX Runtime на CPU).

Особенности:
- Работает 100% офлайн на обычном CPU (без ``llama-server``, Docker, PyTorch и GPU).
- Автоматически ищет локальные веса ONNX в ``models/indra`` или ``models`` рядом с
  ``colibri-converter.exe`` (режим запуска с флешки без записи в ``%USERPROFILE%``).
- Пересортировывает блоки по ``bbox`` и объединяет соседние блоки одной полосы
  (например, два адреса слева и справа в шапке или логотип + реквизиты)
  в невидимую макетную таблицу без рамок — корректно и в Word, и в Excel.
- Автоматически вырезает области ``Picture`` (логотипы, рисунки, печати) из страницы
  и встраивает их прямо в ``.docx`` и ``.xlsx``.
- Поддерживает ручную коррекцию областей (текст / таблица / картинка) с точечным
  пере-распознаванием только изменённых фрагментов.
"""

from __future__ import annotations

import html
import importlib.util
import inspect
import io
import json
import logging
import os
import re
import sys
import tempfile
from collections.abc import Callable, Iterable
from dataclasses import dataclass, field
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

log = logging.getLogger("colibri_converter.render.indra_ocr")

IMAGE_EXTENSIONS: frozenset[str] = frozenset(
    {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}
)
OCR_SORT_MODES: tuple[str, ...] = ("auto", "preview", "row", "xycut", "indra")
LAYOUT_MODES: tuple[str, ...] = ("positioned", "flow")
BLOCK_TYPES: tuple[str, ...] = ("Text", "Table", "Picture")
DEFAULT_OCR_DPI = 200
_CROP_OCR_PAD_PX = 28
_TABLE_CROP_EXPAND_PX = 2
_TABLE_CROP_PAD_PX = 40
_TABLE_AUTO_MARGIN_X = 2
_TABLE_AUTO_MARGIN_Y = 2
DEFAULT_MODEL_REPO = "datalab-to/indra-ocr"
DEFAULT_MODEL_REVISION = "7b8dfd312a0da369f097a2a06972a7c3795c9236"
IMG_TOKEN_PREFIX = "[[COLIBRI_IMG_"
IMG_TOKEN_RE = re.compile(r"\[\[COLIBRI_IMG_(\d+)\]\]")
_PAGE_NUM_RE = re.compile(r"^[-–—\s]*\d{1,4}[-–—\s]*$")

_SAFE_TAGS: frozenset[str] = frozenset(
    {
        "table", "thead", "tbody", "tfoot", "tr", "th", "td", "colgroup", "col",
        "p", "h1", "h2", "h3", "h4", "h5", "h6", "br",
        "b", "strong", "i", "em", "u", "s", "del", "sup", "sub",
        "ul", "ol", "li", "div", "span", "pre", "code", "blockquote", "math",
    }
)
_DROP_CONTENT_TAGS: frozenset[str] = frozenset(
    {"script", "style", "iframe", "object", "embed", "noscript"}
)
_VOID_TAGS: frozenset[str] = frozenset({"br", "col"})
_SAFE_ATTRS: frozenset[str] = frozenset(
    {"colspan", "rowspan", "align", "valign", "width", "height", "style", "data-layout"}
)
_DANGEROUS_CSS_RE = re.compile(r"(url\s*\(|expression\s*\(|javascript\s*:|@import)", re.I)
_DANGEROUS_BLOCK_RE = re.compile(
    r"<(script|style|iframe|object|embed|noscript)\b[^>]*>.*?</\1\s*>",
    re.I | re.S,
)
_HTML_BLOCK_RE = re.compile(r"(<table\b.*?</table>)", re.I | re.S)
_MD_HEADING_RE = re.compile(r"^(#{1,6})\s+(.*)$")
_MD_UL_RE = re.compile(r"^[-*+]\s+(.*)$")
_MD_OL_RE = re.compile(r"^(\d+[.)])\s+(.*)$")
_MD_BOLD_RE = re.compile(r"\*\*(.+?)\*\*|__(.+?)__")
_MD_ITALIC_RE = re.compile(r"(?<!\*)\*(?!\s)(.+?)(?<!\s)\*(?!\*)")

_DEFAULT_HTML_STYLE = """
body { font-family: Calibri, Arial, sans-serif; font-size: 11pt; color: #1F2933; }
h1 { font-size: 16pt; font-weight: bold; margin: 10pt 0 4pt 0; }
h2 { font-size: 14pt; font-weight: bold; margin: 9pt 0 3pt 0; }
h3, h4, h5, h6 { font-size: 12pt; font-weight: bold; margin: 8pt 0 3pt 0; }
p { margin: 0 0 6pt 0; }
table { border-collapse: collapse; margin: 6pt 0; }
td, th { border: 0.5pt solid #8A9BA8; padding: 3pt 5pt; vertical-align: top; }
th { font-weight: bold; background-color: #EEF3F6; }
table[data-layout="true"] td { border: none; background: transparent; padding: 2pt 6pt; }
"""

ImageMap = dict[str, tuple[bytes, float, float]]


class IndraUnavailableError(RuntimeError):
    """Пакет indra-ocr или локальные ONNX-модели недоступны."""


@dataclass
class OcrBlock:
    """Один блок страницы, распознанный Indra или отредактированный вручную."""

    label: str
    bbox: tuple[float, float, float, float]
    content: str
    confidence: float = 1.0
    reading_order: int = 0
    image_bytes: bytes | None = None
    modified: bool = False


@dataclass
class OcrPage:
    """Распознанная страница документа с размерами, блоками и Markdown."""

    index: int
    width: float
    height: float
    blocks: list[OcrBlock] = field(default_factory=list)
    markdown: str = ""


def canonical_block_type(label: str) -> str:
    """Приводит метку блока Indra к одному из трёх типов: Text / Table / Picture."""
    low = (label or "").strip().lower()
    if "table" in low:
        return "Table"
    pic_keys = (
        "picture", "figure", "image", "photo", "logo",
        "stamp", "seal", "graphic", "chart", "diagram", "signature", "emblem",
    )
    if any(k in low for k in pic_keys):
        return "Picture"
    return "Text"


def is_available() -> bool:
    """Возвращает True, если пакет ``indra_ocr`` (``indra-ocr``) установлен."""
    try:
        if importlib.util.find_spec("indra_ocr") is not None:
            return True
    except (ImportError, ValueError):
        pass
    try:
        import indra_ocr  # noqa: F401

        return True
    except ImportError:
        return False


def _dir_has_onnx(path: Path) -> bool:
    if not path.is_dir():
        return False
    try:
        return any(p.suffix.lower() == ".onnx" for p in path.rglob("*.onnx"))
    except OSError:
        return False


def _app_base_dirs() -> list[Path]:
    dirs: list[Path] = []
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        dirs.append(exe_dir)
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            dirs.append(Path(meipass))
    dirs.append(Path.cwd())
    dirs.append(Path(__file__).resolve().parents[2])
    unique: list[Path] = []
    seen: set[str] = set()
    for d in dirs:
        key = str(d)
        if key not in seen:
            seen.add(key)
            unique.append(d)
    return unique


def find_portable_model_dir(explicit: Path | str | None = None) -> Path | None:
    """Ищет папку с локальными ONNX-моделями Indra для полностью офлайн-работы."""
    candidates: list[Path] = []
    if explicit:
        candidates.append(Path(explicit))
    env_dir = os.environ.get("INDRA_OCR_MODEL_DIR", "").strip()
    if env_dir:
        candidates.append(Path(env_dir))
    for base in _app_base_dirs():
        candidates.append(base / "models" / "indra")
        candidates.append(base / "vendor" / "models" / "indra")
        candidates.append(base / "models")

    for cand in candidates:
        if _dir_has_onnx(cand):
            return cand.resolve()
    return None


def download_portable_models(
    dst_dir: Path | str,
    *,
    repo_id: str = DEFAULT_MODEL_REPO,
    revision: str = DEFAULT_MODEL_REVISION,
) -> Path:
    """Скачивает ONNX-модели Indra (закреплённая ревизия) в локальную папку для флешки."""
    try:
        from huggingface_hub import snapshot_download
    except ImportError as exc:
        raise IndraUnavailableError(
            "Для скачивания моделей нужен пакет huggingface_hub (ставится вместе с indra-ocr)."
        ) from exc
    target = Path(dst_dir).resolve()
    target.mkdir(parents=True, exist_ok=True)
    snapshot_download(repo_id=repo_id, revision=revision, local_dir=str(target))
    return target


def _normalize_bbox(raw_bbox: Any, polygon: Any = None) -> tuple[float, float, float, float]:
    if isinstance(raw_bbox, (list, tuple)) and len(raw_bbox) == 4:
        try:
            x0, y0, x1, y1 = (float(v) for v in raw_bbox)
            if x1 < x0:
                x0, x1 = x1, x0
            if y1 < y0:
                y0, y1 = y1, y0
            return (x0, y0, x1, y1)
        except (TypeError, ValueError):
            pass
    if isinstance(polygon, (list, tuple)) and polygon:
        try:
            xs = [float(p[0]) for p in polygon]
            ys = [float(p[1]) for p in polygon]
            return (min(xs), min(ys), max(xs), max(ys))
        except (TypeError, ValueError, IndexError):
            pass
    return (0.0, 0.0, 0.0, 0.0)


def _effective_threads(threads: int | None) -> int:
    if threads is not None and int(threads) > 0:
        return max(1, min(64, int(threads)))
    cpu = os.cpu_count() or 4
    return max(1, min(8, cpu))


# ---------------------------------------------------------------------------
# Работа с изображениями страниц и вырезкой картинок (логотипы / печати)
# ---------------------------------------------------------------------------


def count_source_pages(source: Path) -> int:
    """Возвращает количество страниц в PDF или многостраничном изображении."""
    src = Path(source)
    ext = src.suffix.lower()
    if ext == ".pdf":
        import fitz

        with fitz.open(src) as doc:
            return len(doc)
    if ext in IMAGE_EXTENSIONS:
        from PIL import Image

        with Image.open(src) as im:
            return max(1, int(getattr(im, "n_frames", 1)))
    return 0


def _pil_frame_to_rgb(frame: Any) -> Any:
    """Приводит кадр Pillow любого режима (RGBA/LA/P/CMYK/1/L/16-bit) к чистому RGB."""
    from PIL import Image, ImageOps

    img = ImageOps.exif_transpose(frame)
    mode = img.mode
    if mode in ("RGBA", "LA") or (mode == "P" and "transparency" in img.info):
        rgba = img.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[3])
        return bg
    if mode == "RGB":
        return img.copy()
    return img.convert("RGB")


def _load_image_frames_gray(source: Path) -> list[tuple[Any, tuple[float, float]]]:
    """Читает все кадры PNG/JPG/BMP/TIFF/WEBP через Pillow (включая кириллицу в пути)."""
    import numpy as np
    from PIL import Image, ImageSequence

    frames: list[tuple[Any, tuple[float, float]]] = []
    with Image.open(source) as im:
        for frame in ImageSequence.Iterator(im):
            rgb = _pil_frame_to_rgb(frame)
            size = (float(rgb.width), float(rgb.height))
            gray = rgb.convert("L")
            arr = np.ascontiguousarray(np.asarray(gray, dtype=np.uint8))
            frames.append((arr, size))
    return frames


def _save_image_frames_as_pdf(
    source: Path,
    pdf_path: Path,
    *,
    dpi: int = DEFAULT_OCR_DPI,
) -> list[tuple[float, float]]:
    """Запасной путь: сохраняет кадры изображения во временный PDF через Pillow."""
    from PIL import Image, ImageSequence

    rgb_frames: list[Any] = []
    sizes: list[tuple[float, float]] = []
    with Image.open(source) as im:
        for frame in ImageSequence.Iterator(im):
            rgb = _pil_frame_to_rgb(frame)
            rgb_frames.append(rgb)
            sizes.append((float(rgb.width), float(rgb.height)))
    if not rgb_frames:
        raise ValueError(f"Не удалось прочитать изображение: {source}")
    first, rest = rgb_frames[0], rgb_frames[1:]
    first.save(
        pdf_path,
        format="PDF",
        resolution=float(max(72, int(dpi))),
        save_all=bool(rest),
        append_images=rest,
    )
    return sizes


def render_page_image(source: Path, page_index: int = 0, *, dpi: int = 200) -> Any:
    """Рендерит страницу PDF или открывает изображение в формате ``PIL.Image`` RGB."""
    from PIL import Image

    src = Path(source)
    ext = src.suffix.lower()
    if ext == ".pdf":
        import fitz

        zoom = max(72, min(400, int(dpi))) / 72.0
        with fitz.open(src) as doc:
            page = doc[max(0, min(page_index, len(doc) - 1))]
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
            return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    if ext in IMAGE_EXTENSIONS:
        with Image.open(src) as im:
            n_frames = max(1, int(getattr(im, "n_frames", 1)))
            if n_frames > 1:
                im.seek(max(0, min(page_index, n_frames - 1)))
            return _pil_frame_to_rgb(im)
    raise ValueError(f"Формат {ext or '(без расширения)'} не поддерживается.")


def crop_block_png(
    page_image: Any,
    bbox: tuple[float, float, float, float],
    page_width: float = 0.0,
    page_height: float = 0.0,
) -> bytes | None:
    """Вырезает область ``bbox`` из изображения страницы и возвращает байты PNG."""
    if page_image is None:
        return None
    img_w, img_h = page_image.size
    if img_w <= 0 or img_h <= 0:
        return None
    sx = (img_w / page_width) if page_width > 0 else 1.0
    sy = (img_h / page_height) if page_height > 0 else 1.0
    x0 = max(0, min(img_w - 1, int(round(bbox[0] * sx))))
    y0 = max(0, min(img_h - 1, int(round(bbox[1] * sy))))
    x1 = max(x0 + 1, min(img_w, int(round(bbox[2] * sx))))
    y1 = max(y0 + 1, min(img_h, int(round(bbox[3] * sy))))
    if x1 - x0 < 4 or y1 - y0 < 4:
        return None
    cropped = page_image.crop((x0, y0, x1, y1))
    buf = io.BytesIO()
    cropped.save(buf, format="PNG")
    return buf.getvalue()


def _crop_block_with_margin_png(
    page_image: Any,
    bbox: tuple[float, float, float, float],
    page_width: float = 0.0,
    page_height: float = 0.0,
    *,
    expand_px: int = 0,
) -> bytes | None:
    """Вырезает область с небольшим запасом наружу (для таблиц), не меняя исходный bbox."""
    if page_image is None:
        return None
    img_w, img_h = page_image.size
    if img_w <= 0 or img_h <= 0:
        return None
    sx = (img_w / page_width) if page_width > 0 else 1.0
    sy = (img_h / page_height) if page_height > 0 else 1.0
    ex = max(0, int(expand_px))
    x0 = max(0, min(img_w - 1, int(round(bbox[0] * sx)) - ex))
    y0 = max(0, min(img_h - 1, int(round(bbox[1] * sy)) - ex))
    x1 = max(x0 + 1, min(img_w, int(round(bbox[2] * sx)) + ex))
    y1 = max(y0 + 1, min(img_h, int(round(bbox[3] * sy)) + ex))
    if x1 - x0 < 4 or y1 - y0 < 4:
        return None
    cropped = page_image.crop((x0, y0, x1, y1))
    buf = io.BytesIO()
    cropped.save(buf, format="PNG")
    return buf.getvalue()


def populate_picture_crops(source: Path, pages: list[OcrPage], *, dpi: int = 200) -> None:
    """Заполняет ``image_bytes`` для всех блоков ``Picture`` из исходного PDF/изображения."""
    for page in pages:
        need = [b for b in page.blocks if canonical_block_type(b.label) == "Picture"]
        if not need:
            continue
        try:
            img = render_page_image(source, page.index, dpi=dpi)
        except Exception as exc:
            log.debug("Не удалось отрендерить страницу %d для картинок: %s", page.index, exc)
            continue
        for blk in need:
            if blk.image_bytes is None:
                blk.image_bytes = crop_block_png(img, blk.bbox, page.width, page.height)


def get_source_page_size(
    source: Path,
    page_index: int = 0,
    *,
    dpi: int = DEFAULT_OCR_DPI,
) -> tuple[float, float]:
    """Быстро возвращает размер страницы ``(w, h)`` в пикселях при указанном ``dpi``."""
    src = Path(source)
    ext = src.suffix.lower()
    if ext == ".pdf":
        try:
            import fitz

            scale = max(72, min(400, int(dpi))) / 72.0
            with fitz.open(src) as doc:
                if not len(doc):
                    return (0.0, 0.0)
                rect = doc[max(0, min(page_index, len(doc) - 1))].rect
                return (float(rect.width * scale), float(rect.height * scale))
        except Exception as exc:
            log.debug("Не удалось получить размер PDF-страницы: %s", exc)
            return (0.0, 0.0)
    if ext in IMAGE_EXTENSIONS:
        try:
            from PIL import Image, ImageOps

            with Image.open(src) as im:
                n_frames = max(1, int(getattr(im, "n_frames", 1)))
                if n_frames > 1:
                    im.seek(max(0, min(page_index, n_frames - 1)))
                transposed = ImageOps.exif_transpose(im)
                return (float(transposed.width), float(transposed.height))
        except Exception as exc:
            log.debug("Не удалось получить размер изображения: %s", exc)
            return (0.0, 0.0)
    return (0.0, 0.0)


def _extract_page_obj_size(page_obj: Any) -> tuple[float, float]:
    """Извлекает реальные ``(width, height)`` страницы из объекта Indra (если есть)."""
    w = float(getattr(page_obj, "width", 0.0) or 0.0)
    h = float(getattr(page_obj, "height", 0.0) or 0.0)
    if w > 0 and h > 0:
        return (w, h)
    for attr in ("image_size", "page_size", "size"):
        val = getattr(page_obj, attr, None)
        if isinstance(val, (tuple, list)) and len(val) >= 2:
            vw, vh = float(val[0] or 0.0), float(val[1] or 0.0)
            if vw > 0 and vh > 0:
                return (vw, vh)
    img_bbox = getattr(page_obj, "image_bbox", None)
    if isinstance(img_bbox, (tuple, list)) and len(img_bbox) >= 4:
        vw = float(img_bbox[2] or 0.0) - float(img_bbox[0] or 0.0)
        vh = float(img_bbox[3] or 0.0) - float(img_bbox[1] or 0.0)
        if vw > 0 and vh > 0:
            return (vw, vh)
    img_attr = getattr(page_obj, "image", None)
    size_attr = getattr(img_attr, "size", None) if img_attr is not None else None
    if isinstance(size_attr, (tuple, list)) and len(size_attr) >= 2:
        vw, vh = float(size_attr[0] or 0.0), float(size_attr[1] or 0.0)
        if vw > 0 and vh > 0:
            return (vw, vh)
    return (0.0, 0.0)


def _bbox_iou(
    a: tuple[float, float, float, float],
    b: tuple[float, float, float, float],
) -> float:
    ix0, iy0 = max(a[0], b[0]), max(a[1], b[1])
    ix1, iy1 = min(a[2], b[2]), min(a[3], b[3])
    inter = max(0.0, ix1 - ix0) * max(0.0, iy1 - iy0)
    if inter <= 0.0:
        return 0.0
    area_a = max(1.0, (a[2] - a[0]) * (a[3] - a[1]))
    area_b = max(1.0, (b[2] - b[0]) * (b[3] - b[1]))
    return inter / min(area_a, area_b)


def _boxes_from_mask_cv2(
    mask: Any,
    *,
    min_w: int,
    min_h: int,
    max_area: float,
    kernel_size: int,
) -> list[tuple[int, int, int, int]]:
    import cv2

    k = max(3, int(kernel_size))
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (k, k))
    closed = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, kernel)
    closed = cv2.dilate(closed, kernel, iterations=1)
    contours, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    out: list[tuple[int, int, int, int]] = []
    for cnt in contours:
        x, y, w, h = cv2.boundingRect(cnt)
        if w < min_w or h < min_h:
            continue
        if float(w * h) > max_area:
            continue
        if max(w / max(1, h), h / max(1, w)) > 8.5:
            continue
        roi = mask[y : y + h, x : x + w]
        if float(roi.mean()) / 255.0 < 0.015:
            continue
        out.append((x, y, x + w, y + h))
    return out


def _boxes_from_mask_numpy(
    mask: Any,
    *,
    min_w: int,
    min_h: int,
    max_area: float,
    cell: int = 16,
) -> list[tuple[int, int, int, int]]:
    """Лёгкий fallback поиска графических областей без OpenCV (чистый NumPy)."""
    import numpy as np

    h, w = mask.shape[:2]
    gh = (h + cell - 1) // cell
    gw = (w + cell - 1) // cell
    grid = np.zeros((gh, gw), dtype=bool)
    for r in range(gh):
        y0, y1 = r * cell, min(h, (r + 1) * cell)
        for c in range(gw):
            x0, x1 = c * cell, min(w, (c + 1) * cell)
            if mask[y0:y1, x0:x1].any():
                grid[r, c] = True

    visited = np.zeros_like(grid)
    out: list[tuple[int, int, int, int]] = []
    for r in range(gh):
        for c in range(gw):
            if not grid[r, c] or visited[r, c]:
                continue
            stack = [(r, c)]
            visited[r, c] = True
            r0 = r1 = r
            c0 = c1 = c
            while stack:
                cr, cc = stack.pop()
                r0, r1 = min(r0, cr), max(r1, cr)
                c0, c1 = min(c0, cc), max(c1, cc)
                for dr in (-1, 0, 1):
                    for dc in (-1, 0, 1):
                        nr, nc = cr + dr, cc + dc
                        if 0 <= nr < gh and 0 <= nc < gw and grid[nr, nc] and not visited[nr, nc]:
                            visited[nr, nc] = True
                            stack.append((nr, nc))
            bx0, by0 = c0 * cell, r0 * cell
            bx1, by1 = min(w, (c1 + 1) * cell), min(h, (r1 + 1) * cell)
            bw, bh = bx1 - bx0, by1 - by0
            if bw < min_w or bh < min_h or float(bw * bh) > max_area:
                continue
            if max(bw / max(1, bh), bh / max(1, bw)) > 8.5:
                continue
            out.append((bx0, by0, bx1, by1))
    return out


def _detect_table_grid_boxes(gray_arr: Any) -> list[tuple[int, int, int, int, int, int]]:
    """Находит замкнутые табличные сетки ``(x0, y0, x1, y1, n_h, n_v)`` по линиям (OpenCV)."""
    try:
        import cv2
        import numpy as np
    except ImportError:
        return []

    ih, iw = gray_arr.shape[:2]
    if ih < 80 or iw < 80:
        return []

    bin_inv = cv2.adaptiveThreshold(
        gray_arr, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 15, 10
    )
    h_len = max(35, iw // 28)
    v_len = max(30, ih // 45)
    h_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (h_len, 1))
    v_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, v_len))
    h_lines = cv2.morphologyEx(bin_inv, cv2.MORPH_OPEN, h_kernel)
    v_lines = cv2.morphologyEx(bin_inv, cv2.MORPH_OPEN, v_kernel)

    merged = cv2.bitwise_or(h_lines, v_lines)
    dil_k = max(5, min(11, iw // 220))
    merged = cv2.dilate(merged, cv2.getStructuringElement(cv2.MORPH_RECT, (dil_k, dil_k)))

    num_labels, _labels, stats, _centroids = cv2.connectedComponentsWithStats(
        merged, connectivity=8
    )
    boxes: list[tuple[int, int, int, int, int, int]] = []
    for lbl in range(1, num_labels):
        gx = int(stats[lbl, cv2.CC_STAT_LEFT])
        gy = int(stats[lbl, cv2.CC_STAT_TOP])
        gw = int(stats[lbl, cv2.CC_STAT_WIDTH])
        gh = int(stats[lbl, cv2.CC_STAT_HEIGHT])
        if gw < 70 or gh < 40:
            continue
        # Игнорируем возможную чёрную рамку по периметру всего скана
        if gw > iw * 0.94 and gh > ih * 0.94:
            continue
        gx1 = min(iw, gx + gw)
        gy1 = min(ih, gy + gh)
        comp_h = h_lines[gy:gy1, gx:gx1]
        comp_v = v_lines[gy:gy1, gx:gx1]
        h_proj = (comp_h > 0).sum(axis=1)
        v_proj = (comp_v > 0).sum(axis=0)
        raw_ys = np.nonzero(h_proj >= max(24, int(gw * 0.42)))[0].tolist()
        raw_xs = np.nonzero(v_proj >= max(20, int(gh * 0.42)))[0].tolist()
        h_ys = _cluster_positions([int(y) for y in raw_ys], tol=max(6, gh // 40))
        v_xs = _cluster_positions([int(x) for x in raw_xs], tol=max(6, gw // 40))
        if len(h_ys) < 2 or len(v_xs) < 2:
            continue
        boxes.append((gx, gy, gx1, gy1, len(h_ys), len(v_xs)))
    return boxes


def _pad_and_clamp_bbox(
    bbox: tuple[float, float, float, float],
    page_w: float,
    page_h: float,
    *,
    mx: float,
    my: float,
) -> tuple[float, float, float, float]:
    return (
        round(max(0.0, bbox[0] - mx), 2),
        round(max(0.0, bbox[1] - my), 2),
        round(min(page_w, bbox[2] + mx), 2),
        round(min(page_h, bbox[3] + my), 2),
    )


def expand_table_bboxes_to_grid(
    source: Path,
    pages: list[OcrPage],
    *,
    dpi: int = DEFAULT_OCR_DPI,
) -> int:
    """Расширяет рамки таблиц до полной сетки линий с запасом и находит пропущенные таблицы.

    Возвращает количество расширенных или вновь выделенных блоков ``Table``.
    """
    src = Path(source)
    changed_count = 0

    for page in pages:
        try:
            rgb = render_page_image(src, page.index, dpi=dpi)
        except Exception as exc:
            log.debug(
                "Не удалось отрендерить страницу %d для уточнения таблиц: %s",
                page.index,
                exc,
            )
            continue

        iw, ih = rgb.size
        if iw < 80 or ih < 80:
            continue
        if page.width <= 0:
            page.width = float(iw)
        if page.height <= 0:
            page.height = float(ih)

        sx = iw / max(1.0, page.width)
        sy = ih / max(1.0, page.height)
        inv_x = page.width / float(iw)
        inv_y = page.height / float(ih)
        mx_page = max(_TABLE_AUTO_MARGIN_X * inv_x, page.width * 0.0010)
        my_page = max(_TABLE_AUTO_MARGIN_Y * inv_y, page.height * 0.0010)

        grids: list[tuple[int, int, int, int, int, int]] = []
        try:
            import numpy as np

            gray_arr = np.asarray(rgb.convert("L"), dtype=np.uint8)
            grids = _detect_table_grid_boxes(gray_arr)
        except Exception as exc:
            log.debug("Не удалось выполнить поиск сеток таблиц на стр. %d: %s", page.index, exc)

        grid_page_boxes: list[tuple[tuple[float, float, float, float], int, int]] = [
            (
                (gx0 * inv_x, gy0 * inv_y, gx1 * inv_x, gy1 * inv_y),
                n_h,
                n_v,
            )
            for gx0, gy0, gx1, gy1, n_h, n_v in grids
        ]

        # 1. Привязываем и расширяем уже найденные блоки Table к полной внешней сетке
        covered_grids: set[int] = set()
        for blk in page.blocks:
            if canonical_block_type(blk.label) != "Table":
                continue
            orig = blk.bbox
            target = orig
            blk_area = max(1.0, (orig[2] - orig[0]) * (orig[3] - orig[1]))
            snapped = False
            for gi, (gbox, _nh, _nv) in enumerate(grid_page_boxes):
                inter = _rect_intersection_area(orig, gbox)
                g_area = max(1.0, (gbox[2] - gbox[0]) * (gbox[3] - gbox[1]))
                if inter >= 0.25 * min(blk_area, g_area):
                    target = (
                        min(target[0], gbox[0]),
                        min(target[1], gbox[1]),
                        max(target[2], gbox[2]),
                        max(target[3], gbox[3]),
                    )
                    covered_grids.add(gi)
                    snapped = True

            padded = _pad_and_clamp_bbox(target, page.width, page.height, mx=mx_page, my=my_page)
            grew_px = max(
                (orig[0] - padded[0]) * sx,
                (orig[1] - padded[1]) * sy,
                (padded[2] - orig[2]) * sx,
                (padded[3] - orig[3]) * sy,
            )
            blk.bbox = padded
            # Сохраняем нативное ровное распознавание таблиц Indra: расширение рамки
            # вокруг уже готового <table> не должно помечать блок изменённым и
            # запускать повторную обрезку/пересборку сетки через OpenCV.
            has_table_html = "<table" in (blk.content or "").lower()
            if snapped and grew_px > 6.0:
                if not has_table_html:
                    blk.modified = True
                changed_count += 1
            elif grew_px > 10.0:
                changed_count += 1

        # 2. Повышаем пропущенные таблицы в рамке (например, ИИН/БИН), ошибочно попавшие в Text
        pic_boxes = [b.bbox for b in page.blocks if canonical_block_type(b.label) == "Picture"]
        absorbed_indices: set[int] = set()
        promoted_blocks: list[OcrBlock] = []
        for gi, (gbox, n_h, n_v) in enumerate(grid_page_boxes):
            if gi in covered_grids:
                continue
            # Нужны хотя бы 2 строки или 2 столбца (отсекаем одиночные декоративные рамки)
            if n_h < 3 and n_v < 3:
                continue
            gw_px = (gbox[2] - gbox[0]) * sx
            gh_px = (gbox[3] - gbox[1]) * sy
            if gw_px < 100.0 or gh_px < 50.0:
                continue
            g_area = max(1.0, (gbox[2] - gbox[0]) * (gbox[3] - gbox[1]))
            if any(_rect_intersection_area(gbox, pb) > g_area * 0.25 for pb in pic_boxes):
                continue

            exp_g = _pad_and_clamp_bbox(gbox, page.width, page.height, mx=mx_page, my=my_page)
            inside_text_idx: list[int] = []
            for bi, blk in enumerate(page.blocks):
                if bi in absorbed_indices or canonical_block_type(blk.label) != "Text":
                    continue
                b_area = max(1.0, (blk.bbox[2] - blk.bbox[0]) * (blk.bbox[3] - blk.bbox[1]))
                if _rect_intersection_area(blk.bbox, exp_g) >= b_area * 0.50:
                    inside_text_idx.append(bi)

            if not inside_text_idx:
                continue
            absorbed_indices.update(inside_text_idx)
            first_ro = min(page.blocks[bi].reading_order for bi in inside_text_idx)
            merged_txt = "\n".join(
                page.blocks[bi].content.strip()
                for bi in inside_text_idx
                if (page.blocks[bi].content or "").strip()
            )
            promoted_blocks.append(
                OcrBlock(
                    label="Table",
                    bbox=exp_g,
                    content=merged_txt,
                    confidence=0.90,
                    reading_order=first_ro,
                    image_bytes=None,
                    modified=True,
                )
            )
            changed_count += 1

        if absorbed_indices or promoted_blocks:
            remaining = [b for bi, b in enumerate(page.blocks) if bi not in absorbed_indices]
            remaining.extend(promoted_blocks)
            remaining.sort(key=lambda b: (b.reading_order, b.bbox[1], b.bbox[0]))
            for pos, blk in enumerate(remaining):
                blk.reading_order = pos
            page.blocks = remaining

    return changed_count


def _picture_overlaps_table(
    pic_bbox: tuple[float, float, float, float],
    table_boxes: list[tuple[float, float, float, float]],
) -> bool:
    """Возвращает True, если картинка лежит поверх таблицы (заливка шапки/ячеек)."""
    if not table_boxes:
        return False
    px0, py0, px1, py1 = pic_bbox
    p_area = max(1.0, (px1 - px0) * (py1 - py0))
    pcx = (px0 + px1) * 0.5
    pcy = (py0 + py1) * 0.5
    for tb in table_boxes:
        if tb[0] <= pcx <= tb[2] and tb[1] <= pcy <= tb[3]:
            return True
        if _rect_intersection_area(pic_bbox, tb) >= p_area * 0.30:
            return True
    return False


def remove_pictures_overlapping_tables(pages: Iterable[OcrPage]) -> int:
    """Удаляет блоки Picture, попавшие внутрь Table (таблицы идут без картинок-заливок)."""
    removed = 0
    for page in pages:
        table_boxes = [b.bbox for b in page.blocks if canonical_block_type(b.label) == "Table"]
        if not table_boxes:
            continue
        kept: list[OcrBlock] = []
        for blk in page.blocks:
            if canonical_block_type(blk.label) == "Picture" and _picture_overlaps_table(
                blk.bbox, table_boxes
            ):
                removed += 1
                continue
            kept.append(blk)
        if len(kept) != len(page.blocks):
            for pos, blk in enumerate(kept):
                blk.reading_order = pos
            page.blocks = kept
    return removed


def detect_extra_pictures(
    source: Path,
    pages: list[OcrPage],
    *,
    dpi: int = DEFAULT_OCR_DPI,
) -> int:
    """Автопоиск логотипов, печатей и подписей, пропущенных layout-моделью Indra."""
    try:
        import numpy as np
    except ImportError:
        return 0

    try:
        import cv2

        has_cv2 = True
    except ImportError:
        has_cv2 = False

    added = 0
    for page in pages:
        try:
            img = render_page_image(source, page.index, dpi=dpi)
        except Exception as exc:
            log.debug("Автопоиск картинок пропущен (стр. %d): %s", page.index, exc)
            continue

        arr = np.asarray(img)
        if arr.ndim != 3 or arr.shape[2] < 3:
            continue
        ih, iw = arr.shape[:2]
        if ih < 80 or iw < 80:
            continue
        if page.width <= 0:
            page.width = float(iw)
        if page.height <= 0:
            page.height = float(ih)

        rgb = arr[:, :, :3].astype(np.int32)
        mx = rgb.max(axis=2)
        mn = rgb.min(axis=2)
        sat = mx - mn
        gray = (rgb[:, :, 0] * 299 + rgb[:, :, 1] * 587 + rgb[:, :, 2] * 114) // 1000

        # 1. Цветные печати / штампы / синие или красные подписи
        color_mask = ((sat >= 36) & (mn < 228)).astype(np.uint8) * 255

        # 2. Тёмная графика строго вне всех распознанных блоков Text и Table
        dark_mask = (gray < 185).astype(np.uint8) * 255
        if has_cv2:
            hk = cv2.getStructuringElement(cv2.MORPH_RECT, (max(40, iw // 10), 1))
            vk = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(40, ih // 10)))
            h_lines = cv2.morphologyEx(dark_mask, cv2.MORPH_OPEN, hk)
            v_lines = cv2.morphologyEx(dark_mask, cv2.MORPH_OPEN, vk)
            lines = cv2.dilate(h_lines | v_lines, None, iterations=2)
            dark_mask = cv2.subtract(dark_mask, lines)

        sx = iw / max(1.0, page.width)
        sy = ih / max(1.0, page.height)
        table_boxes_page: list[tuple[float, float, float, float]] = []
        for blk in page.blocks:
            btype = canonical_block_type(blk.label)
            if btype in ("Text", "Table"):
                x0 = max(0, int(blk.bbox[0] * sx) - 4)
                y0 = max(0, int(blk.bbox[1] * sy) - 4)
                x1 = min(iw, int(blk.bbox[2] * sx) + 4)
                y1 = min(ih, int(blk.bbox[3] * sy) + 4)
                dark_mask[y0:y1, x0:x1] = 0
                if btype == "Table":
                    # Заливка шапки/ячеек таблицы не должна определяться как картинка
                    color_mask[y0:y1, x0:x1] = 0
                    table_boxes_page.append(blk.bbox)

        min_dim = max(38, int(min(iw, ih) * 0.032))
        max_area = float(iw * ih) * 0.72
        k_sz = max(11, int(min(iw, ih) * 0.014))

        if has_cv2:
            cand_color = _boxes_from_mask_cv2(
                color_mask, min_w=min_dim, min_h=min_dim, max_area=max_area, kernel_size=k_sz
            )
            cand_dark = _boxes_from_mask_cv2(
                dark_mask, min_w=min_dim, min_h=min_dim, max_area=max_area, kernel_size=k_sz
            )
        else:
            cand_color = _boxes_from_mask_numpy(
                color_mask, min_w=min_dim, min_h=min_dim, max_area=max_area
            )
            cand_dark = _boxes_from_mask_numpy(
                dark_mask, min_w=min_dim, min_h=min_dim, max_area=max_area
            )

        existing_pics = [
            b.bbox for b in page.blocks if canonical_block_type(b.label) == "Picture"
        ]
        all_cands: list[tuple[int, int, int, int]] = []
        for box in cand_color + cand_dark:
            fbox = (float(box[0]), float(box[1]), float(box[2]), float(box[3]))
            if any(
                _bbox_iou(fbox, (float(c[0]), float(c[1]), float(c[2]), float(c[3]))) > 0.35
                for c in all_cands
            ):
                continue
            all_cands.append(box)

        next_ro = max((b.reading_order for b in page.blocks), default=-1) + 1
        inv_x = page.width / max(1.0, float(iw))
        inv_y = page.height / max(1.0, float(ih))
        for bx0, by0, bx1, by1 in all_cands:
            pad = 6
            px0, py0 = max(0, bx0 - pad), max(0, by0 - pad)
            px1, py1 = min(iw, bx1 + pad), min(ih, by1 + pad)
            page_bbox = (
                round(px0 * inv_x, 2),
                round(py0 * inv_y, 2),
                round(px1 * inv_x, 2),
                round(py1 * inv_y, 2),
            )
            if _picture_overlaps_table(page_bbox, table_boxes_page):
                continue
            if any(_bbox_iou(page_bbox, ep) > 0.30 for ep in existing_pics):
                continue
            crop_png = crop_block_png(img, page_bbox, page.width, page.height)
            if crop_png is None:
                continue
            page.blocks.append(
                OcrBlock(
                    label="Picture",
                    bbox=page_bbox,
                    content="",
                    confidence=0.85,
                    reading_order=next_ro,
                    image_bytes=crop_png,
                    modified=False,
                )
            )
            existing_pics.append(page_bbox)
            next_ro += 1
            added += 1
    return added


# ---------------------------------------------------------------------------
# Пересортировка блоков по bbox и группировка в горизонтальные полосы (макет)
# ---------------------------------------------------------------------------


def _group_into_row_bands(blocks: list[OcrBlock]) -> list[list[OcrBlock]]:
    """Группирует блоки в горизонтальные полосы, внутри полосы — слева направо."""
    if not blocks:
        return []
    if len(blocks) == 1:
        return [list(blocks)]

    ordered = sorted(blocks, key=lambda b: (b.bbox[1], b.bbox[0]))
    heights = sorted(max(1.0, b.bbox[3] - b.bbox[1]) for b in ordered)
    median_h = heights[len(heights) // 2]

    bands: list[list[OcrBlock]] = []
    band_top = ordered[0].bbox[1]
    band_bot = ordered[0].bbox[3]
    current: list[OcrBlock] = [ordered[0]]

    for blk in ordered[1:]:
        y0, y1 = blk.bbox[1], blk.bbox[3]
        h = max(1.0, y1 - y0)
        band_h = max(1.0, band_bot - band_top)
        overlap = min(band_bot, y1) - max(band_top, y0)
        same_band = False
        if overlap > 0:
            if overlap >= 0.40 * min(h, band_h):
                same_band = True
        elif abs(y0 - band_top) <= min(median_h * 0.35, 10.0):
            same_band = True

        # Полноценные таблицы данных не склеиваем в одну полосу с обычными блоками
        cur_has_tbl = any(canonical_block_type(x.label) == "Table" for x in current)
        if same_band and (canonical_block_type(blk.label) == "Table" or cur_has_tbl):
            same_band = False

        if same_band:
            current.append(blk)
            band_top = min(band_top, y0)
            band_bot = max(band_bot, y1)
        else:
            bands.append(current)
            current = [blk]
            band_top, band_bot = y0, y1

    bands.append(current)
    for band in bands:
        band.sort(key=lambda b: (b.bbox[0], b.bbox[1]))
    return bands


def _sort_row_bands(blocks: list[OcrBlock]) -> list[OcrBlock]:
    out: list[OcrBlock] = []
    for band in _group_into_row_bands(blocks):
        out.extend(band)
    return out


def _find_cuts_with_gaps(
    intervals: list[tuple[float, float]],
    *,
    min_gap: float,
) -> list[tuple[float, float]]:
    if len(intervals) < 2:
        return []
    sorted_iv = sorted(intervals, key=lambda iv: (iv[0], iv[1]))
    cuts: list[tuple[float, float]] = []
    cur_end = sorted_iv[0][1]
    for start, end in sorted_iv[1:]:
        gap = start - cur_end
        if gap >= min_gap:
            cuts.append(((cur_end + start) * 0.5, gap))
        if end > cur_end:
            cur_end = end
    return cuts


def _find_cuts(intervals: list[tuple[float, float]], *, min_gap: float) -> list[float]:
    return [pos for pos, _gap in _find_cuts_with_gaps(intervals, min_gap=min_gap)]


def _has_multicolumn_structure(blocks: list[OcrBlock], page_width: float) -> bool:
    if len(blocks) < 4 or page_width <= 0:
        return False

    candidates = [
        b for b in blocks
        if page_width * 0.12 <= (b.bbox[2] - b.bbox[0]) <= page_width * 0.72
        and (b.bbox[3] - b.bbox[1]) >= 10.0
    ]
    if len(candidates) < 4:
        return False

    min_gutter = max(14.0, page_width * 0.018)
    x_cuts = _find_cuts([(b.bbox[0], b.bbox[2]) for b in candidates], min_gap=min_gutter)
    if not x_cuts:
        return False

    for cut in x_cuts:
        left = [b for b in candidates if (b.bbox[0] + b.bbox[2]) * 0.5 < cut]
        right = [b for b in candidates if (b.bbox[0] + b.bbox[2]) * 0.5 >= cut]
        if len(left) < 2 or len(right) < 2:
            continue
        left_y0, left_y1 = min(b.bbox[1] for b in left), max(b.bbox[3] for b in left)
        right_y0, right_y1 = min(b.bbox[1] for b in right), max(b.bbox[3] for b in right)
        if min(left_y1, right_y1) - max(left_y0, right_y0) > 45.0:
            return True
    return False


def _xycut_sort(
    blocks: list[OcrBlock],
    *,
    min_y_gap: float,
    min_x_gap: float,
    depth: int = 0,
) -> list[OcrBlock]:
    if len(blocks) <= 1 or depth > 12:
        return _sort_row_bands(blocks)

    x_cuts = _find_cuts([(b.bbox[0], b.bbox[2]) for b in blocks], min_gap=min_x_gap)
    if x_cuts:
        col_buckets: list[list[OcrBlock]] = [[] for _ in range(len(x_cuts) + 1)]
        for b in blocks:
            cx = (b.bbox[0] + b.bbox[2]) * 0.5
            idx = sum(1 for cut in x_cuts if cx >= cut)
            col_buckets[idx].append(b)
        non_empty = [bucket for bucket in col_buckets if bucket]
        is_real_columns = len(non_empty) >= 2 and all(
            len(bucket) >= 2
            or (max(b.bbox[3] for b in bucket) - min(b.bbox[1] for b in bucket)) > 45.0
            for bucket in non_empty
        )
        if is_real_columns and all(len(bucket) < len(blocks) for bucket in non_empty):
            out: list[OcrBlock] = []
            for bucket in non_empty:
                out.extend(
                    _xycut_sort(
                        bucket,
                        min_y_gap=min_y_gap,
                        min_x_gap=min_x_gap,
                        depth=depth + 1,
                    )
                )
            return out

    y_cuts_gaps = _find_cuts_with_gaps([(b.bbox[1], b.bbox[3]) for b in blocks], min_gap=min_y_gap)
    if y_cuts_gaps:
        best_y, _ = max(y_cuts_gaps, key=lambda pair: pair[1])
        top = [b for b in blocks if (b.bbox[1] + b.bbox[3]) * 0.5 < best_y]
        bot = [b for b in blocks if (b.bbox[1] + b.bbox[3]) * 0.5 >= best_y]
        if top and bot:
            return (
                _xycut_sort(top, min_y_gap=min_y_gap, min_x_gap=min_x_gap, depth=depth + 1)
                + _xycut_sort(bot, min_y_gap=min_y_gap, min_x_gap=min_x_gap, depth=depth + 1)
            )

    return _sort_row_bands(blocks)


def _rect_intersection_area(
    a: tuple[float, float, float, float],
    b: tuple[float, float, float, float],
) -> float:
    ix0 = max(a[0], b[0])
    iy0 = max(a[1], b[1])
    ix1 = min(a[2], b[2])
    iy1 = min(a[3], b[3])
    if ix1 <= ix0 or iy1 <= iy0:
        return 0.0
    return (ix1 - ix0) * (iy1 - iy0)


def _is_standalone_page_number(blk: OcrBlock, page_width: float) -> bool:
    txt = (blk.content or "").strip()
    if not txt or len(txt) > 8:
        return False
    w = max(0.0, blk.bbox[2] - blk.bbox[0])
    return bool(_PAGE_NUM_RE.match(txt)) and w < max(80.0, page_width * 0.12)


def _is_centered_short_heading(blk: OcrBlock, page_width: float) -> bool:
    w = max(0.0, blk.bbox[2] - blk.bbox[0])
    if w >= page_width * 0.50 or w <= 0.0:
        return False
    cx = (blk.bbox[0] + blk.bbox[2]) * 0.5
    txt = (blk.content or "").strip()
    return "\n" not in txt and abs(cx - page_width * 0.5) <= page_width * 0.08


def _can_merge_text_blocks(
    a: OcrBlock,
    b: OcrBlock,
    *,
    page_width: float,
    page_height: float,
    max_v_gap: float,
    left_tol: float,
    obstacles: list[OcrBlock],
    all_text: list[OcrBlock],
) -> bool:
    top, bot = (a, b) if a.bbox[1] <= b.bbox[1] else (b, a)
    ax0, ay0, ax1, ay1 = top.bbox
    bx0, by0, bx1, by1 = bot.bbox
    v_gap = by0 - ay1
    if v_gap > max_v_gap:
        return False

    aw = max(1.0, ax1 - ax0)
    bw = max(1.0, bx1 - bx0)
    ah = max(1.0, ay1 - ay0)
    bh = max(1.0, by1 - by0)
    min_w = min(aw, bw)
    max_w = max(aw, bw)
    x_overlap = min(ax1, bx1) - max(ax0, bx0)
    if x_overlap <= 0.0:
        return False

    v_overlap = min(ay1, by1) - max(ay0, by0)
    if v_overlap > 0.55 * min(ah, bh) and x_overlap < 0.70 * min_w:
        return False

    left_aligned = abs(ax0 - bx0) <= left_tol
    right_aligned = abs(ax1 - bx1) <= left_tol
    acx = (ax0 + ax1) * 0.5
    bcx = (bx0 + bx1) * 0.5
    center_aligned = abs(acx - bcx) <= max(44.0, page_width * 0.045)
    overlap_ratio = x_overlap / min_w

    # Не склеиваем номер страницы (например, "5" или "6") с основным текстом
    if (
        _is_standalone_page_number(top, page_width)
        or _is_standalone_page_number(bot, page_width)
    ) and v_gap > max(12.0, page_height * 0.008):
        return False

    # Не склеиваем короткий центрированный заголовок с широким абзацем/адресом
    if not left_aligned and min_w < page_width * 0.48 and max_w > page_width * 0.60:
        if _is_centered_short_heading(top, page_width) or _is_centered_short_heading(
            bot, page_width
        ):
            return False

    horiz_ok = (
        (left_aligned and overlap_ratio >= 0.35)
        or (right_aligned and overlap_ratio >= 0.35)
        or (center_aligned and overlap_ratio >= 0.55)
        or overlap_ratio >= 0.70
    )
    if not horiz_ok:
        return False

    union = (min(ax0, bx0), min(ay0, by0), max(ax1, bx1), max(ay1, by1))
    gap_strip = (union[0], min(ay1, by0), union[2], max(ay1, by0))
    for obs in obstacles:
        obs_area = max(1.0, (obs.bbox[2] - obs.bbox[0]) * (obs.bbox[3] - obs.bbox[1]))
        if _rect_intersection_area(union, obs.bbox) > obs_area * 0.05:
            return False
        if gap_strip[3] > gap_strip[1]:
            if _rect_intersection_area(gap_strip, obs.bbox) > 0.0:
                return False

    # Не перешагиваем через чужой текстовый блок внутри объединяемой полосы
    for other in all_text:
        if other is top or other is bot:
            continue
        if other.bbox[2] <= union[0] or other.bbox[0] >= union[2]:
            continue
        if other.bbox[1] >= ay1 - 2.0 and other.bbox[3] <= by0 + 2.0:
            if other.bbox[0] > max(ax0, bx0) + left_tol:
                return False
            if other.bbox[2] < min(ax1, bx1) - left_tol:
                return False
    return True


def merge_adjacent_text_blocks(
    blocks: Iterable[OcrBlock],
    page_width: float = 0.0,
    page_height: float = 0.0,
) -> list[OcrBlock]:
    """Объединяет раздробленные соседние текстовые строки/абзацы одной колонки в единый блок.

    Не затрагивает ``Table`` и ``Picture``, не склеивает левую и правую колонки,
    отдельные номера страниц и центрированные заголовки.
    """
    items = list(blocks)
    text_blocks = [b for b in items if canonical_block_type(b.label) == "Text"]
    if len(text_blocks) <= 1:
        return items

    obstacles = [b for b in items if canonical_block_type(b.label) != "Text"]
    pw = page_width if page_width > 0 else max((b.bbox[2] for b in items), default=1000.0)
    ph = page_height if page_height > 0 else max((b.bbox[3] for b in items), default=1414.0)

    single_heights = sorted(
        max(1.0, b.bbox[3] - b.bbox[1])
        for b in text_blocks
        if "\n" not in (b.content or "").strip() and (b.bbox[3] - b.bbox[1]) < ph * 0.06
    )
    if single_heights:
        line_h = single_heights[len(single_heights) // 2]
    else:
        all_h = sorted(max(1.0, b.bbox[3] - b.bbox[1]) for b in text_blocks)
        line_h = min(all_h[len(all_h) // 2], max(36.0, ph * 0.025))
    line_h = max(12.0, min(line_h, max(44.0, ph * 0.03)))

    max_v_gap = max(38.0, line_h * 1.9, ph * 0.024)
    left_tol = max(56.0, pw * 0.055)

    # Храним группы исходных блоков, чтобы при склейке сохранять точный порядок строк
    groups: list[tuple[OcrBlock, list[OcrBlock]]] = [
        (b, [b]) for b in sorted(text_blocks, key=lambda x: (x.bbox[1], x.bbox[0]))
    ]

    changed = True
    while changed and len(groups) > 1:
        changed = False
        i = 0
        while i < len(groups):
            cur_blk, cur_members = groups[i]
            j = i + 1
            while j < len(groups):
                cand_blk, cand_members = groups[j]
                if cand_blk.bbox[1] - cur_blk.bbox[3] > max_v_gap:
                    break
                cur_all = [g[0] for g in groups]
                if _can_merge_text_blocks(
                    cur_blk,
                    cand_blk,
                    page_width=pw,
                    page_height=ph,
                    max_v_gap=max_v_gap,
                    left_tol=left_tol,
                    obstacles=obstacles,
                    all_text=cur_all,
                ):
                    members = sorted(
                        cur_members + cand_members,
                        key=lambda m: (m.bbox[1], m.bbox[0], m.reading_order),
                    )
                    merged_bbox = (
                        min(m.bbox[0] for m in members),
                        min(m.bbox[1] for m in members),
                        max(m.bbox[2] for m in members),
                        max(m.bbox[3] for m in members),
                    )
                    merged_content = "\n".join(
                        m.content.strip() for m in members if (m.content or "").strip()
                    )
                    cur_blk = OcrBlock(
                        label="Text",
                        bbox=merged_bbox,
                        content=merged_content,
                        confidence=min(m.confidence for m in members),
                        reading_order=min(m.reading_order for m in members),
                        image_bytes=None,
                        modified=any(m.modified for m in members),
                    )
                    cur_members = members
                    groups[i] = (cur_blk, cur_members)
                    del groups[j]
                    changed = True
                    continue
                j += 1
            i += 1

    merged_all = [g[0] for g in groups] + obstacles
    merged_all.sort(key=lambda b: (b.reading_order, b.bbox[1], b.bbox[0]))
    for pos, blk in enumerate(merged_all):
        blk.reading_order = pos
    return merged_all


def sort_blocks_by_bbox(
    blocks: Iterable[OcrBlock],
    page_width: float = 0.0,
    page_height: float = 0.0,
    *,
    mode: str = "auto",
) -> list[OcrBlock]:
    """Восстанавливает порядок блоков на странице по их координатам ``bbox``."""
    items = list(blocks)
    if len(items) <= 1:
        return items

    chosen = (mode or "auto").strip().lower()
    if chosen not in OCR_SORT_MODES:
        chosen = "auto"
    if chosen == "preview":
        chosen = "auto"

    if chosen == "indra":
        return [
            pair[1]
            for pair in sorted(
                enumerate(items),
                key=lambda pair: (pair[1].reading_order, pair[0]),
            )
        ]

    inferred_w = page_width if page_width > 0 else max((b.bbox[2] for b in items), default=0.0)
    inferred_h = page_height if page_height > 0 else max((b.bbox[3] for b in items), default=0.0)

    if chosen == "row":
        return _sort_row_bands(items)

    use_xycut = chosen == "xycut" or (
        chosen == "auto" and _has_multicolumn_structure(items, inferred_w)
    )
    if not use_xycut:
        return _sort_row_bands(items)

    min_y_gap = max(2.0, inferred_h * 0.002) if inferred_h > 0 else 2.0
    min_x_gap = max(14.0, inferred_w * 0.018) if inferred_w > 0 else 18.0
    return _xycut_sort(items, min_y_gap=min_y_gap, min_x_gap=min_x_gap)


def _are_side_by_side_columns(band: list[OcrBlock], page_width: float) -> bool:
    """Проверяет, образуют ли блоки в полосе соседние колонки (адреса, логотип+текст)."""
    if len(band) < 2:
        return False
    # Таблицы оставляем верхнеуровневыми, чтобы вложенный <table> не терялся в DOCX/XLSX.
    if any(canonical_block_type(b.label) == "Table" for b in band):
        return False
    min_gap = max(8.0, page_width * 0.012) if page_width > 0 else 8.0
    for left, right in zip(band, band[1:], strict=False):
        if right.bbox[0] - left.bbox[2] < min_gap:
            return False
    return True


def _merge_stacked_band_clusters(
    blocks: list[OcrBlock],
    page_width: float,
) -> list[list[list[OcrBlock]]]:
    """Группирует блоки в строки, а подряд идущие 2-колоночные строки (шапки адресов) —
    в одну общую макетную таблицу с колонками [левые блоки | правые блоки]."""
    bands = _group_into_row_bands(blocks)
    if not bands:
        return []

    out: list[list[list[OcrBlock]]] = []
    i = 0
    while i < len(bands):
        band = bands[i]
        if not _are_side_by_side_columns(band, page_width):
            out.extend([[b]] for b in band)
            i += 1
            continue

        # Пробуем объединить подряд идущие строки с одинаковым числом колонок (адреса по строкам)
        n_cols = len(band)
        col_buckets: list[list[OcrBlock]] = [[b] for b in band]
        j = i + 1
        while j < len(bands):
            nxt = bands[j]
            if len(nxt) != n_cols or not _are_side_by_side_columns(nxt, page_width):
                break
            prev_bot = max(b.bbox[3] for col in col_buckets for b in col)
            nxt_top = min(b.bbox[1] for b in nxt)
            # Не склеиваем, если между полосами большой разрыв (разные разделы страницы)
            if nxt_top - prev_bot > 32.0:
                break
            aligned = all(
                abs(nxt[k].bbox[0] - col_buckets[k][0].bbox[0]) < max(35.0, page_width * 0.06)
                for k in range(n_cols)
            )
            if not aligned:
                break
            for k in range(n_cols):
                col_buckets[k].append(nxt[k])
            j += 1

        out.append(col_buckets)
        i = j
    return out


# ---------------------------------------------------------------------------
# Преобразование Markdown / HTML-блоков Indra в безопасный HTML + images_map
# ---------------------------------------------------------------------------


def _clean_style_attr(style: str) -> str:
    if not style or _DANGEROUS_CSS_RE.search(style):
        return ""
    return style.strip()


class _BlockHtmlSanitizer(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self._drop_depth = 0
        self._list_stack: list[tuple[str, int]] = []
        self._in_table = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        if t in _DROP_CONTENT_TAGS:
            self._drop_depth += 1
            return
        if self._drop_depth or t not in _SAFE_TAGS:
            return

        if t == "table":
            self._in_table += 1
        if t in ("ul", "ol") and self._in_table == 0:
            self._list_stack.append((t, 0))
            return
        if t == "li" and self._in_table == 0:
            if self._list_stack:
                ltype, count = self._list_stack[-1]
                count += 1
                self._list_stack[-1] = (ltype, count)
                marker = f"{count}. " if ltype == "ol" else "• "
            else:
                marker = "• "
            self.parts.append(f"<p>{marker}")
            return

        safe_pairs: list[str] = []
        for k, v in attrs:
            kl = k.lower()
            if kl.startswith("on") or kl not in _SAFE_ATTRS:
                continue
            val = (v or "").strip()
            if kl == "style":
                val = _clean_style_attr(val)
                if not val:
                    continue
            elif kl in ("colspan", "rowspan"):
                try:
                    n = max(1, int(val))
                except ValueError:
                    continue
                if n == 1:
                    continue
                val = str(n)
            safe_pairs.append(f'{kl}="{html.escape(val, quote=True)}"')

        attr_str = (" " + " ".join(safe_pairs)) if safe_pairs else ""
        self.parts.append(f"<{t}{attr_str}>")

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        if self._drop_depth or t not in _SAFE_TAGS:
            return
        if t in _VOID_TAGS:
            self.parts.append(f"<{t}>")
            return
        self.handle_starttag(t, attrs)
        self.handle_endtag(t)

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in _DROP_CONTENT_TAGS:
            self._drop_depth = max(0, self._drop_depth - 1)
            return
        if self._drop_depth or t not in _SAFE_TAGS or t in _VOID_TAGS:
            return
        if t in ("ul", "ol") and self._in_table == 0:
            if self._list_stack:
                self._list_stack.pop()
            return
        if t == "li" and self._in_table == 0:
            self.parts.append("</p>")
            return
        if t == "table":
            self._in_table = max(0, self._in_table - 1)
        self.parts.append(f"</{t}>")

    def handle_data(self, data: str) -> None:
        if self._drop_depth:
            return
        self.parts.append(html.escape(data, quote=False))


def sanitize_block_html(raw_html: str) -> str:
    if not raw_html:
        return ""
    parser = _BlockHtmlSanitizer()
    parser.feed(raw_html)
    parser.close()
    cleaned = "".join(parser.parts).strip()
    if not cleaned:
        return ""
    if "<" not in cleaned:
        return f"<p>{cleaned}</p>"
    return cleaned


def _strip_dangerous_blocks(text: str) -> str:
    return _DANGEROUS_BLOCK_RE.sub("", text)


def _inline_md_to_html(text: str) -> str:
    escaped = html.escape(text, quote=False)
    escaped = _MD_BOLD_RE.sub(lambda m: f"<b>{m.group(1) or m.group(2)}</b>", escaped)
    escaped = _MD_ITALIC_RE.sub(lambda m: f"<i>{m.group(1)}</i>", escaped)
    return escaped


def _markdown_chunk_to_html(chunk: str, *, label: str = "Text") -> list[str]:
    out: list[str] = []
    label_low = (label or "").lower()
    is_header_label = "header" in label_low or "title" in label_low

    for raw_line in chunk.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        m_h = _MD_HEADING_RE.match(line)
        if m_h:
            lvl = min(6, len(m_h.group(1)))
            out.append(f"<h{lvl}>{_inline_md_to_html(m_h.group(2).strip())}</h{lvl}>")
            continue
        m_ul = _MD_UL_RE.match(line)
        if m_ul:
            out.append(f"<p>• {_inline_md_to_html(m_ul.group(1).strip())}</p>")
            continue
        m_ol = _MD_OL_RE.match(line)
        if m_ol:
            out.append(f"<p>{m_ol.group(1)} {_inline_md_to_html(m_ol.group(2).strip())}</p>")
            continue
        if is_header_label and len(line) < 160:
            out.append(f"<h2>{_inline_md_to_html(line)}</h2>")
        else:
            out.append(f"<p>{_inline_md_to_html(line)}</p>")
    return out


def block_content_to_html(raw: str, *, label: str = "Text") -> str:
    if not raw or not raw.strip():
        return ""
    stripped = raw.strip()
    if _HTML_BLOCK_RE.search(stripped):
        parts: list[str] = []
        for piece in _HTML_BLOCK_RE.split(stripped):
            if not piece or not piece.strip():
                continue
            if piece.lstrip().lower().startswith("<table"):
                cleaned = sanitize_block_html(piece)
                if cleaned:
                    parts.append(cleaned)
            else:
                parts.extend(_markdown_chunk_to_html(_strip_dangerous_blocks(piece), label=label))
        return "\n".join(parts)

    stripped = _strip_dangerous_blocks(stripped).strip()
    if not stripped:
        return ""
    if re.search(r"<\s*/?\s*(p|h[1-6]|div|ul|ol|li|b|i|strong|em)\b", stripped, re.I):
        return sanitize_block_html(stripped)
    return "\n".join(_markdown_chunk_to_html(stripped, label=label))


def _render_single_block(blk: OcrBlock, images_map: ImageMap) -> str:
    if canonical_block_type(blk.label) == "Picture":
        if blk.image_bytes:
            token = f"{IMG_TOKEN_PREFIX}{len(images_map)}]]"
            w = max(12.0, blk.bbox[2] - blk.bbox[0])
            h = max(12.0, blk.bbox[3] - blk.bbox[1])
            images_map[token] = (blk.image_bytes, w, h)
            return f"<p>{token}</p>"
        return ""
    return block_content_to_html(blk.content, label=blk.label)


def _blocks_to_html_with_layout(
    blocks: list[OcrBlock],
    page_width: float,
    images_map: ImageMap,
    *,
    layout_rows: bool = True,
) -> list[str]:
    """Превращает список блоков в HTML, группируя парные блоки в макетную таблицу без границ."""
    if not layout_rows:
        parts: list[str] = []
        for blk in blocks:
            frag = _render_single_block(blk, images_map)
            if frag:
                parts.append(frag)
        return parts

    clusters = _merge_stacked_band_clusters(blocks, page_width)
    out: list[str] = []
    for cols in clusters:
        if len(cols) == 1:
            for blk in cols[0]:
                frag = _render_single_block(blk, images_map)
                if frag:
                    out.append(frag)
            continue

        # 2+ колонки на одной полосе -> невидимая макетная таблица (левый/правый адрес и т.п.)
        col_widths: list[float] = []
        for col in cols:
            x0 = min(b.bbox[0] for b in col)
            x1 = max(b.bbox[2] for b in col)
            col_widths.append(max(20.0, x1 - x0))
        total_w = sum(col_widths) or 1.0

        cell_htmls: list[str] = []
        for col, cw in zip(cols, col_widths, strict=True):
            inner_parts: list[str] = []
            for blk in col:
                frag = _render_single_block(blk, images_map)
                if frag:
                    inner_parts.append(frag)
            inner_text = "<br>".join(
                re.sub(r"</?(p|div|h[1-6])\b[^>]*>", "", p).strip()
                for p in inner_parts
                if p.strip()
            )
            pct = round(cw * 100.0 / total_w, 1)
            cell_htmls.append(
                f'<td style="border:none;vertical-align:top;width:{pct}%">{inner_text}</td>'
            )

        out.append(
            '<table data-layout="true" style="border:none;border-collapse:collapse;width:100%">'
            f'<tr>{"".join(cell_htmls)}</tr></table>'
        )
    return out


def build_export_bundle(
    pages: Iterable[OcrPage],
    *,
    title: str = "Документ",
    sort_mode: str = "auto",
    layout_rows: bool = True,
) -> tuple[str, ImageMap]:
    """Возвращает ``(html_text, images_map)`` с учётом 2-колоночных шапок и картинок."""
    images_map: ImageMap = {}
    body_parts: list[str] = []
    chosen_sort = (sort_mode or "auto").strip().lower()

    for p_idx, page in enumerate(pages):
        if p_idx > 0:
            body_parts.append('<p style="color:#7C919E"> </p>')

        if chosen_sort == "indra" and page.markdown.strip() and not any(
            canonical_block_type(b.label) == "Picture" and b.image_bytes for b in page.blocks
        ):
            converted = block_content_to_html(page.markdown)
            if converted:
                body_parts.append(converted)
            continue

        if page.blocks:
            use_layout = layout_rows and chosen_sort != "xycut"
            if chosen_sort in ("auto", "row") and not _has_multicolumn_structure(
                page.blocks, page.width
            ):
                body_parts.extend(
                    _blocks_to_html_with_layout(
                        page.blocks,
                        page.width,
                        images_map,
                        layout_rows=layout_rows,
                    )
                )
            else:
                ordered = sort_blocks_by_bbox(
                    page.blocks,
                    page.width,
                    page.height,
                    mode=chosen_sort,
                )
                body_parts.extend(
                    _blocks_to_html_with_layout(
                        ordered,
                        page.width,
                        images_map,
                        layout_rows=use_layout,
                    )
                )
        elif page.markdown.strip():
            converted = block_content_to_html(page.markdown)
            if converted:
                body_parts.append(converted)

    safe_title = html.escape(title or "Документ", quote=False)
    html_text = (
        "<!DOCTYPE html>\n"
        '<html lang="ru">\n'
        "<head>\n"
        '<meta charset="utf-8">\n'
        f"<title>{safe_title}</title>\n"
        f"<style>{_DEFAULT_HTML_STYLE}</style>\n"
        "</head>\n"
        "<body>\n"
        + "\n".join(body_parts)
        + "\n</body>\n"
        "</html>\n"
    )
    return html_text, images_map


def pages_to_html(
    pages: Iterable[OcrPage],
    *,
    title: str = "Документ",
    sort_mode: str = "auto",
) -> str:
    """Собирает чистый HTML из распознанных страниц Indra с сортировкой по ``bbox``."""
    html_text, _images = build_export_bundle(pages, title=title, sort_mode=sort_mode)
    return html_text


# ---------------------------------------------------------------------------
# Прямой экспорт HTML + images_map -> DOCX (python-docx, с макетом и картинками)
# ---------------------------------------------------------------------------


class _DocxHtmlParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.blocks: list[tuple[str, Any]] = []
        self._in_ignored = 0
        self._in_table = 0
        self._cur_table: dict[str, Any] | None = None
        self._cur_row: list[dict[str, Any]] | None = None
        self._cur_cell: dict[str, Any] | None = None
        self._cur_para: dict[str, Any] | None = None
        self._fmt_stack: list[tuple[bool, bool, bool]] = []

    def _cur_fmt(self) -> tuple[bool, bool, bool]:
        b = i = u = False
        for fb, fi, fu in self._fmt_stack:
            b = b or fb
            i = i or fi
            u = u or fu
        return (b, i, u)

    def _flush_para(self) -> None:
        if self._cur_para is None:
            return
        text = "".join(r[0] for r in self._cur_para["runs"]).strip()
        if text:
            self.blocks.append(("para", self._cur_para))
        self._cur_para = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        ad = {k.lower(): (v or "") for k, v in attrs}
        if t in ("head", "style", "script", "title"):
            self._in_ignored += 1
            return
        if self._in_ignored:
            return

        self._fmt_stack.append((t in ("b", "strong", "th"), t in ("i", "em"), t == "u"))

        if t == "table":
            self._flush_para()
            self._in_table += 1
            if self._in_table == 1:
                style = ad.get("style", "").lower()
                is_layout = ad.get("data-layout") == "true" or "border:none" in style.replace(
                    " ", ""
                )
                self._cur_table = {"layout": is_layout, "rows": []}
            return

        if self._in_table == 1 and self._cur_table is not None:
            if t == "tr":
                self._cur_row = []
            elif t in ("td", "th") and self._cur_row is not None:
                try:
                    cs = max(1, int(ad.get("colspan") or 1))
                except ValueError:
                    cs = 1
                try:
                    rs = max(1, int(ad.get("rowspan") or 1))
                except ValueError:
                    rs = 1
                width_pct = None
                m_w = re.search(r"width\s*:\s*([0-9.]+)\s*%", ad.get("style", ""))
                if m_w:
                    width_pct = float(m_w.group(1))
                self._cur_cell = {
                    "colspan": cs,
                    "rowspan": rs,
                    "width_pct": width_pct,
                    "is_header": (t == "th"),
                    "runs": [],
                }
            elif t == "br" and self._cur_cell is not None:
                self._cur_cell["runs"].append(("\n", False, False, False))
            elif t == "p" and self._cur_cell is not None and self._cur_cell["runs"]:
                self._cur_cell["runs"].append(("\n", False, False, False))
            return

        if t in ("h1", "h2", "h3", "h4", "h5", "h6") and self._in_table == 0:
            self._flush_para()
            self._cur_para = {"level": min(4, int(t[1])), "runs": []}
        elif t in ("p", "div") and self._in_table == 0:
            self._flush_para()
            self._cur_para = {"level": 0, "runs": []}
        elif t == "br" and self._cur_para is not None:
            self._cur_para["runs"].append(("\n", False, False, False))

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in ("head", "style", "script", "title"):
            self._in_ignored = max(0, self._in_ignored - 1)
            return
        if self._in_ignored:
            return

        if t == "table":
            if self._in_table == 1 and self._cur_table is not None:
                if self._cur_table["rows"]:
                    self.blocks.append(("table", self._cur_table))
                self._cur_table = None
            self._in_table = max(0, self._in_table - 1)
        elif t in ("td", "th") and self._in_table == 1 and self._cur_cell is not None:
            if self._cur_row is not None:
                self._cur_row.append(self._cur_cell)
            self._cur_cell = None
        elif t == "tr" and self._in_table == 1 and self._cur_row is not None:
            if self._cur_table is not None and self._cur_row:
                self._cur_table["rows"].append(self._cur_row)
            self._cur_row = None
        elif t in ("h1", "h2", "h3", "h4", "h5", "h6", "p", "div") and self._in_table == 0:
            self._flush_para()

        if self._fmt_stack:
            self._fmt_stack.pop()

    def handle_data(self, data: str) -> None:
        if self._in_ignored:
            return
        b, i, u = self._cur_fmt()
        if self._cur_cell is not None:
            self._cur_cell["runs"].append((data, b or self._cur_cell["is_header"], i, u))
        elif self._cur_para is not None:
            self._cur_para["runs"].append((data, b, i, u))
        elif data.strip():
            self._cur_para = {"level": 0, "runs": [(data, b, i, u)]}


def _set_run_font(run: Any, name: str = "Calibri") -> None:
    run.font.name = name
    try:
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn

        rpr = run._r.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.insert(0, rfonts)
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rfonts.set(qn(attr), name)
    except Exception:  # pragma: no cover
        pass


def _strip_docx_table_borders(table: Any) -> None:
    """Убирает видимые рамки у макетной таблицы (шапки слева/справа, логотип + текст)."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tbl_pr = table._tbl.tblPr
    existing = tbl_pr.find(qn("w:tblBorders"))
    if existing is not None:
        tbl_pr.remove(existing)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none")
        borders.append(el)
    tbl_pr.append(borders)


def _append_runs_with_images(
    para: Any,
    runs: list[tuple[str, bool, bool, bool]],
    images_map: ImageMap | None,
    *,
    max_width_in: float = 6.2,
) -> None:
    from docx.shared import Inches

    for text, bold, italic, underline in runs:
        if not text:
            continue
        if images_map and IMG_TOKEN_PREFIX in text:
            pos = 0
            for match in IMG_TOKEN_RE.finditer(text):
                before = text[pos : match.start()]
                if before:
                    r = para.add_run(before)
                    r.bold, r.italic, r.underline = bold, italic, underline
                    _set_run_font(r, "Calibri")
                token = match.group(0)
                img_entry = images_map.get(token)
                if img_entry is not None:
                    img_bytes, w_px, h_px = img_entry
                    # Переводим пропорции картинки в дюймы с безопасным ограничением ширины
                    target_w = min(max_width_in, max(0.6, w_px / 150.0))
                    if h_px > 0 and w_px > 0:
                        target_h = target_w * (h_px / w_px)
                        if target_h > 4.5:
                            target_w = target_w * (4.5 / target_h)
                    para.add_run().add_picture(io.BytesIO(img_bytes), width=Inches(target_w))
                pos = match.end()
            after = text[pos:]
            if after:
                r = para.add_run(after)
                r.bold, r.italic, r.underline = bold, italic, underline
                _set_run_font(r, "Calibri")
        else:
            r = para.add_run(text)
            if bold:
                r.bold = True
            if italic:
                r.italic = True
            if underline:
                r.underline = True
            _set_run_font(r, "Calibri")


def html_to_docx(
    html_text: str,
    dst_docx: Path,
    *,
    images_map: ImageMap | None = None,
) -> None:
    """Создаёт ``.docx`` с сохранением таблиц, макетных колонок и вырезанных картинок."""
    from docx import Document
    from docx.shared import Inches

    parser = _DocxHtmlParser()
    parser.feed(html_text)
    parser.close()
    parser._flush_para()

    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    content_width_in = 6.5

    for kind, payload in parser.blocks:
        if kind == "para":
            if payload["level"]:
                para = doc.add_heading("", level=payload["level"])
            else:
                para = doc.add_paragraph()
            _append_runs_with_images(
                para,
                payload["runs"],
                images_map,
                max_width_in=content_width_in,
            )
        elif kind == "table":
            is_layout = bool(payload["layout"])
            rows_data: list[list[dict[str, Any]]] = payload["rows"]
            n_rows = len(rows_data)
            if not n_rows:
                continue
            occupied: dict[tuple[int, int], tuple[int, int]] = {}
            placements: list[tuple[int, int, int, int, dict[str, Any]]] = []
            max_cols = 1
            for r_idx, row in enumerate(rows_data):
                c_idx = 0
                for cell_data in row:
                    while (r_idx, c_idx) in occupied:
                        c_idx += 1
                    cs = max(1, cell_data["colspan"])
                    rs = max(1, min(cell_data["rowspan"], n_rows - r_idx))
                    max_cols = max(max_cols, c_idx + cs)
                    for rr in range(r_idx, r_idx + rs):
                        for cc in range(c_idx, c_idx + cs):
                            occupied[(rr, cc)] = (r_idx, c_idx)
                    placements.append((r_idx, c_idx, rs, cs, cell_data))
                    c_idx += cs

            tbl = doc.add_table(rows=n_rows, cols=max_cols)
            if is_layout:
                _strip_docx_table_borders(tbl)
                tbl.autofit = False
            else:
                try:
                    tbl.style = "Table Grid"
                except KeyError:
                    pass

            for r_idx, c_idx, rs, cs, cell_data in placements:
                top_left = tbl.cell(r_idx, c_idx)
                if rs > 1 or cs > 1:
                    cell = top_left.merge(tbl.cell(r_idx + rs - 1, c_idx + cs - 1))
                else:
                    cell = top_left
                cell_w_in = content_width_in / max_cols
                if cell_data.get("width_pct"):
                    cell_w_in = max(0.7, content_width_in * cell_data["width_pct"] / 100.0)
                    if is_layout:
                        cell.width = Inches(cell_w_in)
                para = cell.paragraphs[0]
                _append_runs_with_images(
                    para,
                    cell_data["runs"],
                    images_map,
                    max_width_in=max(0.6, cell_w_in - 0.15),
                )

    dst_docx = Path(dst_docx)
    dst_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(dst_docx))


# ---------------------------------------------------------------------------
# Загрузка результатов Indra и ручная коррекция областей (полуавтомат)
# ---------------------------------------------------------------------------


def _page_from_dict(data: dict[str, Any], index: int) -> OcrPage:
    width = float(data.get("width") or 0.0)
    height = float(data.get("height") or 0.0)
    img_bbox = data.get("image_bbox")
    if (width <= 0 or height <= 0) and isinstance(img_bbox, list) and len(img_bbox) >= 4:
        width = float(img_bbox[2])
        height = float(img_bbox[3])

    blocks: list[OcrBlock] = []
    raw_blocks = data.get("blocks")
    if isinstance(raw_blocks, list):
        for pos, b in enumerate(raw_blocks):
            if not isinstance(b, dict):
                continue
            bbox = _normalize_bbox(b.get("bbox") or b.get("box"), b.get("polygon"))
            content = str(b.get("html") or b.get("text") or "")
            blocks.append(
                OcrBlock(
                    label=str(b.get("label") or "Text"),
                    bbox=bbox,
                    content=content,
                    confidence=float(b.get("confidence") or b.get("conf") or 1.0),
                    reading_order=int(b.get("reading_order", pos)),
                )
            )
    elif isinstance(data.get("lines"), list):
        for pos, line in enumerate(data["lines"]):
            if not isinstance(line, dict):
                continue
            bbox = _normalize_bbox(line.get("bbox") or line.get("box"), line.get("polygon"))
            blocks.append(
                OcrBlock(
                    label="Text",
                    bbox=bbox,
                    content=str(line.get("text") or ""),
                    confidence=float(line.get("conf") or line.get("confidence") or 1.0),
                    reading_order=pos,
                )
            )

    if width <= 0 and blocks:
        width = max(b.bbox[2] for b in blocks)
    if height <= 0 and blocks:
        height = max(b.bbox[3] for b in blocks)

    return OcrPage(
        index=index,
        width=width,
        height=height,
        blocks=blocks,
        markdown=str(data.get("markdown") or ""),
    )


def _page_from_obj(
    page_obj: Any,
    index: int,
    *,
    fallback_size: tuple[float, float] = (0.0, 0.0),
) -> OcrPage:
    if isinstance(page_obj, dict):
        return _page_from_dict(page_obj, index)
    if hasattr(page_obj, "model_dump"):
        return _page_from_dict(page_obj.model_dump(), index)

    raw_blocks = getattr(page_obj, "blocks", None) or []
    blocks: list[OcrBlock] = []
    for pos, b in enumerate(raw_blocks):
        if isinstance(b, dict):
            bbox = _normalize_bbox(b.get("bbox") or b.get("box"), b.get("polygon"))
            label = str(b.get("label") or "Text")
            content = str(b.get("html") or b.get("text") or "")
            conf = float(b.get("confidence") or b.get("conf") or 1.0)
            ro = int(b.get("reading_order", pos))
        else:
            bbox = _normalize_bbox(
                getattr(b, "bbox", None) or getattr(b, "box", None),
                getattr(b, "polygon", None),
            )
            label = str(getattr(b, "label", "Text") or "Text")
            content = str(getattr(b, "html", None) or getattr(b, "text", "") or "")
            conf = float(getattr(b, "confidence", None) or getattr(b, "conf", None) or 1.0)
            ro = int(getattr(b, "reading_order", pos))
        blocks.append(
            OcrBlock(label=label, bbox=bbox, content=content, confidence=conf, reading_order=ro)
        )

    if not blocks:
        for pos, line in enumerate(getattr(page_obj, "lines", None) or []):
            if isinstance(line, dict):
                bbox = _normalize_bbox(line.get("box") or line.get("bbox"))
                txt = str(line.get("text") or "")
                conf = float(line.get("conf") or line.get("confidence") or 1.0)
            else:
                bbox = _normalize_bbox(getattr(line, "box", None) or getattr(line, "bbox", None))
                txt = str(getattr(line, "text", "") or "")
                raw_conf = getattr(line, "conf", None) or getattr(line, "confidence", None)
                conf = float(raw_conf or 1.0)
            blocks.append(
                OcrBlock(label="Text", bbox=bbox, content=txt, confidence=conf, reading_order=pos)
            )

    # Добираем картинки из page.pictures, если их не оказалось в page.blocks
    raw_pics = getattr(page_obj, "pictures", None) or []
    existing_pics = [b.bbox for b in blocks if canonical_block_type(b.label) == "Picture"]
    for pic in raw_pics:
        pb = _normalize_bbox(pic.get("bbox") if isinstance(pic, dict) else pic)
        if pb[2] - pb[0] < 8 or pb[3] - pb[1] < 8:
            continue
        if any(_bbox_iou(pb, ep) > 0.35 for ep in existing_pics):
            continue
        blocks.append(
            OcrBlock(
                label="Picture",
                bbox=pb,
                content="",
                confidence=1.0,
                reading_order=len(blocks),
            )
        )
        existing_pics.append(pb)

    width, height = _extract_page_obj_size(page_obj)
    if (width <= 0 or height <= 0) and fallback_size[0] > 0 and fallback_size[1] > 0:
        width, height = fallback_size
    if blocks:
        max_x = max(b.bbox[2] for b in blocks)
        max_y = max(b.bbox[3] for b in blocks)
        # Если модель вернула bbox крупнее ожидаемого DPI (например, другой масштаб PDF)
        if width <= 0 or max_x > width * 1.08:
            width = max_x
        if height <= 0 or max_y > height * 1.08:
            height = max_y

    return OcrPage(
        index=index,
        width=width,
        height=height,
        blocks=blocks,
        markdown=str(getattr(page_obj, "markdown", "") or ""),
    )


def _pad_png_bytes(png_bytes: bytes, pad: int = _CROP_OCR_PAD_PX) -> bytes:
    """Добавляет белые поля вокруг фрагмента, чтобы layout-модель Indra видела таблицу."""
    if pad <= 0:
        return png_bytes
    from PIL import Image

    with Image.open(io.BytesIO(png_bytes)) as im:
        rgb = im.convert("RGB")
        canvas = Image.new("RGB", (rgb.width + pad * 2, rgb.height + pad * 2), (255, 255, 255))
        canvas.paste(rgb, (pad, pad))
        buf = io.BytesIO()
        canvas.save(buf, format="PNG")
        return buf.getvalue()


def _cluster_spans(positions: list[int], tol: int = 12) -> list[tuple[int, int]]:
    if not positions:
        return []
    ordered = sorted(positions)
    groups: list[list[int]] = [[ordered[0]]]
    for val in ordered[1:]:
        if val - groups[-1][-1] <= tol:
            groups[-1].append(val)
        else:
            groups.append([val])
    return [(g[0], g[-1]) for g in groups]


def _cluster_positions(positions: list[int], tol: int = 12) -> list[int]:
    return [int(round((s + e) * 0.5)) for s, e in _cluster_spans(positions, tol=tol)]


def _detect_table_header_cell_boxes(table_png: bytes) -> list[tuple[int, int, int, int]]:
    """Возвращает внутренние прямоугольники ячеек шапки по полным линиям сетки.

    Если внутри первой строки отсутствует хотя бы одна внутренняя вертикальная
    перегородка (настоящий объединённый заголовок ``colspan``), возвращает ``[]``.
    """
    try:
        import cv2
        import numpy as np
        from PIL import Image
    except ImportError:
        return []

    with Image.open(io.BytesIO(table_png)) as im:
        arr = np.asarray(im.convert("L"), dtype=np.uint8)
    ih, iw = arr.shape[:2]
    if ih < 60 or iw < 120:
        return []

    bin_inv = cv2.adaptiveThreshold(
        arr, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 15, 10
    )
    h_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (max(40, iw // 4), 1))
    v_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(32, ih // 5)))
    h_lines = cv2.morphologyEx(bin_inv, cv2.MORPH_OPEN, h_kernel)
    v_lines = cv2.morphologyEx(bin_inv, cv2.MORPH_OPEN, v_kernel)

    h_proj = (h_lines > 0).sum(axis=1)
    v_proj = (v_lines > 0).sum(axis=0)
    raw_ys = [int(y) for y in range(ih) if h_proj[y] >= max(24, int(iw * 0.60))]
    raw_xs = [int(x) for x in range(iw) if v_proj[x] >= max(20, int(ih * 0.55))]
    y_spans = _cluster_spans(raw_ys, tol=max(6, min(14, ih // 50)))
    x_spans = _cluster_spans(raw_xs, tol=max(5, min(12, iw // 80)))
    # Минимум 3 горизонтальных линии (верх, низ шапки, низ тела) и 3 колонки
    if len(y_spans) < 3 or len(x_spans) < 4:
        return []

    y0 = y_spans[0][1] + 1
    y1 = y_spans[1][0] - 1
    if y1 - y0 < 12:
        y0 = y_spans[0][1]
        y1 = y_spans[1][0]
    if y1 - y0 < 10:
        return []

    # Проверяем, что все внутренние вертикальные линии сплошь проходят через шапку
    # (порог 0.72 защищает настоящие 2-строчные объединённые заголовки colspan)
    for xs_lo, xs_hi in x_spans[1:-1]:
        cx0 = max(0, xs_lo - 2)
        cx1 = min(iw, xs_hi + 3)
        band = v_lines[y0:y1, cx0:cx1]
        if band.size == 0 or float((band.max(axis=1) > 0).mean()) < 0.72:
            return []

    boxes: list[tuple[int, int, int, int]] = []
    for c in range(len(x_spans) - 1):
        bx0 = x_spans[c][1] + 1
        bx1 = x_spans[c + 1][0] - 1
        if bx1 - bx0 < 8:
            return []
        boxes.append((bx0, y0, bx1, y1))
    return boxes


def _table_might_have_merged_header(table_html: str) -> bool:
    """Быстрая проверка HTML без рендера страницы: может ли шапка быть склеена."""
    if "<table" not in (table_html or "").lower():
        return False
    parser = _DocxHtmlParser()
    parser.feed(table_html)
    parser.close()
    parser._flush_para()
    tbl = next((pl for kind, pl in parser.blocks if kind == "table"), None)
    if tbl is None:
        return False
    rows: list[list[dict[str, Any]]] = tbl["rows"]
    if len(rows) < 2:
        return False
    hdr = rows[0]
    if any(c["rowspan"] > 1 for c in hdr):
        return False
    body_max_cols = max((sum(c["colspan"] for c in r) for r in rows[1:]), default=0)
    if body_max_cols < 3:
        return False
    needs, _prev = _header_row_needs_repair(table_html, body_max_cols)
    return needs


def _header_row_needs_repair(table_html: str, n_grid_cols: int) -> tuple[bool, int]:
    """Проверяет, склеены ли ячейки шапки относительно тела таблицы и линий сетки."""
    if n_grid_cols < 3 or "<table" not in (table_html or "").lower():
        return (False, 0)
    parser = _DocxHtmlParser()
    parser.feed(table_html)
    parser.close()
    parser._flush_para()
    tbl = next((pl for kind, pl in parser.blocks if kind == "table"), None)
    if tbl is None:
        return (False, 0)
    rows: list[list[dict[str, Any]]] = tbl["rows"]
    if len(rows) < 2:
        return (False, 0)
    hdr = rows[0]
    if any(c["rowspan"] > 1 for c in hdr):
        return (False, 0)

    body_max_cols = max((sum(c["colspan"] for c in r) for r in rows[1:]), default=0)
    if body_max_cols != n_grid_cols:
        return (False, 0)

    hdr_texts = ["".join(r[0] for r in c["runs"]).strip() for c in hdr]
    prev_non_empty = sum(1 for t in hdr_texts if t)
    hdr_has_merge = any(c["colspan"] > 1 for c in hdr)
    hdr_wrong_count = len(hdr) != n_grid_cols
    if hdr_has_merge or hdr_wrong_count:
        return (True, prev_non_empty)

    # Проверяем случай, когда Indra слила две шапки в одну ячейку, оставив соседнюю пустой
    active_cols: set[int] = set()
    for r in rows[1:]:
        ci = 0
        for c in r:
            txt = "".join(run[0] for run in c["runs"]).strip()
            if txt and ci < n_grid_cols:
                active_cols.add(ci)
            ci += c["colspan"]
    hdr_has_empty_active = any(
        ci in active_cols and not hdr_texts[ci] for ci in range(len(hdr_texts))
    )
    return (hdr_has_empty_active, prev_non_empty)


def _extract_single_cell_text(cell_page: OcrPage | None) -> str:
    if cell_page is None:
        return ""
    if cell_page.blocks:
        ordered = sort_blocks_by_bbox(cell_page.blocks, mode="row")
        raw = " ".join(b.content.strip() for b in ordered if b.content.strip())
    else:
        raw = (cell_page.markdown or "").strip()
    if not raw:
        return ""
    cleaned = re.sub(r"<br\s*/?>", " ", raw, flags=re.I)
    cleaned = re.sub(r"</?(p|div|li|h[1-6]|td|th|tr|table)\b[^>]*>", " ", cleaned, flags=re.I)
    cleaned = re.sub(r"<[^>]+>", "", cleaned)
    cleaned = html.unescape(cleaned)
    return re.sub(r"\s+", " ", cleaned).strip()


def _repair_merged_header_row(
    table_html: str,
    table_png: bytes | None,
    *,
    ocr_fn: Callable[..., list[OcrPage]],
    threads: int | None = None,
    model_dir: Path | str | None = None,
    tmp_dir: Path | None = None,
    tag: str = "hdr",
) -> str:
    """Пере-распознаёт ТОЛЬКО склеенную первую строку (шапку) по линиям сетки.

    Все строки тела таблицы остаются нетронутыми байт в байт.
    """
    if not table_png or not table_html or "<table" not in table_html.lower():
        return table_html
    cell_boxes = _detect_table_header_cell_boxes(table_png)
    if not cell_boxes:
        return table_html
    needs_fix, prev_non_empty = _header_row_needs_repair(table_html, len(cell_boxes))
    if not needs_fix:
        return table_html

    try:
        from PIL import Image
    except ImportError:
        return table_html

    with Image.open(io.BytesIO(table_png)) as im:
        rgb = im.convert("RGB")
        iw, ih = rgb.size
        cell_pngs: list[bytes] = []
        for x0, y0, x1, y1 in cell_boxes:
            cx0 = max(0, min(iw - 1, x0))
            cy0 = max(0, min(ih - 1, y0))
            cx1 = max(cx0 + 1, min(iw, x1))
            cy1 = max(cy0 + 1, min(ih, y1))
            buf = io.BytesIO()
            rgb.crop((cx0, cy0, cx1, cy1)).save(buf, format="PNG")
            cell_pngs.append(_pad_png_bytes(buf.getvalue(), pad=24))

    def _run_in_dir(work_dir: Path) -> list[str]:
        texts: list[str] = []
        for ci, cpng in enumerate(cell_pngs):
            cpath = work_dir / f"{tag}_c{ci}.png"
            cpath.write_bytes(cpng)
            cpages = ocr_fn(cpath, threads=threads, model_dir=model_dir, pages=None)
            cpage = cpages[0] if cpages else None
            texts.append(_extract_single_cell_text(cpage))
        return texts

    try:
        if tmp_dir is not None:
            cell_texts = _run_in_dir(tmp_dir)
        else:
            with tempfile.TemporaryDirectory(prefix="colibri_hdr_") as td:
                cell_texts = _run_in_dir(Path(td))
    except Exception as exc:
        log.debug("Не удалось восстановить шапку таблицы (%s): %s", tag, exc)
        return table_html

    new_non_empty = sum(1 for t in cell_texts if t)
    # В широких таблицах крайние ячейки шапки бывают пустыми, поэтому не требуем
    # заполнения len(cell_boxes) - 1: достаточно сохранить/улучшить число заголовков.
    if new_non_empty < max(1, prev_non_empty):
        return table_html

    new_tr = "<tr>" + "".join(
        f"<th>{html.escape(t, quote=False)}</th>" for t in cell_texts
    ) + "</tr>"
    updated, count = re.subn(
        r"<tr\b[^>]*>.*?</tr>", new_tr, table_html, count=1, flags=re.I | re.S
    )
    return updated if count == 1 else table_html


def _extract_table_by_grid_lines(
    padded_png: bytes,
    crop_blocks: list[OcrBlock],
    crop_page_w: float,
    crop_page_h: float,
) -> str:
    """Восстанавливает сетку рамки таблицы по линиям (OpenCV) и раскладывает текст по ячейкам."""
    non_empty = [b for b in crop_blocks if b.content.strip() and "<table" not in b.content.lower()]
    if not non_empty:
        return ""
    try:
        import cv2
        import numpy as np
        from PIL import Image
    except ImportError:
        return ""

    with Image.open(io.BytesIO(padded_png)) as im:
        arr = np.asarray(im.convert("L"))
    ih, iw = arr.shape[:2]
    if ih < 40 or iw < 40:
        return ""

    bin_inv = cv2.adaptiveThreshold(
        arr, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 15, 10
    )
    h_len = max(25, iw // 6)
    v_len = max(25, ih // 6)
    h_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (h_len, 1))
    v_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, v_len))
    h_lines = cv2.morphologyEx(bin_inv, cv2.MORPH_OPEN, h_kernel)
    v_lines = cv2.morphologyEx(bin_inv, cv2.MORPH_OPEN, v_kernel)

    h_proj = (h_lines > 0).sum(axis=1)
    v_proj = (v_lines > 0).sum(axis=0)
    raw_ys = [int(y) for y in range(ih) if h_proj[y] >= max(20, int(iw * 0.22))]
    raw_xs = [int(x) for x in range(iw) if v_proj[x] >= max(20, int(ih * 0.22))]
    ys = _cluster_positions(raw_ys, tol=max(8, ih // 60))
    xs = _cluster_positions(raw_xs, tol=max(8, iw // 60))
    if len(ys) < 2 or len(xs) < 2:
        return ""

    n_rows = len(ys) - 1
    n_cols = len(xs) - 1
    if n_rows * n_cols > 600:
        return ""

    sx = (iw / crop_page_w) if crop_page_w > 0 else 1.0
    sy = (ih / crop_page_h) if crop_page_h > 0 else 1.0

    grid: list[list[list[tuple[float, float, str]]]] = [
        [[] for _ in range(n_cols)] for _ in range(n_rows)
    ]
    placed = 0
    for blk in non_empty:
        # Если в блоке несколько строк текста — раскладываем весь блок по центру
        txt = re.sub(r"<[^>]+>", " ", blk.content).strip()
        if not txt:
            continue
        cx = (blk.bbox[0] + blk.bbox[2]) * 0.5 * sx
        cy = (blk.bbox[1] + blk.bbox[3]) * 0.5 * sy
        r_idx = next((r for r in range(n_rows) if ys[r] - 4 <= cy <= ys[r + 1] + 4), -1)
        c_idx = next((c for c in range(n_cols) if xs[c] - 4 <= cx <= xs[c + 1] + 4), -1)
        if r_idx < 0 or c_idx < 0:
            continue
        grid[r_idx][c_idx].append((blk.bbox[1], blk.bbox[0], txt))
        placed += 1

    if placed == 0:
        return ""

    rows_html: list[str] = []
    for r in range(n_rows):
        cells_html: list[str] = []
        for c in range(n_cols):
            items = sorted(grid[r][c], key=lambda t: (t[0], t[1]))
            cell_txt = "<br>".join(
                html.escape(it[2], quote=False).replace("\n", "<br>") for it in items
            )
            tag = "th" if r == 0 and n_rows >= 2 else "td"
            cells_html.append(f"<{tag}>{cell_txt}</{tag}>")
        rows_html.append("<tr>" + "".join(cells_html) + "</tr>")
    return "<table>" + "".join(rows_html) + "</table>"


def _infer_column_intervals(blocks: list[OcrBlock]) -> list[tuple[float, float]]:
    """Вычисляет общие колонки таблицы по проекции X всех блоков."""
    spans = sorted((b.bbox[0], b.bbox[2]) for b in blocks if b.bbox[2] > b.bbox[0])
    if not spans:
        return []
    merged: list[list[float]] = [[spans[0][0], spans[0][1]]]
    for x0, x1 in spans[1:]:
        prev = merged[-1]
        if x0 <= prev[1] + 4.0:
            prev[1] = max(prev[1], x1)
        else:
            merged.append([x0, x1])
    return [(s[0], s[1]) for s in merged]


def _blocks_to_html_table(blocks: list[OcrBlock]) -> str:
    """Собирает HTML-таблицу из блоков: приоритет — нативный <table> от Indra,
    иначе выравнивание по глобальным колонкам X."""
    non_empty = [b for b in blocks if b.content.strip()]
    if not non_empty:
        return ""
    for b in non_empty:
        if "<table" in b.content.lower():
            return sanitize_block_html(b.content)

    # Глобальные колонки по X — пустые ячейки остаются на своих местах
    col_iv = _infer_column_intervals(non_empty)
    bands = _group_into_row_bands(
        [OcrBlock("Text", b.bbox, b.content) for b in non_empty]
    )
    if len(col_iv) < 2:
        rows_html: list[str] = []
        for band in bands:
            cells = [
                f"<td>{html.escape(b.content.strip(), quote=False)}</td>"
                for b in band
            ]
            rows_html.append(f"<tr>{''.join(cells)}</tr>")
        return "<table>" + "".join(rows_html) + "</table>"

    rows_html = []
    for band in bands:
        buckets: list[list[str]] = [[] for _ in range(len(col_iv))]
        for b in band:
            cx = (b.bbox[0] + b.bbox[2]) * 0.5
            best_c = min(
                range(len(col_iv)),
                key=lambda ci: abs(cx - (col_iv[ci][0] + col_iv[ci][1]) * 0.5),
            )
            buckets[best_c].append(html.escape(b.content.strip(), quote=False))
        cells = [f"<td>{'<br>'.join(bucket)}</td>" for bucket in buckets]
        rows_html.append("<tr>" + "".join(cells) + "</tr>")
    return "<table>" + "".join(rows_html) + "</table>"


def apply_manual_regions(
    source: Path,
    page: OcrPage,
    regions: list[OcrBlock],
    *,
    threads: int | None = None,
    model_dir: Path | str | None = None,
    runner: Callable[..., list[OcrPage]] | None = None,
    dpi: int = 200,
) -> OcrPage:
    """Применяет ручные правки рамок на странице: переснимает Picture и пере-распознаёт
    только новые/изменённые области Text и Table."""
    src = Path(source)
    page_img = None
    try:
        need_img = any(
            canonical_block_type(r.label) == "Picture" or r.modified
            for r in regions
        )
        if need_img:
            page_img = render_page_image(src, page.index, dpi=dpi)
    except Exception as exc:
        log.debug("Не удалось отрендерить страницу для ручной разметки: %s", exc)

    ocr_fn = runner if runner is not None else _default_indra_runner
    updated_blocks: list[OcrBlock] = []

    with tempfile.TemporaryDirectory(prefix="colibri_crop_") as tmp:
        tmp_dir = Path(tmp)
        for pos, reg in enumerate(regions):
            btype = canonical_block_type(reg.label)
            if btype == "Picture":
                img_bytes = reg.image_bytes
                if reg.modified or img_bytes is None:
                    img_bytes = crop_block_png(page_img, reg.bbox, page.width, page.height)
                updated_blocks.append(
                    OcrBlock(
                        label="Picture",
                        bbox=reg.bbox,
                        content="",
                        confidence=1.0,
                        reading_order=pos,
                        image_bytes=img_bytes,
                        modified=False,
                    )
                )
                continue

            # Неизменённый блок: сохраняем уже распознанное содержимое мгновенно
            if not reg.modified and reg.content.strip():
                updated_blocks.append(
                    OcrBlock(
                        label=btype,
                        bbox=reg.bbox,
                        content=reg.content,
                        confidence=reg.confidence,
                        reading_order=pos,
                        modified=False,
                    )
                )
                continue

            # Для таблиц захватываем небольшой запас вокруг рамки (без изменения reg.bbox),
            # чтобы не обрезать внешние линии сетки при ручном выделении.
            expand = _TABLE_CROP_EXPAND_PX if btype == "Table" else 0
            pad_px = _TABLE_CROP_PAD_PX if btype == "Table" else _CROP_OCR_PAD_PX
            crop_png = _crop_block_with_margin_png(
                page_img, reg.bbox, page.width, page.height, expand_px=expand
            )
            if crop_png is None:
                continue
            padded_png = _pad_png_bytes(crop_png, pad=pad_px)
            crop_path = tmp_dir / f"crop_{pos}.png"
            crop_path.write_bytes(padded_png)
            crop_pages = ocr_fn(
                crop_path,
                threads=threads,
                model_dir=model_dir,
                pages=None,
            )
            crop_page = crop_pages[0] if crop_pages else None
            crop_blocks = crop_page.blocks if crop_page else []
            crop_md = crop_page.markdown.strip() if crop_page else ""
            if btype == "Table":
                content = ""
                for cb in crop_blocks:
                    if "<table" in cb.content.lower():
                        content = sanitize_block_html(cb.content)
                        break
                if not content and "<table" in crop_md.lower():
                    m_tbl = _HTML_BLOCK_RE.search(crop_md)
                    if m_tbl:
                        content = sanitize_block_html(m_tbl.group(1))
                if not content and crop_page is not None:
                    content = _extract_table_by_grid_lines(
                        padded_png, crop_blocks, crop_page.width, crop_page.height
                    )
                if not content:
                    content = _blocks_to_html_table(crop_blocks)
                if not content and crop_md:
                    content = crop_md
                if content and "<table" in content.lower():
                    content = _repair_merged_header_row(
                        content,
                        crop_png,
                        ocr_fn=ocr_fn,
                        threads=threads,
                        model_dir=model_dir,
                        tmp_dir=tmp_dir,
                        tag=f"tbl_{pos}",
                    )
            else:
                sorted_cb = sort_blocks_by_bbox(crop_blocks, mode="row")
                content = "\n".join(b.content.strip() for b in sorted_cb if b.content.strip())
                if not content and crop_md:
                    content = crop_md
            updated_blocks.append(
                OcrBlock(
                    label=btype,
                    bbox=reg.bbox,
                    content=content,
                    confidence=1.0,
                    reading_order=pos,
                    modified=False,
                )
            )

    return OcrPage(
        index=page.index,
        width=page.width,
        height=page.height,
        blocks=updated_blocks,
        markdown="",
    )


def load_indra_json(source: Path | str | dict[str, Any] | list[Any]) -> list[OcrPage]:
    if isinstance(source, (str, Path)):
        raw = json.loads(Path(source).read_text(encoding="utf-8"))
    else:
        raw = source

    pages: list[OcrPage] = []
    if isinstance(raw, list):
        for idx, item in enumerate(raw):
            if isinstance(item, dict):
                pages.append(_page_from_dict(item, idx))
    elif isinstance(raw, dict):
        if "blocks" in raw or "lines" in raw or "markdown" in raw:
            pages.append(_page_from_dict(raw, 0))
        elif isinstance(raw.get("pages"), list):
            for idx, item in enumerate(raw["pages"]):
                if isinstance(item, dict):
                    pages.append(_page_from_dict(item, idx))
    return pages


def _default_indra_runner(
    source: Path,
    *,
    threads: int | None = None,
    model_dir: Path | str | None = None,
    pages: tuple[int, int] | None = None,
) -> list[OcrPage]:
    try:
        import indra_ocr
    except ImportError as exc:
        raise IndraUnavailableError(
            "Пакет indra-ocr не установлен. Установите: pip install indra-ocr "
            "(работает на CPU через ONNX Runtime, без llama-server и Docker)."
        ) from exc

    portable_dir = find_portable_model_dir(model_dir)
    prev_env_dir = os.environ.get("INDRA_OCR_MODEL_DIR")
    prev_offline = os.environ.get("HF_HUB_OFFLINE")
    if portable_dir is not None:
        os.environ["INDRA_OCR_MODEL_DIR"] = str(portable_dir)
        os.environ["HF_HUB_OFFLINE"] = "1"
        log.info("Indra OCR: используются локальные модели из %s", portable_dir)

    try:
        load_kwargs: dict[str, Any] = {}
        try:
            params = inspect.signature(indra_ocr.load).parameters
            if "threads" in params:
                load_kwargs["threads"] = _effective_threads(threads)
            if "furniture" in params:
                load_kwargs["furniture"] = True
            if "dpi" in params:
                load_kwargs["dpi"] = DEFAULT_OCR_DPI
            if "path" in params and portable_dir is not None:
                load_kwargs["path"] = str(portable_dir)
            elif "model_dir" in params and portable_dir is not None:
                load_kwargs["model_dir"] = str(portable_dir)
        except (TypeError, ValueError):
            load_kwargs["threads"] = _effective_threads(threads)

        converter = indra_ocr.load(**load_kwargs)
        src_path = Path(source)
        ext = src_path.suffix.lower()
        result_pages: list[OcrPage] = []

        if ext in IMAGE_EXTENSIONS:
            frames = _load_image_frames_gray(src_path)
            if not frames:
                raise IndraUnavailableError(f"Не удалось прочитать изображение: {src_path}")
            ocr_method = getattr(converter, "ocr", None)
            if callable(ocr_method):
                for idx, (gray_arr, size_wh) in enumerate(frames):
                    page_num = idx + 1
                    if pages is not None:
                        p0, p1 = pages
                        if page_num < p0:
                            continue
                        if page_num > p1:
                            break
                    page_obj = ocr_method(gray_arr)
                    result_pages.append(_page_from_obj(page_obj, idx, fallback_size=size_wh))
                return result_pages

            with tempfile.TemporaryDirectory(prefix="colibri_img_") as tmp_dir:
                tmp_pdf = Path(tmp_dir) / "input.pdf"
                sizes = _save_image_frames_as_pdf(src_path, tmp_pdf, dpi=DEFAULT_OCR_DPI)
                for idx, page_obj in converter.convert(str(tmp_pdf)):
                    page_num = int(idx) + 1
                    if pages is not None:
                        p0, p1 = pages
                        if page_num < p0:
                            continue
                        if page_num > p1:
                            break
                    fb = sizes[int(idx)] if int(idx) < len(sizes) else (0.0, 0.0)
                    result_pages.append(_page_from_obj(page_obj, int(idx), fallback_size=fb))
            return result_pages

        try:
            for idx, page_obj in converter.convert(str(src_path)):
                page_num = int(idx) + 1
                if pages is not None:
                    p0, p1 = pages
                    if page_num < p0:
                        continue
                    if page_num > p1:
                        break
                page_dpi = int(getattr(page_obj, "dpi", 0) or DEFAULT_OCR_DPI)
                fb_size = get_source_page_size(src_path, int(idx), dpi=page_dpi)
                result_pages.append(_page_from_obj(page_obj, int(idx), fallback_size=fb_size))
            return result_pages
        except Exception as pdf_exc:
            ocr_method = getattr(converter, "ocr", None)
            if (
                ext == ".pdf"
                and callable(ocr_method)
                and "not a pdf" in str(pdf_exc).lower()
            ):
                log.warning(
                    "Indra convert() не открыл PDF (%s), пробуем рендер через PyMuPDF.", pdf_exc
                )
                import numpy as np

                total = count_source_pages(src_path)
                result_pages = []
                for idx in range(total):
                    page_num = idx + 1
                    if pages is not None:
                        p0, p1 = pages
                        if page_num < p0:
                            continue
                        if page_num > p1:
                            break
                    rgb = render_page_image(src_path, idx, dpi=DEFAULT_OCR_DPI)
                    size_wh = (float(rgb.width), float(rgb.height))
                    gray_arr = np.ascontiguousarray(
                        np.asarray(rgb.convert("L"), dtype=np.uint8)
                    )
                    page_obj = ocr_method(gray_arr)
                    result_pages.append(_page_from_obj(page_obj, idx, fallback_size=size_wh))
                return result_pages
            raise
    except IndraUnavailableError:
        raise
    except Exception as exc:
        hint = (
            f" Локальная папка моделей: {portable_dir}."
            if portable_dir is not None
            else " Для работы офлайн положите ONNX-веса в папку models\\indra рядом с exe."
        )
        raise IndraUnavailableError(f"Ошибка запуска Indra OCR: {exc}.{hint}") from exc
    finally:
        if portable_dir is not None:
            if prev_env_dir is None:
                os.environ.pop("INDRA_OCR_MODEL_DIR", None)
            else:
                os.environ["INDRA_OCR_MODEL_DIR"] = prev_env_dir
            if prev_offline is None:
                os.environ.pop("HF_HUB_OFFLINE", None)
            else:
                os.environ["HF_HUB_OFFLINE"] = prev_offline


def run_indra_ocr(
    source: Path,
    *,
    pages: tuple[int, int] | None = None,
    threads: int | None = None,
    model_dir: Path | str | None = None,
    sort_mode: str = "auto",
    include_pictures: bool = True,
    runner: Callable[..., list[OcrPage]] | None = None,
) -> list[OcrPage]:
    src = Path(source)
    ext = src.suffix.lower()
    if ext != ".pdf" and ext not in IMAGE_EXTENSIONS:
        raise ValueError(f"Формат {ext or '(без расширения)'} не поддерживается для OCR Indra.")

    ocr_fn = runner if runner is not None else _default_indra_runner
    raw_pages = ocr_fn(src, threads=threads, model_dir=model_dir, pages=pages)
    chosen_sort = (sort_mode or "auto").strip().lower()
    if chosen_sort != "indra":
        expand_table_bboxes_to_grid(src, raw_pages)
    remove_pictures_overlapping_tables(raw_pages)
    if include_pictures:
        detect_extra_pictures(src, raw_pages)
        remove_pictures_overlapping_tables(raw_pages)
        populate_picture_crops(src, raw_pages)

    if chosen_sort == "indra":
        return raw_pages

    return [
        OcrPage(
            index=page.index,
            width=page.width,
            height=page.height,
            blocks=sort_blocks_by_bbox(
                merge_adjacent_text_blocks(page.blocks, page.width, page.height),
                page.width,
                page.height,
                mode=chosen_sort,
            ),
            markdown=page.markdown,
        )
        for page in raw_pages
    ]


def ocr_to_export(
    source: Path,
    *,
    title: str | None = None,
    pages: tuple[int, int] | None = None,
    threads: int | None = None,
    model_dir: Path | str | None = None,
    sort_mode: str = "auto",
    runner: Callable[..., list[OcrPage]] | None = None,
) -> tuple[str, ImageMap, int, list[str]]:
    """Возвращает ``(html_text, images_map, num_pages, warnings)`` для экспорта."""
    src = Path(source)
    ocr_pages = run_indra_ocr(
        src,
        pages=pages,
        threads=threads,
        model_dir=model_dir,
        sort_mode=sort_mode,
        include_pictures=True,
        runner=runner,
    )
    ocr_fn = runner if runner is not None else _default_indra_runner
    ocr_pages = [
        apply_manual_regions(
            src,
            page,
            page.blocks,
            threads=threads,
            model_dir=model_dir,
            runner=runner,
        )
        if any(b.modified for b in page.blocks)
        else page
        for page in ocr_pages
    ]
    for page in ocr_pages:
        tbl_blocks = [
            b
            for b in page.blocks
            if canonical_block_type(b.label) == "Table"
            and _table_might_have_merged_header(b.content or "")
        ]
        if not tbl_blocks:
            continue
        try:
            page_img = render_page_image(src, page.index, dpi=DEFAULT_OCR_DPI)
        except Exception as exc:
            log.debug("Рендер стр. %d для проверки шапки таблиц пропущен: %s", page.index, exc)
            continue
        for ti, blk in enumerate(tbl_blocks):
            tbl_png = crop_block_png(page_img, blk.bbox, page.width, page.height)
            blk.content = _repair_merged_header_row(
                blk.content,
                tbl_png,
                ocr_fn=ocr_fn,
                threads=threads,
                model_dir=model_dir,
                tag=f"p{page.index}_t{ti}",
            )
    html_text, images_map = build_export_bundle(
        ocr_pages,
        title=title or src.stem,
        sort_mode=sort_mode,
        layout_rows=True,
    )
    portable_dir = find_portable_model_dir(model_dir)
    src_note = f"локальные модели: {portable_dir.name}" if portable_dir else "ONNX CPU"
    pic_note = f", картинок: {len(images_map)}" if images_map else ""
    warnings = [
        f"Выполнен локальный OCR Indra ({src_note}, порядок блоков: {sort_mode}{pic_note}). "
        "Проверьте критичные цифры и даты вручную."
    ]
    return html_text, images_map, len(ocr_pages), warnings


def ocr_to_html(
    source: Path,
    *,
    title: str | None = None,
    pages: tuple[int, int] | None = None,
    threads: int | None = None,
    model_dir: Path | str | None = None,
    sort_mode: str = "auto",
    runner: Callable[..., list[OcrPage]] | None = None,
) -> tuple[str, int, list[str]]:
    html_text, _images, num_pages, warnings = ocr_to_export(
        source,
        title=title,
        pages=pages,
        threads=threads,
        model_dir=model_dir,
        sort_mode=sort_mode,
        runner=runner,
    )
    return html_text, num_pages, warnings


def indra_json_to_docx(
    json_path: Path,
    dst_docx: Path,
    *,
    sort_mode: str = "auto",
) -> Path:
    src = Path(json_path)
    pages = load_indra_json(src)
    html_text, images_map = build_export_bundle(pages, title=src.stem, sort_mode=sort_mode)
    dst = Path(dst_docx)
    html_to_docx(html_text, dst, images_map=images_map)
    return dst


def indra_json_to_xlsx(
    json_path: Path,
    dst_xlsx: Path,
    *,
    sort_mode: str = "auto",
    sheet_title: str | None = None,
) -> Path:
    from . import html_writer

    src = Path(json_path)
    pages = load_indra_json(src)
    html_text, images_map = build_export_bundle(pages, title=src.stem, sort_mode=sort_mode)
    dst = Path(dst_xlsx)
    with tempfile.TemporaryDirectory(prefix="colibri_indra_") as tmp:
        tmp_html = Path(tmp) / "indra.html"
        tmp_html.write_text(html_text, encoding="utf-8")
        html_writer.html_to_xlsx(
            tmp_html,
            dst,
            sheet_title=sheet_title or src.stem or "Документ",
            images_map=images_map,
        )
    return dst


# ---------------------------------------------------------------------------
# Координатная вёрстка: текстовые блоки Word (Text Boxes) и сетка Excel
# ---------------------------------------------------------------------------

_EMU_PER_PT = 12700
_TWIPS_PER_PT = 20
_VML_NS = "urn:schemas-microsoft-com:vml"
_OFFICE_NS = "urn:schemas-microsoft-com:office:office"
_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _estimate_box_font_pt(lines: list[str], box_h_pt: float) -> float:
    n_lines = max(1, len(lines))
    per_line = box_h_pt / n_lines
    est = per_line * 0.72
    return round(max(7.0, min(14.0, est)), 1)


def _block_plain_lines(block: OcrBlock) -> list[str]:
    raw = (block.content or "").strip()
    if not raw:
        return []
    cleaned = re.sub(r"<br\s*/?>", "\n", raw, flags=re.I)
    cleaned = re.sub(r"</?(p|div|li|h[1-6])\b[^>]*>", "\n", cleaned, flags=re.I)
    cleaned = re.sub(r"<[^>]+>", "", cleaned)
    cleaned = html.unescape(cleaned)
    return [ln.strip() for ln in cleaned.splitlines() if ln.strip()]


def _append_positioned_textbox(
    anchor_para: Any,
    *,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
    lines: list[str],
    align: str = "left",
    bold: bool = False,
    font_pt: float = 9.5,
    z_index: int = 251658240,
) -> None:
    """Вставляет настоящий редактируемый текстовый блок Word (Text Box) по координатам."""
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import qn

    style = (
        f"position:absolute;"
        f"margin-left:{x_pt:.1f}pt;"
        f"margin-top:{y_pt:.1f}pt;"
        f"width:{max(18.0, w_pt):.1f}pt;"
        f"height:{max(12.0, h_pt):.1f}pt;"
        f"z-index:{z_index};"
        f"mso-position-horizontal-relative:page;"
        f"mso-position-vertical-relative:page;"
        f"mso-wrap-style:square"
    )
    rect_xml = (
        f'<w:r xmlns:w="{_W_NS}" xmlns:v="{_VML_NS}" xmlns:o="{_OFFICE_NS}">'
        f'<w:pict>'
        f'<v:rect style="{style}" stroked="f" filled="f">'
        f'<v:textbox inset="0,0,0,0" style="mso-fit-shape-to-text:t">'
        f'<w:txbxContent/>'
        f'</v:textbox>'
        f'</v:rect>'
        f'</w:pict>'
        f'</w:r>'
    )
    r_el = parse_xml(rect_xml)
    txbx = r_el.find(f".//{{{_W_NS}}}txbxContent")
    if txbx is None:
        return

    sz_half_pt = str(int(round(font_pt * 2)))
    for ln in lines:
        p_el = OxmlElement("w:p")
        p_pr = OxmlElement("w:pPr")
        spacing = OxmlElement("w:spacing")
        spacing.set(qn("w:before"), "0")
        spacing.set(qn("w:after"), "0")
        spacing.set(qn("w:line"), "240")
        spacing.set(qn("w:lineRule"), "auto")
        p_pr.append(spacing)
        if align in ("center", "right"):
            jc = OxmlElement("w:jc")
            jc.set(qn("w:val"), align)
            p_pr.append(jc)
        p_el.append(p_pr)

        run_el = OxmlElement("w:r")
        r_pr = OxmlElement("w:rPr")
        r_fonts = OxmlElement("w:rFonts")
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            r_fonts.set(qn(attr), "Calibri")
        r_pr.append(r_fonts)
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), sz_half_pt)
        r_pr.append(sz)
        sz_cs = OxmlElement("w:szCs")
        sz_cs.set(qn("w:val"), sz_half_pt)
        r_pr.append(sz_cs)
        if bold:
            r_pr.append(OxmlElement("w:b"))
        run_el.append(r_pr)

        t_el = OxmlElement("w:t")
        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t_el.text = ln
        run_el.append(t_el)
        p_el.append(run_el)
        txbx.append(p_el)

    anchor_para._p.append(r_el)


def _append_floating_picture(
    doc: Any,
    anchor_para: Any,
    img_bytes: bytes,
    *,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
    doc_pr_id: int,
    behind_doc: bool = True,
) -> None:
    """Вставляет плавающее изображение по точным координатам страницы (``wp:anchor``)."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt

    inline = doc.part.new_pic_inline(
        io.BytesIO(img_bytes),
        width=Pt(max(12.0, w_pt)),
        height=Pt(max(12.0, h_pt)),
    )

    anchor = OxmlElement("wp:anchor")
    anchor.set("distT", "0")
    anchor.set("distB", "0")
    anchor.set("distL", "0")
    anchor.set("distR", "0")
    anchor.set("simplePos", "0")
    anchor.set("relativeHeight", str(251650000 + doc_pr_id))
    anchor.set("behindDoc", "1" if behind_doc else "0")
    anchor.set("locked", "0")
    anchor.set("layoutInCell", "1")
    anchor.set("allowOverlap", "1")

    simple_pos = OxmlElement("wp:simplePos")
    simple_pos.set("x", "0")
    simple_pos.set("y", "0")
    anchor.append(simple_pos)

    pos_h = OxmlElement("wp:positionH")
    pos_h.set("relativeFrom", "page")
    off_h = OxmlElement("wp:posOffset")
    off_h.text = str(int(round(x_pt * _EMU_PER_PT)))
    pos_h.append(off_h)
    anchor.append(pos_h)

    pos_v = OxmlElement("wp:positionV")
    pos_v.set("relativeFrom", "page")
    off_v = OxmlElement("wp:posOffset")
    off_v.text = str(int(round(y_pt * _EMU_PER_PT)))
    pos_v.append(off_v)
    anchor.append(pos_v)

    extent = inline.find(qn("wp:extent"))
    if extent is not None:
        anchor.append(extent)

    eff_ext = OxmlElement("wp:effectExtent")
    for attr in ("l", "t", "r", "b"):
        eff_ext.set(attr, "0")
    anchor.append(eff_ext)

    anchor.append(OxmlElement("wp:wrapNone"))

    doc_pr = inline.find(qn("wp:docPr"))
    if doc_pr is not None:
        doc_pr.set("id", str(doc_pr_id))
        doc_pr.set("name", f"Image {doc_pr_id}")
        anchor.append(doc_pr)

    c_nv = inline.find(qn("wp:cNvGraphicFramePr"))
    if c_nv is not None:
        anchor.append(c_nv)

    graphic = inline.find(qn("a:graphic"))
    if graphic is not None:
        anchor.append(graphic)

    r_el = OxmlElement("w:r")
    drawing = OxmlElement("w:drawing")
    drawing.append(anchor)
    r_el.append(drawing)
    anchor_para._p.append(r_el)


def _compute_proportional_col_widths(
    placements: list[tuple[int, int, int, int, dict[str, Any]]],
    max_cols: int,
    w_tw: int,
) -> list[int]:
    """Подбирает ширину колонок пропорционально объёму текста, а не поровну."""
    import math

    if max_cols <= 1:
        return [w_tw]

    scores = [1.0] * max_cols
    for _r_idx, c_idx, _rs, cs, cell_data in placements:
        if cs != 1:
            continue
        txt = "".join(r[0] for r in cell_data["runs"]).strip()
        if not txt:
            continue
        n_chars = len(txt)
        longest_word = max((len(w) for w in txt.split()), default=1)
        w_score = max(math.sqrt(max(1.0, float(n_chars))) * 1.4, min(14.0, longest_word * 0.85))
        if w_score > scores[c_idx]:
            scores[c_idx] = w_score

    min_col = max(180, min(w_tw // max_cols, int(w_tw * 0.045)))
    total_score = sum(scores) or float(max_cols)
    widths = [max(min_col, int(round(w_tw * s / total_score))) for s in scores]

    # Масштабируем так, чтобы сумма ширин точно равнялась w_tw
    diff = w_tw - sum(widths)
    if diff != 0:
        order = sorted(range(max_cols), key=lambda i: widths[i], reverse=True)
        for i in order:
            if diff == 0:
                break
            if diff < 0:
                take = min(-diff, max(0, widths[i] - min_col))
                widths[i] -= take
                diff += take
            else:
                widths[i] += diff
                diff = 0
    return widths


def _estimate_table_height_pt(
    placements: list[tuple[int, int, int, int, dict[str, Any]]],
    n_rows: int,
    col_widths_pt: list[float],
    font_pt: float,
) -> float:
    """Оценивает высоту таблицы Word в пунктах при заданных ширинах колонок и кегле."""
    row_lines = [1] * n_rows
    char_w = max(2.6, font_pt * 0.48)
    for r_idx, c_idx, rs, _cs, cell_data in placements:
        if rs != 1:
            continue
        col_w = max(12.0, col_widths_pt[c_idx] - 4.5)
        chars_per_line = max(3, int(col_w / char_w))
        txt = "".join(r[0] for r in cell_data["runs"]).strip()
        if not txt:
            continue
        lines = 0
        for part in txt.splitlines():
            p = part.strip()
            lines += max(1, (len(p) + chars_per_line - 1) // chars_per_line) if p else 1
        row_lines[r_idx] = max(row_lines[r_idx], lines)
    line_h = font_pt * 1.18
    return sum(max(11.0, n * line_h + 2.5) for n in row_lines)


def _add_positioned_docx_table(
    doc: Any,
    html_fragment: str,
    *,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float = 0.0,
) -> float:
    """Добавляет реальную таблицу Word, закреплённую по координатам страницы.

    Возвращает оценочную фактическую высоту таблицы в пунктах.
    """
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt

    parser = _DocxHtmlParser()
    parser.feed(html_fragment)
    parser.close()
    parser._flush_para()

    tbl_payload = next((pl for k, pl in parser.blocks if k == "table"), None)
    if tbl_payload is None:
        return h_pt
    rows_data: list[list[dict[str, Any]]] = tbl_payload["rows"]
    n_rows = len(rows_data)
    if not n_rows:
        return h_pt

    occupied: dict[tuple[int, int], tuple[int, int]] = {}
    placements: list[tuple[int, int, int, int, dict[str, Any]]] = []
    max_cols = 1
    for r_idx, row in enumerate(rows_data):
        c_idx = 0
        for cell_data in row:
            while (r_idx, c_idx) in occupied:
                c_idx += 1
            cs = max(1, cell_data["colspan"])
            rs = max(1, min(cell_data["rowspan"], n_rows - r_idx))
            max_cols = max(max_cols, c_idx + cs)
            for rr in range(r_idx, r_idx + rs):
                for cc in range(c_idx, c_idx + cs):
                    occupied[(rr, cc)] = (r_idx, c_idx)
            placements.append((r_idx, c_idx, rs, cs, cell_data))
            c_idx += cs

    tbl = doc.add_table(rows=n_rows, cols=max_cols)
    try:
        tbl.style = "Table Grid"
    except KeyError:
        pass
    tbl.autofit = False

    w_tw = max(400, int(round(w_pt * _TWIPS_PER_PT)))
    x_tw = max(0, int(round(x_pt * _TWIPS_PER_PT)))
    y_tw = max(0, int(round(y_pt * _TWIPS_PER_PT)))
    col_widths_tw = _compute_proportional_col_widths(placements, max_cols, w_tw)
    col_widths_pt = [cw / float(_TWIPS_PER_PT) for cw in col_widths_tw]

    tbl_pr = tbl._tbl.tblPr
    # Строгий порядок элементов ECMA-376 CT_TblPrBase:
    # tblStyle -> tblpPr -> tblOverlap -> tblW -> tblLayout -> tblCellMar -> tblLook
    for tag in ("w:tblpPr", "w:tblOverlap", "w:tblLayout", "w:tblCellMar"):
        existing = tbl_pr.find(qn(tag))
        if existing is not None:
            tbl_pr.remove(existing)

    tbl_style_el = tbl_pr.find(qn("w:tblStyle"))
    insert_at = list(tbl_pr).index(tbl_style_el) + 1 if tbl_style_el is not None else 0

    tblp = OxmlElement("w:tblpPr")
    tblp.set(qn("w:leftFromText"), "0")
    tblp.set(qn("w:rightFromText"), "0")
    tblp.set(qn("w:topFromText"), "0")
    tblp.set(qn("w:bottomFromText"), "0")
    tblp.set(qn("w:vertAnchor"), "page")
    tblp.set(qn("w:horzAnchor"), "page")
    tblp.set(qn("w:tblpX"), str(x_tw))
    tblp.set(qn("w:tblpY"), str(y_tw))
    tbl_pr.insert(insert_at, tblp)

    # Разрешаем наложение, чтобы Word не выталкивал плавающую таблицу вверх страницы
    # при касании с соседним текстовым блоком.
    tbl_overlap = OxmlElement("w:tblOverlap")
    tbl_overlap.set(qn("w:val"), "overlap")
    tbl_pr.insert(insert_at + 1, tbl_overlap)

    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.insert(insert_at + 2, tbl_w)
    tbl_w.set(qn("w:w"), str(w_tw))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_layout = OxmlElement("w:tblLayout")
    tbl_layout.set(qn("w:type"), "fixed")
    tbl_w_idx = list(tbl_pr).index(tbl_w)
    tbl_pr.insert(tbl_w_idx + 1, tbl_layout)

    # Компактные поля ячеек, чтобы таблица не разъезжалась по высоте вниз страницы
    tbl_mar = OxmlElement("w:tblCellMar")
    for side, val in (("top", "18"), ("left", "40"), ("bottom", "18"), ("right", "40")):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), val)
        node.set(qn("w:type"), "dxa")
        tbl_mar.append(node)
    tbl_pr.insert(tbl_w_idx + 2, tbl_mar)

    tbl_grid = tbl._tbl.find(qn("w:tblGrid"))
    if tbl_grid is not None:
        for grid_col, cw_tw in zip(list(tbl_grid), col_widths_tw, strict=False):
            grid_col.set(qn("w:w"), str(cw_tw))

    # Подбираем читаемый кегль так, чтобы таблица поместилась в исходную высоту h_pt
    max_font = 8.5 if max_cols >= 5 else 9.0
    min_font = 6.0 if max_cols >= 5 else 6.5
    font_size = max_font
    est_h = _estimate_table_height_pt(placements, n_rows, col_widths_pt, font_size)
    if h_pt > 20.0:
        while font_size > min_font and est_h > h_pt * 1.03:
            font_size = round(font_size - 0.5, 1)
            est_h = _estimate_table_height_pt(placements, n_rows, col_widths_pt, font_size)

    for r_idx, c_idx, rs, cs, cell_data in placements:
        top_left = tbl.cell(r_idx, c_idx)
        cell = top_left.merge(tbl.cell(r_idx + rs - 1, c_idx + cs - 1)) if (
            rs > 1 or cs > 1
        ) else top_left
        tc_pr = cell._tc.get_or_add_tcPr()
        tc_w = tc_pr.find(qn("w:tcW"))
        if tc_w is None:
            tc_w = OxmlElement("w:tcW")
            tc_pr.append(tc_w)
        span_tw = sum(col_widths_tw[c_idx : c_idx + cs])
        tc_w.set(qn("w:w"), str(span_tw))
        tc_w.set(qn("w:type"), "dxa")

        para = cell.paragraphs[0]
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)
        para.paragraph_format.line_spacing = 1.0
        for text_val, is_bold, is_italic, is_under in cell_data["runs"]:
            r = para.add_run(text_val)
            r.font.size = Pt(font_size)
            if is_bold:
                r.bold = True
            if is_italic:
                r.italic = True
            if is_under:
                r.underline = True
            _set_run_font(r, "Calibri")
    return est_h


def pages_to_docx_positioned(
    pages: Iterable[OcrPage],
    dst_docx: Path,
) -> None:
    """Создаёт ``.docx`` с точным размещением блоков по координатам страницы.

    - ``Text`` -> редактируемые текстовые блоки Word (Text Boxes / Надписи).
    - ``Table`` -> реальные таблицы Word, закреплённые по ``(x, y)`` страницы.
    - ``Picture`` -> плавающие изображения (логотипы/печати) позади текста.
    """
    from docx import Document
    from docx.shared import Pt

    page_list = list(pages)
    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    if not page_list:
        dst_docx = Path(dst_docx)
        dst_docx.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(dst_docx))
        return

    first = page_list[0]
    is_land = first.width > first.height > 0
    doc_w_pt = 841.9 if is_land else 595.3
    doc_h_pt = 595.3 if is_land else 841.9

    sec = doc.sections[0]
    sec.page_width = Pt(doc_w_pt)
    sec.page_height = Pt(doc_h_pt)
    sec.left_margin = Pt(10)
    sec.right_margin = Pt(10)
    sec.top_margin = Pt(10)
    sec.bottom_margin = Pt(10)

    img_counter = 1
    for p_idx, page in enumerate(page_list):
        if p_idx > 0:
            doc.add_page_break()

        anchor_para = doc.add_paragraph()
        anchor_para.paragraph_format.space_before = Pt(0)
        anchor_para.paragraph_format.space_after = Pt(0)

        pw = page.width if page.width > 0 else max((b.bbox[2] for b in page.blocks), default=1000.0)
        ph = page.height if page.height > 0 else max(
            (b.bbox[3] for b in page.blocks), default=1414.0
        )
        sx = doc_w_pt / max(1.0, pw)
        sy = doc_h_pt / max(1.0, ph)

        # Сначала рисуем плавающие картинки позади текста, потом текст и таблицы
        for blk in page.blocks:
            btype = canonical_block_type(blk.label)
            if btype != "Picture" or not blk.image_bytes:
                continue
            x_pt = max(0.0, blk.bbox[0] * sx)
            y_pt = max(0.0, blk.bbox[1] * sy)
            w_pt = max(16.0, (blk.bbox[2] - blk.bbox[0]) * sx)
            h_pt = max(16.0, (blk.bbox[3] - blk.bbox[1]) * sy)
            _append_floating_picture(
                doc,
                anchor_para,
                blk.image_bytes,
                x_pt=x_pt,
                y_pt=y_pt,
                w_pt=w_pt,
                h_pt=h_pt,
                doc_pr_id=img_counter,
                behind_doc=True,
            )
            img_counter += 1

        # Сначала размещаем таблицы и фиксируем их реальные границы, чтобы текст
        # никогда не наезжал поверх таблицы, а блоки под ней не перекрывались.
        placed_tables: list[tuple[float, float, float, float, float]] = []
        for blk in page.blocks:
            if canonical_block_type(blk.label) != "Table":
                continue
            tbl_html = block_content_to_html(blk.content)
            if "<table" not in tbl_html.lower():
                continue
            x_pt = max(0.0, min(doc_w_pt - 24.0, blk.bbox[0] * sx))
            y_pt = max(0.0, min(doc_h_pt - 18.0, blk.bbox[1] * sy))
            w_pt = max(24.0, min(doc_w_pt - x_pt, (blk.bbox[2] - blk.bbox[0]) * sx))
            h_pt = max(12.0, min(doc_h_pt - y_pt, (blk.bbox[3] - blk.bbox[1]) * sy))
            est_h = _add_positioned_docx_table(
                doc, tbl_html, x_pt=x_pt, y_pt=y_pt, w_pt=w_pt, h_pt=h_pt
            )
            sep = doc.add_paragraph()
            sep.paragraph_format.space_before = Pt(0)
            sep.paragraph_format.space_after = Pt(0)
            sep.paragraph_format.line_spacing = Pt(1)
            actual_y1 = min(doc_h_pt - 8.0, max(y_pt + h_pt, y_pt + est_h))
            placed_tables.append((x_pt, y_pt, x_pt + w_pt, y_pt + h_pt, actual_y1))

        # Накопленный сдвиг вниз для блоков ниже таблицы, если она стала чуть выше оригинала
        y_shift = 0.0
        for z_off, blk in enumerate(page.blocks):
            btype = canonical_block_type(blk.label)
            if btype == "Picture":
                continue
            if btype == "Table" and "<table" in block_content_to_html(blk.content).lower():
                continue
            x_pt = max(0.0, min(doc_w_pt - 24.0, blk.bbox[0] * sx))
            y_pt = max(0.0, min(doc_h_pt - 18.0, blk.bbox[1] * sy))
            w_pt = max(24.0, min(doc_w_pt - x_pt, (blk.bbox[2] - blk.bbox[0]) * sx))
            h_pt = max(12.0, min(doc_h_pt - y_pt, (blk.bbox[3] - blk.bbox[1]) * sy))
            blk_box = (x_pt, y_pt, x_pt + w_pt, y_pt + h_pt)
            blk_area = max(1.0, w_pt * h_pt)

            # Отбрасываем случайный текстовый блок, целиком оказавшийся внутри таблицы
            inside_tbl = False
            nudge_y = y_pt
            for tx0, ty0, tx1, pdf_ty1, act_ty1 in placed_tables:
                if x_pt + w_pt <= tx0 + 2.0 or x_pt >= tx1 - 2.0:
                    continue
                inter = _rect_intersection_area(blk_box, (tx0, ty0, tx1, pdf_ty1))
                if inter >= blk_area * 0.45:
                    inside_tbl = True
                    break
                if y_pt >= pdf_ty1 - 4.0 and act_ty1 > pdf_ty1:
                    needed = act_ty1 - pdf_ty1 + 4.0
                    if needed > y_shift:
                        y_shift = needed
                if ty0 <= y_pt < act_ty1 and y_pt >= pdf_ty1 - 6.0:
                    nudge_y = max(nudge_y, act_ty1 + 4.0)
            if inside_tbl:
                continue
            if y_shift > 0.0 and any(y_pt >= t[3] - 4.0 for t in placed_tables):
                nudge_y = max(nudge_y, y_pt + y_shift)
            y_pt = min(doc_h_pt - 14.0, nudge_y)

            lines = _block_plain_lines(blk)
            if not lines:
                continue
            font_pt = _estimate_box_font_pt(lines, h_pt)
            cx_pt = x_pt + w_pt * 0.5
            is_centered = (
                len(lines) <= 2
                and abs(cx_pt - doc_w_pt * 0.5) < doc_w_pt * 0.08
                and w_pt < doc_w_pt * 0.85
            )
            _append_positioned_textbox(
                anchor_para,
                x_pt=x_pt,
                y_pt=y_pt,
                w_pt=w_pt,
                h_pt=h_pt,
                lines=lines,
                align="center" if is_centered else "left",
                bold=(is_centered and len(lines) == 1 and len(lines[0]) <= 48),
                font_pt=font_pt,
                z_index=251658240 + z_off,
            )

    dst_docx = Path(dst_docx)
    dst_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(dst_docx))


def pages_to_xlsx_positioned(
    pages: Iterable[OcrPage],
    dst_xlsx: Path,
    *,
    sheet_title: str = "Документ",
) -> None:
    """Сохраняет страницы в ``.xlsx`` с координатной сеткой (колонки по X, строки по Y)."""
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    safe_title = re.sub(r"[\\/*?:\[\]]", " ", sheet_title or "Документ").strip()[:31]
    ws.title = safe_title or "Документ"

    thin = Side(style="thin", color="8A9BA8")
    grid_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", start_color="EEF3F6", end_color="EEF3F6")

    n_grid_cols = 12
    for c_idx in range(1, n_grid_cols + 1):
        ws.column_dimensions[get_column_letter(c_idx)].width = 11.5

    row_cursor = 1
    for p_idx, page in enumerate(pages):
        if p_idx > 0:
            row_cursor += 2
        if not page.blocks:
            continue
        pw = page.width if page.width > 0 else max((b.bbox[2] for b in page.blocks), default=1000.0)
        ph = page.height if page.height > 0 else max(
            (b.bbox[3] for b in page.blocks), default=1414.0
        )

        # Группируем блоки по полосам Y, чтобы шапки слева/справа попали на одну строку
        bands = _group_into_row_bands(page.blocks)
        for band in bands:
            table_blocks = [b for b in band if canonical_block_type(b.label) == "Table"]
            other_blocks = [b for b in band if canonical_block_type(b.label) != "Table"]

            max_band_h_pt = 18.0
            for blk in other_blocks:
                c0 = max(1, min(n_grid_cols, int(blk.bbox[0] * n_grid_cols / max(1.0, pw)) + 1))
                c1 = max(c0, min(n_grid_cols, int(blk.bbox[2] * n_grid_cols / max(1.0, pw)) + 1))
                btype = canonical_block_type(blk.label)
                if btype == "Picture" and blk.image_bytes:
                    xl_img = XLImage(io.BytesIO(blk.image_bytes))
                    col_w_px = (c1 - c0 + 1) * 80.0
                    scale = min(1.0, col_w_px / max(1.0, float(xl_img.width or 100)))
                    xl_img.width = max(24, int(round((xl_img.width or 100) * scale)))
                    xl_img.height = max(18, int(round((xl_img.height or 60) * scale)))
                    if xl_img.height > 260:
                        s2 = 260.0 / xl_img.height
                        xl_img.width = max(24, int(round(xl_img.width * s2)))
                        xl_img.height = 260
                    ws.add_image(xl_img, f"{get_column_letter(c0)}{row_cursor}")
                    max_band_h_pt = max(max_band_h_pt, xl_img.height * 72.0 / 96.0 + 6.0)
                else:
                    lines = _block_plain_lines(blk)
                    if not lines:
                        continue
                    cell_text = "\n".join(lines)
                    cell = ws.cell(row=row_cursor, column=c0, value=cell_text)
                    cell.font = Font(name="Calibri", size=10)
                    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                    if c1 > c0:
                        ws.merge_cells(
                            start_row=row_cursor,
                            start_column=c0,
                            end_row=row_cursor,
                            end_column=c1,
                        )
                    est_h = max(18.0, len(lines) * 14.0 + 6.0)
                    box_h_est = (blk.bbox[3] - blk.bbox[1]) * 700.0 / max(1.0, ph)
                    est_h = min(400.0, max(est_h, box_h_est))
                    max_band_h_pt = max(max_band_h_pt, est_h)

            if other_blocks:
                ws.row_dimensions[row_cursor].height = round(min(409.0, max_band_h_pt), 1)
                row_cursor += 1

            for t_blk in table_blocks:
                t_html = block_content_to_html(t_blk.content)
                dp = _DocxHtmlParser()
                dp.feed(t_html)
                dp.close()
                dp._flush_para()
                tbl_pl = next((pl for k, pl in dp.blocks if k == "table"), None)
                if tbl_pl is None:
                    continue
                occupied: set[tuple[int, int]] = set()
                for r_off, row in enumerate(tbl_pl["rows"]):
                    xl_r = row_cursor + r_off
                    xl_c = 1
                    row_lines = 1
                    for cell_data in row:
                        while (xl_r, xl_c) in occupied:
                            xl_c += 1
                        cs = max(1, cell_data["colspan"])
                        rs = max(1, cell_data["rowspan"])
                        for rr in range(xl_r, xl_r + rs):
                            for cc in range(xl_c, xl_c + cs):
                                occupied.add((rr, cc))
                        raw_t = "".join(r[0] for r in cell_data["runs"]).strip()
                        c_obj = ws.cell(row=xl_r, column=xl_c, value=raw_t)
                        if raw_t and raw_t[0] in ("=", "+", "-", "@"):
                            c_obj.data_type = "s"
                            c_obj.number_format = "@"
                        is_hdr = r_off == 0 and any(r[1] for r in cell_data["runs"])
                        c_obj.font = Font(name="Calibri", size=9.5, bold=is_hdr)
                        c_obj.alignment = Alignment(
                            horizontal="left", vertical="top", wrap_text=True
                        )
                        if is_hdr:
                            c_obj.fill = header_fill
                        for rr in range(xl_r, xl_r + rs):
                            for cc in range(xl_c, xl_c + cs):
                                ws.cell(row=rr, column=cc).border = grid_border
                        if cs > 1 or rs > 1:
                            ws.merge_cells(
                                start_row=xl_r,
                                start_column=xl_c,
                                end_row=xl_r + rs - 1,
                                end_column=xl_c + cs - 1,
                            )
                        row_lines = max(row_lines, raw_t.count("\n") + 1)
                        xl_c += cs
                    rh = max(18.0, row_lines * 13.5)
                    ws.row_dimensions[xl_r].height = round(min(220.0, rh), 1)
                row_cursor += len(tbl_pl["rows"]) + 1

    dst_xlsx = Path(dst_xlsx)
    dst_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(dst_xlsx))
