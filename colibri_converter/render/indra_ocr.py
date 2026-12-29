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
OCR_SORT_MODES: tuple[str, ...] = ("auto", "row", "xycut", "indra")
BLOCK_TYPES: tuple[str, ...] = ("Text", "Table", "Picture")
DEFAULT_MODEL_REPO = "datalab-to/indra-ocr"
DEFAULT_MODEL_REVISION = "7b8dfd312a0da369f097a2a06972a7c3795c9236"
IMG_TOKEN_PREFIX = "[[COLIBRI_IMG_"
IMG_TOKEN_RE = re.compile(r"\[\[COLIBRI_IMG_(\d+)\]\]")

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
    if any(k in low for k in ("picture", "figure", "image", "photo", "logo", "stamp")):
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


def render_page_image(source: Path, page_index: int = 0, *, dpi: int = 200) -> Any:
    """Рендерит страницу PDF или открывает изображение в формате ``PIL.Image`` RGB."""
    from PIL import Image, ImageOps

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
            return ImageOps.exif_transpose(im.convert("RGB")).copy()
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


def _page_from_obj(page_obj: Any, index: int) -> OcrPage:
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

    width = float(getattr(page_obj, "width", 0.0) or 0.0)
    height = float(getattr(page_obj, "height", 0.0) or 0.0)
    if width <= 0 and blocks:
        width = max(b.bbox[2] for b in blocks)
    if height <= 0 and blocks:
        height = max(b.bbox[3] for b in blocks)

    return OcrPage(
        index=index,
        width=width,
        height=height,
        blocks=blocks,
        markdown=str(getattr(page_obj, "markdown", "") or ""),
    )


def _blocks_to_html_table(blocks: list[OcrBlock]) -> str:
    """Если пользователь пометил область как Table, а Indra вернула строки без <table> —
    собираем аккуратную HTML-таблицу по координатам строк/колонок."""
    non_empty = [b for b in blocks if b.content.strip()]
    if not non_empty:
        return ""
    for b in non_empty:
        if "<table" in b.content.lower():
            return b.content

    bands = _group_into_row_bands(
        [OcrBlock("Text", b.bbox, b.content) for b in non_empty]
    )
    rows_html: list[str] = []
    for band in bands:
        cells = [
            f"<td>{html.escape(b.content.strip(), quote=False)}</td>"
            for b in band
        ]
        rows_html.append(f"<tr>{''.join(cells)}</tr>")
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

            # Новый/изменённый Text или Table -> точечный OCR только по вырезанному фрагменту
            crop_png = crop_block_png(page_img, reg.bbox, page.width, page.height)
            if crop_png is None:
                continue
            crop_path = tmp_dir / f"crop_{pos}.png"
            crop_path.write_bytes(crop_png)
            crop_pages = ocr_fn(
                crop_path,
                threads=threads,
                model_dir=model_dir,
                pages=None,
            )
            crop_blocks = crop_pages[0].blocks if crop_pages else []
            if btype == "Table":
                content = _blocks_to_html_table(crop_blocks)
                if not content and crop_pages and crop_pages[0].markdown.strip():
                    content = crop_pages[0].markdown.strip()
            else:
                sorted_cb = sort_blocks_by_bbox(crop_blocks, mode="row")
                content = "\n".join(b.content.strip() for b in sorted_cb if b.content.strip())
                if not content and crop_pages and crop_pages[0].markdown.strip():
                    content = crop_pages[0].markdown.strip()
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
            if "path" in params and portable_dir is not None:
                load_kwargs["path"] = str(portable_dir)
            elif "model_dir" in params and portable_dir is not None:
                load_kwargs["model_dir"] = str(portable_dir)
        except (TypeError, ValueError):
            load_kwargs["threads"] = _effective_threads(threads)

        converter = indra_ocr.load(**load_kwargs)
        result_pages: list[OcrPage] = []
        for idx, page_obj in converter.convert(str(source)):
            page_num = int(idx) + 1
            if pages is not None:
                p0, p1 = pages
                if page_num < p0:
                    continue
                if page_num > p1:
                    break
            result_pages.append(_page_from_obj(page_obj, int(idx)))
        return result_pages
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
    if include_pictures:
        populate_picture_crops(src, raw_pages)

    chosen_sort = (sort_mode or "auto").strip().lower()
    if chosen_sort == "indra":
        return raw_pages

    return [
        OcrPage(
            index=page.index,
            width=page.width,
            height=page.height,
            blocks=sort_blocks_by_bbox(page.blocks, page.width, page.height, mode=chosen_sort),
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
