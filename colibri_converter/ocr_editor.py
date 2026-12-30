"""Интерактивный предпросмотр страниц и ручная разметка областей OCR (PySide6).

Позволяет проверить автоматическую разметку Indra (Текст / Таблица / Картинка),
передвинуть или изменить размер рамок, удалить лишние области, нарисовать новые
и сменить тип блока. При экспорте в Word (.docx) и Excel (.xlsx) повторно
распознаются только новые или изменённые области.
"""

from __future__ import annotations

import io
import logging
import re
from pathlib import Path

from PySide6.QtCore import QObject, QPointF, QRectF, Qt, QThread, Signal
from PySide6.QtGui import QBrush, QColor, QFont, QKeyEvent, QMouseEvent, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QButtonGroup,
    QComboBox,
    QDialog,
    QFileDialog,
    QGraphicsItem,
    QGraphicsRectItem,
    QGraphicsScene,
    QGraphicsView,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QSizePolicy,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from . import branding as B
from .engine import ConversionError, ocr_pages_to_docx, ocr_pages_to_xlsx
from .render import indra_ocr

log = logging.getLogger("colibri_converter.ocr_editor")

_TYPE_META: dict[str, tuple[str, str, str]] = {
    "Text": ("Текст", "#3B82F6", "#1D4ED8"),
    "Table": ("Таблица", "#10B981", "#047857"),
    "Picture": ("Картинка", "#EC4899", "#BE185D"),
}

_HANDLE_SIZE = 10.0
_MIN_BOX_W = 14.0
_MIN_BOX_H = 10.0
_PREVIEW_DPI = indra_ocr.DEFAULT_OCR_DPI


def _bbox_to_rect(
    bbox: tuple[float, float, float, float],
    page_w: float,
    page_h: float,
    img_w: float,
    img_h: float,
) -> QRectF:
    x0, y0, x1, y1 = bbox
    sx = (img_w / page_w) if page_w > 0 else 1.0
    sy = (img_h / page_h) if page_h > 0 else 1.0
    rx0 = max(0.0, min(img_w - _MIN_BOX_W, x0 * sx))
    ry0 = max(0.0, min(img_h - _MIN_BOX_H, y0 * sy))
    rx1 = max(rx0 + _MIN_BOX_W, min(img_w, x1 * sx))
    ry1 = max(ry0 + _MIN_BOX_H, min(img_h, y1 * sy))
    return QRectF(rx0, ry0, rx1 - rx0, ry1 - ry0)


def _rect_to_bbox(
    rect: QRectF,
    page_w: float,
    page_h: float,
    img_w: float,
    img_h: float,
) -> tuple[float, float, float, float]:
    norm = rect.normalized()
    sx = (page_w / img_w) if (page_w > 0 and img_w > 0) else 1.0
    sy = (page_h / img_h) if (page_h > 0 and img_h > 0) else 1.0
    x0 = max(0.0, norm.left() * sx)
    y0 = max(0.0, norm.top() * sy)
    x1 = max(x0 + 1.0, norm.right() * sx)
    y1 = max(y0 + 1.0, norm.bottom() * sy)
    if page_w > 0:
        x1 = min(page_w, x1)
    if page_h > 0:
        y1 = min(page_h, y1)
    return (round(x0, 2), round(y0, 2), round(x1, 2), round(y1, 2))


def _block_preview_text(block: indra_ocr.OcrBlock) -> str:
    btype = indra_ocr.canonical_block_type(block.label)
    ru_label = _TYPE_META[btype][0]
    mark = " *" if block.modified else ""
    if btype == "Picture":
        return f"[{ru_label}{mark}] вырезка изображения"
    plain = re.sub(r"<[^>]+>", " ", block.content or "")
    plain = re.sub(r"\s+", " ", plain).strip()
    if not plain:
        return f"[{ru_label}{mark}] (будет распознано при экспорте)"
    if len(plain) > 48:
        plain = plain[:45].rstrip() + "…"
    return f"[{ru_label}{mark}] {plain}"


def _clone_block(block: indra_ocr.OcrBlock) -> indra_ocr.OcrBlock:
    return indra_ocr.OcrBlock(
        label=indra_ocr.canonical_block_type(block.label),
        bbox=tuple(block.bbox),
        content=block.content,
        confidence=block.confidence,
        reading_order=block.reading_order,
        image_bytes=block.image_bytes,
        modified=block.modified,
    )


class _RegionItem(QGraphicsRectItem):
    """Перетаскиваемая и масштабируемая рамка области OCR."""

    def __init__(
        self,
        rect: QRectF,
        block: indra_ocr.OcrBlock,
        bounds: QRectF,
        on_changed,
    ) -> None:
        w = max(_MIN_BOX_W, rect.width())
        h = max(_MIN_BOX_H, rect.height())
        super().__init__(QRectF(0.0, 0.0, w, h))
        self.setPos(rect.topLeft())
        self.block = block
        self._bounds = bounds
        self._on_changed = on_changed
        self._resizing = False
        self._moving = False
        self._start_pos = QPointF()
        self._start_rect = QRectF()
        self._start_scene = QPointF()

        self.setFlags(
            QGraphicsItem.GraphicsItemFlag.ItemIsSelectable
            | QGraphicsItem.GraphicsItemFlag.ItemSendsGeometryChanges
        )
        self.setAcceptHoverEvents(True)
        self.setZValue(10)

    def _handle_rect(self) -> QRectF:
        r = self.rect()
        return QRectF(
            r.right() - _HANDLE_SIZE,
            r.bottom() - _HANDLE_SIZE,
            _HANDLE_SIZE,
            _HANDLE_SIZE,
        )

    def _hit_handle(self, pos: QPointF) -> bool:
        return self._handle_rect().adjusted(-4, -4, 4, 4).contains(pos)

    def scene_rect(self) -> QRectF:
        return QRectF(self.pos(), self.rect().size())

    def set_block_type(self, btype: str) -> None:
        canon = indra_ocr.canonical_block_type(btype)
        if canon == self.block.label:
            return
        self.block.label = canon
        self.block.modified = True
        if canon == "Picture":
            self.block.content = ""
        else:
            self.block.image_bytes = None
        self.update()
        self._on_changed()

    def hoverMoveEvent(self, event) -> None:
        if self._hit_handle(event.pos()):
            self.setCursor(Qt.CursorShape.SizeFDiagCursor)
        else:
            self.setCursor(Qt.CursorShape.SizeAllCursor)
        super().hoverMoveEvent(event)

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self._start_scene = event.scenePos()
            self._start_pos = self.pos()
            self._start_rect = self.rect()
            if self._hit_handle(event.pos()):
                self._resizing = True
                self._moving = False
                if self.scene() is not None:
                    self.scene().clearSelection()
                self.setSelected(True)
                event.accept()
                return
            self._moving = True
            self._resizing = False
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event) -> None:
        if self._resizing:
            delta = event.scenePos() - self._start_scene
            max_w = max(_MIN_BOX_W, self._bounds.right() - self.pos().x())
            max_h = max(_MIN_BOX_H, self._bounds.bottom() - self.pos().y())
            new_w = max(_MIN_BOX_W, min(max_w, self._start_rect.width() + delta.x()))
            new_h = max(_MIN_BOX_H, min(max_h, self._start_rect.height() + delta.y()))
            self.setRect(0.0, 0.0, new_w, new_h)
            event.accept()
            return
        if self._moving:
            delta = event.scenePos() - self._start_scene
            max_x = max(0.0, self._bounds.right() - self.rect().width())
            max_y = max(0.0, self._bounds.bottom() - self.rect().height())
            nx = max(0.0, min(max_x, self._start_pos.x() + delta.x()))
            ny = max(0.0, min(max_y, self._start_pos.y() + delta.y()))
            self.setPos(nx, ny)
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event) -> None:
        changed = False
        if self._resizing or self._moving:
            changed = (
                self.pos() != self._start_pos or self.rect() != self._start_rect
            )
            self._resizing = False
            self._moving = False
        super().mouseReleaseEvent(event)
        if changed:
            self.block.modified = True
            self.update()
            self._on_changed()

    def paint(self, painter: QPainter, option, widget=None) -> None:
        del option, widget
        btype = indra_ocr.canonical_block_type(self.block.label)
        ru_label, hex_color, dark_hex = _TYPE_META[btype]
        color = QColor(hex_color)
        dark = QColor(dark_hex)
        is_sel = self.isSelected()

        fill = QColor(color)
        fill.setAlpha(46 if is_sel else 26)
        pen = QPen(dark if is_sel else color, 2.6 if is_sel else 1.8)
        if self.block.modified:
            pen.setStyle(Qt.PenStyle.DashLine)

        r = self.rect()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.fillRect(r, QBrush(fill))
        painter.setPen(pen)
        painter.drawRect(r)

        badge_text = f"{ru_label}*" if self.block.modified else ru_label
        font = QFont()
        font.setPointSize(9)
        font.setBold(True)
        painter.setFont(font)
        fm = painter.fontMetrics()
        tw = fm.horizontalAdvance(badge_text) + 10
        th = fm.height() + 4
        by = r.top() - th if self.pos().y() >= th else r.top()
        badge_rect = QRectF(r.left(), by, tw, th)
        painter.fillRect(badge_rect, dark if is_sel else color)
        painter.setPen(QColor("#FFFFFF"))
        painter.drawText(badge_rect, Qt.AlignmentFlag.AlignCenter, badge_text)

        if is_sel:
            hr = self._handle_rect()
            painter.fillRect(hr, dark)
            painter.setPen(QPen(QColor("#FFFFFF"), 1.0))
            painter.drawRect(hr)


class _PageCanvasView(QGraphicsView):
    """Холст с масштабированием, рисованием новых областей и удалением по Delete."""

    region_drawn = Signal(QRectF, str)
    delete_requested = Signal()

    def __init__(self, scene: QGraphicsScene, parent: QWidget | None = None) -> None:
        super().__init__(scene, parent)
        self.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        self.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
        self.setTransformationAnchor(QGraphicsView.ViewportAnchor.AnchorUnderMouse)
        self.setResizeAnchor(QGraphicsView.ViewportAnchor.AnchorUnderMouse)
        self.setBackgroundBrush(QBrush(QColor("#E8EEF2")))
        self._tool = "select"
        self._drawing = False
        self._origin = QPointF()
        self._rubber: QGraphicsRectItem | None = None

    def cancel_drawing(self) -> None:
        """Сбрасывает незавершённую рамку перед очисткой сцены."""
        self._drawing = False
        self._rubber = None

    def set_tool(self, tool: str) -> None:
        self._tool = tool
        if tool == "select":
            self.setCursor(Qt.CursorShape.ArrowCursor)
            self.setDragMode(QGraphicsView.DragMode.NoDrag)
        else:
            self.setCursor(Qt.CursorShape.CrossCursor)
            self.setDragMode(QGraphicsView.DragMode.NoDrag)

    def wheelEvent(self, event) -> None:
        if event.modifiers() & Qt.KeyboardModifier.ControlModifier:
            factor = 1.15 if event.angleDelta().y() > 0 else 1.0 / 1.15
            self.scale(factor, factor)
            event.accept()
            return
        super().wheelEvent(event)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.key() in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace):
            self.delete_requested.emit()
            event.accept()
            return
        super().keyPressEvent(event)

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if (
            self._tool.startswith("draw_")
            and event.button() == Qt.MouseButton.LeftButton
        ):
            btype = self._tool.split("_", 1)[1]
            self._drawing = True
            self._origin = self.mapToScene(event.pos())
            color = QColor(_TYPE_META.get(btype, _TYPE_META["Text"])[1])
            pen = QPen(color, 2.0, Qt.PenStyle.DashLine)
            fill = QColor(color)
            fill.setAlpha(40)
            self._rubber = self.scene().addRect(
                QRectF(self._origin, self._origin), pen, QBrush(fill)
            )
            self._rubber.setZValue(50)
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        if self._drawing and self._rubber is not None:
            cur = self.mapToScene(event.pos())
            rect = QRectF(self._origin, cur).normalized()
            self._rubber.setRect(rect)
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if self._drawing and event.button() == Qt.MouseButton.LeftButton:
            self._drawing = False
            rect = QRectF()
            if self._rubber is not None:
                rect = self._rubber.rect().normalized()
                self.scene().removeItem(self._rubber)
                self._rubber = None
            btype = self._tool.split("_", 1)[1]
            if rect.width() >= _MIN_BOX_W and rect.height() >= _MIN_BOX_H:
                self.region_drawn.emit(rect, btype)
            event.accept()
            return
        super().mouseReleaseEvent(event)


class _AutoOcrWorker(QObject):
    """Фоновый запуск авторазметки Indra OCR без блокировки GUI."""

    finished = Signal(list)
    failed = Signal(str)

    def __init__(
        self,
        source: Path,
        *,
        sort_mode: str,
        threads: int | None,
        model_dir: Path | str | None,
    ) -> None:
        super().__init__()
        self._source = source
        self._sort_mode = sort_mode
        self._threads = threads
        self._model_dir = model_dir

    def run(self) -> None:
        try:
            pages = indra_ocr.run_indra_ocr(
                self._source,
                threads=self._threads,
                model_dir=self._model_dir,
                sort_mode=self._sort_mode,
                include_pictures=True,
            )
        except Exception as exc:
            log.exception("Ошибка авторазметки Indra OCR")
            self.failed.emit(str(exc))
            return
        self.finished.emit(pages)


class _ExportWorker(QObject):
    """Точечный пересчёт изменённых областей и экспорт в DOCX / XLSX."""

    progress = Signal(str)
    finished = Signal(str, str)
    failed = Signal(str)

    def __init__(
        self,
        source: Path,
        pages: list[indra_ocr.OcrPage],
        dst: Path,
        fmt: str,
        *,
        sort_mode: str,
        layout_mode: str,
        xlsx_engine: str,
        threads: int | None,
        model_dir: Path | str | None,
    ) -> None:
        super().__init__()
        self._source = source
        self._pages = pages
        self._dst = dst
        self._fmt = fmt
        self._sort_mode = sort_mode
        self._layout_mode = layout_mode
        self._xlsx_engine = xlsx_engine
        self._threads = threads
        self._model_dir = model_dir

    def run(self) -> None:
        try:
            updated_pages: list[indra_ocr.OcrPage] = []
            total = len(self._pages)
            for idx, page in enumerate(self._pages):
                has_dirty = any(b.modified for b in page.blocks)
                if has_dirty:
                    self.progress.emit(
                        f"Обработка изменённых областей: стр. {idx + 1}/{total}…"
                    )
                    new_page = indra_ocr.apply_manual_regions(
                        self._source,
                        page,
                        page.blocks,
                        threads=self._threads,
                        model_dir=self._model_dir,
                    )
                    updated_pages.append(new_page)
                else:
                    updated_pages.append(page)

            if self._fmt == "xlsx":
                self.progress.emit("Сохранение в Excel (.xlsx)…")
                res = ocr_pages_to_xlsx(
                    self._source,
                    updated_pages,
                    self._dst,
                    sort_mode=self._sort_mode,
                    layout_mode=self._layout_mode,
                    xlsx_engine=self._xlsx_engine,
                )
            else:
                self.progress.emit("Сохранение в Word (.docx)…")
                res = ocr_pages_to_docx(
                    self._source,
                    updated_pages,
                    self._dst,
                    sort_mode=self._sort_mode,
                    layout_mode=self._layout_mode,
                )
        except (ConversionError, indra_ocr.IndraUnavailableError) as exc:
            self.failed.emit(str(exc))
            return
        except Exception as exc:
            log.exception("Ошибка экспорта из редактора OCR")
            self.failed.emit(str(exc))
            return
        self.finished.emit(str(res.output), res.backend)


class OcrEditorDialog(QDialog):
    """Диалог предпросмотра страниц и ручной коррекции блоков Текст/Таблица/Картинка."""

    def __init__(
        self,
        source: Path,
        *,
        parent: QWidget | None = None,
        ocr_sort: str = "auto",
        xlsx_engine: str = "builtin",
        ocr_threads: int | None = None,
        ocr_model_dir: Path | str | None = None,
    ) -> None:
        super().__init__(parent)
        self.source = Path(source)
        self._ocr_sort = ocr_sort
        self._xlsx_engine = xlsx_engine
        self._ocr_threads = ocr_threads
        self._ocr_model_dir = ocr_model_dir

        self._total_pages = max(1, indra_ocr.count_source_pages(self.source))
        self._page_idx = 0
        self._pages: list[indra_ocr.OcrPage] = [
            indra_ocr.OcrPage(index=i, width=0.0, height=0.0, blocks=[], markdown="")
            for i in range(self._total_pages)
        ]
        self._pixmap_cache: dict[int, QPixmap] = {}
        self._items: list[_RegionItem] = []
        self._img_w = 0.0
        self._img_h = 0.0
        self._syncing_list = False

        self._thread: QThread | None = None
        self._worker: QObject | None = None

        self.setWindowTitle(f"Предпросмотр и разметка — {self.source.name}")
        self.resize(1180, 780)
        self.setStyleSheet(
            f"""
            QDialog {{ background: {B.CANVAS}; color: {B.INK}; }}
            QLabel#info {{ color: {B.INK_SOFT}; font-size: 12px; }}
            QPushButton {{
                background: {B.SURFACE}; color: {B.INK};
                border: 1px solid {B.LINE}; border-radius: 6px;
                padding: 5px 10px; font-size: 12px;
            }}
            QPushButton:hover {{ border-color: {B.TEAL_SOFT}; background: {B.ACCENT_BG}; }}
            QPushButton:checked {{
                background: {B.TEAL_DEEP}; color: #FFFFFF; border-color: {B.TEAL_DEEP};
            }}
            QPushButton#exportBtn {{
                background: {B.TEAL_DEEP}; color: #FFFFFF;
                border: none; font-weight: 600; padding: 7px 16px;
            }}
            QPushButton#exportBtn:hover {{ background: {B.TEAL_SOFT}; }}
            QListWidget {{
                background: {B.SURFACE}; border: 1px solid {B.LINE};
                border-radius: 6px; font-size: 12px;
            }}
            QListWidget::item {{ padding: 5px 6px; }}
            QListWidget::item:selected {{
                background: {B.ACCENT_BG}; color: {B.INK};
            }}
            """
        )

        self._build_ui()
        self._load_page(0, fit=True)

        if indra_ocr.is_available():
            self._start_auto_ocr()
        else:
            self._status.setText(
                "Indra OCR не найдена — можно разметить области вручную или проверить установку."
            )

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        # Верхняя панель инструментов
        top = QHBoxLayout()
        top.setSpacing(6)

        self._prev_btn = QPushButton("◀")
        self._prev_btn.setFixedWidth(32)
        self._prev_btn.clicked.connect(lambda: self._go_page(-1))
        top.addWidget(self._prev_btn)

        self._page_label = QLabel(f"Стр. 1 из {self._total_pages}")
        self._page_label.setMinimumWidth(90)
        self._page_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        top.addWidget(self._page_label)

        self._next_btn = QPushButton("▶")
        self._next_btn.setFixedWidth(32)
        self._next_btn.clicked.connect(lambda: self._go_page(1))
        top.addWidget(self._next_btn)

        top.addSpacing(12)

        self._tool_group = QButtonGroup(self)
        self._tool_group.setExclusive(True)
        for tool_id, label in (
            ("select", "Выбор"),
            ("draw_Text", "+ Текст"),
            ("draw_Table", "+ Таблица"),
            ("draw_Picture", "+ Картинка"),
        ):
            btn = QPushButton(label)
            btn.setCheckable(True)
            btn.setChecked(tool_id == "select")
            btn.clicked.connect(lambda _checked, tid=tool_id: self._canvas.set_tool(tid))
            self._tool_group.addButton(btn)
            top.addWidget(btn)

        top.addSpacing(12)

        zoom_out = QPushButton("−")
        zoom_out.setFixedWidth(30)
        zoom_out.clicked.connect(lambda: self._canvas.scale(1.0 / 1.2, 1.0 / 1.2))
        top.addWidget(zoom_out)

        zoom_100 = QPushButton("100%")
        zoom_100.clicked.connect(self._reset_zoom)
        top.addWidget(zoom_100)

        zoom_in = QPushButton("+")
        zoom_in.setFixedWidth(30)
        zoom_in.clicked.connect(lambda: self._canvas.scale(1.2, 1.2))
        top.addWidget(zoom_in)

        zoom_fit = QPushButton("По окну")
        zoom_fit.clicked.connect(self._fit_page)
        top.addWidget(zoom_fit)

        top.addStretch()

        self._auto_btn = QPushButton("Авторазметка (Indra)")
        self._auto_btn.clicked.connect(self._start_auto_ocr)
        top.addWidget(self._auto_btn)

        root.addLayout(top)

        # Центр: холст + правая панель списка блоков
        splitter = QSplitter(Qt.Orientation.Horizontal)

        self._scene = QGraphicsScene(self)
        self._scene.selectionChanged.connect(self._on_scene_selection)
        self._canvas = _PageCanvasView(self._scene, self)
        self._canvas.region_drawn.connect(self._on_region_drawn)
        self._canvas.delete_requested.connect(self._delete_selected)
        self._canvas.setSizePolicy(
            QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding
        )
        splitter.addWidget(self._canvas)

        side = QWidget()
        side.setMinimumWidth(260)
        side.setMaximumWidth(360)
        s_lay = QVBoxLayout(side)
        s_lay.setContentsMargins(6, 0, 0, 0)
        s_lay.setSpacing(6)

        hint = QLabel(
            "Рамки можно двигать, тянуть за правый нижний угол, "
            "удалять (Del) или рисовать заново. Для таблицы лучше "
            "захватывать рамку чуть шире внешних линий.\n"
            "• Синий — Текст   • Зелёный — Таблица   • Розовый — Картинка"
        )
        hint.setObjectName("info")
        hint.setWordWrap(True)
        s_lay.addWidget(hint)

        s_lay.addWidget(QLabel("Блоки на странице:"))
        self._list = QListWidget()
        self._list.currentRowChanged.connect(self._on_list_selection)
        s_lay.addWidget(self._list, stretch=1)

        s_lay.addWidget(QLabel("Сменить тип выбранного блока:"))
        type_row = QHBoxLayout()
        type_row.setSpacing(4)
        for btype in indra_ocr.BLOCK_TYPES:
            btn = QPushButton(_TYPE_META[btype][0])
            btn.clicked.connect(lambda _c, bt=btype: self._retype_selected(bt))
            type_row.addWidget(btn)
        s_lay.addLayout(type_row)

        del_btn = QPushButton("Удалить выбранную область")
        del_btn.clicked.connect(self._delete_selected)
        s_lay.addWidget(del_btn)

        clear_btn = QPushButton("Очистить все области")
        clear_btn.clicked.connect(self._clear_all_regions)
        s_lay.addWidget(clear_btn)

        splitter.addWidget(side)
        splitter.setStretchFactor(0, 4)
        splitter.setStretchFactor(1, 1)
        root.addWidget(splitter, stretch=1)

        # Нижняя панель статуса и экспорта
        self._progress = QProgressBar()
        self._progress.setRange(0, 0)
        self._progress.setVisible(False)
        root.addWidget(self._progress)

        bottom = QHBoxLayout()
        bottom.setSpacing(8)

        self._status = QLabel("Готово.")
        self._status.setObjectName("info")
        bottom.addWidget(self._status, stretch=1)

        self._layout_combo = QComboBox()
        self._layout_combo.addItem("По координатам (текст-блоки)", "positioned")
        self._layout_combo.addItem("Потоковый (таблицы без границ)", "flow")
        self._layout_combo.setMinimumWidth(220)
        bottom.addWidget(self._layout_combo)

        self._export_docx_btn = QPushButton("Экспорт в Word (.docx)")
        self._export_docx_btn.setObjectName("exportBtn")
        self._export_docx_btn.clicked.connect(lambda: self._start_export("docx"))
        bottom.addWidget(self._export_docx_btn)

        self._export_xlsx_btn = QPushButton("Экспорт в Excel (.xlsx)")
        self._export_xlsx_btn.setObjectName("exportBtn")
        self._export_xlsx_btn.clicked.connect(lambda: self._start_export("xlsx"))
        bottom.addWidget(self._export_xlsx_btn)

        close_btn = QPushButton("Закрыть")
        close_btn.clicked.connect(self.close)
        bottom.addWidget(close_btn)

        root.addLayout(bottom)

    # -- Работа со страницами и рамками --------------------------------------

    def _get_page_pixmap(self, page_idx: int) -> QPixmap:
        cached = self._pixmap_cache.get(page_idx)
        if cached is not None:
            return cached
        pil_img = indra_ocr.render_page_image(self.source, page_idx, dpi=_PREVIEW_DPI)
        buf = io.BytesIO()
        pil_img.save(buf, format="PNG")
        pix = QPixmap()
        pix.loadFromData(buf.getvalue(), "PNG")
        self._pixmap_cache[page_idx] = pix
        return pix

    def _commit_current_page(self) -> None:
        if not (0 <= self._page_idx < len(self._pages)):
            return
        if not self._items and (self._img_w <= 0 or self._img_h <= 0):
            return
        page = self._pages[self._page_idx]
        if page.width <= 0:
            page.width = self._img_w
        if page.height <= 0:
            page.height = self._img_h
        blocks: list[indra_ocr.OcrBlock] = []
        for pos, item in enumerate(self._items):
            try:
                blk = item.block
                if blk.modified:
                    blk.bbox = _rect_to_bbox(
                        item.scene_rect(), page.width, page.height, self._img_w, self._img_h
                    )
            except RuntimeError:
                continue
            blk.reading_order = pos
            blocks.append(_clone_block(blk))
        page.blocks = blocks

    def _load_page(self, page_idx: int, *, fit: bool = False) -> None:
        self._page_idx = max(0, min(self._total_pages - 1, page_idx))
        self._page_label.setText(f"Стр. {self._page_idx + 1} из {self._total_pages}")
        self._prev_btn.setEnabled(self._page_idx > 0)
        self._next_btn.setEnabled(self._page_idx < self._total_pages - 1)

        # Сначала обнуляем ссылки на элементы и глушим сигналы сцены, иначе
        # selectionChanged внутри scene.clear() обращается к уже удалённому C++-объекту.
        self._syncing_list = True
        try:
            self._canvas.cancel_drawing()
            self._items = []
            prev_block = self._scene.blockSignals(True)
            try:
                self._scene.clear()
            finally:
                self._scene.blockSignals(prev_block)
        finally:
            self._syncing_list = False

        try:
            pix = self._get_page_pixmap(self._page_idx)
        except Exception as exc:
            self._status.setText(f"Не удалось отрендерить страницу: {exc}")
            return

        self._img_w = float(pix.width())
        self._img_h = float(pix.height())
        bounds = QRectF(0.0, 0.0, self._img_w, self._img_h)
        bg = self._scene.addPixmap(pix)
        bg.setZValue(0)
        self._scene.setSceneRect(bounds)

        page = self._pages[self._page_idx]
        pw = page.width if page.width > 0 else self._img_w
        ph = page.height if page.height > 0 else self._img_h

        for blk in page.blocks:
            rect = _bbox_to_rect(blk.bbox, pw, ph, self._img_w, self._img_h)
            item = _RegionItem(rect, _clone_block(blk), bounds, self._refresh_list)
            self._scene.addItem(item)
            self._items.append(item)

        self._refresh_list()
        if fit:
            self._fit_page()

    def _go_page(self, delta: int) -> None:
        target = self._page_idx + delta
        if not (0 <= target < self._total_pages):
            return
        self._commit_current_page()
        self._load_page(target, fit=True)

    def _fit_page(self) -> None:
        if self._img_w > 0 and self._img_h > 0:
            self._canvas.fitInView(
                self._scene.sceneRect(), Qt.AspectRatioMode.KeepAspectRatio
            )

    def _reset_zoom(self) -> None:
        self._canvas.resetTransform()

    def _selected_item(self) -> _RegionItem | None:
        for item in list(self._items):
            try:
                if item.isSelected():
                    return item
            except RuntimeError:
                if item in self._items:
                    self._items.remove(item)
        return None

    def _refresh_list(self) -> None:
        self._syncing_list = True
        try:
            cur_sel = self._selected_item()
            self._list.clear()
            sel_row = -1
            for idx, item in enumerate(self._items):
                li = QListWidgetItem(_block_preview_text(item.block))
                btype = indra_ocr.canonical_block_type(item.block.label)
                li.setForeground(QColor(_TYPE_META[btype][2]))
                self._list.addItem(li)
                if item is cur_sel:
                    sel_row = idx
            if sel_row >= 0:
                self._list.setCurrentRow(sel_row)
        finally:
            self._syncing_list = False

    def _on_scene_selection(self) -> None:
        if self._syncing_list:
            return
        self._syncing_list = True
        try:
            sel = self._selected_item()
            row = self._items.index(sel) if sel in self._items else -1
            self._list.setCurrentRow(row)
        finally:
            self._syncing_list = False

    def _on_list_selection(self, row: int) -> None:
        if self._syncing_list:
            return
        self._syncing_list = True
        try:
            self._scene.clearSelection()
            if 0 <= row < len(self._items):
                item = self._items[row]
                try:
                    item.setSelected(True)
                    self._canvas.ensureVisible(item, 30, 30)
                except RuntimeError:
                    log.debug("Выбранная область уже удалена со сцены.")
        finally:
            self._syncing_list = False

    def _on_region_drawn(self, rect: QRectF, btype: str) -> None:
        bounds = QRectF(0.0, 0.0, self._img_w, self._img_h)
        clamped = rect.intersected(bounds)
        if clamped.width() < _MIN_BOX_W or clamped.height() < _MIN_BOX_H:
            return
        page = self._pages[self._page_idx]
        pw = page.width if page.width > 0 else self._img_w
        ph = page.height if page.height > 0 else self._img_h
        blk = indra_ocr.OcrBlock(
            label=indra_ocr.canonical_block_type(btype),
            bbox=_rect_to_bbox(clamped, pw, ph, self._img_w, self._img_h),
            content="",
            confidence=1.0,
            reading_order=len(self._items),
            modified=True,
        )
        item = _RegionItem(clamped, blk, bounds, self._refresh_list)
        self._scene.clearSelection()
        self._scene.addItem(item)
        item.setSelected(True)
        self._items.append(item)
        self._refresh_list()
        self._status.setText(
            f"Добавлена область «{_TYPE_META[blk.label][0]}». "
            "При экспорте она будет обработана автоматически."
        )

    def _retype_selected(self, btype: str) -> None:
        item = self._selected_item()
        if item is None:
            return
        item.set_block_type(btype)
        self._status.setText(
            f"Тип области изменён на «{_TYPE_META[btype][0]}»."
        )

    def _delete_selected(self) -> None:
        item = self._selected_item()
        if item is None:
            return
        self._syncing_list = True
        try:
            if item in self._items:
                self._items.remove(item)
            prev_block = self._scene.blockSignals(True)
            try:
                try:
                    item.setSelected(False)
                    self._scene.removeItem(item)
                except RuntimeError:
                    log.debug("Удаляемая область уже отсутствовала на сцене.")
            finally:
                self._scene.blockSignals(prev_block)
        finally:
            self._syncing_list = False
        self._commit_current_page()
        self._refresh_list()
        self._status.setText("Область удалена.")

    def _clear_all_regions(self) -> None:
        if not self._items:
            return
        ans = QMessageBox.question(
            self,
            "Очистить области",
            f"Удалить все области ({len(self._items)}) на текущей странице?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if ans != QMessageBox.StandardButton.Yes:
            return
        items = list(self._items)
        self._items.clear()
        self._syncing_list = True
        try:
            prev_block = self._scene.blockSignals(True)
            try:
                for item in items:
                    try:
                        item.setSelected(False)
                        self._scene.removeItem(item)
                    except RuntimeError:
                        log.debug("Область уже была удалена при очистке.")
            finally:
                self._scene.blockSignals(prev_block)
        finally:
            self._syncing_list = False
        if 0 <= self._page_idx < len(self._pages):
            self._pages[self._page_idx].blocks = []
        self._refresh_list()
        self._status.setText("Все области на странице очищены.")

    # -- Фоновые операции ----------------------------------------------------

    def _set_busy(self, busy: bool, text: str = "") -> None:
        self._progress.setVisible(busy)
        self._auto_btn.setEnabled(not busy)
        self._export_docx_btn.setEnabled(not busy)
        self._export_xlsx_btn.setEnabled(not busy)
        self._prev_btn.setEnabled((not busy) and self._page_idx > 0)
        self._next_btn.setEnabled((not busy) and self._page_idx < self._total_pages - 1)
        if text:
            self._status.setText(text)

    def _teardown_thread(self) -> None:
        if self._thread is not None:
            self._thread.quit()
            self._thread.wait(5_000)
            self._thread.deleteLater()
        self._thread = None
        self._worker = None

    def _start_auto_ocr(self) -> None:
        if self._thread is not None:
            return
        if not indra_ocr.is_available():
            QMessageBox.warning(
                self,
                "Indra OCR недоступна",
                "Пакет indra-ocr не установлен. Разметку можно задать вручную.",
            )
            return
        self._set_busy(True, "Авторазметка документа (Indra OCR на CPU)…")
        self._thread = QThread(self)
        self._worker = _AutoOcrWorker(
            self.source,
            sort_mode=self._ocr_sort,
            threads=self._ocr_threads,
            model_dir=self._ocr_model_dir,
        )
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._thread.finished.connect(self._worker.deleteLater)
        self._worker.finished.connect(self._on_auto_ocr_done)
        self._worker.failed.connect(self._on_worker_failed)
        self._thread.start()

    def _on_auto_ocr_done(self, pages: list) -> None:
        self._teardown_thread()
        if pages:
            by_idx = {p.index: p for p in pages}
            merged: list[indra_ocr.OcrPage] = []
            for i in range(self._total_pages):
                if i in by_idx:
                    merged.append(by_idx[i])
                else:
                    merged.append(
                        indra_ocr.OcrPage(
                            index=i, width=0.0, height=0.0, blocks=[], markdown=""
                        )
                    )
            self._pages = merged
        n_blocks = sum(len(p.blocks) for p in self._pages)
        n_pics = sum(
            1
            for p in self._pages
            for b in p.blocks
            if indra_ocr.canonical_block_type(b.label) == "Picture"
        )
        self._load_page(self._page_idx, fit=True)
        self._set_busy(
            False,
            f"Найдено блоков: {n_blocks} (картинок: {n_pics}). "
            "Проверьте рамки или сразу экспортируйте.",
        )

    def _start_export(self, fmt: str) -> None:
        if self._thread is not None:
            return
        self._commit_current_page()
        ext = ".xlsx" if fmt == "xlsx" else ".docx"
        filter_str = "Excel (*.xlsx)" if fmt == "xlsx" else "Word (*.docx)"
        default_name = str(self.source.with_suffix(ext))
        out_path, _ = QFileDialog.getSaveFileName(
            self, "Сохранить результат", default_name, filter_str
        )
        if not out_path:
            return
        dst = Path(out_path)
        if dst.suffix.lower() != ext:
            dst = dst.with_suffix(ext)

        self._set_busy(True, "Подготовка экспорта…")
        self._thread = QThread(self)
        self._worker = _ExportWorker(
            self.source,
            list(self._pages),
            dst,
            fmt,
            sort_mode=self._ocr_sort,
            layout_mode=self._layout_combo.currentData() or "positioned",
            xlsx_engine=self._xlsx_engine,
            threads=self._ocr_threads,
            model_dir=self._ocr_model_dir,
        )
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._thread.finished.connect(self._worker.deleteLater)
        self._worker.progress.connect(self._status.setText)
        self._worker.finished.connect(self._on_export_done)
        self._worker.failed.connect(self._on_worker_failed)
        self._thread.start()

    def _on_export_done(self, out_path: str, backend: str) -> None:
        self._teardown_thread()
        self._set_busy(False, f"Сохранено: {out_path}")
        QMessageBox.information(
            self,
            "Экспорт завершён",
            f"Файл успешно сохранён:\n{out_path}\n\nДвижок: {backend}",
        )

    def _on_worker_failed(self, message: str) -> None:
        self._teardown_thread()
        self._set_busy(False, f"Ошибка: {message}")
        QMessageBox.critical(self, "Ошибка", message)

    def closeEvent(self, event) -> None:
        if self._thread is not None:
            QMessageBox.information(
                self,
                "Операция выполняется",
                "Дождитесь завершения распознавания или экспорта.",
            )
            event.ignore()
            return
        event.accept()
