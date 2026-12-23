'''效果预览窗口：逐页绘制排版效果，提供缩放与「重新预览 / 打开预览文件 / 保存 · 导出」。'''

from __future__ import annotations
import math
from pathlib import Path
from typing import Optional
from PyQt5.QtCore import (QRectF, Qt, pyqtSignal)
from PyQt5.QtGui import (QColor, QFont, QPainter)
from PyQt5.QtWidgets import (QDialog, QFrame, QHBoxLayout, QLabel, QPushButton, QScrollArea, QSizePolicy, QVBoxLayout, QWidget)
from ..modules import get_module
from . import scaling, theme
from .preview import PreviewDocument, paint_page

class PreviewCanvas(QWidget):
    '''把所有页面纵向排列绘制在画布上（页面按 96dpi 逻辑尺寸 × 缩放比）。'''

    MARGIN = 26
    GAP = 24
    LABEL_H = 22
    def __init__(self, parent: Optional[QWidget]=None):
        super().__init__(parent)
        self._doc = None
        self._zoom = 1.0
        self.margin = scaling.scaled(self.MARGIN)
        self.gap = scaling.scaled(self.GAP)
        self.label_h = scaling.scaled(self.LABEL_H)
        self._label_font = QFont()
        self._label_font.setPixelSize(scaling.scaled_font_size(12, minimum=9))

    def set_scale(self, scale: float) -> None:
        self.margin = scaling.scaled(self.MARGIN, scale)
        self.gap = scaling.scaled(self.GAP, scale)
        self.label_h = scaling.scaled(self.LABEL_H, scale)
        self._label_font.setPixelSize(scaling.scaled_font_size(12, scale, minimum=9))
        self._sync_size()
        self.update()

    def set_document(self, doc: Optional[PreviewDocument]) -> None:
        self._doc = doc
        self._sync_size()
        self.update()

    def set_zoom(self, zoom: float) -> None:
        self._zoom = zoom
        self._sync_size()
        self.update()

    def _sync_size(self) -> None:
        doc = self._doc
        empty_w, empty_h = scaling.scaled(360), scaling.scaled(240)
        if doc is None or not doc.pages:
            self.setFixedSize(empty_w, empty_h)
            return
        width = int(math.ceil(doc.page_width * self._zoom)) + 2 * self.margin
        count = len(doc.pages)
        height = 2 * self.margin + int(math.ceil(count * doc.page_height * self._zoom)) + max(0, count - 1) * (self.label_h + self.gap) + count * self.label_h
        self.setFixedSize(max(empty_w, width), max(empty_h, height))

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setRenderHint(QPainter.TextAntialiasing, True)
        painter.fillRect(self.rect(), QColor('#E4E9EF'))
        doc = self._doc
        if doc is None or not doc.pages:
            painter.end()
            return
        zoom = self._zoom
        page_w = doc.page_width * zoom
        page_h = doc.page_height * zoom
        x = max(self.margin, (self.width() - page_w) / 2.0)
        y = float(self.margin)
        total = len(doc.pages)
        for index, page in enumerate(doc.pages):
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor(20, 30, 45, 30))
            painter.drawRoundedRect(QRectF(x + 2, y + 4, page_w, page_h), 3, 3)
            painter.fillRect(QRectF(x, y, page_w, page_h), QColor('#FFFFFF'))
            painter.save()
            painter.setClipRect(QRectF(x, y, page_w, page_h))
            painter.translate(x, y)
            painter.scale(zoom, zoom)
            paint_page(painter, page)
            painter.restore()
            painter.setFont(self._label_font)
            painter.setPen(QColor('#5B6676'))
            painter.drawText(QRectF(x, y + page_h + 5, page_w, self.label_h - 6), Qt.AlignCenter, f'第 {index + 1} 页 / 共 {total} 页')
            y += page_h + self.label_h + self.gap
            continue
        painter.end()


class PreviewView(QScrollArea):
    '''带缩放与「适应宽度」的预览滚动区。'''

    zoomChanged = pyqtSignal(float)
    def __init__(self, parent: Optional[QWidget]=None):
        super().__init__(parent)
        self.setObjectName('PreviewView')
        self.setFrameShape(QFrame.NoFrame)
        self.setWidgetResizable(False)
        self.setAlignment(Qt.AlignHCenter | Qt.AlignTop)
        self._canvas = PreviewCanvas(self)
        self.setWidget(self._canvas)
        self._doc = None
        self._zoom = 1.0
        self._mode = 'fit'

    def set_document(self, doc: Optional[PreviewDocument]) -> None:
        self._doc = doc
        self._canvas.set_document(doc)
        self._mode = 'fit'
        self._apply_zoom(self._fit_zoom())
        self.verticalScrollBar().setValue(0)
        self.horizontalScrollBar().setValue(0)

    def _fit_zoom(self) -> float:
        if self._doc is None:
            return 1.0
        available = self.viewport().width() - 2 * self._canvas.margin - 6
        if available < 240:
            return 0.65
        return max(0.3, min(1.3, available / self._doc.page_width))

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        if self._mode == 'fit':
            if self._doc is not None:
                target = self._fit_zoom()
                if abs(target - self._zoom) > 0.002:
                    self._apply_zoom(target)

    def _apply_zoom(self, zoom: float) -> None:
        self._zoom = max(0.25, min(2.5, zoom))
        self._canvas.set_zoom(self._zoom)
        self.zoomChanged.emit(self._zoom)

    def zoom_by(self, step: float) -> None:
        self._mode = 'manual'
        self._apply_zoom(round((self._zoom + step) * 100) / 100.0)

    def fit_to_width(self) -> None:
        self._mode = 'fit'
        self._apply_zoom(self._fit_zoom())

    @property
    def zoom(self) -> float:
        return self._zoom

    def wheelEvent(self, event) -> None:
        if event.modifiers() & Qt.ControlModifier:
            delta = event.angleDelta().y()
            if delta:
                self.zoom_by(0.1 if delta > 0 else -0.1)
            event.accept()
            return
        super().wheelEvent(event)


class PreviewWindow(QDialog):
    '''效果预览窗口（非模态，随主窗口主题变色）。'''

    def __init__(self, main_window):
        super().__init__(main_window)
        self.main = main_window
        self._module_key = 'gongwen'
        self._docx_path = None
        self.setObjectName('PreviewWindow')
        self.setWindowTitle('效果预览')
        self.setModal(False)
        self.setWindowFlags(Qt.Window | Qt.WindowTitleHint | Qt.WindowSystemMenuHint | Qt.WindowMinMaxButtonsHint | Qt.WindowCloseButtonHint)
        self._layout_scales = []
        self._build_ui()
        self.apply_scale(scaling.current_scale())
        avail_w, avail_h = scaling.available_size()
        target_w = min(scaling.scaled(1060), max(self.minimumWidth(), int(avail_w * 0.86)))
        target_h = min(scaling.scaled(900), max(self.minimumHeight(), int(avail_h * 0.86)))
        self.resize(target_w, target_h)

    def _reg_layout(self, layout, margins=None, spacing=None):
        if margins is not None:
            layout.setContentsMargins(*(scaling.scaled(v) for v in margins))
        if spacing is not None:
            layout.setSpacing(scaling.scaled(spacing))
        self._layout_scales.append((layout, margins, spacing))
        return layout

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        self._reg_layout(root, (0, 0, 0, 0), 0)
        top = QFrame()
        top.setObjectName('PreviewTop')
        top_layout = QHBoxLayout(top)
        self._reg_layout(top_layout, (18, 11, 18, 11), 10)
        self.title_label = QLabel('效果预览')
        self.title_label.setObjectName('PreviewTitle')
        self.badge_label = QLabel('')
        self.badge_label.setObjectName('PreviewBadge')
        self.meta_label = QLabel('')
        self.meta_label.setObjectName('PreviewMeta')
        top_layout.addWidget(self.title_label)
        top_layout.addWidget(self.badge_label)
        top_layout.addWidget(self.meta_label)
        top_layout.addStretch(1)
        self.fit_btn = QPushButton('适应宽度')
        self.fit_btn.setObjectName('SmallBtn')
        self.fit_btn.setToolTip('按窗口宽度缩放整页')
        self.fit_btn.clicked.connect((lambda: self.view.fit_to_width()))
        self.zoom_out_btn = QPushButton('－')
        self.zoom_out_btn.setObjectName('ZoomBtn')
        self.zoom_out_btn.setToolTip('缩小（Ctrl + 滚轮）')
        self.zoom_out_btn.clicked.connect((lambda: self.view.zoom_by(-0.1)))
        self.zoom_label = QLabel('100%')
        self.zoom_label.setObjectName('PreviewMeta')
        self.zoom_label.setAlignment(Qt.AlignCenter)
        self.zoom_label.setFixedWidth(scaling.scaled(48))
        self.zoom_in_btn = QPushButton('＋')
        self.zoom_in_btn.setObjectName('ZoomBtn')
        self.zoom_in_btn.setToolTip('放大（Ctrl + 滚轮）')
        self.zoom_in_btn.clicked.connect((lambda: self.view.zoom_by(0.1)))
        for widget in self.fit_btn, self.zoom_out_btn, self.zoom_label, self.zoom_in_btn:
            top_layout.addWidget(widget)
        root.addWidget(top)
        self.banner_label = QLabel('内容已修改，当前预览已过期 —— 请点击「重新预览」后再保存。')
        self.banner_label.setObjectName('PreviewBanner')
        self.banner_label.setAlignment(Qt.AlignCenter)
        self.banner_label.setVisible(False)
        root.addWidget(self.banner_label)
        self.view = PreviewView(self)
        self.view.zoomChanged.connect(self._on_zoom_changed)
        root.addWidget(self.view, 1)
        bottom = QFrame()
        bottom.setObjectName('PreviewBottom')
        bottom_layout = QHBoxLayout(bottom)
        self._reg_layout(bottom_layout, (18, 10, 18, 10), 10)
        info_col = QVBoxLayout()
        self._reg_layout(info_col, None, 2)
        self.path_label = QLabel('')
        self.path_label.setObjectName('PreviewPath')
        self.path_label.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        note_label = QLabel('预览文件只写入临时目录；点击「保存 / 导出」后才会保存到你选择的位置。')
        note_label.setObjectName('PreviewPath')
        info_col.addWidget(self.path_label)
        info_col.addWidget(note_label)
        bottom_layout.addLayout(info_col, 1)
        self.open_btn = QPushButton('用 Word/WPS 打开预览文件')
        self.open_btn.setToolTip('用系统关联的 Word / WPS 打开临时预览文件')
        self.open_btn.clicked.connect((lambda: self.main.open_preview_file()))
        self.refresh_btn = QPushButton('重新预览')
        self.refresh_btn.setToolTip('按当前编辑内容重新生成预览')
        self.refresh_btn.clicked.connect((lambda: self.main.preview()))
        self.save_btn = QPushButton('保存 / 导出…')
        self.save_btn.setObjectName('SaveBtn')
        self.save_btn.setCursor(Qt.PointingHandCursor)
        self.save_btn.setToolTip('选择位置并保存为 .docx')
        self.save_btn.clicked.connect((lambda: self.main._save_from_preview()))
        self.close_btn = QPushButton('关闭')
        self.close_btn.setObjectName('SmallBtn')
        self.close_btn.clicked.connect(self.close)
        for button in self.open_btn, self.refresh_btn, self.save_btn, self.close_btn:
            bottom_layout.addWidget(button)
        root.addWidget(bottom)

    def _on_zoom_changed(self, zoom: float) -> None:
        self.zoom_label.setText(f'{int(round(zoom * 100))}%')

    def apply_scale(self, scale: float=None) -> float:
        value = scaling.set_scale(scale if scale is not None else scaling.preferred_scale())
        self.setStyleSheet(theme.build_qss(self._module_key, value))
        for layout, margins, spacing in self._layout_scales:
            if margins is not None:
                layout.setContentsMargins(*(scaling.scaled(v, value) for v in margins))
            if spacing is not None:
                layout.setSpacing(scaling.scaled(spacing, value))
        self.zoom_label.setFixedWidth(scaling.scaled(48, value))
        self.view._canvas.set_scale(value)
        if self.view._mode == 'fit':
            self.view.fit_to_width()
        avail_w, avail_h = scaling.available_size()
        self.setMinimumSize(min(scaling.scaled(860, value), avail_w), min(scaling.scaled(640, value), avail_h))
        return value

    def set_module(self, key: str) -> None:
        self._module_key = key
        self.setStyleSheet(theme.build_qss(key))
        self.badge_label.setText(f'当前模块：{get_module(key).short_label}')

    def set_document(self, doc: Optional[PreviewDocument], docx_path, meta_text: str, module_key: str, stale: bool=False) -> None:
        self.set_module(module_key)
        self._docx_path = Path(docx_path)
        self.meta_label.setText(meta_text)
        self.path_label.setToolTip(str(self._docx_path))
        self._update_path_label()
        self.setWindowTitle(f'效果预览 — {self._docx_path.name}')
        if doc is not None:
            self.view.set_document(doc)
        self.set_stale(stale)

    def _update_path_label(self) -> None:
        if self._docx_path is None:
            self.path_label.setText('')
            return
        full = f'预览文件：{self._docx_path}'
        width = max(160, self.path_label.width())
        self.path_label.setText(self.path_label.fontMetrics().elidedText(full, Qt.ElideMiddle, width))

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._update_path_label()

    def set_stale(self, stale: bool) -> None:
        self.banner_label.setVisible(stale)
        self.save_btn.setEnabled(not stale and self._docx_path is not None)


