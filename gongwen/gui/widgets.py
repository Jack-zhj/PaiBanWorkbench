'''界面通用控件：带行号的编辑器（CodeEditor）、模块切换按钮（ModuleButton）、卡片容器（Card）。'''

from __future__ import annotations
from typing import Optional
from PyQt5.QtCore import (QRect, QSize, Qt)
from PyQt5.QtGui import (QColor, QFont, QFontMetrics, QPainter, QTextFormat)
from PyQt5.QtWidgets import (QFrame, QHBoxLayout, QLabel, QPlainTextEdit, QPushButton, QTextEdit, QVBoxLayout, QWidget)
from ..base import Module
from . import scaling
_EDITOR_FAMILIES = ['Microsoft YaHei UI', 'Microsoft YaHei', 'PingFang SC', 'Noto Sans CJK SC', 'SimSun']

class _LineNumberArea(QWidget):
    '''编辑器左侧的行号槽。'''

    def __init__(self, editor: 'CodeEditor'):
        super().__init__(editor)
        self._editor = editor

    def sizeHint(self) -> QSize:
        return QSize(self._editor.line_number_area_width(), 0)

    def paintEvent(self, event) -> None:
        self._editor.line_number_area_paint_event(event)


class CodeEditor(QPlainTextEdit):
    '''带行号与当前行高亮的纯文本编辑器（Ctrl+Enter 由主窗口的快捷键处理）。'''

    def __init__(self, parent: Optional[QWidget]=None):
        super().__init__(parent)
        self.setObjectName('Editor')
        self.setLineWrapMode(QPlainTextEdit.WidgetWidth)
        font = QFont()
        font.setFamilies(_EDITOR_FAMILIES)
        font.setPointSize(scaling.scaled_font_size(11))
        self.setFont(font)
        self.setTabStopDistance(QFontMetrics(font).horizontalAdvance(' ') * 2)
        self.setAcceptDrops(False)
        self._line_color = QColor('#8D98A8')
        self._gutter_bg = QColor('#F7F9FC')
        self._gutter_border = QColor('#EBEFF5')
        self._line_highlight = QColor('#F2F6FF')
        self._line_numbers = _LineNumberArea(self)
        self.blockCountChanged.connect(self._update_line_number_area_width)
        self.updateRequest.connect(self._update_line_number_area)
        self.cursorPositionChanged.connect(self._highlight_current_line)
        self._update_line_number_area_width(0)
        self._highlight_current_line()

    def set_scale(self, scale: float=None) -> None:
        '''按新缩放系数刷新编辑器字号、制表宽与行号槽。'''

        font = QFont(self.font())
        font.setPointSize(scaling.scaled_font_size(11, scale))
        self.setFont(font)
        self.setTabStopDistance(QFontMetrics(font).horizontalAdvance(' ') * 2)
        self._update_line_number_area_width(0)
        self._line_numbers.update()
        self._highlight_current_line()

    def set_highlight_color(self, color: QColor) -> None:
        '''当前行底色随模块主色浅底变化。'''

        self._line_highlight = QColor(color)
        self._highlight_current_line()

    def line_number_area_width(self) -> int:
        digits = len(str(max(1, self.blockCount())))
        return scaling.scaled(26) + self.fontMetrics().horizontalAdvance('9') * digits

    def _update_line_number_area_width(self, _count: int) -> None:
        self.setViewportMargins(self.line_number_area_width(), 0, 0, 0)

    def _update_line_number_area(self, rect: QRect, dy: int) -> None:
        if dy:
            self._line_numbers.scroll(0, dy)
        else:
            self._line_numbers.update(0, rect.y(), self._line_numbers.width(), rect.height())
        if rect.contains(self.viewport().rect()):
            self._update_line_number_area_width(0)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        cr = self.contentsRect()
        self._line_numbers.setGeometry(QRect(cr.left(), cr.top(), self.line_number_area_width(), cr.height()))

    def line_number_area_paint_event(self, event) -> None:
        painter = QPainter(self._line_numbers)
        painter.fillRect(event.rect(), self._gutter_bg)
        painter.setPen(self._gutter_border)
        painter.drawLine(self._line_numbers.width() - 1, event.rect().top(), self._line_numbers.width() - 1, event.rect().bottom())
        block = self.firstVisibleBlock()
        block_number = block.blockNumber()
        top = self.blockBoundingGeometry(block).translated(self.contentOffset()).top()
        bottom = top + self.blockBoundingRect(block).height()
        painter.setPen(self._line_color)
        painter.setFont(self.font())
        height = self.fontMetrics().height()
        while block.isValid() and top <= event.rect().bottom():
            if block.isVisible() and bottom >= event.rect().top():
                painter.drawText(0, int(top), self._line_numbers.width() - scaling.scaled(12), height, Qt.AlignRight | Qt.AlignVCenter, str(block_number + 1))
            block = block.next()
            top = bottom
            bottom = top + self.blockBoundingRect(block).height()
            block_number += 1
        painter.end()

    def _highlight_current_line(self) -> None:
        if self.isReadOnly():
            self.setExtraSelections([])
            return
        selection = QTextEdit.ExtraSelection()
        selection.format.setBackground(self._line_highlight)
        selection.format.setProperty(QTextFormat.FullWidthSelection, True)
        selection.cursor = self.textCursor()
        selection.cursor.clearSelection()
        self.setExtraSelections([selection])


class ModuleButton(QPushButton):
    '''三段式模块切换按钮：上行模块名，下行适用文种；选中态用模块主色填充。'''

    def __init__(self, module: Module, parent: Optional[QWidget]=None):
        super().__init__(parent)
        self.setObjectName('ModuleBtn')
        self.setCheckable(True)
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumWidth(scaling.scaled(172))
        self.setFixedHeight(scaling.scaled(58))
        self.setToolTip(module.label)
        self.module_key = module.key
        self._layout = QVBoxLayout(self)
        self._layout.setContentsMargins(scaling.scaled(16), scaling.scaled(7), scaling.scaled(16), scaling.scaled(7))
        self._layout.setSpacing(1)
        self.name_label = QLabel(module.short_label, self)
        self.caption_label = QLabel(module.caption, self)
        for label in self.name_label, self.caption_label:
            label.setAttribute(Qt.WA_TransparentForMouseEvents, True)
        self._layout.addWidget(self.name_label)
        self._layout.addWidget(self.caption_label)
        self.toggled.connect(self._sync_colors)
        self._sync_colors(False)

    def set_scale(self, scale: float=None) -> None:
        '''按新缩放系数调整模块按钮宽高、内边距与文字大小。'''

        self.setMinimumWidth(scaling.scaled(172, scale))
        self.setFixedHeight(scaling.scaled(58, scale))
        self._layout.setContentsMargins(scaling.scaled(16, scale), scaling.scaled(7, scale), scaling.scaled(16, scale), scaling.scaled(7, scale))
        self._sync_colors(self.isChecked())

    def _sync_colors(self, checked: bool) -> None:
        name_size = scaling.scaled_font_size(14)
        caption_size = scaling.scaled_font_size(11)
        if checked:
            self.name_label.setStyleSheet(f'color: #FFFFFF; font-size: {name_size}px; font-weight: 700; background: transparent;')
            self.caption_label.setStyleSheet(f'color: rgba(255, 255, 255, 0.86); font-size: {caption_size}px; background: transparent;')
            return
        self.name_label.setStyleSheet(f'color: #1F2A37; font-size: {name_size}px; font-weight: 600; background: transparent;')
        self.caption_label.setStyleSheet(f'color: #7A8595; font-size: {caption_size}px; background: transparent;')


class Card(QFrame):
    '''白底圆角卡片：add_header 返回标题行布局，便于在右侧追加小按钮。'''

    def __init__(self, parent: Optional[QWidget]=None):
        super().__init__(parent)
        self.setObjectName('Card')
        self.body = QVBoxLayout(self)
        self.body.setContentsMargins(scaling.scaled(16), scaling.scaled(14), scaling.scaled(16), scaling.scaled(14))
        self.body.setSpacing(scaling.scaled(10))
        self._header_rows = []

    def set_scale(self, scale: float=None) -> None:
        self.body.setContentsMargins(scaling.scaled(16, scale), scaling.scaled(14, scale), scaling.scaled(16, scale), scaling.scaled(14, scale))
        self.body.setSpacing(scaling.scaled(10, scale))
        for row in self._header_rows:
            row.setSpacing(scaling.scaled(8, scale))

    def add_header(self, title: str, hint: str='') -> QHBoxLayout:
        row = QHBoxLayout()
        row.setSpacing(scaling.scaled(8))
        title_label = QLabel(title)
        title_label.setObjectName('CardTitle')
        row.addWidget(title_label)
        if hint:
            hint_label = QLabel(hint)
            hint_label.setObjectName('Hint')
            row.addWidget(hint_label)
        row.addStretch(1)
        self.body.addLayout(row)
        self._header_rows.append(row)
        return row


