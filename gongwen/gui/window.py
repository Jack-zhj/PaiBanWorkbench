'''主窗口：三个平行模块可切换的排版工作台。

左侧编辑纯文本（键值行 + 正文流），右侧实时显示解析摘要与排版提示；
顶部三段式开关在「公文 / 汇报材料 / 标书」之间切换——切换即换整套版式、校验规则与示例，
底层调用的是模块注册表 `modules.switch()`，界面层不写死任何文体逻辑。
'''

from __future__ import annotations
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import (Dict, List, Optional)
from PyQt5.QtCore import (QEvent, QPoint, QSettings, Qt, QTimer)
from PyQt5.QtGui import (QColor, QKeySequence, QTextCursor)
from PyQt5.QtWidgets import (QAction, QActionGroup, QApplication, QButtonGroup, QFileDialog, QFrame, QHBoxLayout, QLabel, QLineEdit, QMainWindow, QMenu, QMenuBar, QMessageBox, QPushButton, QShortcut, QStatusBar, QTabWidget, QTextBrowser, QVBoxLayout, QWidget)
from .. import __version__
from ..fonts import FontResolver
from ..importer import (FILE_FILTER, SUPPORTED_SUFFIXES, load_document)
from ..modules import (DEFAULT_MODULE, available, get_module, switch as switch_module_global)
from ..parser import HINT_MODES, TABLE_MODES, parse_text, validate
from ..renderer import RenderResult, render
from . import scaling, theme
from .help import (analysis_html, empty_analysis_html, font_status_html, module_help_html, placeholder_for)
from .widgets import (Card, CodeEditor, ModuleButton)

def is_frozen() -> bool:
    '''是否为 PyInstaller 打包后的运行环境。'''

    return bool(getattr(sys, 'frozen', False))

def bundled_root() -> Optional[Path]:
    '''打包运行时内置资源的解包目录（PyInstaller 的 sys._MEIPASS）；源码运行返回 None。'''

    base = getattr(sys, '_MEIPASS', None)
    if base:
        return Path(base)

def project_root() -> Path:
    '''仓库根目录（gongwen/gui/window.py → 上三级）；打包后为 .exe 所在目录。'''

    if is_frozen():
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[2]

def examples_dir() -> Path:
    '''示例目录：打包内置资源 → 仓库内 examples/ → 当前工作目录下 examples/。'''

    candidates = []
    bundle = bundled_root()
    if bundle is not None:
        candidates.append(bundle / 'examples')
    candidates.extend((project_root() / 'examples', Path.cwd() / 'examples'))
    for candidate in candidates:
        if candidate.is_dir():
            return candidate
    return candidates[0]

def _is_writable_dir(path: Path) -> bool:
    '''尝试创建目录并写入探针文件，判断是否可写。'''

    try:
        path.mkdir(parents=True, exist_ok=True)
        probe = path / f'.write-test-{os.getpid()}'
        probe.write_bytes(b'')
        probe.unlink()
        return True
    except OSError:
        return False

def default_output_root() -> Path:
    '''默认输出根目录。

    源码运行：仓库根目录 / output。
    打包运行：优先 .exe 同级的 output\\（便携、便于「打开所在文件夹」）；
    安装目录不可写（如装在 Program Files）时回落到「文档\\排版工作台\\output」。
    '''

    if is_frozen():
        beside_exe = project_root() / 'output'
        if _is_writable_dir(beside_exe):
            return beside_exe
        return Path.home() / 'Documents' / '排版工作台' / 'output'
    return project_root() / 'output'

def preview_cache_dir() -> Path:
    '''预览文件临时目录：保存前的预览 docx 只写这里，不落在用户输出目录。'''

    return Path(tempfile.gettempdir()) / 'GongwenStudio' / 'preview'

def read_text_file(path) -> str:
    '''读文本文件：按 BOM 与 UTF-8 → GB18030 → Big5 → UTF-16 顺序回退，避免中文乱码。'''

    from ..importer import decode_text_bytes
    text, _warnings = decode_text_bytes(Path(path).read_bytes())
    return text

def display_path(path) -> str:
    '''界面里显示的路径：位于当前目录下时显示相对路径（如 output\\通知_排版.docx），否则原样返回。'''

    try:
        rel = os.path.relpath(str(path))
    except ValueError:
        return str(path)
    if rel.startswith('..'):
        return str(path)
    return rel

def open_in_system(path) -> None:
    target = str(path)
    if sys.platform == 'win32':
        os.startfile(target)
        return
    if sys.platform == 'darwin':
        subprocess.Popen(['open', target])
        return
    subprocess.Popen(['xdg-open', target])

def reveal_in_folder(path) -> None:
    target = Path(path)
    if sys.platform == 'win32':
        subprocess.Popen(['explorer', '/select,', str(target)])
        return
    open_in_system(target.parent)

HINT_KEY = 'import/headingMode'
HINT_MODE_LABELS = {'merge': '序数优先（推荐）', 'strict': '严格按原 Word 样式', 'off': '关闭样式映射'}
TABLE_KEY = 'import/tableWidthMode'
TABLE_MODE_LABELS = {'ratio': '按比例铺满版心（推荐）', 'exact': '保留原始绝对宽度', 'off': '忽略原表格列宽'}


def hint_mode() -> str:
    '''读取持久化的「标题层级映射」策略，默认 merge。'''

    try:
        value = str(QSettings('GongwenStudio', 'PaiBanWorkbench').value(HINT_KEY, 'merge'))
    except Exception:
        return 'merge'
    return value if value in HINT_MODES else 'merge'


def set_hint_mode(value: str) -> None:
    try:
        QSettings('GongwenStudio', 'PaiBanWorkbench').setValue(HINT_KEY, value if value in HINT_MODES else 'merge')
    except Exception:
        pass


def table_width_mode() -> str:
    '''读取持久化的「原表格列宽」策略，默认 ratio。'''

    try:
        value = str(QSettings('GongwenStudio', 'PaiBanWorkbench').value(TABLE_KEY, 'ratio'))
    except Exception:
        return 'ratio'
    return value if value in TABLE_MODES else 'ratio'


def set_table_width_mode(value: str) -> None:
    try:
        QSettings('GongwenStudio', 'PaiBanWorkbench').setValue(TABLE_KEY, value if value in TABLE_MODES else 'ratio')
    except Exception:
        pass


class MainWindow(QMainWindow):
    APP_TITLE = f'排版工作台 v{__version__}'
    def __init__(self, output_dir: Optional[Path]=None, preview_dir: Optional[Path]=None):
        super().__init__()
        self._output_dir_override = Path(output_dir) if output_dir else None
        self._preview_dir_override = Path(preview_dir) if preview_dir else None
        self.source_path = None
        self.output_manual = False
        self.last_output = None
        self.last_result = None
        self.last_preview_result = None
        self.last_preview_docx = None
        self.preview_document = None
        self.preview_valid = False
        self.preview_window = None
        self.last_preview_elapsed_ms = 0.0
        self._preview_meta = ''
        self.active_key = DEFAULT_MODULE
        self._warnings = []
        self._auto_key = DEFAULT_MODULE
        self._last_doc = None
        self._last_tips = []
        self._layout_scales = []
        self._cards = []
        self._scale_actions = {}
        self._heading_hints = {}
        self._hint_mode = hint_mode()
        self._hint_actions = {}
        self._table_hints = []
        self._table_mode = table_width_mode()
        self._table_actions = {}
        self.setWindowTitle(self.APP_TITLE)
        scaling.set_scale(scaling.preferred_scale())
        self.setAcceptDrops(True)
        self._build_ui()
        self._setup_scale_menu()
        self._setup_import_menu()
        self._apply_window_geometry(initial=True)
        self._connect_screen_signals()
        self._debounce = QTimer(self)
        self._debounce.setSingleShot(True)
        self._debounce.setInterval(220)
        self._debounce.timeout.connect(self.refresh_analysis)
        self.editor.textChanged.connect(self._on_text_changed)
        self.switch_module(switch_module_global(DEFAULT_MODULE).key, announce=False)
        self.font_view.setHtml(font_status_html(FontResolver()))

    def _make_browser(self) -> QTextBrowser:
        view = QTextBrowser()
        view.setOpenLinks(False)
        view.setFrameShape(QFrame.NoFrame)
        return view

    def _reg_layout(self, layout, margins=None, spacing=None):
        '''登记布局的基准边距/间距，便于分辨率变化时统一重算。'''

        if margins is not None:
            layout.setContentsMargins(*(scaling.scaled(v) for v in margins))
        if spacing is not None:
            layout.setSpacing(scaling.scaled(spacing))
        self._layout_scales.append((layout, margins, spacing))
        return layout

    def _build_ui(self) -> None:
        root = QWidget()
        root.setObjectName('Root')
        self.setCentralWidget(root)
        outer = QVBoxLayout(root)
        self._reg_layout(outer, (0, 0, 0, 0), 0)
        top = QFrame()
        top.setObjectName('TopBar')
        top_layout = QHBoxLayout(top)
        self._reg_layout(top_layout, (20, 12, 20, 12), 14)
        brand = QVBoxLayout()
        self._reg_layout(brand, None, 2)
        title_row = QHBoxLayout()
        self._reg_layout(title_row, None, 8)
        title = QLabel('排版工作台')
        title.setObjectName('AppTitle')
        version = QLabel(f'v{__version__}')
        version.setObjectName('VersionTag')
        title_row.addWidget(title)
        title_row.addWidget(version, 0, Qt.AlignVCenter)
        title_row.addStretch(1)
        subtitle = QLabel('公文 · 汇报材料 · 标书 —— 三个平行模块，切换即换整套版式')
        subtitle.setObjectName('AppSub')
        brand.addLayout(title_row)
        brand.addWidget(subtitle)
        top_layout.addLayout(brand)
        top_layout.addStretch(1)
        switch_box = QHBoxLayout()
        self._reg_layout(switch_box, None, 10)
        self.module_group = QButtonGroup(self)
        self.module_group.setExclusive(True)
        self.module_buttons = {}
        for module in available():
            button = ModuleButton(module)
            button.clicked.connect((lambda _checked=False, key=module.key: self.switch_module(key)))
            self.module_group.addButton(button)
            switch_box.addWidget(button)
            self.module_buttons[module.key] = button
        top_layout.addLayout(switch_box)
        outer.addWidget(top)
        desc_row = QWidget()
        desc_layout = QHBoxLayout(desc_row)
        self._reg_layout(desc_layout, (18, 10, 18, 0), 8)
        self.desc_label = QLabel('')
        self.desc_label.setObjectName('TopDesc')
        desc_layout.addWidget(self.desc_label)
        desc_layout.addStretch(1)
        outer.addWidget(desc_row)
        content = QWidget()
        content_layout = QHBoxLayout(content)
        self._reg_layout(content_layout, (16, 10, 16, 12), 12)
        outer.addWidget(content, 1)
        left_card = Card()
        self._cards.append(left_card)
        header_row = left_card.add_header('输入内容', '键值行 + 正文流，空行忽略')
        self.open_btn = QPushButton('导入文件…')
        self.open_btn.setObjectName('SmallBtn')
        self.open_btn.setToolTip('导入 .doc / .docx / .txt / .md 文件并重新排版')
        self.open_btn.clicked.connect(self.choose_text_file)
        self.sample_btn = QPushButton('载入示例')
        self.sample_btn.setObjectName('SmallBtn')
        self.sample_btn.setToolTip('载入当前模块的示例文本')
        self.sample_btn.clicked.connect(self.show_sample_menu)
        self.clear_btn = QPushButton('清空')
        self.clear_btn.setObjectName('SmallBtn')
        self.clear_btn.clicked.connect(self.clear_text)
        for button in self.open_btn, self.sample_btn, self.clear_btn:
            header_row.addWidget(button)
        self.editor = CodeEditor()
        left_card.body.addWidget(self.editor, 1)
        meta_row = QHBoxLayout()
        self._reg_layout(meta_row, None, 8)
        self.meta_left = QLabel('0 行 · 0 字')
        self.meta_left.setObjectName('Hint')
        self.detect_btn = QPushButton('等待输入')
        self.detect_btn.setObjectName('DetectBtn')
        self.detect_btn.setProperty('state', 'idle')
        self.detect_btn.clicked.connect(self._on_detect_clicked)
        self.module_badge = QLabel('当前模块：公文')
        self.module_badge.setObjectName('Hint')
        meta_row.addWidget(self.meta_left)
        meta_row.addSpacing(4)
        meta_row.addWidget(self.detect_btn)
        meta_row.addStretch(1)
        meta_row.addWidget(self.module_badge)
        left_card.body.addLayout(meta_row)
        content_layout.addWidget(left_card, 1)
        right_col = QWidget()
        right_col.setFixedWidth(scaling.scaled(440))
        self._right_col = right_col
        right_layout = QVBoxLayout(right_col)
        self._reg_layout(right_layout, (0, 0, 0, 0), 12)
        out_card = Card()
        self._cards.append(out_card)
        out_card.add_header('排版与导出', '先预览效果，确认后再保存')
        flow_hint = QLabel('① 生成效果预览 → ② 在预览窗口确认 → ③ 保存 / 导出到目标位置')
        flow_hint.setObjectName('Hint')
        flow_hint.setWordWrap(True)
        out_card.body.addWidget(flow_hint)
        path_row = QHBoxLayout()
        self._reg_layout(path_row, None, 6)
        dest_label = QLabel('保存到')
        dest_label.setObjectName('Hint')
        self.output_edit = QLineEdit()
        self.output_edit.setPlaceholderText('保存位置（.docx）')
        self.output_edit.setToolTip('点击「保存 / 导出」时的默认位置，可在保存对话框里更改')
        self.output_edit.textEdited.connect(self._on_output_edited)
        self.browse_btn = QPushButton('浏览…')
        self.browse_btn.setObjectName('SmallBtn')
        self.browse_btn.setToolTip('选择默认保存位置')
        self.browse_btn.clicked.connect(self.choose_output_path)
        path_row.addWidget(dest_label)
        path_row.addWidget(self.output_edit, 1)
        path_row.addWidget(self.browse_btn)
        out_card.body.addLayout(path_row)
        self.primary_btn = QPushButton('① 生成效果预览   Ctrl+Enter')
        self.primary_btn.setObjectName('PrimaryBtn')
        self.primary_btn.setCursor(Qt.PointingHandCursor)
        self.primary_btn.setToolTip('只在临时目录生成预览文件并打开预览窗口，不会写入保存位置')
        self.primary_btn.clicked.connect(self.preview)
        out_card.body.addWidget(self.primary_btn)
        preview_links = QHBoxLayout()
        self._reg_layout(preview_links, None, 6)
        self.view_preview_btn = QPushButton('查看预览窗口')
        self.view_preview_btn.setObjectName('LinkBtn')
        self.view_preview_btn.setEnabled(False)
        self.view_preview_btn.clicked.connect(self.show_preview_window)
        self.open_preview_btn = QPushButton('用 Word/WPS 打开预览文件')
        self.open_preview_btn.setObjectName('LinkBtn')
        self.open_preview_btn.setEnabled(False)
        self.open_preview_btn.clicked.connect(self.open_preview_file)
        preview_links.addWidget(self.view_preview_btn)
        preview_links.addWidget(self.open_preview_btn)
        preview_links.addStretch(1)
        out_card.body.addLayout(preview_links)
        self.save_btn = QPushButton('② 保存 / 导出文档…')
        self.save_btn.setObjectName('SaveBtn')
        self.save_btn.setCursor(Qt.PointingHandCursor)
        self.save_btn.setEnabled(False)
        self.save_btn.setToolTip('先完成预览；点击后选择位置，把预览结果保存为 .docx')
        self.save_btn.clicked.connect(self._on_save_clicked)
        out_card.body.addWidget(self.save_btn)
        self.result_label = QLabel('')
        self.result_label.setObjectName('ResultLine')
        self.result_label.setWordWrap(True)
        self.result_label.setVisible(False)
        out_card.body.addWidget(self.result_label)
        action_row = QHBoxLayout()
        self._reg_layout(action_row, None, 6)
        self.open_doc_btn = QPushButton('打开已保存文档')
        self.open_doc_btn.setObjectName('LinkBtn')
        self.open_doc_btn.setEnabled(False)
        self.open_doc_btn.clicked.connect((lambda: self._open_output(reveal=False)))
        self.open_dir_btn = QPushButton('打开所在文件夹')
        self.open_dir_btn.setObjectName('LinkBtn')
        self.open_dir_btn.setEnabled(False)
        self.open_dir_btn.clicked.connect((lambda: self._open_output(reveal=True)))
        action_row.addWidget(self.open_doc_btn)
        action_row.addWidget(self.open_dir_btn)
        action_row.addStretch(1)
        out_card.body.addLayout(action_row)
        right_layout.addWidget(out_card)
        info_card = Card()
        self._cards.append(info_card)
        info_header = info_card.add_header('解析与说明')
        self.font_refresh_btn = QPushButton('重新检测字体')
        self.font_refresh_btn.setObjectName('GhostBtn')
        self.font_refresh_btn.clicked.connect(self.refresh_fonts)
        info_header.addWidget(self.font_refresh_btn)
        self.tabs = QTabWidget()
        self.tabs.setObjectName('InfoTabs')
        self.tabs.setDocumentMode(True)
        self.analysis_view = self._make_browser()
        self.help_view = self._make_browser()
        self.font_view = self._make_browser()
        self.tabs.addTab(self.analysis_view, '检查结果')
        self.tabs.addTab(self.help_view, '模块说明')
        self.tabs.addTab(self.font_view, '字体状态')
        info_card.body.addWidget(self.tabs, 1)
        right_layout.addWidget(info_card, 1)
        content_layout.addWidget(right_col)
        bar = QStatusBar()
        self.setStatusBar(bar)
        self.status_label = QLabel('就绪')
        bar.addWidget(self.status_label, 1)
        self.status_module = QLabel('')
        bar.addPermanentWidget(self.status_module)
        self._submit_shortcut = QShortcut(QKeySequence('Ctrl+Return'), self)
        self._submit_shortcut.activated.connect(self.preview)

    def _setup_scale_menu(self) -> None:
        '''右上角「视图 → 界面缩放」：默认自动，可手动覆盖并持久化。'''

        view_menu = self.menuBar().addMenu('视图(&V)')
        scale_menu = view_menu.addMenu('界面缩放')
        self._scale_group = QActionGroup(self)
        self._scale_group.setExclusive(True)
        auto_action = scale_menu.addAction('自动（按屏幕分辨率）')
        auto_action.setCheckable(True)
        auto_action.setData(scaling.AUTO)
        self._scale_group.addAction(auto_action)
        self._scale_actions[scaling.AUTO] = auto_action
        for value in scaling.MANUAL_OPTIONS:
            key = f'{value:.2f}'
            action = scale_menu.addAction(f'{int(round(value * 100))}%')
            action.setCheckable(True)
            action.setData(key)
            self._scale_group.addAction(action)
            self._scale_actions[key] = action
        self._scale_group.triggered.connect(self._on_scale_action)
        self._sync_scale_menu()

    def _sync_scale_menu(self) -> None:
        mode = scaling.scale_mode()
        if mode not in self._scale_actions:
            mode = scaling.AUTO
        self._scale_actions[mode].setChecked(True)

    def _on_scale_action(self, action) -> None:
        scaling.set_scale_mode(str(action.data()))
        self.apply_scale(scaling.preferred_scale())

    def _setup_import_menu(self) -> None:
        '''「导入 → 标题层级映射 / 原表格列宽」：两项导入策略的选择，均持久化。'''

        import_menu = self.menuBar().addMenu('导入(&I)')
        heading_menu = import_menu.addMenu('标题层级映射')
        self._hint_group = QActionGroup(self)
        self._hint_group.setExclusive(True)
        for mode in HINT_MODES:
            action = heading_menu.addAction(HINT_MODE_LABELS[mode])
            action.setCheckable(True)
            action.setData(mode)
            self._hint_group.addAction(action)
            self._hint_actions[mode] = action
        self._hint_group.triggered.connect(self._on_hint_action)
        self._sync_hint_menu()
        column_menu = import_menu.addMenu('原表格列宽')
        self._table_group = QActionGroup(self)
        self._table_group.setExclusive(True)
        for mode in TABLE_MODES:
            action = column_menu.addAction(TABLE_MODE_LABELS[mode])
            action.setCheckable(True)
            action.setData(mode)
            self._table_group.addAction(action)
            self._table_actions[mode] = action
        self._table_group.triggered.connect(self._on_table_action)
        self._sync_table_menu()

    def _sync_hint_menu(self) -> None:
        mode = self._hint_mode if self._hint_mode in self._hint_actions else 'merge'
        self._hint_actions[mode].setChecked(True)

    def _on_hint_action(self, action) -> None:
        self._hint_mode = str(action.data())
        set_hint_mode(self._hint_mode)
        self._invalidate_preview()
        self.refresh_analysis()
        self.status_label.setText(f'标题层级映射已切换为「{HINT_MODE_LABELS[self._hint_mode]}」，请重新生成效果预览')

    def _sync_table_menu(self) -> None:
        mode = self._table_mode if self._table_mode in self._table_actions else 'ratio'
        self._table_actions[mode].setChecked(True)

    def _on_table_action(self, action) -> None:
        self._table_mode = str(action.data())
        set_table_width_mode(self._table_mode)
        self._invalidate_preview()
        self.refresh_analysis()
        self.status_label.setText(f'原表格列宽已切换为「{TABLE_MODE_LABELS[self._table_mode]}」，请重新生成效果预览')

    def _table_notes(self, text: str) -> List[str]:
        '''返回当前列宽策略与命中表格数的说明（显示在「检查结果」）。'''

        if not self._table_hints or self._table_mode == 'off':
            return []
        lines = {line.strip() for line in text.splitlines()}
        hit = 0
        for hint in self._table_hints:
            key = getattr(hint, 'key', '')
            if not key:
                continue
            cells = key.split('|')
            row = '| ' + ' | '.join(cells) + ' |'
            if row in lines:
                hit += 1
        if not hit:
            return []
        return [f'已按原 Word 表格列宽识别 {hit} 个表格（策略：{TABLE_MODE_LABELS[self._table_mode]}），可在「导入 → 原表格列宽」切换。']

    def _hint_notes(self, text: str) -> List[str]:
        '''返回当前映射策略与命中标题数的说明（显示在「检查结果」）。'''

        if not self._heading_hints or self._hint_mode == 'off':
            return []
        lines = {line.strip() for line in text.splitlines()}
        hit = sum(1 for key in self._heading_hints if key in lines)
        if not hit:
            return []
        return [f'已按原 Word 标题样式识别 {hit} 个标题（策略：{HINT_MODE_LABELS[self._hint_mode]}），可在「导入 → 标题层级映射」切换。']

    def _connect_screen_signals(self) -> None:
        app = QApplication.instance()
        if app is None:
            return
        screen = app.primaryScreen()
        if screen is None:
            return
        for signal_name in ('geometryChanged', 'availableGeometryChanged', 'logicalDotsPerInchChanged'):
            signal = getattr(screen, signal_name, None)
            if signal is not None:
                try:
                    signal.connect(self._on_screen_changed)
                except Exception:
                    pass
        screen_added = getattr(app, 'screenAdded', None)
        if screen_added is not None:
            try:
                screen_added.connect(self._on_screen_changed)
            except Exception:
                pass

    def _on_screen_changed(self, *_args) -> None:
        if scaling.scale_mode() == scaling.AUTO:
            self.apply_scale(scaling.auto_scale())

    def changeEvent(self, event) -> None:
        super().changeEvent(event)
        dpi_change = getattr(QEvent, 'DevicePixelRatioChange', -1)
        screen_change = getattr(QEvent, 'ScreenChange', -1)
        if event.type() in (dpi_change, screen_change) and scaling.scale_mode() == scaling.AUTO:
            self.apply_scale(scaling.auto_scale())

    def _apply_window_geometry(self, initial: bool=False) -> None:
        avail_w, avail_h = scaling.available_size()
        min_w = min(scaling.scaled(1080), max(320, avail_w - 24))
        min_h = min(scaling.scaled(700), max(240, avail_h - 40))
        self.setMinimumSize(min_w, min_h)
        if initial:
            target_w = min(scaling.scaled(1260), max(min_w, int(avail_w * 0.92)))
            target_h = min(scaling.scaled(830), max(min_h, int(avail_h * 0.90)))
            self.resize(target_w, target_h)
        elif self.width() > avail_w or self.height() > avail_h:
            self.resize(min(self.width(), max(min_w, avail_w - 12)), min(self.height(), max(min_h, avail_h - 36)))

    def _apply_scale_values(self, value: float) -> None:
        self.setStyleSheet(theme.build_qss(self.active_key, value))
        for layout, margins, spacing in self._layout_scales:
            if margins is not None:
                layout.setContentsMargins(*(scaling.scaled(v, value) for v in margins))
            if spacing is not None:
                layout.setSpacing(scaling.scaled(spacing, value))
        self._right_col.setFixedWidth(scaling.scaled(440, value))
        for button in self.module_buttons.values():
            button.set_scale(value)
        self.editor.set_scale(value)
        for card in self._cards:
            card.set_scale(value)
        self._apply_window_geometry(initial=False)
        preview = getattr(self, 'preview_window', None)
        if preview is not None:
            preview.apply_scale(value)

    def apply_scale(self, scale: float=None) -> float:
        '''按目标系数刷新全局字体、QSS、布局边距与全部固定控件尺寸；屏幕放不下时自动收敛。'''

        value = scaling.set_scale(scale if scale is not None else scaling.preferred_scale())
        for _ in range(2):
            self._apply_scale_values(value)
            self.layout().activate()
            hint = self.minimumSizeHint()
            avail_w, avail_h = scaling.available_size()
            if hint.width() <= avail_w and hint.height() <= avail_h:
                break
            shrink = min(avail_w / max(1, hint.width()), avail_h / max(1, hint.height())) * 0.97
            fitted = round(max(scaling.MIN_SCALE, value * shrink), 2)
            if fitted >= value - 0.001:
                break
            value = scaling.set_scale(fitted)
        self._sync_scale_menu()
        return value

    def switch_module(self, key: str, *, announce: bool=True) -> None:
        '''切换当前模块：按钮选中态、主题主色、占位示例、模块说明、默认输出名一起换。'''

        module = switch_module_global(key)
        self.active_key = module.key
        for module_key, button in self.module_buttons.items():
            button.setChecked(module_key == module.key)
        self.setStyleSheet(theme.build_qss(module.key))
        _, _, tint = theme.accent_for(module.key)
        self.editor.set_highlight_color(QColor(tint))
        self.editor.setPlaceholderText(placeholder_for(module))
        self.desc_label.setText(f'{module.short_label}　{module.intro}')
        self.module_badge.setText(f'当前模块：{module.short_label}')
        self.status_module.setText(f'模块：{module.short_label}')
        self.help_view.setHtml(module_help_html(module))
        self._reset_preview()
        if not self.output_manual:
            self._apply_default_output()
        self._warnings = []
        self.result_label.setVisible(False)
        if announce:
            self.status_label.setText(f'已切换到「{module.short_label}」模块：{module.intro}')
        self.refresh_analysis()

    def _output_dir(self) -> Path:
        if self._output_dir_override is not None:
            return self._output_dir_override
        root = project_root()
        if not is_frozen():
            if (root / 'examples').is_dir():
                return root / 'output'
        return default_output_root()

    def default_output_path(self) -> Path:
        module = get_module(self.active_key)
        name = f'{self.source_path.stem}_排版.docx' if self.source_path else f'{module.short_label}_排版.docx'
        return self._output_dir() / name

    def _apply_default_output(self) -> None:
        shown = display_path(self.default_output_path())
        self.output_edit.setText(shown)
        self.output_edit.setCursorPosition(0)
        self.output_edit.setToolTip(str(self.default_output_path()))

    def _resolve_output_path(self) -> Path:
        raw = self.output_edit.text().strip()
        out = Path(raw) if raw else self.default_output_path()
        if out.suffix.lower() != '.docx':
            out = out.with_suffix('.docx') if out.suffix else Path(str(out) + '.docx')
        return out

    def _on_output_edited(self, text: str) -> None:
        self.output_manual = True
        self.output_edit.setToolTip(text.strip())

    def choose_output_path(self) -> None:
        start = self._resolve_output_path()
        path, _ = QFileDialog.getSaveFileName(self, '选择输出位置', str(start), 'Word 文档 (*.docx);;所有文件 (*)')
        if not path:
            return
        if not path.lower().endswith('.docx'):
            path += '.docx'
        self.output_edit.setText(path)
        self.output_edit.setToolTip(path)
        self.output_manual = True

    def _on_text_changed(self) -> None:
        self._warnings = []
        self._invalidate_preview()
        self._debounce.start()

    def _update_counts(self, text: str) -> None:
        if not text:
            self.meta_left.setText('0 行 · 0 字')
            return
        lines = text.count('\n') + 1
        chars = len(re.sub('\\s', '', text))
        self.meta_left.setText(f'{lines} 行 · {chars} 字')

    def _set_detect_state(self, state: str, text: str, clickable: bool) -> None:
        self.detect_btn.setText(text)
        self.detect_btn.setProperty('state', state)
        self.detect_btn.setCursor(Qt.PointingHandCursor if clickable else Qt.ArrowCursor)
        self.detect_btn.style().unpolish(self.detect_btn)
        self.detect_btn.style().polish(self.detect_btn)

    def _on_detect_clicked(self) -> None:
        if self.detect_btn.property('state') == 'diff':
            if self._auto_key != self.active_key:
                self.switch_module(self._auto_key)

    def refresh_analysis(self) -> None:
        '''重新解析编辑器里的文本：摘要 + 校验提示 + 自动识别一致性，全部显示在「检查结果」。'''

        module = get_module(self.active_key)
        text = self.editor.toPlainText()
        self._update_counts(text)
        if not text.strip():
            self._last_doc, self._last_tips, self._auto_key = None, [], module.key
            self.analysis_view.setHtml(empty_analysis_html(module))
            self.primary_btn.setEnabled(False)
            self._set_detect_state('idle', '等待输入', False)
            return
        self.primary_btn.setEnabled(True)
        doc = parse_text(text, genre=module.key, heading_hints=self._heading_hints, hint_mode=self._hint_mode, table_hints=self._table_hints, table_mode=self._table_mode)
        auto_module = get_module(parse_text(text).genre)
        tips = validate(doc)
        notes = self._hint_notes(text) + self._table_notes(text)
        if auto_module.key != module.key:
            notes.append(f'已按所选模块「{module.short_label}」排版；工具自动识别为「{auto_module.short_label}」（文本内容或「文体：」声明与当前模块不同），可点下方提示或上方按钮切换。')
            self._set_detect_state('diff', f'内容更像「{auto_module.short_label}」· 点此切换', True)
        else:
            self._set_detect_state('ok', f'识别一致 · {module.short_label}', False)
        self._last_doc, self._last_tips, self._auto_key = doc, tips, auto_module.key
        self.analysis_view.setHtml(analysis_html(doc, module, tips, notes, self._warnings))

    def choose_text_file(self) -> None:
        start_dir = self.source_path.parent if self.source_path else examples_dir()
        path, _ = QFileDialog.getOpenFileName(self, '导入文件（支持 doc / docx / txt / md）', str(start_dir), FILE_FILTER)
        if path:
            self.open_text_file(Path(path))

    def open_text_file(self, path) -> bool:
        path = Path(path)
        if not path.is_file():
            QMessageBox.warning(self, '找不到文件', f'文件不存在：\n{path}')
            return False
        try:
            suffix = path.suffix.lower()
            if suffix in ('.doc', '.docx') or suffix not in ('.txt', '.md'):
                import_dir = preview_cache_dir() / 'imported'
                shutil.rmtree(import_dir, ignore_errors=True)
                result = load_document(path, image_dir=import_dir, use_styles=(self._hint_mode != 'off'), keep_columns=(self._table_mode != 'off'))
                text = result.text
                warnings = list(result.warnings)
                if result.image_count:
                    warnings.append(f'已从原文档提取 {result.image_count} 张图片，并以 [图片：路径] 指令保留在正文中。')
                if result.heading_count and self._hint_mode != 'off':
                    warnings.append(f'已按原 Word 标题样式识别 {result.heading_count} 个标题（策略：{HINT_MODE_LABELS[self._hint_mode]}），可在「导入 → 标题层级映射」切换。')
                if result.table_count and self._table_mode != 'off':
                    warnings.append(f'已读取 {result.table_count} 个原表格的列宽（策略：{TABLE_MODE_LABELS[self._table_mode]}），可在「导入 → 原表格列宽」切换。')
                kind_note = {'docx': 'Word (.docx)', 'doc': 'Word 97-2003 (.doc)', 'txt': '文本'}.get(result.kind, '文档')
                hints = result.heading_hints
                col_hints = result.table_hints
            else:
                text = read_text_file(path)
                warnings = []
                kind_note = '文本'
                hints = {}
                col_hints = []
        except (OSError, ValueError, KeyError, ImportError) as exc:
            QMessageBox.warning(self, '无法读取', f'读取文件失败：\n{path}\n\n{exc}')
            return False
        self.load_text(text, source=path, warnings=warnings, heading_hints=hints, table_hints=col_hints)
        self.status_label.setText(f'已导入{kind_note}：{path.name}（可直接点击排版生成新 Word 文档）')
        return True

    def load_text(self, text: str, source: Optional[Path]=None, warnings: Optional[List[str]]=None, heading_hints: Optional[Dict[str, str]]=None, table_hints=None) -> None:
        self._debounce.stop()
        self._reset_preview()
        self.source_path = Path(source) if source else None
        self.output_manual = False
        self._warnings = list(warnings or [])
        self._heading_hints = dict(heading_hints or {})
        self._table_hints = list(table_hints or [])
        self.result_label.setVisible(False)
        self.open_doc_btn.setEnabled(False)
        self.open_dir_btn.setEnabled(False)
        self.last_output = None
        self.editor.setPlainText(text)
        self._debounce.stop()
        self.editor.moveCursor(QTextCursor.Start)
        self._apply_default_output()
        self._update_window_title()
        self.refresh_analysis()

    def _update_window_title(self) -> None:
        if self.source_path:
            self.setWindowTitle(f'{self.source_path.name} — {self.APP_TITLE}')
            return
        self.setWindowTitle(self.APP_TITLE)

    def sample_names(self) -> List[str]:
        return list(get_module(self.active_key).samples)

    def load_sample(self, name: str) -> bool:
        path = examples_dir() / name
        if not path.is_file():
            QMessageBox.warning(self, '示例缺失', f'找不到示例文件：\n{path}')
            return False
        self.open_text_file(path)
        self.status_label.setText(f'已载入示例：{name}')
        return True

    def show_sample_menu(self) -> None:
        names = self.sample_names()
        menu = QMenu(self)
        for name in names:
            action = menu.addAction(name)
            action.triggered.connect((lambda _checked=False, sample=name: self.load_sample(sample)))
        if not names:
            action = menu.addAction('（本模块暂无示例）')
            action.setEnabled(False)
        menu.exec_(self.sample_btn.mapToGlobal(QPoint(0, self.sample_btn.height() + 2)))

    def clear_text(self) -> None:
        self._debounce.stop()
        self._reset_preview()
        self.source_path = None
        self.output_manual = False
        self._warnings = []
        self._heading_hints = {}
        self._table_hints = []
        self.result_label.setVisible(False)
        self.open_doc_btn.setEnabled(False)
        self.open_dir_btn.setEnabled(False)
        self.last_output = None
        self.editor.clear()
        self._debounce.stop()
        self._apply_default_output()
        self._update_window_title()
        self.refresh_analysis()
        self.status_label.setText('已清空输入')

    def _preview_dir(self) -> Path:
        return self._preview_dir_override or preview_cache_dir()

    def _reset_preview(self) -> None:
        '''丢弃当前预览（切换模块 / 载入新文本 / 清空时调用），关闭预览窗口与保存入口。'''

        self.preview_valid = False
        self.last_preview_result = None
        self.last_preview_docx = None
        self.preview_document = None
        self._preview_meta = ''
        if self.preview_window is not None:
            try:
                self.preview_window.close()
            except Exception:
                pass
            self.preview_window = None
        if hasattr(self, 'save_btn'):
            self.save_btn.setEnabled(False)
            self.view_preview_btn.setEnabled(False)
            self.open_preview_btn.setEnabled(False)
        if hasattr(self, 'result_label'):
            self.result_label.setVisible(False)

    def _invalidate_preview(self) -> None:
        '''编辑内容变化后旧预览失效：禁用保存，提示重新预览。'''

        if self.last_preview_docx is None and not self.preview_valid:
            return
        had_preview = self.last_preview_docx is not None
        self.preview_valid = False
        if hasattr(self, 'save_btn'):
            self.save_btn.setEnabled(False)
        if self.preview_window is not None:
            self.preview_window.set_stale(True)
        if had_preview and hasattr(self, 'result_label'):
            self.result_label.setText('内容已修改 · 请重新点击「生成效果预览」后再保存')
            self.result_label.setVisible(True)
        self.status_label.setText('内容已修改，请重新生成效果预览')

    def preview(self) -> Optional[RenderResult]:
        '''按当前模块排版，只写入临时预览文件并打开效果预览窗口；不会写入保存位置。

        返回渲染结果（失败返回 None 并在界面提示）。
        '''

        text = self.editor.toPlainText()
        if not text.strip():
            self.status_label.setText('请先在左侧输入内容，或点「导入文件」「载入示例」')
            return
        module = get_module(self.active_key)
        try:
            doc = parse_text(text, genre=module.key, heading_hints=self._heading_hints, hint_mode=self._hint_mode, table_hints=self._table_hints, table_mode=self._table_mode)
        except Exception as exc:
            QMessageBox.critical(self, '预览失败', f'解析内容时出现错误：\n{exc}')
            self.status_label.setText(f'预览失败：{exc}')
        directory = self._preview_dir()
        try:
            directory.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            QMessageBox.warning(self, '无法生成预览', f'无法创建预览临时目录：\n{directory}\n\n{exc}')
            self.status_label.setText('预览失败：无法创建临时目录')
        stem = self.source_path.stem if self.source_path else module.short_label
        candidates = [directory / f'{stem}_预览.docx'] + [directory / f'{stem}_预览_{index}.docx' for index in range(2, 6)]
        for old in directory.glob('*_预览*.docx'):
            if old not in candidates:
                try:
                    old.unlink()
                except OSError:
                    continue
        result = None
        elapsed_ms = 0.0
        last_error = None
        for candidate in candidates:
            try:
                started = time.perf_counter()
                result = render(doc, candidate, FontResolver())
                elapsed_ms = (time.perf_counter() - started) * 1000
            except PermissionError as exc:
                last_error = exc
                continue
            except Exception as exc:
                QMessageBox.critical(self, '预览失败', f'排版过程中出现错误：\n{exc}')
                self.status_label.setText(f'预览失败：{exc}')
                return
            break
        if result is None:
            QMessageBox.warning(self, '无法生成预览', f'预览文件可能正被 Word / WPS 占用，且无法写入新的预览文件：\n{directory}\n\n请关闭已打开的预览文档后重试。\n\n{last_error}')
            self.status_label.setText('预览失败：预览文件被占用')
            return
        preview_path = Path(result.path)
        preview_document = None
        build_error = None
        try:
            from .preview import build_preview
            preview_document = build_preview(preview_path)
        except Exception as exc:
            build_error = exc
        self.last_preview_result = result
        self.last_preview_docx = preview_path
        self.preview_document = preview_document
        self.preview_valid = True
        self.last_preview_elapsed_ms = elapsed_ms
        self._warnings = list(result.warnings)
        pages = len(preview_document.pages) if preview_document is not None else 0
        size_kb = preview_path.stat().st_size / 1024 if preview_path.exists() else 0.0
        if preview_document is not None:
            self._preview_meta = f'共 {pages} 页 · {result.paragraph_count} 段 · {elapsed_ms:.0f} ms'
            line = f'预览已生成 · {pages} 页 · {result.paragraph_count} 段 · {size_kb:.1f} KB · {elapsed_ms:.0f} ms'
        else:
            self._preview_meta = f'{result.paragraph_count} 段 · {size_kb:.1f} KB'
            line = f'预览已生成（{result.paragraph_count} 段 · {size_kb:.1f} KB）· 逐页视图不可用：{build_error}'
        self.result_label.setText(line)
        self.result_label.setToolTip(str(preview_path))
        self.result_label.setVisible(True)
        self.save_btn.setEnabled(True)
        self.view_preview_btn.setEnabled(True)
        self.open_preview_btn.setEnabled(True)
        self.refresh_analysis()
        suffix = f'（{len(result.warnings)} 条警告，见「检查结果」）' if result.warnings else ''
        self.status_label.setText(f'预览已生成，尚未保存：{preview_path}{suffix}')
        self.show_preview_window()
        return result

    def generate(self) -> Optional[RenderResult]:
        '''兼容旧调用：等价于 preview()（只生成临时预览，不直接写入保存位置）。'''

        return self.preview()

    def show_preview_window(self) -> None:
        '''打开或刷新效果预览窗口；没有可用预览时在状态栏提示。'''

        if self.last_preview_docx is None or not self.last_preview_docx.exists():
            self.status_label.setText('还没有可查看的预览，请先点击「生成效果预览」')
            return
        from .preview_window import PreviewWindow
        if self.preview_window is None:
            self.preview_window = PreviewWindow(self)
        meta = self._preview_meta or self.result_label.text()
        self.preview_window.set_document(self.preview_document, self.last_preview_docx, meta, self.active_key, stale=not self.preview_valid)
        self.preview_window.show()
        self.preview_window.raise_()
        self.preview_window.activateWindow()

    def open_preview_file(self) -> None:
        '''用系统关联程序（Word / WPS）打开临时预览文件。'''

        path = self.last_preview_docx
        if not path or not path.exists():
            self.status_label.setText('还没有可打开的预览文件，请先生成效果预览')
            return
        try:
            open_in_system(path)
            return
        except OSError as exc:
            QMessageBox.warning(self, '无法打开', f'调用系统程序打开预览文件失败：\n{exc}')

    def _can_save(self) -> bool:
        if self.preview_valid and self.last_preview_docx is not None and self.last_preview_docx.exists():
            return True
        if self.last_preview_docx is not None and not self.preview_valid:
            QMessageBox.information(self, '请重新预览', '编辑内容已变化，请先重新点击「生成效果预览」，确认效果后再保存。')
            self.status_label.setText('内容已修改，请先重新预览再保存')
            return False
        QMessageBox.information(self, '请先预览', '请先点击「① 生成效果预览」，确认排版效果后再保存 / 导出。')
        self.status_label.setText('请先生成效果预览，再保存 / 导出')
        return False

    def save_document(self) -> Optional[Path]:
        '''弹出保存对话框，把当前预览结果保存 / 导出到用户选择的位置；返回保存路径。'''

        if not self._can_save():
            return
        start = self._resolve_output_path()
        path, _ = QFileDialog.getSaveFileName(self, '保存 / 导出 Word 文档', str(start), 'Word 文档 (*.docx);;所有文件 (*)')
        if not path:
            return
        if not path.lower().endswith('.docx'):
            path += '.docx'
        return self.save_to(path)

    def save_to(self, target) -> Optional[Path]:
        '''把有效的预览文件保存 / 导出到 target（不弹对话框；后缀自动补 .docx）。'''

        if not self._can_save():
            return
        target = Path(target)
        if target.suffix.lower() != '.docx':
            target = target.with_suffix('.docx') if target.suffix else Path(str(target) + '.docx')
        preview_path = self.last_preview_docx
        try:
            target.parent.mkdir(parents=True, exist_ok=True)
            if target.resolve() != preview_path.resolve():
                shutil.copyfile(preview_path, target)
        except PermissionError as exc:
            QMessageBox.warning(self, '无法保存文件', f'目标文件可能正被 Word / WPS 占用：\n{target}\n\n请关闭后重试。\n\n{exc}')
        except OSError as exc:
            QMessageBox.warning(self, '保存失败', f'写入文件失败：\n{target}\n\n{exc}')
            self.status_label.setText(f'保存失败：{exc}')
        result = self.last_preview_result
        size_kb = target.stat().st_size / 1024 if target.exists() else 0.0
        paragraphs = result.paragraph_count if result is not None else 0
        self.last_output = target
        self.last_result = result
        self.result_label.setText(f'已保存 · {target.name} · {size_kb:.1f} KB · {paragraphs} 段')
        self.result_label.setToolTip(str(target))
        self.result_label.setVisible(True)
        self.output_edit.setText(display_path(target))
        self.output_edit.setCursorPosition(0)
        self.output_edit.setToolTip(str(target))
        self.open_doc_btn.setEnabled(True)
        self.open_dir_btn.setEnabled(True)
        warnings = list(self._warnings)
        suffix = f'（{len(warnings)} 条警告，见「检查结果」）' if warnings else ''
        self.status_label.setText(f'已保存：{target}{suffix}')
        return target

    def _on_save_clicked(self) -> None:
        saved = self.save_document()
        if saved is not None:
            if self.preview_window is not None:
                self.preview_window.close()
                self.preview_window = None

    _save_from_preview = _on_save_clicked
    def _open_output(self, *, reveal: bool) -> None:
        if not self.last_output or not self.last_output.exists():
            self.status_label.setText('还没有可打开的已保存文档')
            return
        try:
            if reveal:
                reveal_in_folder(self.last_output)
                return
            open_in_system(self.last_output)
            return
        except OSError as exc:
            QMessageBox.warning(self, '无法打开', f'调用系统程序打开失败：\n{exc}')

    def closeEvent(self, event) -> None:
        if self.preview_window is not None:
            self.preview_window.close()
            self.preview_window = None
        super().closeEvent(event)

    def refresh_fonts(self) -> None:
        self.font_view.setHtml(font_status_html(FontResolver()))
        self.status_label.setText('字体检测已更新')

    def dragEnterEvent(self, event) -> None:
        urls = event.mimeData().urls() if event.mimeData().hasUrls() else []
        if any((url.isLocalFile() and Path(url.toLocalFile()).suffix.lower() in SUPPORTED_SUFFIXES for url in urls)):
            event.acceptProposedAction()
            return
        event.ignore()

    def dropEvent(self, event) -> None:
        for url in event.mimeData().urls():
            if url.isLocalFile():
                self.open_text_file(Path(url.toLocalFile()))
                event.acceptProposedAction()
                return


