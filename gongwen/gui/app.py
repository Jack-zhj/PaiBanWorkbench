'''图形界面入口：python -m gongwen.gui [文本.txt] 或 python -m gongwen --gui。'''

from __future__ import annotations
import sys
from pathlib import Path
from typing import List, Optional
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QFont, QIcon
from PyQt5.QtWidgets import QApplication
from .. import __version__
from . import scaling
from .window import MainWindow
_UI_FAMILIES = ['Microsoft YaHei UI', 'Microsoft YaHei', 'PingFang SC', 'Noto Sans CJK SC', 'Segoe UI']

def _resource_path(*parts: str) -> Optional[Path]:
    '''查找随包资源：优先打包解包目录（_MEIPASS），其次源码仓库根目录。'''

    candidates = []
    bundle = getattr(sys, '_MEIPASS', None)
    if bundle:
        candidates.append(Path(bundle).joinpath(*parts))
    candidates.append(Path(__file__).resolve().parents[2].joinpath(*parts))
    for candidate in candidates:
        if not candidate.is_file():
            continue
        return candidate

def _apply_font(app: QApplication) -> None:
    font = QFont()
    font.setFamilies(_UI_FAMILIES)
    font.setPointSize(scaling.scaled_font_size(10))
    app.setFont(font)

def _apply_icon_and_identity(app: QApplication) -> None:
    '''窗口/任务栏图标与 Windows 任务栏分组标识（打包后由 assets/app.ico 提供）。'''

    icon_path = _resource_path('assets', 'app.ico')
    if icon_path is not None:
        app.setWindowIcon(QIcon(str(icon_path)))
    if sys.platform == 'win32':
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('GongwenStudio.PaiBanWorkbench')
            return
        except Exception:
            pass

def main(argv: Optional[List[str]]=None) -> int:
    '''启动界面；可选传入一个文本文件路径直接打开。'''

    if QApplication.instance() is None:
        QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
        QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
        app = QApplication([sys.argv[0]])
    else:
        app = QApplication.instance()
    app.setApplicationName('公文排版工具')
    app.setApplicationDisplayName(f'排版工作台 {__version__}')
    app.setStyle('Fusion')
    scaling.set_scale(scaling.preferred_scale())
    _apply_font(app)
    _apply_icon_and_identity(app)
    window = MainWindow()
    window.show()
    args = list(argv) if argv is not None else sys.argv[1:]
    for arg in args:
        candidate = Path(arg)
        if candidate.is_file():
            window.open_text_file(candidate)
            return app.exec_()
    return app.exec_()

if __name__ == '__main__':
    raise SystemExit(main())
