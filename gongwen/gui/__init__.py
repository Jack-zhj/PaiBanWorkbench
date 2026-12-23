'''PyQt5 图形界面：三个平行模块（公文 / 汇报材料 / 标书）可切换的排版工作台。

python -m gongwen.gui [文本.txt]
python -m gongwen --gui

from gongwen.gui import main
main()
'''

from __future__ import annotations
from typing import List, Optional
__all__ = ['main', 'MainWindow']

def main(argv: Optional[List[str]]=None) -> int:
    '''启动图形界面（延迟导入 PyQt5，避免只用命令行时也加载界面库）。'''

    from .app import main as _main
    return _main(argv)

def __getattr__(name: str):
    if name == 'MainWindow':
        from .window import MainWindow
        return MainWindow
    raise AttributeError(f'module {__name__!r} has no attribute {name!r}')

