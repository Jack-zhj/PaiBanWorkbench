'''gongwen —— 轻量排版工具：公文 / 汇报材料 / 标书，三个平行可切换模块。

import gongwen
from gongwen import modules
modules.available()      # 公文 → 汇报材料 → 标书
modules.switch("bid")    # 切换模块
'''

__version__ = '0.6.4'
from . import modules
from .base import (FooterProfile, HeaderProfile, Module, PageProfile, Profile, TableProfile)
from .fonts import FontResolver
from .parser import (Block, GongwenDoc, parse_text, validate)
from .profiles import PROFILES, profile_for
from .renderer import (RenderResult, Renderer, render)
__all__ = ['__version__', 'modules', 'Module', 'PageProfile', 'FooterProfile', 'HeaderProfile', 'TableProfile', 'Profile', 'Block', 'GongwenDoc', 'parse_text', 'validate', 'FontResolver', 'PROFILES', 'profile_for', 'Renderer', 'RenderResult', 'render']
