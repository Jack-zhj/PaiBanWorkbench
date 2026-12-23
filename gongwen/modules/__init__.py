'''文体模块注册表：三个平行模块（公文 → 汇报材料 → 标书），可列举、可切换。

用法：
    from gongwen import modules
    modules.available()        # [GongwenModule, ReportModule, BidModule]（按展示顺序）
    modules.switch("bid")      # 切换当前默认模块，返回模块实例
    modules.current()          # 当前模块
    modules.get_module("report")   # 按标识取模块（未知回落到默认公文）
'''

from __future__ import annotations
from typing import (Dict, List, Optional)
from ..base import Module
from .bid import BidModule
from .gongwen import GongwenModule
from .report import ReportModule
MODULE_CLASSES = GongwenModule, ReportModule, BidModule
MODULES: 'Dict[str, Module]' = {cls.key: cls() for cls in MODULE_CLASSES}
DEFAULT_MODULE = 'gongwen'
_active: 'str' = DEFAULT_MODULE

def available() -> List[Module]:
    '''按固定顺序（公文、汇报材料、标书）返回全部模块。'''

    return [MODULES[cls.key] for cls in MODULE_CLASSES]

def get_module(key: Optional[str]) -> Module:
    '''按标识取模块；未知或空值回落到默认模块（公文）。'''

    return MODULES.get(key or DEFAULT_MODULE, MODULES[DEFAULT_MODULE])

def switch(key: str) -> Module:
    '''切换当前模块（CLI / 界面层的“切换”入口），返回切换后的模块。'''

    global _active
    if key not in MODULES:
        raise KeyError(f'未知模块：{key}（可选：{' / '.join(MODULES)}）')
    _active = key
    return MODULES[key]

def current() -> Module:
    '''当前模块（未切换时为默认公文）。'''

    return MODULES[_active]

__all__ = ['MODULE_CLASSES', 'MODULES', 'DEFAULT_MODULE', 'GongwenModule', 'ReportModule', 'BidModule', 'available', 'get_module', 'switch', 'current']
