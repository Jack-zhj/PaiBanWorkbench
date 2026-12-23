'''兼容层：旧的「一套 Profile 打天下」入口，现在直接读取三个文体模块的配置档。

新代码请用 `gongwen.modules`（模块注册表）或 `gongwen.base.Profile`。
'''

from __future__ import annotations
from typing import Dict, Optional
from .base import (FooterProfile, HeaderProfile, PageProfile, Profile, TableProfile)
from .modules import MODULES, get_module
PROFILES: 'Dict[str, Profile]' = {key: module.profile for key, module in MODULES.items()}

def profile_for(genre: Optional[str]) -> Profile:
    '''按文体标识取配置，未知/空值回落到公文。'''

    return get_module(genre).profile

__all__ = ['PageProfile', 'FooterProfile', 'HeaderProfile', 'TableProfile', 'Profile', 'PROFILES', 'profile_for']
