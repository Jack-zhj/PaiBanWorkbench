'''字体探测与降级。

公文标准推荐的「方正小标宋简体」「仿宋_GB2312」「楷体_GB2312」并非 Windows 自带，
别人的电脑上打开很容易“全变样”。本模块在生成前探测系统字体，按 rules.FONTS 的
“档位”逐级查找：同一档内视为等价（如 宋体 / SimSun、仿宋 / FangSong），
本档找不到才降到下一档（如 仿宋_GB2312 → 仿宋），并把降级情况作为警告交给调用方。
'''

from __future__ import annotations
import re
import sys
from typing import (Dict, List, Optional, Set, Tuple)
from . import rules
_SUFFIX_RE = re.compile('\\s*\\([^)]*\\)\\s*$')

def normalize_font_name(name: str) -> str:
    '''「仿宋_GB2312 (TrueType)」→「仿宋_gb2312」，用于宽松匹配。'''

    name = _SUFFIX_RE.sub('', name).strip().lower()
    return re.sub('\\s+', '', name)

def load_installed_fonts() -> Optional[Set[str]]:
    '''读取注册表得到已安装字体的规范化名称集合。

    非 Windows 或读取失败返回 None，表示“无法检测”，此时不做降级。
    '''

    if sys.platform != 'win32':
        return
    try:
        import winreg
    except ImportError:
        return
    names = set()
    locations = (winreg.HKEY_LOCAL_MACHINE, 'SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\Fonts'), (winreg.HKEY_CURRENT_USER, 'SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\Fonts')
    for root, path in locations:
        try:
            with winreg.OpenKey(root, path, 0, winreg.KEY_READ) as key:
                index = 0
                while True:
                    try:
                        display_name, filename, _ = winreg.EnumValue(key, index)
                    except OSError:
                        break
                    index += 1
                    cleaned = _SUFFIX_RE.sub('', display_name)
                    for part in cleaned.split('&'):
                        normalized = normalize_font_name(part)
                        if normalized:
                            names.add(normalized)
                    stem = filename.rsplit('\\', 1)[-1].rsplit('.', 1)[0]
                    if stem:
                        names.add(normalize_font_name(stem))
                return names
        except OSError:
            continue
    try:
        pass
    except OSError:
        pass

class FontResolver:
    '''按角色解析实际使用的字体名。

    installed 可注入（测试用）；detect=False 时不做系统探测，直接取首选字体。
    '''

    def __init__(self, installed: Optional[Set[str]]=None, *, detect: bool=True):
        if installed is not None:
            self.installed = {normalize_font_name(n) for n in installed}
        elif detect:
            self.installed = load_installed_fonts()
        else:
            self.installed = None
        self._cache = {}
        self._fallback = {}
        self.warnings = []

    def _has(self, name: str) -> bool:
        if self.installed is None:
            return True
        return normalize_font_name(name) in self.installed

    def resolve(self, role: str) -> str:
        if role in self._cache:
            return self._cache[role]
        tiers = rules.FONTS[role]
        standard = tiers[0][0]
        chosen = None
        for tier_index, aliases in enumerate(tiers):
            for name in aliases:
                if not self._has(name):
                    continue
                chosen = name
                self._fallback[role] = tier_index > 0
                if tier_index > 0:
                    label = rules.ROLE_LABELS.get(role, role)
                    self.warnings.append(f'字体「{standard}」未安装，{label}改用「{chosen}」；安装原字体后重新生成即可获得标准字形')
                break
            if chosen is not None:
                break
        if chosen is None:
            chosen = tiers[-1][0]
            self._fallback[role] = True
            self.warnings.append(f'字体「{standard}」及其备用字体均未找到，{role} 暂用「{chosen}」')
        self._cache[role] = chosen
        return chosen

    def is_fallback(self, role: str) -> bool:
        self.resolve(role)
        return self._fallback[role]

    def status(self) -> List[Tuple[str, str, bool]]:
        '''[(角色, 实际字体, 是否降级)]，用于 --check-fonts 展示。'''

        result = []
        for role in rules.FONTS:
            chosen = self.resolve(role)
            result.append((role, chosen, self.is_fallback(role)))
        return result


# WARNING: Decompyle incomplete
