'''三个平行文体模块的共同契约：版式配置档（Profile）与模块抽象基类（Module）。

每个文体模块（公文 / 汇报材料 / 标书）各自声明：
- 身份与切换标识（key / label / aliases / order）；
- 自动识别线索（markers 键标记、title_words 标题关键词、判定优先级）；
- 一整套版式（Profile：页面、段落样式表、页眉页脚、表格）；
- 自己的排版流程 render(painter) 与校验规则 validate(doc)。

引擎（renderer.Painter）只提供“画一段、画表格、分节、装页眉页脚”等原语，
不写死任何文体差异；新增文体只需在 gongwen/modules/ 下加一个模块并登记。
'''

from __future__ import annotations
from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from typing import (TYPE_CHECKING, Dict, FrozenSet, List, Optional, Tuple)
from . import rules
from .rules import ParaSpec
if TYPE_CHECKING:
    from .document import GongwenDoc
    from .renderer import Renderer

@dataclass(frozen=True)
class PageProfile:
    '''页面与版心参数（毫米 / 磅 / twips）。'''

    width_mm: 'float' = rules.PAGE_WIDTH_MM
    height_mm: 'float' = rules.PAGE_HEIGHT_MM
    top_mm: 'float' = rules.MARGIN_TOP_MM
    bottom_mm: 'float' = rules.MARGIN_BOTTOM_MM
    left_mm: 'float' = rules.MARGIN_LEFT_MM
    right_mm: 'float' = rules.MARGIN_RIGHT_MM
    header_mm: 'float' = 15.0
    footer_mm: 'float' = rules.FOOTER_DISTANCE_MM
    line_pitch_pt: 'float' = rules.LINE_PITCH_PT
    doc_grid_type: 'str' = 'lines'
    doc_grid_line_pitch: 'int' = rules.DOC_GRID_LINE_PITCH_TWIPS
    squeeze_body: 'bool' = True
    @property
    def text_width_mm(self) -> float:
        return self.width_mm - self.left_mm - self.right_mm


@dataclass(frozen=True)
class FooterProfile:
    '''页脚（页码）方案。'''

    mode: 'str' = 'odd_even_dash'
    size_pt: 'float' = rules.PAGE_NUMBER_SIZE_PT
    font: 'str' = 'songti'
    total_field: 'str' = 'NUMPAGES'

@dataclass(frozen=True)
class HeaderProfile:
    '''页眉方案：enabled=False 时只有显式写了「页眉：」才排（由模块决定）。'''

    enabled: 'bool' = False
    size_pt: 'float' = 10.5
    font: 'str' = 'songti'
    border: 'bool' = True

@dataclass(frozen=True)
class TableProfile:
    '''表格默认样式（各模块可覆盖）。'''

    font: 'str' = 'songti'
    size_pt: 'float' = 10.5
    line_pt: 'float' = 18.0
    align: 'str' = 'center'
    header_bold: 'bool' = True
    header_fill: 'str' = 'F2F2F2'

@dataclass(frozen=True)
class Profile:
    '''一套完整的文体版式。'''

    key: 'str'
    label: 'str'
    page: 'PageProfile'
    styles: 'Dict[str, ParaSpec]'
    footer: 'FooterProfile' = field(default_factory=FooterProfile)
    header: 'HeaderProfile' = field(default_factory=HeaderProfile)
    table: 'TableProfile' = field(default_factory=TableProfile)
    cover: 'bool' = False
    toc_title: 'str' = '目  录'

class Module(ABC):
    '''一个文体模块：身份、版式、流程、校验四件事全在自己文件里。'''

    key: 'str' = ''
    label: 'str' = ''
    order: 'int' = 0
    aliases: 'Tuple[str, ...]' = ()
    markers: 'FrozenSet[str]' = frozenset()
    title_words: 'Tuple[str, ...]' = ()
    detect_order: 'int' = 100
    title_order: 'int' = 100
    profile: 'Profile'
    meta_keys: 'Dict[str, str]' = {}
    directives: 'Dict[str, str]' = {}
    accepts_implicit_title: 'bool' = True
    date_key_as_cover: 'bool' = False
    intro: 'str' = ''
    caption: 'str' = ''
    samples: 'Tuple[str, ...]' = ()
    syntax_notes: 'Tuple[str, ...]' = ()
    def matches(self, genre_text: str) -> bool:
        return genre_text in (self.key, *self.aliases)

    @property
    def short_label(self) -> str:
        '''模块短名：「公文（通知、请示等法定公文）」→「公文」。'''

        return self.label.split('（')[0].strip() or self.key

    @abstractmethod
    def render(self, painter: 'Renderer') -> None:
        '''把本模块负责的版式排进 painter.document。'''

    def validate(self, doc: 'GongwenDoc') -> List[str]:
        return []

    def header_text(self, doc: 'GongwenDoc') -> str:
        return (doc.header_text or '').strip()

    def summary(self, doc: 'GongwenDoc') -> List[str]:
        return []


