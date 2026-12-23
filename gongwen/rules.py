'''GB/T 9704-2012《党政机关公文格式》排版规则表（单一事实来源）。

渲染器只消费这里的常量，不写死数字；要微调版式只改本文件。
单位说明：1 pt = 20 twips；1 mm = 1440 / 25.4 twips ≈ 56.6929 twips。
'''

from __future__ import annotations
from dataclasses import dataclass
from typing import (Dict, List, Optional)
PAGE_WIDTH_MM = 210.0
PAGE_HEIGHT_MM = 297.0
MARGIN_TOP_MM = 37.0
MARGIN_BOTTOM_MM = 35.0
MARGIN_LEFT_MM = 28.0
MARGIN_RIGHT_MM = 26.0
TEXT_WIDTH_MM = PAGE_WIDTH_MM - MARGIN_LEFT_MM - MARGIN_RIGHT_MM
TEXT_HEIGHT_MM = PAGE_HEIGHT_MM - MARGIN_TOP_MM - MARGIN_BOTTOM_MM
LINES_PER_PAGE = 22
CHARS_PER_LINE = 28
LINE_PITCH_PT = 28.9
DOC_GRID_LINE_PITCH_TWIPS = 579
ENFORCE_CHARS_PER_LINE = True
BODY_CHAR_SPACING_TWIPS = -4
PAGE_NUMBER_SIZE_PT = 14.0
PAGE_NUMBER_FONT_ROLE = 'songti'
FOOTER_DISTANCE_MM = 23.0
FONTS: 'Dict[str, List[List[str]]]' = {'xiaobiaosong': [['方正小标宋简体', 'FZXiaoBiaoSong-B05S', '方正小标宋_GBK'], ['宋体', 'SimSun']], 'fangsong': [['仿宋_GB2312', 'FangSong_GB2312'], ['仿宋', 'FangSong', '方正仿宋简体'], ['宋体', 'SimSun']], 'kaiti': [['楷体_GB2312', 'KaiTi_GB2312'], ['楷体', 'KaiTi', '方正楷体简体'], ['宋体', 'SimSun']], 'heiti': [['黑体', 'SimHei', '方正黑体简体'], ['宋体', 'SimSun']], 'songti': [['宋体', 'SimSun']]}
ROLE_LABELS: 'Dict[str, str]' = {'xiaobiaosong': '标题/发文机关标志', 'fangsong': '正文', 'kaiti': '二级标题/签发人', 'heiti': '一级标题', 'songti': '页码'}
FALLBACK_BOLD_ROLES = {'xiaobiaosong'}
SIZE_TITLE_PT = 22.0
SIZE_BODY_PT = 16.0
SIZE_SMALL_PT = 14.0
LETTERHEAD_SIZE_PT = 40.0
TITLE_LINE_PT = 35.0
LETTERHEAD_TOP_MM = 35.0
RED_LINE_COLOR = 'FF0000'
RED_LINE_SZ = 12
THICK_RULE_SZ = 8
THIN_RULE_SZ = 6

@dataclass(frozen=True)
class ParaSpec:
    '''一个段落的完整版式描述（各文体通用）。字符类缩进按“字符数”计，渲染时同时写 Chars 与 twips。'''

    font: 'str'
    size: 'float'
    align: 'str' = 'justify'
    first_line_chars: 'float' = 0.0
    left_chars: 'float' = 0.0
    right_chars: 'float' = 0.0
    line_pt: 'Optional[float]' = LINE_PITCH_PT
    line_multiple: 'Optional[float]' = None
    before_pt: 'float' = 0.0
    after_pt: 'float' = 0.0
    keep_next: 'bool' = False
    squeeze_to_fit: 'bool' = False
    bold: 'bool' = False
    outline_level: 'Optional[int]' = None
    page_break_before: 'bool' = False
    char_spacing_twips: 'Optional[int]' = None

TITLE = ParaSpec('xiaobiaosong', SIZE_TITLE_PT, align='center', line_pt=TITLE_LINE_PT)
LETTERHEAD = ParaSpec('xiaobiaosong', LETTERHEAD_SIZE_PT, align='center', line_pt=LETTERHEAD_SIZE_PT * 1.35)
DOC_NO = ParaSpec('fangsong', SIZE_BODY_PT, align='center', squeeze_to_fit=True)
SIGNER_LINE = ParaSpec('fangsong', SIZE_BODY_PT, align='left', squeeze_to_fit=True)
COPY_NO = ParaSpec('fangsong', SIZE_BODY_PT, align='left', squeeze_to_fit=True)
BLOCK_TAG = ParaSpec('heiti', SIZE_BODY_PT, align='left')
RECIPIENT = ParaSpec('fangsong', SIZE_BODY_PT, align='justify', first_line_chars=0, squeeze_to_fit=True)
BODY = ParaSpec('fangsong', SIZE_BODY_PT, first_line_chars=2, squeeze_to_fit=True)
H1 = ParaSpec('heiti', SIZE_BODY_PT, first_line_chars=2, keep_next=True, squeeze_to_fit=True, outline_level=0)
H2 = ParaSpec('kaiti', SIZE_BODY_PT, first_line_chars=2, keep_next=True, squeeze_to_fit=True, outline_level=1)
H3 = ParaSpec('fangsong', SIZE_BODY_PT, first_line_chars=2, keep_next=True, squeeze_to_fit=True, outline_level=2)
H4 = ParaSpec('fangsong', SIZE_BODY_PT, first_line_chars=2, keep_next=True, squeeze_to_fit=True, outline_level=3)
CHAPTER = ParaSpec('heiti', SIZE_BODY_PT, first_line_chars=2, keep_next=True, squeeze_to_fit=True, outline_level=0)
ATTACH_FIRST = ParaSpec('fangsong', SIZE_BODY_PT, align='left', left_chars=2, squeeze_to_fit=True)
ATTACH_ITEM = ParaSpec('fangsong', SIZE_BODY_PT, align='left', left_chars=5, squeeze_to_fit=True)
SIGNATURE = ParaSpec('fangsong', SIZE_BODY_PT, align='right', right_chars=2, squeeze_to_fit=True)
DATE = ParaSpec('fangsong', SIZE_BODY_PT, align='right', right_chars=4, squeeze_to_fit=True)
NOTE = ParaSpec('fangsong', SIZE_BODY_PT, align='left', left_chars=2, squeeze_to_fit=True)
CC = ParaSpec('fangsong', SIZE_SMALL_PT, align='justify', left_chars=1, right_chars=1)
PRINT_LINE = ParaSpec('fangsong', SIZE_SMALL_PT, align='left', left_chars=1, right_chars=1)
TOC_TITLE = ParaSpec('xiaobiaosong', SIZE_TITLE_PT, align='center', line_pt=40, after_pt=12, keep_next=True)
CAPTION = ParaSpec('songti', 10.5, align='center', line_pt=18, before_pt=3, after_pt=9)
PARA_SPECS = {'chapter': CHAPTER, 'h1': H1, 'h2': H2, 'h3': H3, 'h4': H4, 'body': BODY}
