'''文档数据模型：解析结果（GongwenDoc）与正文块（Block），供三个文体模块共用。

数据模型只描述“写了什么”，不描述“怎么排”；各文体的版式与流程在
gongwen/modules/ 下的三个平行模块里，各自实现。
'''

from __future__ import annotations
from dataclasses import (asdict, dataclass, field)
from typing import (List, Optional, Tuple)
import re

def table_hint_key(cells: 'List[str]') -> str:
    '''规范化表格首行，作为「原表格列宽提示」的匹配键（importer 与 parser 共用）。

    只压缩空白、不做大小写或全半角转换，避免歧义；与编辑器可见文本解耦，
    用户改写了表头内容时自动回退到分隔行的短横线权重。
    '''

    return '|'.join(re.sub(r'\s+', ' ', str(cell or '')).strip() for cell in cells)

@dataclass
class Block:
    '''正文流中的一项。

    kind ∈ {chapter, h1, h2, h3, h4, body, page_break, toc, table, image}
    - table：rows 为单元格文本矩阵，header_rows 为表头行数，text 为原始文本；
      col_weights 为列宽权重，table_width_twips 非空时按绝对宽度排版（原表格列宽）
    - image：text 为图片路径，width_mm 为显示宽度（毫米）
    '''

    kind: 'str'
    text: 'str'
    rows: 'List[List[str]]' = field(default_factory=list)
    header_rows: 'int' = 0
    width_mm: 'Optional[float]' = None
    caption: 'str' = ''
    col_aligns: 'List[str]' = field(default_factory=list)
    col_weights: 'List[float]' = field(default_factory=list)
    table_width_twips: 'Optional[float]' = None
    def columns_widths(self, total: float) -> Optional[List[float]]:
        '''按权重把总宽度分配到各列；未声明或权重全相等时返回 None（各列等宽）。'''

        if not self.col_weights or len(self.col_weights) == 0:
            return
        weights = [max(w, 0.0) for w in self.col_weights]
        total_weight = sum(weights)
        if total_weight <= 0:
            return
        if max(weights) - min(weights) < 1e-9:
            return
        return [total * w / total_weight for w in weights]


@dataclass
class GongwenDoc:
    genre: 'str' = 'gongwen'
    copy_no: 'str' = ''
    secrecy: 'str' = ''
    urgency: 'str' = ''
    letterhead: 'str' = ''
    doc_no: 'str' = ''
    signer: 'str' = ''
    title: 'List[str]' = field(default_factory=list)
    subtitle: 'str' = ''
    recipient: 'str' = ''
    blocks: 'List[Block]' = field(default_factory=list)
    attachments: 'List[str]' = field(default_factory=list)
    signature: 'str' = ''
    signatures: 'List[str]' = field(default_factory=list)
    date: 'str' = ''
    sign_date: 'str' = ''
    note: 'str' = ''
    cc: 'str' = ''
    printer: 'str' = ''
    print_date: 'str' = ''
    cc_position: 'str' = ''
    seal_image: 'str' = ''
    seal_images: 'List[str]' = field(default_factory=list)
    seal_size: 'str' = ''
    cover_title: 'str' = ''
    cover_mode: 'str' = ''
    header_text: 'str' = ''
    cover_items: 'List[Tuple[str, str]]' = field(default_factory=list)
    reporter: 'str' = ''
    report_unit: 'str' = ''
    def to_dict(self) -> dict:
        return asdict(self)


