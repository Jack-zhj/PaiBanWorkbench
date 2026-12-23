'''排版引擎（Painter）：只提供与文体无关的绘制原语，具体流程交给 gongwen/modules 下的模块。

引擎能力：
- 页面/版心/文档网格、Normal 样式兜底；
- 段落（固定行距或多倍行距、字符单位缩进、字符间距、大纲级别、段前分页）；
- 页码（奇偶页不同 / 居中一字线 / 第 X 页 共 Y 页，支持 NUMPAGES 与 SECTIONPAGES）；
- 页眉（居中 + 下框线）；
- 分节（new_section）与分节页码格式（ooxml.set_page_numbering）；
- 自动目录域、表格、图片、附件说明、落款、附注等通用段落。

三个文体模块（公文 / 汇报材料 / 标书）各自决定“先画什么、后画什么、用哪套样式”，
引擎内部不出现任何 `if genre == ...` 的分支。
'''

from __future__ import annotations
import copy
import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import (Dict, List, Optional, Sequence, Tuple)
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from . import ooxml, rules
from .base import (FooterProfile, HeaderProfile, Module)
from .document import Block, GongwenDoc
from .fonts import FontResolver
RunSpec = Tuple[str, str]
TOC_FIELD = 'TOC \\o "1-3" \\h \\z \\u'
_OFF_VALUES = ('无', '不', '关闭', 'none', 'false', '否')

@dataclass
class RenderResult:
    path: 'str'
    genre: 'str' = 'gongwen'
    warnings: 'List[str]' = field(default_factory=list)
    paragraph_count: 'int' = 0
    font_plan: 'Dict[str, str]' = field(default_factory=dict)

class Renderer:
    '''一次排版过程的画布：持有文档、字体解析器与文体模块，对外暴露绘制原语。'''

    ''
    ''
    def __init__(self, doc: GongwenDoc, fonts: Optional[FontResolver]=None, profile=None, module: Optional[Module]=None):
        from .modules import get_module
        self.g = doc
        self.fonts = fonts or FontResolver()
        self.module = module or get_module(doc.genre)
        self.profile = profile or self.module.profile
        self.styles = self.profile.styles
        self.warnings = []
        self.document = Document()
        self._paragraph_count = 0
        self.pending_page_break = False
        self._suppress_break_once = False
        self._signature_rendered = False

    def font(self, role: str) -> str:
        return self.fonts.resolve(role)

    def bold_for(self, role: str, font_name: str) -> bool:
        '''标准字体缺失而降级时，小标宋用加粗补偿字重（如 宋体加粗）。'''

        return role in rules.FALLBACK_BOLD_ROLES and self.fonts.is_fallback(role)

    @property
    def cover_active(self) -> bool:
        '''标书式封面：Profile 默认开启封面，可用「封面：无」关闭。'''

        if not self.profile.cover:
            return False
        return (self.g.cover_mode or '').strip().lower() not in _OFF_VALUES

    def add_para(self, text: str, spec: rules.ParaSpec, *, color: Optional[str]=None, runs: Optional[List[RunSpec]]=None, keep_with_next: bool=False):
        p = self.document.add_paragraph()
        want_break = (self.pending_page_break or spec.page_break_before) and self._paragraph_count > 0
        if self._suppress_break_once:
            want_break = False
            self._suppress_break_once = False
        self.pending_page_break = False
        ooxml.style_paragraph(p, align=spec.align, line_pt=spec.line_pt, line_multiple=spec.line_multiple, before_pt=spec.before_pt, after_pt=spec.after_pt, first_line_chars=spec.first_line_chars, left_chars=spec.left_chars, right_chars=spec.right_chars, char_pt=spec.size, keep_next=spec.keep_next or keep_with_next, outline_level=spec.outline_level, page_break_before=want_break)
        char_spacing = None
        if spec.char_spacing_twips is not None:
            char_spacing = spec.char_spacing_twips
        elif spec.squeeze_to_fit and self.profile.page.squeeze_body and rules.ENFORCE_CHARS_PER_LINE:
            char_spacing = rules.BODY_CHAR_SPACING_TWIPS
        if runs is None:
            if text:
                font = self.font(spec.font)
                run = p.add_run(text)
                ooxml.style_run(run, font, spec.size, bold=spec.bold or self.bold_for(spec.font, font), color=color, char_spacing_twips=char_spacing)
        else:
            for chunk, role in runs:
                if chunk:
                    font = self.font(role)
                    run = p.add_run(chunk)
                    ooxml.style_run(run, font, spec.size, bold=spec.bold or self.bold_for(role, font), color=color, char_spacing_twips=char_spacing)
        self._paragraph_count += 1
        return p

    def blank(self, line_pt: Optional[float]=None):
        '''空行（固定行高），用于“空一行 / 空二行”等间距；不消耗待分页标记。'''

        if line_pt is None:
            line_pt = self.profile.page.line_pitch_pt
        p = self.document.add_paragraph()
        ooxml.style_paragraph(p, align='left', line_pt=line_pt, char_pt=rules.SIZE_BODY_PT)
        self._paragraph_count += 1
        return p

    def clear_runs(self, paragraph) -> None:
        for run in list(paragraph.runs):
            run._r.getparent().remove(run._r)

    def right_tab(self, paragraph, char_pt: float) -> None:
        '''右对齐制表位：距版心右边缘空一字（公文签发人行、版记印发行）。'''

        paragraph.paragraph_format.tab_stops.add_tab_stop(Mm(self.profile.page.text_width_mm) - Pt(char_pt), WD_TAB_ALIGNMENT.RIGHT)

    def _setup(self) -> None:
        d = self.document
        page = self.profile.page
        sec = d.sections[0]
        sec.page_width = Mm(page.width_mm)
        sec.page_height = Mm(page.height_mm)
        sec.top_margin = Mm(page.top_mm)
        sec.bottom_margin = Mm(page.bottom_mm)
        sec.left_margin = Mm(page.left_mm)
        sec.right_margin = Mm(page.right_mm)
        sec.header_distance = Mm(page.header_mm)
        sec.footer_distance = Mm(page.footer_mm)
        ooxml.set_doc_grid(sec, line_pitch_twips=page.doc_grid_line_pitch, grid_type=page.doc_grid_type)
        body_spec = self.styles['body']
        normal = d.styles['Normal']
        normal.font.size = Pt(body_spec.size)
        normal.paragraph_format.space_before = Pt(0)
        normal.paragraph_format.space_after = Pt(0)
        rpr = normal.element.get_or_add_rPr()
        rfonts = rpr.find(qn('w:rFonts'))
        if rfonts is None:
            rfonts = OxmlElement('w:rFonts')
            rpr.insert(0, rfonts)
        body_font = self.font(body_spec.font)
        for attr in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
            rfonts.set(qn(attr), body_font)
        g = self.g
        d.core_properties.title = ''.join(g.title) or g.cover_title or g.letterhead or '文档'
        d.core_properties.author = g.signature or g.letterhead or g.report_unit or 'gongwen'

    def new_section(self):
        '''结束当前节并另起一页：把当前节属性落到最后一个段落上，返回新节。

        新节不携带上一节的页眉页脚引用：没有引用即按 Word 规则继承上一节；
        需要独立页眉页脚时，模块再显式调用 apply_header / apply_footer。
        '''

        body = self.document.element.body
        sentinel = body.get_or_add_sectPr()
        cloned = copy.deepcopy(sentinel)
        for tag in ('w:type', 'w:headerReference', 'w:footerReference'):
            for el in cloned.findall(qn(tag)):
                cloned.remove(el)
        paragraphs = body.findall(qn('w:p'))
        if paragraphs:
            ppr = paragraphs[-1].get_or_add_pPr()
            ppr.insert_element_before(cloned, 'w:pPrChange')
        else:
            p = self.document.add_paragraph()
            p._p.get_or_add_pPr().insert_element_before(cloned, 'w:pPrChange')
        for tag in ('w:headerReference', 'w:footerReference'):
            for ref in sentinel.findall(qn(tag)):
                sentinel.remove(ref)
        self.pending_page_break = False
        self._suppress_break_once = True
        return self.document.sections[-1]

    def _append_dash_page(self, p, font: str, size: float) -> None:
        run = p.add_run('— ')
        ooxml.style_run(run, font, size)
        ooxml.add_field(p, 'PAGE', '1', font_name=font, size_pt=size)
        run = p.add_run(' —')
        ooxml.style_run(run, font, size)

    def _append_total_page(self, p, font: str, size: float, total_field: str) -> None:
        run = p.add_run('第 ')
        ooxml.style_run(run, font, size)
        ooxml.add_field(p, 'PAGE', '1', font_name=font, size_pt=size)
        run = p.add_run(' 页 共 ')
        ooxml.style_run(run, font, size)
        ooxml.add_field(p, total_field, '1', font_name=font, size_pt=size)
        run = p.add_run(' 页')
        ooxml.style_run(run, font, size)

    def apply_footer(self, section, mode: Optional[str]=None, *, font_role: Optional[str]=None, size_pt: Optional[float]=None, total_field: Optional[str]=None) -> None:
        '''按方案给指定节装页脚。'''

        conf = self.profile.footer
        mode = mode or conf.mode
        font = self.font(font_role or conf.font)
        size = size_pt or conf.size_pt
        total = total_field or conf.total_field
        if mode == 'none':
            section.footer.is_linked_to_previous = False
            p = section.footer.paragraphs[0]
            self.clear_runs(p)
            return
        if mode == 'odd_even_dash':
            ooxml.enable_even_odd_headers(self.document)
            layouts = (section.footer, 'right', 1.0, 0.0), (section.even_page_footer, 'left', 0.0, 1.0)
            for ftr, align, right_chars, left_chars in layouts:
                ftr.is_linked_to_previous = False
                p = ftr.paragraphs[0]
                self.clear_runs(p)
                ooxml.style_paragraph(p, align=align, line_pt=None, char_pt=size, left_chars=left_chars, right_chars=right_chars)
                self._append_dash_page(p, font, size)
            return
        section.footer.is_linked_to_previous = False
        p = section.footer.paragraphs[0]
        self.clear_runs(p)
        if mode == 'center_dash':
            ooxml.style_paragraph(p, align='center', line_pt=None, char_pt=size)
            self._append_dash_page(p, font, size)
            return
        if mode == 'center_total':
            ooxml.style_paragraph(p, align='center', line_pt=None, char_pt=size)
            self._append_total_page(p, font, size, total)

    def apply_header(self, section, text: str, *, font_role: Optional[str]=None, size_pt: Optional[float]=None, border: Optional[bool]=None) -> None:
        '''给指定节装页眉：居中 + 下框线。'''

        conf = self.profile.header
        font = self.font(font_role or conf.font)
        size = size_pt or conf.size_pt
        section.header.is_linked_to_previous = False
        hp = section.header.paragraphs[0]
        self.clear_runs(hp)
        ooxml.style_paragraph(hp, align='center', line_pt=None, char_pt=size)
        if text:
            run = hp.add_run(text)
            ooxml.style_run(run, font, size)
            if border is None:
                if conf.border:
                    pass
            elif border:
                ooxml.set_paragraph_border(hp, 'bottom', sz=6, color='auto', space=1)

    def hide_first_page_furniture(self) -> None:
        '''封面不显示页眉页码：首页页眉页脚留空。'''

        sec = self.document.sections[-1]
        sec.different_first_page_header_footer = True
        sec.first_page_header.is_linked_to_previous = False
        sec.first_page_footer.is_linked_to_previous = False
        for part in sec.first_page_header, sec.first_page_footer:
            for para in part.paragraphs:
                self.clear_runs(para)

    def apply_default_furniture(self) -> None:
        '''单节文体的默认页眉页脚：按 Profile 给当前（最后一）节装上。'''

        sec = self.document.sections[-1]
        self.apply_footer(sec)
        conf = self.profile.header
        text = self.module.header_text(self.g)
        if conf.enabled:
            if text:
                self.apply_header(sec, text)

    def render_title(self) -> None:
        g = self.g
        if not g.title:
            return
        for line in g.title:
            self.add_para(line, self.styles['title'])
        if g.recipient or g.blocks or g.attachments or g.signature or g.date:
            self.blank()

    def render_recipient(self) -> None:
        if not self.g.recipient:
            return
        text = self.g.recipient.strip()
        if not text.endswith(('：', ':')):
            text += '：'
        self.add_para(text, self.styles['recipient'])

    def render_blocks(self, blocks: Optional[Sequence[Block]]=None) -> None:
        styles = self.styles
        for block in self.g.blocks if blocks is None else blocks:
            if block.kind == 'page_break':
                self.pending_page_break = True
                continue
            if block.kind == 'toc':
                self.render_toc()
                continue
            if block.kind == 'table':
                self.render_table(block)
                continue
            if block.kind == 'image':
                self.render_image(block)
                continue
            spec = styles.get(block.kind) or styles['body']
            self.add_para(block.text, spec)

    def render_toc(self, page_break_after: bool=True) -> None:
        '''目录标题 + TOC 域（dirty=true），打开文档后自动收集带大纲级别的标题。'''

        self.add_para(self.profile.toc_title, self.styles.get('toc_title', rules.TOC_TITLE))
        p = self.document.add_paragraph()
        ooxml.style_paragraph(p, align='left', line_pt=None, char_pt=12)
        self._paragraph_count += 1
        ooxml.add_field(p, TOC_FIELD, '【打开文档后更新域即可生成目录】', font_name=self.font('songti'), size_pt=12, dirty=True)
        ooxml.enable_update_fields(self.document)
        if page_break_after:
            self.pending_page_break = True

    def render_table(self, block: Block) -> None:
        '''按模块的 TableProfile 渲染管道表格：全宽、网格线、表头加粗底纹并跨页重复。'''

        rows = block.rows
        if not rows:
            return
        tp = self.profile.table
        ncols = max((len(row) for row in rows))
        if self.pending_page_break and self._paragraph_count > 0:
            p = self.document.add_paragraph()
            ooxml.style_paragraph(p, align='left', line_pt=1, char_pt=tp.size_pt, page_break_before=True)
            self.pending_page_break = False
            self._suppress_break_once = False
            self._paragraph_count += 1
        else:
            self.pending_page_break = False
        table = self.document.add_table(rows=len(rows), cols=ncols)
        table.style = 'Table Grid'
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        text_width_twips = self.profile.page.text_width_mm * 1440 / 25.4
        widths = block.columns_widths(text_width_twips)
        if block.table_width_twips and widths:
            # 保留原表格绝对宽度；超出版心时等比缩小，避免溢出页面
            exact_total = min(max(float(block.table_width_twips), 0.0), text_width_twips)
            widths = block.columns_widths(exact_total)
            ooxml.set_table_width_dxa(table, exact_total)
        else:
            ooxml.set_table_width_pct(table, 5000)
        if widths:
            ooxml.set_table_columns(table, [int(round(w)) for w in widths[:ncols]])
        for r_index, row in enumerate(rows):
            is_header = r_index < block.header_rows
            table_row = table.rows[r_index]
            if is_header:
                ooxml.mark_header_row(table_row)
            for c_index in range(ncols):
                cell = table_row.cells[c_index]
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                text = row[c_index] if c_index < len(row) else ''
                align = tp.align
                if c_index < len(block.col_aligns) and block.col_aligns[c_index]:
                    align = block.col_aligns[c_index]
                para = cell.paragraphs[0]
                ooxml.style_paragraph(para, align=align, line_pt=tp.line_pt, char_pt=tp.size_pt)
                run = para.add_run(text)
                ooxml.style_run(run, self.font(tp.font), tp.size_pt, bold=tp.header_bold and is_header)
                if not is_header:
                    continue
                if not tp.header_fill:
                    continue
                ooxml.set_cell_shading(cell, tp.header_fill)
                continue
            continue

    def render_image(self, block: Block) -> None:
        path = block.text
        if not path or not os.path.isfile(path):
            self.warnings.append(f'图片文件不存在，已跳过：{path}')
            return
        p = self.document.add_paragraph()
        ooxml.style_paragraph(p, align='center', line_pt=None, char_pt=12)
        run = p.add_run()
        try:
            run.add_picture(path, width=Mm(block.width_mm or 120.0))
        except Exception as exc:
            self.warnings.append(f'图片无法读取，已跳过：{path}（{exc}）')
            p._p.getparent().remove(p._p)
        self._paragraph_count += 1
        if block.caption:
            spec = self.styles.get('caption') or rules.CAPTION
            self.add_para(block.caption, spec)

    def render_attachments(self) -> None:
        items = [a for a in self.g.attachments if a.strip()]
        if not items:
            return
        self.blank()
        for index, item in enumerate(items):
            if index == 0:
                self.add_para('附件：' + item.strip(), self.styles['attach_first'], keep_with_next=len(items) > 1)
            else:
                self.add_para(item.strip(), self.styles['attach_item'], keep_with_next=index < len(items) - 1)

    def render_signature(self, date_text: Optional[str]=None):
        '''落款：署名（可多行，联合发文）+ 日期；返回 (末个署名段, 日期段)。

        date_text 为 None 时取「成文日期」（doc.date）；汇报材料传「落款日期」。
        '''

        g = self.g
        sig_para = date_para = None
        signatures = list(g.signatures) or ([g.signature] if g.signature else [])
        date_value = g.date if date_text is None else date_text
        if not signatures and not date_value:
            return sig_para, date_para
        self.blank()
        for index, name in enumerate(signatures):
            keep = index < len(signatures) - 1 or bool(date_value)
            sig_para = self.add_para(name, self.styles['signature'], keep_with_next=keep)
        if date_value:
            date_para = self.add_para(date_value, self.styles['date'])
        self._signature_rendered = True
        return sig_para, date_para

    def render_note(self) -> None:
        g = self.g
        if not g.note:
            return
        has_tail = self._signature_rendered
        if not has_tail:
            if g.blocks or g.attachments:
                self.blank()
        text = g.note.strip()
        if not (text.startswith('（') and text.endswith('）')):
            text = '（' + text.strip('（）()') + '）'
        self.add_para(text, self.styles['note'])

    def _finalize_body(self) -> None:
        '''Word 要求正文末元素是段落：文档以表格结尾时补一个空段。'''

        body = self.document.element.body
        children = [el for el in body if el.tag != qn('w:sectPr')]
        if children:
            if children[-1].tag == qn('w:tbl'):
                self.document.add_paragraph()

    def render(self, out_path) -> RenderResult:
        self._setup()
        self.module.render(self)
        self._finalize_body()
        out = Path(out_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        self.document.save(str(out))
        warnings = list(self.fonts.warnings) + self.warnings
        return RenderResult(path=str(out.resolve()), genre=self.module.key, warnings=warnings, paragraph_count=self._paragraph_count, font_plan={role: self.fonts.resolve(role) for role in rules.FONTS})


def render(doc: GongwenDoc, out_path, fonts: Optional[FontResolver]=None, profile=None, module: Optional[Module]=None) -> RenderResult:
    '''便捷函数：渲染并保存为 .docx。'''

    return Renderer(doc, fonts, profile, module).render(out_path)

