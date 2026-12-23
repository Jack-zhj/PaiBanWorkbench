'''标书模块（投标文件 / 技术标 / 商务标）。

职责：
- 版式：A4 上下 25.4mm、左 30mm、右 25mm，不吸附文档网格；正文小四宋体 1.5 倍行距；
  封面大标题小标宋、章标题黑体小二居中且每章另起一页、一~四级标题带大纲级别；
- 流程：封面 → 目录节 → 正文节 → 附件说明 → 落款 → 附注；
- 专有功能：
  * 分节页码：封面节不排页眉页码；目录节罗马数字（— I —）从 I 起；
    正文节「第 X 页 共 Y 页」从 1 起，总页数按本节页数（SECTIONPAGES）计；
  * 页眉：默认取封面「项目名称」，可用「页眉：」覆盖，居中五号宋体 + 下框线；
  * 表格：`| 单元格 | 单元格 |` 管道表格，全宽、网格线、表头加粗底纹并跨页重复；
  * 图片：`[图片：路径|宽度mm]`，居中插图。
'''

from __future__ import annotations
import re
from typing import List
from .. import ooxml
from ..base import (FooterProfile, HeaderProfile, Module, PageProfile, Profile, TableProfile)
from ..document import GongwenDoc
from ..rules import ParaSpec
RE_DATE = re.compile('^\\d{4}年\\d{1,2}月\\d{1,2}日$')
COVER_TOP_SPACER_MM = 40.0
COVER_GAP_PT = 30.0
STYLES = {'cover_title': ParaSpec('xiaobiaosong', 42, align='center', line_pt=64, char_spacing_twips=80), 'cover_item': ParaSpec('fangsong', 18, align='center', line_pt=34), 'toc_title': ParaSpec('heiti', 22, align='center', line_pt=40, after_pt=18, keep_next=True), 'title': ParaSpec('heiti', 22, align='center', line_pt=36, after_pt=6), 'recipient': ParaSpec('songti', 12, align='left', line_multiple=1.5), 'chapter': ParaSpec('heiti', 18, align='center', line_multiple=1.5, after_pt=18, keep_next=True, outline_level=0, page_break_before=True), 'h1': ParaSpec('heiti', 14, align='left', first_line_chars=2, line_multiple=1.5, before_pt=12, after_pt=6, keep_next=True, outline_level=1), 'h2': ParaSpec('heiti', 12, align='left', first_line_chars=2, line_multiple=1.5, before_pt=6, keep_next=True, outline_level=2), 'h3': ParaSpec('songti', 12, align='left', first_line_chars=2, line_multiple=1.5, bold=True, keep_next=True, outline_level=3), 'h4': ParaSpec('fangsong', 12, align='left', first_line_chars=2, line_multiple=1.5, keep_next=True, outline_level=4), 'body': ParaSpec('songti', 12, align='justify', first_line_chars=2, line_multiple=1.5), 'attach_first': ParaSpec('songti', 12, align='left', left_chars=2, line_multiple=1.5), 'attach_item': ParaSpec('songti', 12, align='left', left_chars=5, line_multiple=1.5), 'signature': ParaSpec('songti', 12, align='right', right_chars=2, line_multiple=1.5), 'date': ParaSpec('songti', 12, align='right', right_chars=4, line_multiple=1.5), 'caption': ParaSpec('songti', 10.5, align='center', line_pt=18, before_pt=3, after_pt=9), 'note': ParaSpec('songti', 12, align='left', left_chars=2, line_multiple=1.5)}
PROFILE = Profile(key='bid', label='标书（投标文件）', page=PageProfile(top_mm=25.4, bottom_mm=25.4, left_mm=30.0, right_mm=25.0, header_mm=15.0, footer_mm=15.0, line_pitch_pt=18.0, doc_grid_type='default', doc_grid_line_pitch=360, squeeze_body=False), styles=STYLES, footer=FooterProfile('center_total', 10.5, 'songti', total_field='SECTIONPAGES'), header=HeaderProfile(enabled=True, size_pt=10.5, font='songti', border=True), table=TableProfile(font='songti', size_pt=10.5, line_pt=18.0, align='center', header_bold=True, header_fill='F2F2F2'), cover=True, toc_title='目  录')

class BidModule(Module):
    key = 'bid'
    label = '标书（投标文件）'
    order = 2
    aliases = ('标书', '投标文件', '投标书', '招标文件', '商务标', '技术标')
    markers = frozenset({'包号', '标包', '标段', '投标人', '招标人', '标段号', '采购人', '封面标题', '投标单位', '投标日期', '招标单位', '招标编号', '采购编号', '项目名称', '项目编号', '投标人名称'})
    title_words = ('投标文件', '投标书', '标书')
    detect_order = 2
    title_order = 1
    profile = PROFILE
    meta_keys = {'封面标题': 'cover_title', '文件类型': 'cover_title', '封面': 'cover_mode', '项目名称': 'cover', '项目编号': 'cover', '招标编号': 'cover', '采购编号': 'cover', '标段': 'cover', '标段号': 'cover', '包号': 'cover', '标包': 'cover', '招标人': 'cover', '采购人': 'cover', '招标单位': 'cover', '投标人': 'cover', '投标单位': 'cover', '投标人名称': 'cover', '法定代表人': 'cover', '委托代理人': 'cover', '法定代表人或其委托代理人': 'cover', '投标日期': 'cover'}
    accepts_implicit_title = False
    date_key_as_cover = True
    intro = '投标文件：封面、自动目录、分节页码、页眉、管道表格与插图'
    caption = '投标文件 · 技术标 · 商务标'
    samples = ('标书_投标文件.txt',)
    syntax_notes = ('封面键按书写顺序逐行排入封面：封面标题、项目名称、招标编号、标段、招标人、投标人、法定代表人、日期…；「封面：无」关闭封面。', '写「[目录]」生成自动目录域：目录节页码用罗马数字（— I —），正文「第 X 页 共 Y 页」按本节计页（SECTIONPAGES），封面不编码。', '「第一章 …」另起一页并带大纲级别；页眉默认取项目名称，可用「页眉：」覆盖。', '管道表格：分隔行的冒号控制对齐（:--- 左 / ---: 右 / :---: 居中），短横线数量控制列宽比例；[图片：路径|宽度mm|图注] 居中插图并生成题注。')
    def render(self, r) -> None:
        g = r.g
        blocks = list(g.blocks)
        split = 0
        while split < len(blocks) and blocks[split].kind in ('toc', 'page_break'):
            split += 1
        toc_blocks, body_blocks = blocks[:split], blocks[split:]
        has_toc = any((block.kind == 'toc' for block in toc_blocks))
        has_cover = r.cover_active
        needs_body = bool(body_blocks or g.recipient or g.attachments or g.signature or g.date or g.note or g.title and not has_toc)
        kinds = []
        if has_cover:
            self._render_cover(r)
            kinds.append('cover')
            r.new_section()
        if has_toc:
            if g.title:
                for line in g.title:
                    r.add_para(line, r.styles['title'])
            for block in toc_blocks:
                if block.kind == 'toc':
                    r.render_toc(page_break_after=False)
            kinds.append('toc')
            if needs_body:
                r.new_section()
        if not has_toc or needs_body:
            kinds.append('body')
            if g.title and not has_toc:
                r.render_title()
            r.render_recipient()
            r.render_blocks(body_blocks)
            r.render_attachments()
            r.render_signature()
            r.render_note()
        self._apply_furniture(r, kinds)

    def _render_cover(self, r) -> None:
        g = r.g
        r.blank(line_pt=COVER_TOP_SPACER_MM * 72 / 25.4)
        title = (g.cover_title or '投标文件').strip()
        r.add_para(title, r.styles['cover_title'])
        rows = [(label, value) for label, value in g.cover_items if value]
        if rows:
            r.blank(line_pt=COVER_GAP_PT)
            for label, value in rows:
                r.add_para(f'{label}：{value}', r.styles['cover_item'])

    def _apply_furniture(self, r, kinds: List[str]) -> None:
        '''按节角色装页眉页脚：封面留白、目录罗马页码、正文十进制从 1 起。'''

        sections = r.document.sections
        header = self.header_text(r.g)
        for index, kind in enumerate(kinds):
            if index >= len(sections):
                return
            sec = sections[index]
            if kind == 'cover':
                continue
            if kind == 'toc':
                if header:
                    r.apply_header(sec, header)
                r.apply_footer(sec, 'center_dash')
                ooxml.set_page_numbering(sec, fmt='upperRoman', start=1)
            else:
                if kind != 'body':
                    continue
                prev = kinds[index - 1] if index > 0 else None
                if header and prev != 'toc':
                    r.apply_header(sec, header)
                r.apply_footer(sec, 'center_total', total_field='SECTIONPAGES')
                ooxml.set_page_numbering(sec, fmt='decimal', start=1)

    def header_text(self, doc: GongwenDoc) -> str:
        if doc.header_text and doc.header_text.strip():
            return doc.header_text.strip()
        for label, value in doc.cover_items:
            if label != '项目名称':
                continue
            if value:
                return value.strip()
        return ''

    def validate(self, doc: GongwenDoc) -> List[str]:
        tips = []
        labels = {label for label, value in doc.cover_items if value}
        if not doc.cover_items:
            tips.append('标书未填写封面信息（项目名称、招标编号、投标人等），封面仅显示文件类型')
        else:
            if '项目名称' not in labels:
                tips.append('封面缺少「项目名称」')
            if not any(('投标人' in label or '投标单位' in label for label in labels)):
                tips.append('封面缺少「投标人」，标书通常需填写投标人并盖章')
        if not doc.blocks:
            tips.append('未识别到正文内容')
        if not any((block.kind == 'toc' for block in doc.blocks)):
            tips.append('建议在正文前加一行「[目录]」，生成带页码的自动目录（章节标题已设大纲级别）')
        for block in doc.blocks:
            if block.kind != 'table':
                continue
            if block.header_rows == 0:
                tips.append('表格未写表头分隔行（|---|---|），首行将按普通行排版')
        return tips

    def summary(self, doc: GongwenDoc) -> List[str]:
        has_toc = any((block.kind == 'toc' for block in doc.blocks))
        tables = [block for block in doc.blocks if block.kind == 'table']
        images = [block for block in doc.blocks if block.kind == 'image']
        lines = [f'封面：{'开启' if (doc.cover_mode or '').strip().lower() not in ('无', '不', '关闭', 'none', 'false', '否') else '关闭'}（{doc.cover_title or '投标文件'}，{len(doc.cover_items)} 项信息）；页眉：{'有' if self.header_text(doc) else '无'}', f'目录：{'有' if has_toc else '无'}；分节页码：' + ('封面不编码 / 目录罗马数字 / 正文从 1 起' if has_toc else '正文从 1 起（封面不编码）')]
        if tables or images:
            lines.append(f'表格：{len(tables)} 个；图片：{len(images)} 张')
        return lines


MODULE = BidModule()
