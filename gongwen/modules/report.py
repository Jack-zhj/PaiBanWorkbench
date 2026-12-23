'''汇报材料模块（工作汇报、总结、讲话稿、述职报告、交流发言）。

职责：
- 版式：沿用公文版心（156×225mm、三号仿宋、固定行距 28.9pt、22 行×28 字、28 字/行微调），
  另设标题二号小标宋、副标题/署名楷体三号、三级标题仿宋加粗；
- 流程：封面（可选）→ 标题 → 副标题 → 署名行（汇报单位 / 汇报人 / 日期）→ 主送（称呼）
  → 正文 → 附件说明 → 附注；不排版头、版记、落款；
- 专有功能：`封面：有` 排汇报材料封面（封面不显示页码）；写了「页眉：」才排页眉；
- 页脚：居中「— X —」四号宋体。
'''

from __future__ import annotations
import re
from typing import List
from .. import ooxml, rules
from ..base import (FooterProfile, HeaderProfile, Module, PageProfile, Profile, TableProfile)
from ..document import GongwenDoc
from ..rules import ParaSpec
RE_DATE = re.compile('^\\d{4}年\\d{1,2}月\\d{1,2}日$')
_COVER_ON_VALUES = ('有', '是', '开启', '开', 'on', 'true', 'yes', '1')
COVER_TOP_MM = 70.0
STYLES = {'cover_title': ParaSpec('xiaobiaosong', 30.0, align='center', line_pt=52), 'cover_subtitle': ParaSpec('kaiti', 18.0, align='center', line_pt=34), 'cover_byline': ParaSpec('kaiti', 16.0, align='center', line_pt=32), 'title': rules.TITLE, 'subtitle': ParaSpec('kaiti', rules.SIZE_BODY_PT, align='center', line_pt=30), 'byline': ParaSpec('kaiti', rules.SIZE_BODY_PT, align='center', line_pt=rules.LINE_PITCH_PT), 'recipient': rules.RECIPIENT, 'chapter': rules.CHAPTER, 'h1': rules.H1, 'h2': rules.H2, 'h3': ParaSpec('fangsong', rules.SIZE_BODY_PT, first_line_chars=2, keep_next=True, squeeze_to_fit=True, bold=True, outline_level=2), 'h4': rules.H4, 'body': rules.BODY, 'attach_first': rules.ATTACH_FIRST, 'attach_item': rules.ATTACH_ITEM, 'signature': rules.SIGNATURE, 'date': rules.DATE, 'note': rules.NOTE, 'toc_title': rules.TOC_TITLE}
PROFILE = Profile(key='report', label='汇报材料（工作汇报、总结、讲话稿）', page=PageProfile(), styles=STYLES, footer=FooterProfile('center_dash', rules.PAGE_NUMBER_SIZE_PT, rules.PAGE_NUMBER_FONT_ROLE), header=HeaderProfile(enabled=False, size_pt=10.5, font='songti', border=True), cover=False, table=TableProfile(font='fangsong', size_pt=12.0, line_pt=22.0, align='center', header_bold=True, header_fill='F2F2F2'))

class ReportModule(Module):
    key = 'report'
    label = '汇报材料（工作汇报、总结、讲话稿）'
    order = 1
    aliases = ('汇报材料', '汇报', '工作汇报', '述职报告', '述职', '总结', '工作总结', '讲话', '讲话稿', '发言', '发言材料', '交流材料')
    markers = frozenset({'副标题', '报告人', '汇报人', '汇报单位', '汇报日期'})
    title_words = ('汇报', '述职', '总结', '讲话', '发言')
    detect_order = 1
    title_order = 2
    profile = PROFILE
    meta_keys = {'汇报人': 'reporter', '报告人': 'reporter', '汇报单位': 'report_unit', '汇报日期': 'date'}
    intro = '汇报材料沿用公文版心与字体层次，另设副标题、署名行与封面'
    caption = '工作汇报 · 总结 · 讲话稿'
    samples = ('汇报材料_工作汇报.txt',)
    syntax_notes = ('「封面：有」排封面（标题 / 副标题 / 署名），正文另起一页且从第 1 页计；不写则直接排标题区。', '写「页眉：」才排页眉（居中五号宋体 + 下框线）。', '标题下署名用「汇报单位」「汇报人」「日期」；要落款则写「发文机关署名」+「落款日期」。', '三级标题「1.」为仿宋加粗，与二级楷体拉开层次。')
    def render(self, r) -> None:
        g = r.g
        cover = self.cover_requested(g)
        if cover:
            self._render_cover(r)
            r.pending_page_break = True
        else:
            self._render_front_matter(r)
        r.render_recipient()
        r.render_blocks()
        r.render_attachments()
        if g.signature or g.sign_date:
            r.render_signature(date_text=g.sign_date)
        r.render_note()
        self._setup_furniture(r, cover)

    @staticmethod
    def cover_requested(doc: GongwenDoc) -> bool:
        return (doc.cover_mode or '').strip().lower() in _COVER_ON_VALUES

    def _render_front_matter(self, r) -> None:
        g = r.g
        styles = r.styles
        if g.title:
            for line in g.title:
                r.add_para(line, styles['title'])
        if g.subtitle:
            r.add_para(g.subtitle, styles['subtitle'])
        for line in self._byline(g):
            r.add_para(line, styles['byline'])
        has_more = bool(g.recipient or g.blocks or g.attachments or g.note)
        if g.title:
            if has_more:
                r.blank()

    def _render_cover(self, r) -> None:
        '''汇报材料封面：标题 + 副标题 + 署名，居中大字，单独一页。'''

        g = r.g
        styles = r.styles
        r.blank(line_pt=COVER_TOP_MM * 72 / 25.4)
        for line in g.title or ['（未填写标题）']:
            r.add_para(line, styles['cover_title'])
        if g.subtitle:
            r.add_para(g.subtitle, styles['cover_subtitle'])
        byline = self._byline(g)
        if byline:
            r.blank(line_pt=36)
            for line in byline:
                r.add_para(line, styles['cover_byline'])

    @staticmethod
    def _byline(g: GongwenDoc) -> List[str]:
        lines = []
        if g.report_unit:
            lines.append(g.report_unit)
        if g.reporter:
            lines.append(f'汇报人：{g.reporter}')
        if g.date:
            lines.append(g.date)
        return lines

    def _setup_furniture(self, r, cover: bool) -> None:
        sec = r.document.sections[-1]
        r.apply_footer(sec, 'center_dash')
        header = self.header_text(r.g)
        if header:
            r.apply_header(sec, header)
        if cover:
            r.hide_first_page_furniture()
            ooxml.set_page_numbering(sec, fmt='decimal', start=0)

    def validate(self, doc: GongwenDoc) -> List[str]:
        tips = []
        if not doc.title:
            tips.append('未识别到标题：请写「标题：……」或把标题放在第一行')
        if not doc.blocks:
            tips.append('未识别到正文内容')
        if not doc.report_unit and not doc.reporter and not doc.date:
            tips.append('汇报材料建议填写「汇报单位」/「汇报人」/「日期」，排在标题下方')
        if doc.signature and not doc.sign_date:
            tips.append('已写「发文机关署名」，请补「落款日期」（标题下的「日期」用于署名行）')
        if doc.sign_date and not doc.signature:
            tips.append('有「落款日期」但缺少「发文机关署名」')
        if doc.date and not RE_DATE.match(doc.date):
            tips.append(f'日期「{doc.date}」不是「YYYY年M月D日」格式，请核对')
        if self.cover_requested(doc) and not doc.report_unit and not doc.reporter:
            tips.append('已排封面，但缺少「汇报单位」/「汇报人」，封面署名区为空')
        return tips

    def summary(self, doc: GongwenDoc) -> List[str]:
        lines = [f'标题：{''.join(doc.title) or '（无）'}']
        if doc.subtitle:
            lines.append(f'副标题：{doc.subtitle}')
        byline = self._byline(doc)
        if byline:
            lines.append('署名：' + ' / '.join(byline))
        lines.append(f'封面：{'有' if self.cover_requested(doc) else '无'}；页眉：{'有' if doc.header_text else '无'}')
        if doc.signature or doc.sign_date:
            tail = ' / '.join((x for x in (doc.signature, doc.sign_date) if x))
            lines.append(f'落款：{tail}')
        return lines


MODULE = ReportModule()
