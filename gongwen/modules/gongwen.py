'''公文模块（通知、请示、批复、函、纪要等法定公文）。

职责：
- 版式：GB/T 9704-2012 全套（版心、字体、字号、行距、字距微调）；
- 流程：版头（份号/密级/紧急程度 → 发文机关标志 → 发文字号/签发人 → 红色分隔线）
  → 标题 → 主送机关 → 正文 → 附件说明 → 落款 → 电子印章 → 附注 → 版记；
- 专有功能：版记贴末页版心底、电子印章“骑年盖月”压在成文日期上；
- 校验：标题/正文缺失、发文字号六角括号、日期格式、印章文件是否存在。
'''

from __future__ import annotations
import os
import re
from typing import List
from .. import ooxml, rules
from ..base import (FooterProfile, HeaderProfile, Module, PageProfile, Profile, TableProfile)
from ..document import GongwenDoc
from ..rules import ParaSpec
RE_DATE = re.compile('^\\d{4}年\\d{1,2}月\\d{1,2}日$')
RE_DOC_NO_YEAR = re.compile('〔\\d{4}〕')
STYLES = {'copy_no': rules.COPY_NO, 'block_tag': rules.BLOCK_TAG, 'letterhead': rules.LETTERHEAD, 'doc_no': rules.DOC_NO, 'signer_line': rules.SIGNER_LINE, 'title': rules.TITLE, 'recipient': rules.RECIPIENT, 'chapter': rules.CHAPTER, 'h1': rules.H1, 'h2': rules.H2, 'h3': rules.H3, 'h4': rules.H4, 'body': rules.BODY, 'attach_first': rules.ATTACH_FIRST, 'attach_item': rules.ATTACH_ITEM, 'signature': rules.SIGNATURE, 'date': rules.DATE, 'note': rules.NOTE, 'cc': rules.CC, 'print_line': rules.PRINT_LINE, 'toc_title': rules.TOC_TITLE}
RED_LINE_SPEC = ParaSpec('fangsong', rules.SIZE_BODY_PT, align='left', line_pt=6, before_pt=2, after_pt=0)
PROFILE = Profile(key='gongwen', label='公文（通知、请示等法定公文）', page=PageProfile(), styles=STYLES, footer=FooterProfile('odd_even_dash', rules.PAGE_NUMBER_SIZE_PT, rules.PAGE_NUMBER_FONT_ROLE), header=HeaderProfile(enabled=False), table=TableProfile(font='fangsong', size_pt=12.0, line_pt=22.0, align='center', header_bold=True, header_fill='F2F2F2'))
_CC_FLOW_VALUES = ('续', '随文', '正文后', '流式', 'flow', 'no', '否')
DEFAULT_SEAL_SIZE_MM = 42.0

class GongwenModule(Module):
    key = 'gongwen'
    label = '公文（通知、请示等法定公文）'
    order = 0
    aliases = ('公文', '法定公文', '通知', '请示', '报告', '批复', '函', '纪要', '会议纪要', '意见', '决定', '公告', '通告', '通报', '议案', '命令', '公报')
    markers = frozenset({'抄送', '签发人', '印发日期', '印发机关', '发文字号', '抄送机关', '发文机关标志'})
    title_words = ()
    detect_order = 0
    profile = PROFILE
    meta_keys = {'份号': 'copy_no', '密级': 'secrecy', '密级和保密期限': 'secrecy', '紧急程度': 'urgency', '发文机关标志': 'letterhead', '发文字号': 'doc_no', '签发人': 'signer', '抄送': 'cc', '抄送机关': 'cc', '印发机关': 'printer', '印发日期': 'print_date', '版记位置': 'cc_position', '印章': 'seal_image', '电子印章': 'seal_image', '印章图片': 'seal_image', '印章大小': 'seal_size', '印章直径': 'seal_size'}
    intro = 'GB/T 9704-2012 法定公文：版头、红线、正文、落款、印章、版记一次排好'
    caption = '通知 · 请示 · 批复 · 纪要'
    samples = ('关于做好2026年元旦春节期间有关工作的通知.txt', '请示_上行文.txt', '公文_联合发文.txt')
    syntax_notes = ('「发文机关署名」「印章」可各写多行：联合发文逐家署名、逐枚盖章，印章并排错位压在成文日期上。', '「印章：路径」配合「印章大小：42」：浮动图片骑年盖月，不推挤文字；版记（抄送/印发）默认贴末页版心底，写「版记位置：随文」则跟随正文。', '标题可省略：正文第一行自动作为标题；上行文写「签发人：」自动排在发文字号右侧。', '正文流按「一、 → （一） → 1. → （1）」自动分级：黑体 / 楷体 / 仿宋 / 仿宋。')
    def render(self, r) -> None:
        self._render_marks_and_letterhead(r)
        r.render_title()
        r.render_recipient()
        r.render_blocks()
        r.render_attachments()
        _, date_para = r.render_signature()
        self._render_seal(r, date_para)
        r.render_note()
        self._render_footer_block(r)
        r.apply_default_furniture()

    def _render_marks_and_letterhead(self, r) -> None:
        g = r.g
        styles = r.styles
        if g.copy_no:
            r.add_para(g.copy_no, styles['copy_no'])
        if g.secrecy:
            r.add_para(g.secrecy, styles['block_tag'])
        if g.urgency:
            r.add_para(g.urgency, styles['block_tag'])
        if g.letterhead:
            r.blank(line_pt=rules.LETTERHEAD_TOP_MM * 72 / 25.4)
            r.add_para(g.letterhead, styles['letterhead'], color=rules.RED_LINE_COLOR)
            r.blank()
            r.blank()
            if g.signer:
                p = r.add_para('', styles['signer_line'], runs=[('　', 'fangsong'), (g.doc_no, 'fangsong'), ('\t', 'fangsong'), ('签发人：', 'fangsong'), (g.signer, 'kaiti')])
                r.right_tab(p, rules.SIZE_BODY_PT)
            elif g.doc_no:
                r.add_para(g.doc_no, styles['doc_no'])
            self._render_red_line(r)
            r.blank()
            r.blank()
            return
        if g.doc_no:
            r.add_para(g.doc_no, styles['doc_no'])
            r.blank()

    @staticmethod
    def _render_red_line(r) -> None:
        '''发文字号下 4mm 处与版心等宽的红色分隔线（空段 + 红色下边框）。'''

        p = r.add_para('', RED_LINE_SPEC)
        ooxml.set_paragraph_border(p, 'bottom', sz=rules.RED_LINE_SZ, color=rules.RED_LINE_COLOR, space=1)

    def _render_seal(self, r, date_para) -> None:
        '''电子印章：浮动图片，水平对准成文日期中心、垂直骑在成文日期行上（骑年盖月）。

        联合发文可写多行「印章：」，多枚印章以成文日期中心为轴并排错开，
        不推挤文字，最左/最右都不超出 156mm 版心。
        '''

        g = r.g
        seals = list(g.seal_images) or ([g.seal_image] if g.seal_image else [])
        if not seals:
            return
        valid = []
        for path in seals:
            if os.path.isfile(path):
                valid.append(path)
            else:
                r.warnings.append(f'印章图片不存在，已跳过：{path}')
        if not valid:
            return
        anchor = date_para
        right_chars = 4.0
        anchor_text = (g.date or '').strip()
        if anchor is None:
            anchor = self._signature_para(r)
            right_chars = 2.0
            anchor_text = (g.signature or '').strip()
        if anchor is None:
            r.warnings.append('填写了印章但缺少落款（成文日期），印章未定位')
            return
        size_mm = _parse_size(g.seal_size, DEFAULT_SEAL_SIZE_MM)
        char_mm = rules.SIZE_BODY_PT * 25.4 / 72
        text_width = r.profile.page.text_width_mm
        date_mm = _visual_chars(anchor_text) * char_mm
        center = text_width - right_chars * char_mm - date_mm / 2
        count = len(valid)
        spacing = size_mm * 1.02 if count > 1 else 0.0
        for index, path in enumerate(valid):
            seal_center = center + (index - (count - 1) / 2) * spacing
            left_mm = seal_center - size_mm / 2
            left_mm = min(max(left_mm, 0.0), max(text_width - size_mm, 0.0))
            try:
                ooxml.add_floating_picture(anchor, path, width_mm=size_mm, offset_x_emu=int(left_mm * 36000), align_y='center', behind_text=False, name='印章' if index == 0 else f'印章{index + 1}')
            except Exception as exc:
                r.warnings.append(f'印章图片无法读取，已跳过：{path}（{exc}）')
                continue

    @staticmethod
    def _signature_para(r):
        '''没有成文日期时，退而把印章压在署名末段上。'''

        if r.g.signature:
            for p in reversed(r.document.paragraphs):
                if not p.text.strip() == r.g.signature.strip():
                    continue
                return p

    def _render_footer_block(self, r) -> None:
        g = r.g
        if not g.cc and not g.printer and not g.print_date:
            return
        r.blank()
        has_print = bool(g.printer or g.print_date)
        block_paras = []
        if g.cc:
            cc = g.cc.strip()
            if not cc.endswith(('。', '.')):
                cc += '。'
            p = r.add_para('抄送：' + cc, r.styles['cc'], keep_with_next=has_print)
            ooxml.set_paragraph_border(p, 'top', sz=rules.THICK_RULE_SZ, space=2)
            ooxml.set_paragraph_border(p, 'bottom', sz=rules.THIN_RULE_SZ if has_print else rules.THICK_RULE_SZ, space=2)
            block_paras.append(p)
        if has_print:
            p = r.add_para('', r.styles['print_line'], runs=[(g.printer, 'fangsong'), ('\t', 'fangsong'), (g.print_date, 'fangsong')])
            r.right_tab(p, rules.SIZE_SMALL_PT)
            if not g.cc:
                ooxml.set_paragraph_border(p, 'top', sz=rules.THICK_RULE_SZ, space=2)
            ooxml.set_paragraph_border(p, 'bottom', sz=rules.THICK_RULE_SZ, space=2)
            block_paras.append(p)
        if self._footer_block_at_bottom(g):
            width_twips = int(round(r.profile.page.text_width_mm * 1440 / 25.4))
            for p in block_paras:
                ooxml.set_paragraph_frame(p, width_twips=width_twips)

    @staticmethod
    def _footer_block_at_bottom(g: GongwenDoc) -> bool:
        return (g.cc_position or '').strip().lower() not in _CC_FLOW_VALUES

    def validate(self, doc: GongwenDoc) -> List[str]:
        tips = []
        if not doc.title:
            tips.append('未识别到标题：请写「标题：……」或把标题放在第一行')
        if not doc.blocks:
            tips.append('未识别到正文内容')
        if doc.doc_no and not doc.letterhead:
            tips.append('有发文字号但缺少「发文机关标志」，将按白头文件排版（不渲染红头与红线）')
        if doc.letterhead and not doc.doc_no:
            tips.append('有发文机关标志但缺少「发文字号」')
        if doc.signer and not doc.doc_no:
            tips.append('有签发人但缺少「发文字号」')
        if doc.signature and not doc.date:
            tips.append('有发文机关署名但缺少「成文日期」')
        if doc.date and not RE_DATE.match(doc.date):
            tips.append(f'成文日期「{doc.date}」不是「YYYY年M月D日」格式，请核对')
        if doc.doc_no and not RE_DOC_NO_YEAR.search(doc.doc_no):
            tips.append(f'发文字号「{doc.doc_no}」的年份建议使用六角括号〔〕，如「×政发〔2026〕1号」')
        if doc.print_date and not doc.printer:
            tips.append('有印发日期但缺少「印发机关」')
        seals = doc.seal_images or ([doc.seal_image] if doc.seal_image else [])
        for path in seals:
            if os.path.isfile(path):
                continue
            tips.append(f'印章图片不存在：{path}')
        usable = [path for path in seals if os.path.isfile(path)]
        if len(doc.signatures) > 1:
            if 0 < len(usable) < len(doc.signatures):
                tips.append(f'联合发文有 {len(doc.signatures)} 家署名，但只有 {len(usable)} 枚可用印章（请按署名顺序逐个写「印章：」）')
        return tips

    def summary(self, doc: GongwenDoc) -> List[str]:
        lines = [f'标题：{''.join(doc.title) or '（无，标题由首行承担）'}']
        position = '贴底' if self._footer_block_at_bottom(doc) else '随文'
        lines.append(f'附件：{len(doc.attachments)} 项；版记：{'有（' + position + '）' if doc.cc or doc.printer or doc.print_date else '无'}')
        if len(doc.signatures) > 1:
            lines.append(f'联合发文：{len(doc.signatures)} 家署名（{'、'.join(doc.signatures)}）')
        seals = doc.seal_images or ([doc.seal_image] if doc.seal_image else [])
        if len(seals) == 1:
            lines.append(f'印章：{seals[0]}（直径 {_parse_size(doc.seal_size, DEFAULT_SEAL_SIZE_MM):g}mm）')
            return lines
        if seals:
            lines.append(f'印章：{len(seals)} 枚并排压在成文日期上（直径 {_parse_size(doc.seal_size, DEFAULT_SEAL_SIZE_MM):g}mm）')
        return lines


def _parse_size(value: str, default: float) -> float:
    match = re.search('\\d+(?:\\.\\d+)?', value or '')
    if match:
        return float(match.group())
    return default

def _visual_chars(text: str) -> float:
    '''按全角/半角估算文本宽度（汉字 1 字宽，数字/字母 0.5 字宽）。'''

    return sum((1.0 if ord(ch) > 11904 else 0.5 for ch in text))

MODULE = GongwenModule()
