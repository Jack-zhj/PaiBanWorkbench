'''排版效果预览：把生成的 .docx 解析成逐页可绘制的图元（不依赖 Word / WPS）。

预览以“已生成的 docx 文件”为唯一事实来源：
- 读取正文段落（对齐、缩进、行距、边框、底纹、分页、框架）、表格（固定列宽、表头底色、
  边框）、图片（嵌入式与浮动式印章）、分节（页面尺寸、页边距、页码格式、首页不同、奇偶页）；
- 读取页眉 / 页脚部件，替换 PAGE / NUMPAGES / SECTIONPAGES 域为真实页码；
- 用纯 Python 做中文断行与分页：字宽按 em 估算（非 ASCII 字符 1 字宽、ASCII 半字宽，
  正好对应公文 28 字/行），因此离屏与桌面环境下的布局结果一致；
- 每页输出 TextItem / RectItem / LineItem / ImageItem，由界面层用 QPainter 绘制。
'''

from __future__ import annotations
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import (Dict, List, Optional, Tuple)
from docx import Document
from docx.oxml.ns import qn
from PyQt5.QtCore import (QPointF, QRectF, Qt)
from PyQt5.QtGui import (QColor, QFont, QImage, QPainter, QPen)
PX_PER_MM = 3.7795275590551185
TWIP_PX = 0.06666666666666667
EMU_PX = 0.00010498687664041995
PT_PX = 1.3333333333333333
DEFAULT_FONT_PX = 14
_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
_WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
_CLOSING = '，。、；：！？）】》」』”’…·％%.,;:!?)]}'
_OPENING = '（【《「『“‘([{'
_WORD_CHARS = re.compile("[A-Za-z0-9_@#$%&+\\-./\\\\']+")

def _w(tag: str) -> str:
    return f'{{{_W!s}}}{tag!s}'

def _wp(tag: str) -> str:
    return f'{{{_WP!s}}}{tag!s}'

def _a(tag: str) -> str:
    return f'{{{_A!s}}}{tag!s}'

def _r(tag: str) -> str:
    return f'{{{_R!s}}}{tag!s}'

def _twips(value, default: float=0.0) -> float:
    try:
        return float(value) * TWIP_PX
    except (TypeError, ValueError):
        return default

def _int(value, default: int=0) -> int:
    try:
        return int(float(value))
    except (TypeError, ValueError):
        return default

def _color(value: Optional[str]) -> str:
    if not value or value.lower() in ('auto', 'none'):
        return '#000000'
    value = value.strip().lstrip('#')
    if re.fullmatch('[0-9A-Fa-f]{6}', value):
        return '#' + value.upper()
    return '#000000'

@dataclass(frozen=True)
class TextStyle:
    family: 'str' = 'SimSun'
    size_px: 'int' = DEFAULT_FONT_PX
    bold: 'bool' = False
    italic: 'bool' = False
    underline: 'bool' = False
    color: 'str' = '#000000'

@dataclass
class TextItem:
    x: 'float'
    baseline: 'float'
    text: 'str'
    style: 'TextStyle'

@dataclass
class RectItem:
    x: 'float'
    y: 'float'
    w: 'float'
    h: 'float'
    fill: 'str' = ''
    border: 'str' = ''
    border_width: 'float' = 0.75

@dataclass
class LineItem:
    x1: 'float'
    y1: 'float'
    x2: 'float'
    y2: 'float'
    width: 'float' = 1.0
    color: 'str' = '#000000'

@dataclass
class ImageItem:
    x: 'float'
    y: 'float'
    w: 'float'
    h: 'float'
    image: 'QImage'

@dataclass
class PreviewPage:
    width: 'float'
    height: 'float'
    section: 'int'
    number: 'str'
    items: 'List[object]' = field(default_factory=list)

@dataclass
class PreviewDocument:
    source: 'Path'
    pages: 'List[PreviewPage]'
    page_width: 'float'
    page_height: 'float'

@dataclass
class _TextTok:
    text: 'str'
    style: 'TextStyle'

@dataclass
class _BreakTok:
    pass

@dataclass
class _PageBreakTok:
    pass

@dataclass
class _ImageTok:
    w: 'float'
    h: 'float'
    image: 'QImage'

@dataclass
class _AnchorTok:
    rel_h: 'str'
    h_align: 'str'
    h_value: 'float'
    rel_v: 'str'
    v_align: 'str'
    v_value: 'float'
    w: 'float'
    h: 'float'
    image: 'QImage'

@dataclass
class _Spacing:
    before: 'float' = 0.0
    after: 'float' = 0.0
    rule: 'str' = 'auto'
    line_px: 'float' = 0.0
    multiplier: 'float' = 1.0

@dataclass
class _ParaProps:
    align: 'str' = 'left'
    left: 'float' = 0.0
    right: 'float' = 0.0
    first_line: 'float' = 0.0
    spacing: '_Spacing' = field(default_factory=_Spacing)
    page_break_before: 'bool' = False
    border_top: 'Optional[Tuple[float, str]]' = None
    border_bottom: 'Optional[Tuple[float, str]]' = None
    shading: 'str' = ''
    frame: 'Optional[dict]' = None
    tokens: 'list' = field(default_factory=list)

@dataclass
class _Atom:
    kind: 'str' = 'text'
    text: 'str' = ''
    style: 'Optional[TextStyle]' = None
    width: 'float' = 0.0
    height: 'float' = 0.0
    image: 'object' = None

@dataclass
class _Section:
    index: 'int'
    page_w: 'float'
    page_h: 'float'
    margin_top: 'float'
    margin_right: 'float'
    margin_bottom: 'float'
    margin_left: 'float'
    header_dist: 'float'
    footer_dist: 'float'
    title_pg: 'bool'
    num_fmt: 'str'
    num_start: 'Optional[int]'
    headers: 'Dict[str, str]' = field(default_factory=dict)
    footers: 'Dict[str, str]' = field(default_factory=dict)
    @property
    def content_left(self) -> float:
        return self.margin_left

    @property
    def content_top(self) -> float:
        return self.margin_top

    @property
    def content_right(self) -> float:
        return self.page_w - self.margin_right

    @property
    def content_bottom(self) -> float:
        return self.page_h - self.margin_bottom

    @property
    def content_width(self) -> float:
        return self.page_w - self.margin_left - self.margin_right


@dataclass
class _Flow:
    items: 'List[object]'
    y: 'float'
    x_left: 'float'
    width: 'float'
    bottom: 'float'
    allow_paging: 'bool' = True

def char_width(ch: str, size_px: float) -> float:
    '''单个字符宽度：ASCII 半字宽，其余（中日韩、全角标点）一字宽。'''

    return size_px * (0.5 if ord(ch) < 128 else 1.0)

def text_width(text: str, size_px: float) -> float:
    return sum((char_width(ch, size_px) for ch in text))

def _atoms_from_text(text: str, style: TextStyle) -> List[_Atom]:
    atoms = []
    i, n = 0, len(text)
    while i < n:
        ch = text[i]
        if ch == ' ' or ch == '　':
            atoms.append(_Atom('text', ch, style, char_width(ch, style.size_px)))
            i += 1
        elif ord(ch) < 128 and _WORD_CHARS.match(ch):
            match = _WORD_CHARS.match(text, i)
            word = match.group(0) if match else ch
            atoms.append(_Atom('text', word, style, text_width(word, style.size_px)))
            i += len(word)
        else:
            atoms.append(_Atom('text', ch, style, char_width(ch, style.size_px)))
            i += 1
    return atoms

def _wrap_atoms(atoms: List[_Atom], first_width: float, rest_width: float) -> List[Optional[List[_Atom]]]:
    '''把原子流断成行；None 表示段内强制分页（w:br type=page）。'''

    entries = []
    cur = []
    cur_w = 0.0
    avail = max(20.0, first_width)
    def push_line():
        nonlocal cur_w, cur, avail
        while cur and cur[-1].kind == 'text' and cur[-1].text == ' ':
            cur_w -= cur[-1].width
            cur.pop()
        entries.append(cur)
        cur = []
        cur_w = 0.0
        avail = max(20.0, rest_width)

    for atom in atoms:
        if atom.kind == 'break':
            push_line()
            continue
        if atom.kind == 'pagebreak':
            if cur:
                push_line()
            entries.append(None)
            avail = max(20.0, rest_width)
            continue
        w = atom.width
        if atom.kind == 'text' and atom.text == ' ':
            if not cur:
                continue
        if cur and cur_w + w > avail + 1e-6:
            if atom.kind == 'text' and len(atom.text) == 1 and atom.text in _CLOSING:
                cur.append(atom)
                cur_w += w
                push_line()
                continue
            if atom.kind == 'text' and len(atom.text) > 1:
                for ch in atom.text:
                    cw = char_width(ch, atom.style.size_px)
                    if cur and cur_w + cw > avail + 1e-6:
                        push_line()
                    cur.append(_Atom('text', ch, atom.style, cw))
                    cur_w += cw
                continue
            push_line()
        cur.append(atom)
        cur_w += w
        continue
    if cur or not entries:
        entries.append(cur)
    return entries

def _line_metrics(atoms: List[_Atom], spacing: _Spacing) -> Tuple[float, float]:
    '''返回 (行高 px, 基准字号 px)。'''

    sizes = [a.style.size_px for a in atoms if a.kind == 'text' if a.style is not None]
    base = max(sizes) if sizes else DEFAULT_FONT_PX
    natural = base * 1.35
    if spacing.rule == 'exact' and spacing.line_px > 0:
        height = spacing.line_px
    elif spacing.rule == 'atLeast' and spacing.line_px > 0:
        height = max(spacing.line_px, natural)
    else:
        height = natural * spacing.multiplier
    img_h = max((a.height for a in atoms if a.kind == 'image' if a.height), default=0.0)
    if img_h > height:
        height = img_h + 2.0
    return height, base

def _emit_line(items: List[object], atoms: List[_Atom], x0: float, avail: float, y_top: float, line_h: float, align: str, justify: bool, base_size: float) -> None:
    if not atoms:
        return
    total_w = sum((a.width for a in atoms))
    if align == 'center':
        x = x0 + max(0.0, (avail - total_w) / 2.0)
    elif align == 'right':
        x = x0 + max(0.0, avail - total_w)
    else:
        x = x0
    fs = max((a.style.size_px for a in atoms if a.kind == 'text' if a.style is not None), default=base_size)
    baseline = y_top + (line_h - fs) / 2.0 + fs * 0.86
    extra = avail - total_w if justify and total_w < avail else 0.0
    if extra > 0.5:
        chars = []
        for atom in atoms:
            if atom.kind == 'image':
                chars.append(('', atom))
            else:
                for ch in atom.text:
                    chars.append((ch, atom.style))
        while chars and chars[-1][0] == ' ':
            chars.pop()
        gaps = max(1, len(chars) - 1)
        gap = extra / gaps
        cursor = x
        for ch, obj in chars:
            if ch == '':
                atom = obj
                items.append(ImageItem(cursor, y_top + (line_h - atom.height) / 2.0, atom.width, atom.height, atom.image))
                cursor += atom.width
            else:
                items.append(TextItem(cursor, baseline, ch, obj))
                cursor += char_width(ch, obj.size_px) + gap
        return
    cursor = x
    run_chars = []
    run_style = None
    run_x = x
    def flush():
        nonlocal run_chars, run_style
        if run_chars and run_style is not None:
            items.append(TextItem(run_x, baseline, ''.join(run_chars), run_style))
        run_chars = []
        run_style = None

    for atom in atoms:
        if atom.kind == 'image':
            flush()
            items.append(ImageItem(cursor, y_top + (line_h - atom.height) / 2.0, atom.width, atom.height, atom.image))
            cursor += atom.width
            continue
        style = atom.style
        if run_chars and style != run_style:
            flush()
        if not run_chars:
            run_style = style
            run_x = cursor
        run_chars.append(atom.text)
        cursor += atom.width
    flush()

def _run_style(r_el, default: TextStyle) -> TextStyle:
    rpr = r_el.find(_w('rPr'))
    if rpr is None:
        return default
    family, size, bold, italic, underline, color = default.family, default.size_px, default.bold, default.italic, default.underline, default.color
    fonts = rpr.find(_w('rFonts'))
    if fonts is not None:
        family = fonts.get(_w('eastAsia')) or fonts.get(_w('ascii')) or family
    sz = rpr.find(_w('sz'))
    if sz is not None:
        try:
            size = max(6, int(round(float(sz.get(_w('val'))) / 2.0 * PT_PX)))
        except (TypeError, ValueError):
            pass
    def toggle(name: str) -> Optional[bool]:
        el = rpr.find(_w(name))
        if el is None:
            return
        return (el.get(_w('val')) or 'true').lower() not in ('0', 'false', 'off', 'none')

    b = toggle('b')
    if b is not None:
        bold = b
    i = toggle('i')
    if i is not None:
        italic = i
    u = toggle('u')
    if u is not None:
        underline = u
    color_el = rpr.find(_w('color'))
    if color_el is not None:
        color = _color(color_el.get(_w('val')))
    return TextStyle(family, size, bold, italic, underline, color)

def _parse_drawing(drawing_el, part) -> List[object]:
    '''解析 w:drawing：返回 _ImageTok（嵌入式）或 _AnchorTok（浮动式）。'''

    tokens = []
    inline = drawing_el.find(_wp('inline'))
    anchor = drawing_el.find(_wp('anchor'))
    node = inline if inline is not None else anchor
    if node is None:
        return tokens
    extent = node.find(_wp('extent'))
    if extent is None:
        return tokens
    cx = _int(extent.get('cx'))
    cy = _int(extent.get('cy'))
    blip = node.find('.//' + _a('blip'))
    if blip is None:
        return tokens
    rid = blip.get(_r('embed'))
    if not rid:
        return tokens
    image_part = part.related_parts.get(rid)
    if image_part is None:
        return tokens
    image = QImage.fromData(image_part.blob)
    if image.isNull():
        return tokens
    w, h = cx * EMU_PX, cy * EMU_PX
    if anchor is None:
        tokens.append(_ImageTok(w, h, image))
        return tokens
    def position(tag: str):
        el = anchor.find(_wp(tag))
        if el is None:
            return ('margin', 'left', 0.0)
        rel = el.get('relativeFrom') or 'margin'
        offset = el.find(_wp('posOffset'))
        if offset is not None and offset.text:
            return rel, 'offset', _int(offset.text) * EMU_PX
        align = el.find(_wp('align'))
        if align is not None and align.text:
            return rel, align.text.strip(), 0.0
        return rel, 'offset', 0.0

    rel_h, h_align, h_val = position('positionH')
    rel_v, v_align, v_val = position('positionV')
    tokens.append(_AnchorTok(rel_h, h_align, h_val, rel_v, v_align, v_val, w, h, image))
    return tokens

def _parse_tokens(p_el, part, default_style: TextStyle, page_context: Optional[dict]=None) -> List[object]:
    '''把段落里的 w:r 序列解析成文本 / 换行 / 分页 / 图片 token（支持 PAGE 等域替换）。'''

    tokens = []
    instr_all = ''.join((''.join((t.text or '' for t in r.findall(_w('instrText')))) for r in p_el.findall(_w('r'))))
    if 'TOC' in instr_all and page_context is None:
        hint = TextStyle('SimSun', 16, False, True, False, '#7A8595')
        return [_TextTok('（目录将在 Word / WPS 打开文档时自动更新）', hint)]
    field_state = None
    field_instr = ''
    field_replaced = False
    def handle_run(r_el):
        nonlocal field_state, field_instr, field_replaced
        style = _run_style(r_el, default_style)
        for sub in r_el:
            tag = sub.tag
            if tag == _w('fldChar'):
                ftype = sub.get(_w('fldCharType'))
                if ftype == 'begin':
                    field_state, field_instr, field_replaced = 'instr', '', False
                    continue
                if ftype == 'separate':
                    field_state = 'result'
                    continue
                if ftype == 'end':
                    field_state, field_instr, field_replaced = None, '', False
                    continue
                continue
            if tag == _w('instrText'):
                if field_state == 'instr':
                    field_instr += sub.text or ''
                    continue
                continue
            if tag == _w('t'):
                text = sub.text or ''
                if not text:
                    continue
                if field_state == 'instr':
                    continue
                if field_state == 'result':
                    if page_context is not None and not field_replaced:
                        upper = field_instr.upper()
                        if 'PAGE' in upper and 'NUMPAGES' not in upper and 'SECTIONPAGES' not in upper:
                            tokens.append(_TextTok(str(page_context.get('page', '')), style))
                            field_replaced = True
                            continue
                        if 'SECTIONPAGES' in upper:
                            tokens.append(_TextTok(str(page_context.get('section_pages', '')), style))
                            field_replaced = True
                            continue
                        if 'NUMPAGES' in upper:
                            tokens.append(_TextTok(str(page_context.get('total_pages', '')), style))
                            field_replaced = True
                            continue
                    if page_context is not None:
                        if field_replaced:
                            continue
                tokens.append(_TextTok(text, style))
                continue
            if tag == _w('tab'):
                tokens.append(_TextTok('    ', style))
                continue
            if tag == _w('br'):
                if sub.get(_w('type')) == 'page':
                    tokens.append(_PageBreakTok())
                    continue
                tokens.append(_BreakTok())
                continue
            if tag == _w('cr'):
                tokens.append(_BreakTok())
                continue
            if tag == _w('noBreakHyphen'):
                tokens.append(_TextTok('-', style))
                continue
            if tag != _w('drawing'):
                continue
            tokens.extend(_parse_drawing(sub, part))
            continue

    for child in p_el:
        if child.tag == _w('r'):
            handle_run(child)
        elif child.tag == _w('hyperlink'):
            for r in child.findall(_w('r')):
                handle_run(r)
    return tokens

def _parse_para(p_el, part, default_style: Optional[TextStyle]=None) -> _ParaProps:
    base_style = default_style or TextStyle()
    tokens = _parse_tokens(p_el, part, base_style)
    props = _ParaProps(tokens=tokens)
    ppr = p_el.find(_w('pPr'))
    if ppr is None:
        return props
    mark_px = None
    mark_rpr = ppr.find(_w('rPr'))
    if mark_rpr is not None:
        mark_sz = mark_rpr.find(_w('sz'))
        if mark_sz is not None:
            try:
                mark_px = float(mark_sz.get(_w('val'))) / 2.0 * PT_PX
            except (TypeError, ValueError):
                mark_px = None
    if mark_px is None:
        for tok in tokens:
            if not isinstance(tok, _TextTok):
                continue
            mark_px = float(tok.style.size_px)
            break
    base_px = mark_px or DEFAULT_FONT_PX
    jc = ppr.find(_w('jc'))
    if jc is not None:
        val = jc.get(_w('val')) or 'left'
        props.align = {'start': 'left', 'end': 'right', 'justify': 'both', 'distribute': 'both'}.get(val, val)
        if props.align not in ('left', 'center', 'right', 'both'):
            props.align = 'left'
    ind = ppr.find(_w('ind'))
    if ind is not None:
        def length(attr: str, chars_attr: str) -> float:
            raw = ind.get(_w(attr))
            if raw is not None:
                return _twips(raw)
            chars = ind.get(_w(chars_attr))
            if chars is not None:
                try:
                    return float(chars) / 100.0 * base_px
                except ValueError:
                    return 0.0
            return 0.0

        props.left = length('left', 'leftChars') or length('start', 'startChars') or 0.0
        props.right = length('right', 'rightChars') or length('end', 'endChars') or 0.0
        first = ind.get(_w('firstLine'))
        hanging = ind.get(_w('hanging'))
        if first is not None:
            props.first_line = _twips(first)
        elif hanging is not None:
            props.first_line = -_twips(hanging)
        else:
            fchars = ind.get(_w('firstLineChars'))
            hchars = ind.get(_w('hangingChars'))
            if fchars is not None:
                try:
                    props.first_line = float(fchars) / 100.0 * base_px
                except ValueError:
                    pass
            elif hchars is not None:
                try:
                    props.first_line = -float(hchars) / 100.0 * base_px
                except ValueError:
                    pass
    spacing_el = ppr.find(_w('spacing'))
    if spacing_el is not None:
        sp = _Spacing()
        sp.before = _twips(spacing_el.get(_w('before')))
        sp.after = _twips(spacing_el.get(_w('after')))
        line_raw = spacing_el.get(_w('line'))
        rule = spacing_el.get(_w('lineRule')) or 'auto'
        if line_raw is not None:
            line_val = _int(line_raw)
            if rule == 'exact':
                sp.rule, sp.line_px = 'exact', line_val * TWIP_PX
            elif rule == 'atLeast':
                sp.rule, sp.line_px = 'atLeast', line_val * TWIP_PX
            else:
                sp.rule, sp.multiplier = 'auto', line_val / 240.0
        props.spacing = sp
    pbb = ppr.find(_w('pageBreakBefore'))
    if pbb is not None:
        if (pbb.get(_w('val')) or 'true').lower() not in ('0', 'false', 'off'):
            props.page_break_before = True
    borders = ppr.find(_w('pBdr'))
    if borders is not None:
        for side in ('top', 'bottom'):
            el = borders.find(_w(side))
            if el is None:
                continue
            val = (el.get(_w('val')) or 'single').lower()
            if val in ('nil', 'none'):
                continue
            sz = _int(el.get(_w('sz')), 4) / 8.0 * PT_PX
            width = max(0.6, sz)
            color = _color(el.get(_w('color')))
            if side == 'top':
                props.border_top = width, color
            else:
                props.border_bottom = width, color
    shd = ppr.find(_w('shd'))
    if shd is not None:
        fill = shd.get(_w('fill'))
        if fill and fill.lower() not in ('auto', 'none'):
            props.shading = _color(fill)
    frame = ppr.find(_w('framePr'))
    if frame is not None:
        props.frame = {'width': _twips(frame.get(_w('w'))) if frame.get(_w('w')) else 0.0, 'x_align': frame.get(_w('xAlign')) or 'left', 'y_align': frame.get(_w('yAlign')) or 'bottom', 'v_anchor': frame.get(_w('vAnchor')) or 'margin'}
    return props

def _roman(n: int, upper: bool=True) -> str:
    if n <= 0:
        return str(n)
    table = [(1000, 'M'), (900, 'CM'), (500, 'D'), (400, 'CD'), (100, 'C'), (90, 'XC'), (50, 'L'), (40, 'XL'), (10, 'X'), (9, 'IX'), (5, 'V'), (4, 'IV'), (1, 'I')]
    out = []
    for value, sym in table:
        while n >= value:
            out.append(sym)
            n -= value
    text = ''.join(out)
    if upper:
        return text
    return text.lower()

def _letters(n: int, upper: bool=True) -> str:
    if n <= 0:
        return str(n)
    out = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr((65 if upper else 97) + rem))
    return ''.join(reversed(out))

def format_page_number(n: int, fmt: str) -> str:
    fmt = (fmt or 'decimal').lower()
    if fmt == 'upperroman':
        return _roman(n, True)
    if fmt == 'lowerroman':
        return _roman(n, False)
    if fmt == 'upperletter':
        return _letters(n, True)
    if fmt == 'lowerletter':
        return _letters(n, False)
    return str(n)

class _Builder:
    def __init__(self, docx_path: Path):
        self.source = Path(docx_path)
        self.document = Document(str(docx_path))
        self.part = self.document.part
        self._body = self.document.element.body
        self._raw = []
        self._sections = []
        self._items = []
        self._sec = None
        self._y = 0.0
        self._even_odd = self._body_even_odd()

    def _body_even_odd(self) -> bool:
        try:
            settings = self.document.settings.element
        except Exception:
            return False
        el = settings.find(_w('evenAndOddHeaders'))
        if el is None:
            return False
        return (el.get(_w('val')) or 'true').lower() not in ('0', 'false', 'off')

    def _new_page(self) -> None:
        self._items = []
        self._raw.append((self._sec, self._items))
        self._y = self._sec.content_top

    def _groups(self) -> List[Tuple[List[object], object]]:
        elements = [el for el in self._body if el.tag in (_w('p'), _w('tbl'))]
        body_sect = self._body.find(_w('sectPr'))
        groups = []
        cur = []
        for el in elements:
            cur.append(el)
            if el.tag == _w('p'):
                ppr = el.find(_w('pPr'))
                sect = ppr.find(_w('sectPr')) if ppr is not None else None
                if sect is not None:
                    groups.append((cur, sect))
                    cur = []
        if cur:
            groups.append((cur, body_sect))
        if not groups:
            groups.append(([], body_sect))
        return groups

    def _make_section(self, index: int, sect_pr, headers: Dict[str, str], footers: Dict[str, str]) -> _Section:
        page_w = page_h = 0.0
        top = right = bottom = left = 0.0
        header_dist = footer_dist = 42.5
        title_pg = False
        num_fmt = 'decimal'
        num_start = None
        if sect_pr is not None:
            pg_sz = sect_pr.find(_w('pgSz'))
            if pg_sz is not None:
                page_w = _twips(pg_sz.get(_w('w'))) or 210 * PX_PER_MM
                page_h = _twips(pg_sz.get(_w('h'))) or 297 * PX_PER_MM
            pg_mar = sect_pr.find(_w('pgMar'))
            if pg_mar is not None:
                top = _twips(pg_mar.get(_w('top')), 1440 * TWIP_PX)
                right = _twips(pg_mar.get(_w('right')), 1800 * TWIP_PX)
                bottom = _twips(pg_mar.get(_w('bottom')), 1440 * TWIP_PX)
                left = _twips(pg_mar.get(_w('left')), 1800 * TWIP_PX)
                header_dist = _twips(pg_mar.get(_w('header')), 851 * TWIP_PX)
                footer_dist = _twips(pg_mar.get(_w('footer')), 992 * TWIP_PX)
            title_pg = sect_pr.find(_w('titlePg')) is not None
            pg_num = sect_pr.find(_w('pgNumType'))
            if pg_num is not None:
                num_fmt = pg_num.get(_w('fmt')) or 'decimal'
                if pg_num.get(_w('start')) is not None:
                    num_start = _int(pg_num.get(_w('start')))
        if not page_w:
            page_w, page_h = 210 * PX_PER_MM, 297 * PX_PER_MM
        if not top and not bottom:
            top = bottom = 1440 * TWIP_PX
            left = right = 1800 * TWIP_PX
        return _Section(index, page_w, page_h, top, right, bottom, left, header_dist, footer_dist, title_pg, num_fmt, num_start, headers=headers, footers=footers)

    def _layout_para(self, props: _ParaProps, flow: _Flow) -> None:
        if props.page_break_before and flow.allow_paging and flow.items:
            self._new_page()
            flow.items, flow.y = self._items, self._y
        atoms = []
        anchors = []
        for tok in props.tokens:
            if isinstance(tok, _TextTok):
                atoms.extend(_atoms_from_text(tok.text, tok.style))
                continue
            if isinstance(tok, _BreakTok):
                atoms.append(_Atom(kind='break'))
                continue
            if isinstance(tok, _PageBreakTok):
                atoms.append(_Atom(kind='pagebreak'))
                continue
            if isinstance(tok, _ImageTok):
                atoms.append(_Atom(kind='image', width=tok.w, height=tok.h, image=tok.image))
                continue
            if not isinstance(tok, _AnchorTok):
                continue
            anchors.append(tok)
            continue
        avail_total = max(20.0, flow.width - props.left - props.right)
        first_indent = props.first_line
        first_w = max(20.0, avail_total - first_indent)
        rest_w = avail_total
        entries = _wrap_atoms(atoms, first_w, rest_w) if atoms else [[]]
        sp = props.spacing
        flow.y += sp.before
        x_content = flow.x_left + props.left
        if props.border_top:
            width, color = props.border_top
            flow.items.append(LineItem(x_content, flow.y, flow.x_left + flow.width - props.right, flow.y, width, color))
        if props.shading:
            pass
        non_empty = [e for e in entries if e is not None]
        last_entry = non_empty[-1] if non_empty else None
        line_index = 0
        anchors_done = False
        for entry in entries:
            if entry is None:
                if flow.allow_paging:
                    self._new_page()
                    flow.items, flow.y = self._items, self._y
                line_index += 1
                continue
            line_h, base_size = _line_metrics(entry, sp)
            if flow.allow_paging and flow.y + line_h > flow.bottom + 0.5 and flow.y > self._sec.content_top - 0.01:
                self._new_page()
                flow.items, flow.y = self._items, self._y
            y_top = flow.y
            if props.shading:
                flow.items.append(RectItem(flow.x_left + props.left, y_top, avail_total, line_h, fill=props.shading))
            if anchors and not anchors_done:
                self._emit_anchors(anchors, flow, y_top, line_h)
                anchors_done = True
            if line_index == 0:
                x_line = x_content + first_indent
                w_line = first_w
            else:
                x_line = x_content
                w_line = rest_w
            is_last = entry is last_entry is None
            _emit_line(flow.items, entry, x_line, w_line, y_top, line_h, props.align, props.align == 'both' and not is_last, base_size)
            flow.y = y_top + line_h
            line_index += 1
            continue
        if props.border_bottom:
            width, color = props.border_bottom
            flow.items.append(LineItem(x_content, flow.y, flow.x_left + flow.width - props.right, flow.y, width, color))
        flow.y += sp.after

    def _emit_anchors(self, anchors: List[_AnchorTok], flow: _Flow, y_top: float, line_h: float) -> None:
        sec = self._sec
        for a in anchors:
            if a.rel_h == 'page':
                base_x, area_w = 0.0, sec.page_w
            elif a.rel_h == 'paragraph':
                base_x, area_w = sec.content_left, sec.content_width
            else:
                base_x, area_w = sec.content_left, sec.content_width
            if a.h_align == 'center':
                x = base_x + (area_w - a.w) / 2.0
            elif a.h_align == 'right':
                x = base_x + area_w - a.w
            elif a.h_align == 'left':
                x = base_x
            else:
                x = base_x + a.h_value
            if a.v_align == 'center':
                y = y_top + (line_h - a.h) / 2.0
            elif a.v_align == 'top':
                y = y_top
            elif a.v_align == 'bottom':
                y = y_top + line_h - a.h
            else:
                y = y_top + a.v_value
            flow.items.append(ImageItem(x, y, a.w, a.h, a.image))
            continue

    def _flush_frame(self, props_list: List[_ParaProps]) -> None:
        '''版记等框架段落：先按框架宽度排版，再整体锚定到当前页版心底端。'''

        sec = self._sec
        frame = props_list[0].frame or {}
        fw = frame.get('width') or sec.content_width
        sub = _Flow(items=[], y=0.0, x_left=0.0, width=fw, bottom=1000000000000.0, allow_paging=False)
        for props in props_list:
            saved = props.frame
            props.frame = None
            self._layout_para(props, sub)
            props.frame = saved
        height = sub.y
        if not sub.items:
            return
        content_bottom = sec.content_bottom
        top = content_bottom - height
        if top < sec.content_top:
            top = sec.content_top
        x_align = frame.get('x_align', 'left')
        if x_align == 'center':
            x = sec.content_left + (sec.content_width - fw) / 2.0
        elif x_align == 'right':
            x = sec.content_right - fw
        else:
            x = sec.content_left
        for item in sub.items:
            if isinstance(item, TextItem):
                item.x += x
                item.baseline += top
            elif isinstance(item, RectItem):
                item.x += x
                item.y += top
            elif isinstance(item, LineItem):
                item.x1 += x
                item.x2 += x
                item.y1 += top
                item.y2 += top
            elif isinstance(item, ImageItem):
                item.x += x
                item.y += top
            self._items.append(item)
            continue

    def _layout_table(self, tbl) -> None:
        sec = self._sec
        flow = _Flow(self._items, self._y, sec.content_left, sec.content_width, sec.content_bottom)
        tbl_pr = tbl.find(_w('tblPr'))
        jc = 'left'
        indent = 0.0
        cell_mar = {'left': 108 * TWIP_PX, 'right': 108 * TWIP_PX, 'top': 0.0, 'bottom': 0.0}
        if tbl_pr is not None:
            jc_el = tbl_pr.find(_w('jc'))
            if jc_el is not None:
                jc = jc_el.get(_w('val')) or 'left'
            ind_el = tbl_pr.find(_w('tblInd'))
            if ind_el is not None:
                indent = _twips(ind_el.get(_w('w')))
            mar = tbl_pr.find(_w('tblCellMar'))
            if mar is not None:
                for side in ('left', 'right', 'top', 'bottom'):
                    el = mar.find(_w(side))
                    if el is not None:
                        if el.get(_w('w')) is not None:
                            cell_mar[side] = _twips(el.get(_w('w')))
        grid = []
        grid_el = tbl.find(_w('tblGrid'))
        if grid_el is not None:
            grid = [_twips(g.get(_w('w'))) for g in grid_el.findall(_w('gridCol'))]
        if not grid:
            first_tr = tbl.find(_w('tr'))
            if first_tr is not None:
                for tc in first_tr.findall(_w('tc')):
                    tc_pr = tc.find(_w('tcPr'))
                    tc_w = tc_pr.find(_w('tcW')) if tc_pr is not None else None
                    grid.append(_twips(tc_w.get(_w('w')), 100.0) if tc_w is not None else 100.0)
        if not grid:
            return
        total_w = sum(grid)
        if total_w > flow.width:
            factor = flow.width / total_w
            grid = [g * factor for g in grid]
            total_w = flow.width
        if jc == 'center':
            table_x = flow.x_left + (flow.width - total_w) / 2.0
        elif jc in ('right', 'end'):
            table_x = flow.x_left + flow.width - total_w
        else:
            table_x = flow.x_left + indent
        col_x = [0.0]
        for g in grid:
            col_x.append(col_x[-1] + g)
        rows = []
        header_layouts = []
        header_count = 0
        for tr in tbl.findall(_w('tr')):
            tr_pr = tr.find(_w('trPr'))
            is_header = False
            if tr_pr is not None:
                th = tr_pr.find(_w('tblHeader'))
                if th is not None:
                    if (th.get(_w('val')) or 'true').lower() not in ('0', 'false', 'off'):
                        is_header = True
            cells = []
            col = 0
            for tc in tr.findall(_w('tc')):
                tc_pr = tc.find(_w('tcPr'))
                span, vmerge, shading, valign = 1, None, '', 'top'
                if tc_pr is not None:
                    gs = tc_pr.find(_w('gridSpan'))
                    if gs is not None:
                        span = max(1, _int(gs.get(_w('val')), 1))
                    vm = tc_pr.find(_w('vMerge'))
                    if vm is not None:
                        vmerge = vm.get(_w('val')) or 'continue'
                    shd = tc_pr.find(_w('shd'))
                    if shd is not None:
                        fill = shd.get(_w('fill'))
                        if fill and fill.lower() not in ('auto', 'none'):
                            shading = _color(fill)
                    va = tc_pr.find(_w('vAlign'))
                    if va is not None:
                        valign = va.get(_w('val')) or 'top'
                width = sum(grid[col:col + span]) if col < len(grid) else grid[-1] * span
                paras = [_parse_para(p, self.part) for p in tc.findall(_w('p'))]
                inner_w = max(12.0, width - cell_mar['left'] - cell_mar['right'])
                cell_flow = _Flow(items=[], y=0.0, x_left=0.0, width=inner_w, bottom=1000000000000.0, allow_paging=False)
                for props in paras:
                    self._layout_para(props, cell_flow)
                heights = cell_flow.y
                cells.append({'col': col, 'span': span, 'width': width, 'shading': shading, 'valign': valign, 'items': cell_flow.items, 'height': heights, 'merge': vmerge})
                col += span
                continue
            content_h = max((c['height'] for c in cells if c['merge'] != 'continue'), default=0.0)
            row_h = max(16.0, content_h) + cell_mar['top'] + cell_mar['bottom']
            layout = {'cells': cells, 'height': row_h, 'is_header': is_header}
            rows.append(layout)
            if not is_header:
                continue
            if header_count != len(rows) - 1:
                continue
            header_count += 1
            header_layouts.append(layout)
            continue
        def draw_row(layout, y):
            for cell in layout['cells']:
                x = table_x + col_x[min(cell['col'], len(col_x) - 1)]
                flow.items.append(RectItem(x, y, cell['width'], layout['height'], fill=cell['shading'], border='#333333', border_width=0.75))
                if cell['merge'] == 'continue':
                    continue
                inner_used = cell['height']
                extra = max(0.0, layout['height'] - cell_mar['top'] - cell_mar['bottom'] - inner_used)
                offset_y = 0.0
                if cell['valign'] == 'center':
                    offset_y = extra / 2.0
                elif cell['valign'] in ('bottom',):
                    offset_y = extra
                dx = x + cell_mar['left']
                dy = y + cell_mar['top'] + offset_y
                for item in cell['items']:
                    self._shift_into(flow.items, item, dx, dy)

        data_rows = [r for r in rows if not r['is_header']]
        first_data_h = data_rows[0]['height'] if data_rows else 0.0
        for i, layout in enumerate(rows):
            need = layout['height']
            if i == 0 and header_layouts:
                need = sum((h['height'] for h in header_layouts)) + first_data_h
            if flow.allow_paging and flow.y + need > flow.bottom + 0.5 and flow.y > sec.content_top + 0.5:
                self._new_page()
                flow.items, flow.y = self._items, self._y
                if not layout['is_header']:
                    for hl in header_layouts:
                        draw_row(hl, flow.y)
                        flow.y += hl['height']
            draw_row(layout, flow.y)
            flow.y += layout['height']
            continue
        self._y = flow.y

    @staticmethod
    def _shift_into(target: List[object], item, dx: float, dy: float) -> None:
        if isinstance(item, TextItem):
            target.append(TextItem(item.x + dx, item.baseline + dy, item.text, item.style))
            return
        if isinstance(item, RectItem):
            target.append(RectItem(item.x + dx, item.y + dy, item.w, item.h, item.fill, item.border, item.border_width))
            return
        if isinstance(item, LineItem):
            target.append(LineItem(item.x1 + dx, item.y1 + dy, item.x2 + dx, item.y2 + dy, item.width, item.color))
            return
        if isinstance(item, ImageItem):
            target.append(ImageItem(item.x + dx, item.y + dy, item.w, item.h, item.image))

    def _part_element(self, rid: Optional[str]):
        if not rid:
            return
        part = self.part.related_parts.get(rid)
        if part is None:
            return
        element = getattr(part, 'element', None)
        if element is None:
            element = getattr(part, '_element', None)
        return element

    def _furniture_items(self, element, sec: _Section, context: dict, is_footer: bool) -> List[object]:
        if element is None:
            return []
        items = []
        flow = _Flow(items=[], y=0.0, x_left=sec.content_left, width=sec.content_width, bottom=1000000000000.0, allow_paging=False)
        for p in element.findall(_w('p')):
            tokens = _parse_tokens(p, self.part, TextStyle(), page_context=context)
            full = _parse_para(p, self.part)
            full.tokens = tokens
            self._layout_para(full, flow)
        if not flow.items:
            return []
        if is_footer:
            start_y = sec.page_h - sec.footer_dist - flow.y
        else:
            start_y = sec.header_dist
        for item in flow.items:
            self._shift_into(items, item, 0.0, start_y)
        return items

    def build(self) -> PreviewDocument:
        groups = self._groups()
        effective_h = {}
        effective_f = {}
        specs = []
        for index, (elements, sect_pr) in enumerate(groups):
            headers = dict(effective_h)
            footers = dict(effective_f)
            if sect_pr is not None:
                for ref in sect_pr.findall(_w('headerReference')):
                    rid = ref.get(_r('id'))
                    if not rid:
                        continue
                    headers[ref.get(_w('type')) or 'default'] = rid
                for ref in sect_pr.findall(_w('footerReference')):
                    rid = ref.get(_r('id'))
                    if not rid:
                        continue
                    footers[ref.get(_w('type')) or 'default'] = rid
            effective_h, effective_f = headers, footers
            sec = self._make_section(index, sect_pr, headers, footers)
            self._sections.append(sec)
            specs.append((sec, elements))
            continue
        for sec, elements in specs:
            self._sec = sec
            self._new_page()
            frame_buf = []
            for el in elements:
                if el.tag == _w('tbl'):
                    if frame_buf:
                        self._flush_frame(frame_buf)
                        frame_buf = []
                    self._layout_table(el)
                else:
                    props = _parse_para(el, self.part)
                    if props.frame is not None:
                        frame_buf.append(props)
                        continue
                    if frame_buf:
                        self._flush_frame(frame_buf)
                        frame_buf = []
                    flow = _Flow(self._items, self._y, sec.content_left, sec.content_width, sec.content_bottom)
                    self._layout_para(props, flow)
                    self._y = flow.y
            if not frame_buf:
                continue
            self._flush_frame(frame_buf)
            continue
        raw = self._raw
        page_records = []
        section_counter = {}
        section_start = {}
        next_number = 1
        for sec, items in raw:
            if sec.index not in section_start:
                section_start[sec.index] = sec.num_start if sec.num_start is not None else next_number
            offset = section_counter.get(sec.index, 0)
            number = section_start[sec.index] + offset
            section_counter[sec.index] = offset + 1
            next_number = number + 1
            page_records.append((sec, items, number, offset))
        section_pages = {}
        for sec, items in raw:
            section_pages[sec.index] = section_pages.get(sec.index, 0) + 1
        total_pages = len(page_records)
        pages = []
        for sec, body_items, number, offset in page_records:
            label = format_page_number(number, sec.num_fmt)
            context = {'page': label, 'total_pages': format_page_number(total_pages, sec.num_fmt), 'section_pages': format_page_number(section_pages.get(sec.index, 1), sec.num_fmt)}
            hdr_el = ftr_el = None
            if sec.title_pg and offset == 0:
                hdr_el = self._part_element(sec.headers.get('first'))
                ftr_el = self._part_element(sec.footers.get('first'))
            else:
                if self._even_odd and number % 2 == 0:
                    h_rid = sec.headers.get('even') or sec.headers.get('default')
                    f_rid = sec.footers.get('even') or sec.footers.get('default')
                else:
                    h_rid = sec.headers.get('default')
                    f_rid = sec.footers.get('default')
                hdr_el = self._part_element(h_rid)
                ftr_el = self._part_element(f_rid)
            header_items = self._furniture_items(hdr_el, sec, context, is_footer=False)
            footer_items = self._furniture_items(ftr_el, sec, context, is_footer=True)
            pages.append(PreviewPage(width=sec.page_w, height=sec.page_h, section=sec.index, number=label, items=header_items + list(body_items) + footer_items))
            continue
        first = pages[0] if pages else None
        return PreviewDocument(source=self.source, pages=pages, page_width=first.width if first else 210 * PX_PER_MM, page_height=first.height if first else 297 * PX_PER_MM)


def build_preview(docx_path) -> PreviewDocument:
    '''读取 docx，返回逐页可绘制的预览文档。'''

    return _Builder(Path(docx_path)).build()

_QT_FONT_CACHE: 'Dict[TextStyle, QFont]' = {}

def qt_font(style: TextStyle) -> QFont:
    font = _QT_FONT_CACHE.get(style)
    if font is None:
        font = QFont(style.family)
        font.setPixelSize(int(style.size_px))
        font.setBold(style.bold)
        font.setItalic(style.italic)
        font.setUnderline(style.underline)
        _QT_FONT_CACHE[style] = font
    return font

def paint_page(painter: QPainter, page: PreviewPage) -> None:
    '''在给定画笔上绘制一页（坐标单位为 96dpi 逻辑像素，页面原点在左上角）。'''

    for item in page.items:
        if isinstance(item, TextItem):
            painter.setFont(qt_font(item.style))
            painter.setPen(QColor(item.style.color))
            painter.drawText(QPointF(item.x, item.baseline), item.text)
            continue
        if isinstance(item, RectItem):
            rect = QRectF(item.x, item.y, item.w, item.h)
            if item.fill:
                painter.setPen(Qt.NoPen)
                painter.setBrush(QColor(item.fill))
                painter.drawRect(rect)
            if item.border:
                pen = QPen(QColor(item.border))
                pen.setWidthF(item.border_width)
                pen.setJoinStyle(Qt.MiterJoin)
                painter.setPen(pen)
                painter.setBrush(Qt.NoBrush)
                painter.drawRect(rect)
                continue
        else:
            if isinstance(item, LineItem):
                pen = QPen(QColor(item.color))
                pen.setWidthF(item.width)
                pen.setCapStyle(Qt.FlatCap)
                painter.setPen(pen)
                painter.drawLine(QPointF(item.x1, item.y1), QPointF(item.x2, item.y2))
                continue
            if not isinstance(item, ImageItem):
                continue
            painter.drawImage(QRectF(item.x, item.y, item.w, item.h), item.image)
            continue

