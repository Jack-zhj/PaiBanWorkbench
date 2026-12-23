'''OOXML 底层工具：字体、字符间距、字符单位缩进、段落边框、文档网格、域代码、奇偶页设置。

python-docx 的高层 API 覆盖不到公文需要的能力（firstLineChars、固定行距、
PAGE 域、奇偶页不同页脚、段落边框、文档网格），这些都在这里补。
'''

from __future__ import annotations
from typing import Optional
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import (Mm, Pt, RGBColor)
ALIGN_MAP = {'left': WD_ALIGN_PARAGRAPH.LEFT, 'center': WD_ALIGN_PARAGRAPH.CENTER, 'right': WD_ALIGN_PARAGRAPH.RIGHT, 'justify': WD_ALIGN_PARAGRAPH.JUSTIFY}
_RPR_AFTER_SPACING = ('w:w', 'w:kern', 'w:position', 'w:sz', 'w:szCs', 'w:highlight', 'w:u', 'w:effect', 'w:bdr', 'w:shd', 'w:fitText', 'w:vertAlign', 'w:rtl', 'w:cs', 'w:em', 'w:lang', 'w:eastAsianLayout', 'w:specVanish', 'w:oMath')
_PPR_AFTER_PBDR = ('w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap', 'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:bidi', 'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind', 'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap', 'w:jc', 'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap', 'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange')
_BORDER_EDGE_ORDER = ('top', 'left', 'bottom', 'right', 'between', 'bar')
_BORDER_TAG = {'top': 'w:top', 'left': 'w:left', 'bottom': 'w:bottom', 'right': 'w:right'}
_EVEN_ODD_SUCCESSORS = ('w:bookFoldRevPrinting', 'w:bookFoldPrinting', 'w:bookFoldPrintingSheets', 'w:drawingGridHorizontalSpacing', 'w:drawingGridVerticalSpacing', 'w:displayHorizontalDrawingGridEvery', 'w:displayVerticalDrawingGridEvery', 'w:doNotUseMarginsForDrawingGridOrigin', 'w:drawingGridHorizontalOrigin', 'w:drawingGridVerticalOrigin', 'w:doNotShadeFormData', 'w:noPunctuationKerning', 'w:characterSpacingControl', 'w:printTwoOnOne', 'w:strictFirstAndLastChars', 'w:noLineBreaksAfter', 'w:noLineBreaksBefore', 'w:savePreviewPicture', 'w:doNotValidateAgainstSchema', 'w:saveInvalidXml', 'w:ignoreMixedContent', 'w:alwaysShowPlaceholderText', 'w:doNotDemarcateInvalidXml', 'w:saveXmlDataOnly', 'w:useXSLTWhenSaving', 'w:saveThroughXslt', 'w:showXMLTags', 'w:alwaysMergeEmptyNamespace', 'w:updateFields', 'w:hdrShapeDefaults', 'w:footnotePr', 'w:endnotePr', 'w:compat', 'w:docVars', 'w:rsids', 'w:mathPr', 'w:attachedSchema', 'w:themeFontLang', 'w:clrSchemeMapping', 'w:doNotIncludeSubdocsInStats', 'w:doNotAutoCompressPictures', 'w:forceUpgrade', 'w:captions', 'w:readModeInkLockDown', 'w:smartTagType', 'w:schemaLibrary', 'w:shapeDefaults', 'w:doNotEmbedSmartTags', 'w:decimalSymbol', 'w:listSeparator')

def style_run(run, font_name: str, size_pt: float, *, bold: bool=False, color: Optional[str]=None, char_spacing_twips: Optional[int]=None) -> None:
    '''设置 run 的中西文字体（含 eastAsia）、字号、加粗、颜色与字符间距。'''

    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = OxmlElement('w:rFonts')
        rpr.insert(0, rfonts)
    for attr in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        rfonts.set(qn(attr), font_name)
    run.font.size = Pt(size_pt)
    if bold:
        run.font.bold = True
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    if char_spacing_twips:
        spacing = rpr.find(qn('w:spacing'))
        if spacing is None:
            spacing = OxmlElement('w:spacing')
            rpr.insert_element_before(spacing, *_RPR_AFTER_SPACING)
        spacing.set(qn('w:val'), str(int(char_spacing_twips)))

def style_paragraph(paragraph, *, align: str='justify', line_pt: Optional[float]=None, line_multiple: Optional[float]=None, before_pt: float=0.0, after_pt: float=0.0, first_line_chars: float=0.0, left_chars: float=0.0, right_chars: float=0.0, hanging_chars: float=0.0, char_pt: float=16.0, keep_next: bool=False, outline_level: Optional[int]=None, page_break_before: bool=False) -> None:
    '''设置段落版式。缩进同时写入「字符」与 twips 两套属性，Word/WPS 都认。'''

    pf = paragraph.paragraph_format
    pf.alignment = ALIGN_MAP.get(align, WD_ALIGN_PARAGRAPH.JUSTIFY)
    pf.space_before = Pt(before_pt)
    pf.space_after = Pt(after_pt)
    if line_multiple is not None:
        pf.line_spacing = float(line_multiple)
    elif line_pt is not None:
        pf.line_spacing = Pt(line_pt)
    if keep_next:
        pf.keep_with_next = True
    if page_break_before:
        pf.page_break_before = True
    if outline_level is not None:
        ppr = paragraph._p.get_or_add_pPr()
        el = ppr.find(qn('w:outlineLvl'))
        if el is None:
            el = OxmlElement('w:outlineLvl')
            ppr.insert_element_before(el, 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange')
        el.set(qn('w:val'), str(int(outline_level)))
    if first_line_chars or left_chars or right_chars or hanging_chars:
        ind = paragraph._p.get_or_add_pPr().get_or_add_ind()
        def twips(chars: float) -> str:
            return str(int(round(chars * char_pt * 20)))

        if left_chars:
            ind.set(qn('w:leftChars'), str(int(round(left_chars * 100))))
            ind.set(qn('w:left'), twips(left_chars))
        if right_chars:
            ind.set(qn('w:rightChars'), str(int(round(right_chars * 100))))
            ind.set(qn('w:right'), twips(right_chars))
        if first_line_chars:
            ind.set(qn('w:firstLineChars'), str(int(round(first_line_chars * 100))))
            ind.set(qn('w:firstLine'), twips(first_line_chars))
        if hanging_chars:
            ind.set(qn('w:hangingChars'), str(int(round(hanging_chars * 100))))
            ind.set(qn('w:hanging'), twips(hanging_chars))

def set_paragraph_border(paragraph, edge: str, *, sz: int=6, color: str='auto', space: int=1) -> None:
    '''给段落加一条边框线（公文用于红色分隔线与版记分隔线）。sz 单位 1/8 磅。'''

    ppr = paragraph._p.get_or_add_pPr()
    pbdr = ppr.find(qn('w:pBdr'))
    if pbdr is None:
        pbdr = OxmlElement('w:pBdr')
        ppr.insert_element_before(pbdr, *_PPR_AFTER_PBDR)
    el = pbdr.find(qn(_BORDER_TAG[edge]))
    if el is None:
        el = OxmlElement(_BORDER_TAG[edge])
        later = [n for n in _BORDER_EDGE_ORDER[_BORDER_EDGE_ORDER.index(edge) + 1:] if n in _BORDER_TAG]
        inserted = False
        for name in later:
            nxt = pbdr.find(qn(_BORDER_TAG[name]))
            if not nxt is not None:
                continue
            nxt.addprevious(el)
            inserted = True
            break
        if not inserted:
            pbdr.append(el)
    el.set(qn('w:val'), 'single')
    el.set(qn('w:sz'), str(int(sz)))
    el.set(qn('w:space'), str(int(space)))
    el.set(qn('w:color'), color)

def set_doc_grid(section, *, line_pitch_twips: int, grid_type: str='lines') -> None:
    '''写文档网格：linePitch 决定“每页 N 行”，lines 类型不强制压缩字号。'''

    sect_pr = section._sectPr
    doc_grid = sect_pr.find(qn('w:docGrid'))
    if doc_grid is None:
        doc_grid = OxmlElement('w:docGrid')
        sect_pr.insert_element_before(doc_grid, 'w:printerSettings', 'w:sectPrChange')
    doc_grid.set(qn('w:type'), grid_type)
    doc_grid.set(qn('w:linePitch'), str(int(line_pitch_twips)))

def enable_even_odd_headers(doc) -> None:
    '''打开“奇偶页不同”，配合 PAGE 域实现单页居右、双页居左的页码。'''

    settings = doc.settings.element
    if settings.find(qn('w:evenAndOddHeaders')) is not None:
        return
    el = OxmlElement('w:evenAndOddHeaders')
    settings.insert_element_before(el, *_EVEN_ODD_SUCCESSORS)

_UPDATE_FIELDS_SUCCESSORS = ('w:hdrShapeDefaults', 'w:footnotePr', 'w:endnotePr', 'w:compat', 'w:docVars', 'w:rsids', 'w:mathPr', 'w:attachedSchema', 'w:themeFontLang', 'w:clrSchemeMapping', 'w:doNotIncludeSubdocsInStats', 'w:doNotAutoCompressPictures', 'w:forceUpgrade', 'w:captions', 'w:readModeInkLockDown', 'w:smartTagType', 'w:schemaLibrary', 'w:shapeDefaults', 'w:doNotEmbedSmartTags', 'w:decimalSymbol', 'w:listSeparator')

def enable_update_fields(doc) -> None:
    '''打开文档时自动更新域：插入 [目录] 后让 Word/WPS 直接生成带页码的目录。'''

    settings = doc.settings.element
    if settings.find(qn('w:updateFields')) is not None:
        return
    el = OxmlElement('w:updateFields')
    el.set(qn('w:val'), 'true')
    settings.insert_element_before(el, *_UPDATE_FIELDS_SUCCESSORS)

def add_field(paragraph, instr: str, placeholder: str, *, font_name: str, size_pt: float, color: Optional[str]=None, dirty: bool=False) -> None:
    '''向段落追加一个简单域（begin / instrText / separate / 占位文本 / end）。

    dirty=True 时在 begin 上标 w:dirty，Word/WPS 打开文档会自动更新该域（用于 TOC）。
    '''

    def _styled_empty_run():
        run = paragraph.add_run()
        style_run(run, font_name, size_pt, color=color)
        return run

    run = _styled_empty_run()
    fld_begin = OxmlElement('w:fldChar')
    fld_begin.set(qn('w:fldCharType'), 'begin')
    if dirty:
        fld_begin.set(qn('w:dirty'), 'true')
    run._r.append(fld_begin)
    run = _styled_empty_run()
    instr_el = OxmlElement('w:instrText')
    instr_el.set(qn('xml:space'), 'preserve')
    instr_el.text = f' {instr} '
    run._r.append(instr_el)
    run = _styled_empty_run()
    fld_sep = OxmlElement('w:fldChar')
    fld_sep.set(qn('w:fldCharType'), 'separate')
    run._r.append(fld_sep)
    cached = paragraph.add_run(placeholder)
    style_run(cached, font_name, size_pt, color=color)
    run = _styled_empty_run()
    fld_end = OxmlElement('w:fldChar')
    fld_end.set(qn('w:fldCharType'), 'end')
    run._r.append(fld_end)

_PPR_AFTER_FRAMEPR = ('w:widowControl', 'w:numPr', 'w:suppressLineNumbers', 'w:pBdr', 'w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap', 'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:bidi', 'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind', 'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap', 'w:jc', 'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap', 'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange')

def set_paragraph_frame(paragraph, *, width_twips: int, v_anchor: str='margin', h_anchor: str='margin', x_align: str='left', y_align: str='bottom', wrap: str='around') -> None:
    '''把段落放进“锚定在版心底端”的段落框架（版记贴末页最后一行）。

    连续多个带完全相同 framePr 的段落会被 Word 合并进同一个框架，
    因此版记的抄送行、印发行要传同样的参数。
    '''

    ppr = paragraph._p.get_or_add_pPr()
    frame = ppr.find(qn('w:framePr'))
    if frame is None:
        frame = OxmlElement('w:framePr')
        ppr.insert_element_before(frame, *_PPR_AFTER_FRAMEPR)
    frame.set(qn('w:wrap'), wrap)
    frame.set(qn('w:vAnchor'), v_anchor)
    frame.set(qn('w:hAnchor'), h_anchor)
    frame.set(qn('w:xAlign'), x_align)
    frame.set(qn('w:yAlign'), y_align)
    frame.set(qn('w:w'), str(int(width_twips)))
    frame.set(qn('w:hSpace'), '0')
    frame.set(qn('w:vSpace'), '0')

_PGNUMTYPE_SUCCESSORS = ('w:cols', 'w:formProt', 'w:vAlign', 'w:noEndnote', 'w:titlePg', 'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid', 'w:printerSettings', 'w:sectPrChange')

def set_page_numbering(section, *, fmt: Optional[str]=None, start: Optional[int]=None) -> None:
    '''设置本节页码格式（fmt：decimal / upperRoman / lowerRoman …）与起始页码。'''

    sect_pr = section._sectPr
    el = sect_pr.find(qn('w:pgNumType'))
    if el is None:
        el = OxmlElement('w:pgNumType')
        sect_pr.insert_element_before(el, *_PGNUMTYPE_SUCCESSORS)
    if fmt:
        el.set(qn('w:fmt'), fmt)
    if start is not None:
        el.set(qn('w:start'), str(int(start)))

_TBLPR_AFTER_TBLW = ('w:jc', 'w:tblCellSpacing', 'w:tblInd', 'w:tblBorders', 'w:shd', 'w:tblLayout', 'w:tblCellMar', 'w:tblLook', 'w:tblCaption', 'w:tblDescription', 'w:tblPrChange')
_TCPR_AFTER_SHD = ('w:noWrap', 'w:tcMar', 'w:textDirection', 'w:tcFitText', 'w:vAlign', 'w:hideMark', 'w:headers', 'w:cellIns', 'w:cellDel', 'w:cellMerge', 'w:tcPrChange')

def _table_width_element(table):
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn('w:tblW'))
    if tbl_w is None:
        tbl_w = OxmlElement('w:tblW')
        tbl_pr.insert_element_before(tbl_w, *_TBLPR_AFTER_TBLW)
    return tbl_w

def set_table_width_pct(table, pct: int=5000) -> None:
    '''表格宽度按版心百分比（5000 = 100%）。'''

    tbl_w = _table_width_element(table)
    tbl_w.set(qn('w:type'), 'pct')
    tbl_w.set(qn('w:w'), str(int(pct)))

def set_table_width_dxa(table, twips) -> None:
    '''表格宽度按绝对 twips（保留原 Word 表格宽度时用）。'''

    tbl_w = _table_width_element(table)
    tbl_w.set(qn('w:type'), 'dxa')
    tbl_w.set(qn('w:w'), str(int(round(twips))))

def set_table_columns(table, widths_twips) -> None:
    '''固定表格列宽：关闭自动调整（tblLayout=fixed），按 twips 逐个写 gridCol 与单元格 tcW。'''

    table.autofit = False
    tbl = table._tbl
    grid = tbl.find(qn('w:tblGrid'))
    if grid is not None:
        cols = grid.findall(qn('w:gridCol'))
        for col, width in zip(cols, widths_twips):
            col.set(qn('w:w'), str(int(width)))
    for row in table.rows:
        for cell, width in zip(row.cells, widths_twips):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn('w:tcW'))
            if tc_w is None:
                tc_w = OxmlElement('w:tcW')
                tc_pr.insert(0, tc_w)
            tc_w.set(qn('w:type'), 'dxa')
            tc_w.set(qn('w:w'), str(int(width)))

def set_cell_shading(cell, fill: str) -> None:
    '''单元格底纹（表头行常用浅灰）。'''

    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn('w:shd'))
    if shd is None:
        shd = OxmlElement('w:shd')
        tc_pr.insert_element_before(shd, *_TCPR_AFTER_SHD)
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)

def mark_header_row(row) -> None:
    '''把表格行标记为标题行：跨页时自动重复。'''

    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn('w:tblHeader')) is not None:
        return
    el = OxmlElement('w:tblHeader')
    el.set(qn('w:val'), 'true')
    tr_pr.append(el)

def add_floating_picture(paragraph, image_path, *, width_mm: float, offset_x_emu: int, align_y: str='center', behind_text: bool=False, name: str='图片'):
    '''在段落中插入一张浮动图片（不占行、不推挤文字）。

    - 水平方向：相对左边距定位，offset_x_emu 为图片左边缘到左边距的距离（EMU）
    - 垂直方向：相对所在段落居中/顶端对齐（align_y = center / top / bottom）
    用于公文电子印章“骑年盖月”压在成文日期上。
    '''

    run = paragraph.add_run()
    run.add_picture(image_path, width=Mm(width_mm))
    drawing = run._r.find(qn('w:drawing'))
    inline = drawing.find(qn('wp:inline'))
    if inline is None:
        return run
    anchor = OxmlElement('wp:anchor')
    for key, value in ('distT', '0'), ('distB', '0'), ('distL', '0'), ('distR', '0'), ('simplePos', '0'), ('relativeHeight', '251658240'), ('behindDoc', '1' if behind_text else '0'), ('locked', '0'), ('layoutInCell', '1'), ('allowOverlap', '1'):
        anchor.set(key, value)
    simple_pos = OxmlElement('wp:simplePos')
    simple_pos.set('x', '0')
    simple_pos.set('y', '0')
    anchor.append(simple_pos)
    pos_h = OxmlElement('wp:positionH')
    pos_h.set('relativeFrom', 'margin')
    offset = OxmlElement('wp:posOffset')
    offset.text = str(int(offset_x_emu))
    pos_h.append(offset)
    anchor.append(pos_h)
    pos_v = OxmlElement('wp:positionV')
    pos_v.set('relativeFrom', 'paragraph')
    align = OxmlElement('wp:align')
    align.text = align_y
    pos_v.append(align)
    anchor.append(pos_v)
    extent = inline.find(qn('wp:extent'))
    if extent is not None:
        anchor.append(extent)
    effect = OxmlElement('wp:effectExtent')
    for key in ('l', 't', 'r', 'b'):
        effect.set(key, '0')
    anchor.append(effect)
    anchor.append(OxmlElement('wp:wrapNone'))
    doc_pr = inline.find(qn('wp:docPr'))
    if doc_pr is not None:
        doc_pr.set('name', name)
        anchor.append(doc_pr)
    graphic_frame = inline.find(qn('wp:cNvGraphicFramePr'))
    if graphic_frame is not None:
        anchor.append(graphic_frame)
    graphic = inline.find(qn('a:graphic'))
    if graphic is not None:
        anchor.append(graphic)
    drawing.remove(inline)
    drawing.append(anchor)
    return run

