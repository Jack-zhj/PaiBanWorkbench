'''界面文案：全部由模块声明（intro / caption / meta_keys / syntax_notes）与 Profile 数据生成。

这样切换模块时，「模块说明」「示例菜单」「检查结果」自动跟着换，界面层不写死任何文体文案。
'''

from __future__ import annotations
import html
from collections import Counter
from typing import (Dict, Iterable, List, Sequence, Tuple)
from .. import rules
from ..base import Module
from ..document import GongwenDoc
from ..fonts import FontResolver
from ..modules import available
from ..parser import SHARED_META_KEYS
CN_SIZES: 'Dict[float, str]' = {42.0: '初号', 36.0: '小初', 26.0: '一号', 24.0: '小一', 22.0: '二号', 18.0: '小二', 16.0: '三号', 15.0: '小三', 14.0: '四号', 12.0: '小四', 10.5: '五号', 9.0: '小五'}
ROLE_SHORT: 'Dict[str, str]' = {'xiaobiaosong': '小标宋', 'fangsong': '仿宋', 'kaiti': '楷体', 'heiti': '黑体', 'songti': '宋体'}
ALIGN_TEXT: 'Dict[str, str]' = {'left': '左对齐', 'center': '居中', 'right': '右对齐', 'justify': '两端对齐'}
FOOTER_TEXT: 'Dict[str, str]' = {'odd_even_dash': '奇偶页不同，「— X —」单页居右、双页居左', 'center_dash': '居中「— X —」', 'center_total': '居中「第 X 页 共 Y 页」', 'none': '无页码'}
BLOCK_LABELS: 'Dict[str, str]' = {'chapter': '章', 'h1': '一级', 'h2': '二级', 'h3': '三级', 'h4': '四级', 'body': '正文', 'table': '表格', 'image': '图片', 'toc': '目录', 'page_break': '分页'}
FIELD_LABELS: 'Dict[str, str]' = {'genre': '文体（自动识别或强制指定）', 'title': '标题（可多行）', 'subtitle': '副标题', 'recipient': '主送机关 / 称呼', 'attachment': '附件说明（可重复，续行自动并入）', 'signature': '发文机关署名（可多行：联合发文）', 'date': '成文日期 / 日期', 'sign_date': '落款日期', 'note': '附注', 'header_text': '页眉文字', 'copy_no': '份号', 'secrecy': '密级和保密期限', 'urgency': '紧急程度', 'letterhead': '发文机关标志（红头）', 'doc_no': '发文字号', 'signer': '签发人', 'cc': '抄送机关', 'printer': '印发机关', 'print_date': '印发日期', 'cc_position': '版记位置（写「随文」跟随正文，默认贴底）', 'seal_image': '印章图片路径（可多行：多枚印章）', 'seal_size': '印章直径（mm，默认 42）', 'reporter': '汇报人 / 报告人', 'report_unit': '汇报单位', 'cover_title': '封面大标题（默认「投标文件」）', 'cover_mode': '是否排封面（写「有」开启）', 'cover': '封面信息项（按书写顺序逐行排入封面）', 'page_break': '另起一页', 'toc': '自动目录域', 'image': '居中插图'}
PLACEHOLDERS: 'Dict[str, str]' = {'gongwen': '发文机关标志：××市人民政府办公室文件\n发文字号：×政办发〔2026〕36号\n标题：××市人民政府办公室关于……的通知\n主送机关：各区县人民政府，市政府各部门：\n正文内容……\n发文机关署名：××市人民政府办公室\n成文日期：2026年12月23日', 'report': '标题：××市2026年重点项目建设情况汇报\n汇报单位：××市发展和改革委员会\n汇报人：李××\n日期：2026年12月23日\n\n正文内容……\n一、总体情况\n（一）……', 'bid': '封面标题：投标文件\n项目名称：××市××建设项目\n招标编号：××CG-2026-018\n招标人：××市大数据管理局\n投标人：××科技有限公司\n日期：2026年12月23日\n[目录]\n第一章 投标函\n一、投标说明\n正文内容……'}

def _esc(text) -> str:
    return html.escape(str(text))

def _section(title: str, body: str) -> str:
    return f'<div style="margin-top: 16px; font-size: 13px; font-weight: 700; color: #16202C;">{_esc(title)}</div><div style="margin-top: 4px;">{body}</div>'

def _kv_table(rows: Sequence[Tuple[str, str]], key_width: str='36%') -> str:
    if not rows:
        return '<div style="font-size: 12px; color: #7A8595;">—</div>'
    body = ''.join((f'<tr><td width="{key_width}" valign="top" style="font-size: 12px; color: #5B6676;">{_esc(key)}</td><td valign="top" style="font-size: 12px; color: #1F2A37;">{_esc(value)}</td></tr>' for key, value in rows))
    return '<table width="100%" cellspacing="0" cellpadding="5" border="0" style="border-collapse: collapse;">' + body + '</table>'

def _group_keys(mapping: Dict[str, str]) -> List[Tuple[str, str]]:
    '''把「键 → 字段」按字段归并成（「键A / 键B」, 说明）行。'''

    grouped = {}
    for key, field in mapping.items():
        grouped.setdefault(field, []).append(key)
    return [('　'.join(keys) if len(keys) > 1 else keys[0], FIELD_LABELS.get(field, field)) for field, keys in grouped.items()]

def describe_spec(spec) -> str:
    '''把 ParaSpec 写成一句人话，如「黑体，三号（16pt），两端对齐，固定行距 28.9pt」。'''

    font = ROLE_SHORT.get(spec.font, spec.font)
    size = _size_text(float(spec.size))
    parts = [font, size]
    if spec.bold:
        parts.append('加粗')
    parts.append(ALIGN_TEXT.get(spec.align, spec.align))
    if spec.line_multiple:
        parts.append(f'{spec.line_multiple:g} 倍行距')
    elif spec.line_pt:
        parts.append(f'固定行距 {spec.line_pt:g}pt')
    if spec.first_line_chars:
        parts.append(f'首行缩进 {spec.first_line_chars:g} 字')
    if spec.page_break_before:
        parts.append('段前分页')
    if spec.outline_level is not None:
        parts.append(f'大纲 {spec.outline_level + 1} 级')
    return '，'.join(parts)

def _size_text(pt: float) -> str:
    cn = CN_SIZES.get(round(pt, 1))
    if cn:
        return f'{pt:g}pt（{cn}）'
    return f'{pt:g}pt'

def placeholder_for(module: Module) -> str:
    tail = '\n\n（也可直接粘贴文本；点右上角「载入示例」查看完整样例）'
    return PLACEHOLDERS.get(module.key, '在此输入正文……') + tail

def module_help_html(module: Module) -> str:
    '''「模块说明」页：简介、版式速览、键值行、指令、本模块专有说明。'''

    profile = module.profile
    page = profile.page
    parts = [f'<div style="font-size: 13px; color: #26313F;">{_esc(module.label)}<br/><span style="color: #5B6676;">{_esc(module.intro)}。</span></div>']
    text_height = page.height_mm - page.top_mm - page.bottom_mm
    layout_rows = [('页面', f'{page.width_mm:g} × {page.height_mm:g} mm；页边距 上 {page.top_mm:g} / 下 {page.bottom_mm:g} / 左 {page.left_mm:g} / 右 {page.right_mm:g} mm'), ('版心', f'{page.text_width_mm:g} × {text_height:g} mm' + ('；按行网格吸附' if page.doc_grid_type == 'lines' else '；不吸附文档网格'))]
    for label, key in (('标题', 'title'), ('章标题', 'chapter'), ('一级 一、', 'h1'), ('二级 （一）', 'h2'), ('三级 1.', 'h3'), ('四级 （1）', 'h4'), ('正文', 'body')):
        spec = profile.styles.get(key)
        if spec is not None:
            layout_rows.append((label, describe_spec(spec)))
    layout_rows.append(('版面元素', f'封面：{'默认排' if profile.cover else '按需开启'}；页脚：{FOOTER_TEXT.get(profile.footer.mode, profile.footer.mode)}'))
    parts.append(_section('版式速览', _kv_table(layout_rows, key_width='22%')))
    parts.append(_section('通用键值行（每行一条，写成「键：值」）', _kv_table(_group_keys(SHARED_META_KEYS))))
    module_rows = _group_keys(module.meta_keys)
    if module_rows:
        parts.append(_section(f'「{module.short_label}」专有键值行', _kv_table(module_rows)))
    aliases_text = '；'.join((f'{m.short_label} = {' / '.join(m.aliases[:5])}{'…' if len(m.aliases) > 5 else ''}' for m in available()))
    parts.append(f'<div style="margin-top: 6px; font-size: 12px; color: #7A8595;">「文体：」可写：{_esc(aliases_text)}</div>')
    directive_rows = [('[分页] / [换页]', '下一段另起一页，不产生空白页'), ('[目录] / [自动目录]', '插入自动目录域（打开文档时更新）'), ('[图片：路径|宽度mm|图注]', '居中插图；宽度默认 120mm，可附题注'), ('| 单元格 | 单元格 |', '连续行组成表格；分隔行冒号控对齐，短横线数控列宽比例'), ('一、 / （一） / 1. / （1）', '正文自动分级，字体字号随本模块版式'), ('第X章 / 第X部分', '章级标题（标书每章另起一页）'), ('导入 .docx 的原标题样式', '标题 1~4 → 一级~四级；可在「导入 → 标题层级映射」切换策略'), ('导入 .docx 的原表格列宽', '读 tblGrid / tcW / tblW 与合并单元格；可在「导入 → 原表格列宽」切换比例 / 绝对宽度 / 忽略'), ('分隔行短横线数量', '手工指定列宽比例（如 |-----|---|）；优先于导入的原表格列宽')]
    parts.append(_section('正文指令与分级', _kv_table(directive_rows)))
    if module.syntax_notes:
        notes = ''.join((f'<div style="margin: 4px 0 4px 2px; font-size: 12px; color: #26313F;">• {_esc(note)}</div>' for note in module.syntax_notes))
        parts.append(_section(f'「{module.short_label}」专有说明', notes))
    parts.append('<div style="margin-top: 16px; font-size: 12px; color: #7A8595;">上方三个模块随时切换，切换即换整套版式、校验规则与专有功能；Ctrl+Enter 生成排版文档。</div>')
    return ''.join(parts)

def empty_analysis_html(module: Module) -> str:
    return f'<div style="margin-top: 34px; text-align: center; color: #8A94A3; font-size: 13px;"><div style="font-size: 14px; font-weight: 700; color: #4A5565;">当前模块：{_esc(module.label)}</div><div style="margin-top: 10px;">在左侧粘贴或输入文本，这里实时显示解析摘要与排版提示。</div><div style="margin-top: 6px;">也可以点「导入文件」「载入示例」，或把 .doc / .docx / .txt 文件直接拖进窗口。</div></div>'

def analysis_html(doc: GongwenDoc, module: Module, tips: Sequence[str], notes: Sequence[str]=(), warnings: Sequence[str]=()) -> str:
    '''「检查结果」页：顶部说明 + 解析摘要 + 排版提示 + 生成警告。'''

    parts = []
    for note in notes:
        parts.append(f'<div style="background-color: #FDF2DF; color: #8A5A00; font-size: 12px; padding: 4px 6px; margin-bottom: 8px;">{_esc(note)}</div>')
    rows = []
    for line in module.summary(doc):
        if '：' in line:
            key, value = line.split('：', 1)
            rows.append((key, value))
        else:
            rows.append(('', line))
    counts = Counter((block.kind for block in doc.blocks))
    detail = ' · '.join((f'{BLOCK_LABELS.get(kind, kind)} {counts[kind]}' for kind in BLOCK_LABELS if counts.get(kind)))
    rows.append(('正文流', f'{len(doc.blocks)} 项' + (f'（{detail}）' if detail else '')))
    parts.append(_section('解析摘要', _kv_table(rows, key_width='18%')))
    if tips:
        tip_html = ''.join(('<div style="margin: 5px 0; font-size: 12px; color: #8A5A00;">• ' + _esc(tip) + '</div>' for tip in tips))
    else:
        tip_html = '<div style="font-size: 12px; color: #157A45;">• 没有排版提示，可以直接生成。</div>'
    parts.append(_section(f'排版提示（{len(tips)}）', tip_html))
    if warnings:
        warn_html = ''.join(('<div style="margin: 5px 0; font-size: 12px; color: #B42318;">• ' + _esc(w) + '</div>' for w in warnings))
        parts.append(_section(f'生成警告（{len(warnings)}）', warn_html))
    return ''.join(parts)

def font_status_html(resolver: FontResolver) -> str:
    '''「字体状态」页：五个角色的标准字体、实际使用与是否降级。'''

    if resolver.installed is None:
        intro = '当前环境无法读取系统字体表，按首选字体输出，不做降级判断。'
    else:
        intro = '标准字体缺失时自动降到系统自带字体，并在生成时给出警告；安装原字体后重新生成即可恢复标准字形。'
    rows = []
    for role, chosen, fallback in resolver.status():
        standard = rules.FONTS[role][0][0]
        label = rules.ROLE_LABELS.get(role, role)
        if fallback:
            badge = '<span style="color: #9A5B05; background-color: #FDF2DF;">&nbsp;降级&nbsp;</span>'
        else:
            badge = '<span style="color: #157A45; background-color: #EAF6EF;">&nbsp;已就绪&nbsp;</span>'
        rows.append(f'<tr><td valign="top" style="font-size: 12px; color: #5B6676;">{_esc(label)}</td><td valign="top" style="font-size: 12px; color: #1F2A37;">{_esc(standard)}</td><td valign="top" style="font-size: 12px; color: #1F2A37;">{_esc(chosen)}</td><td valign="top">{badge}</td></tr>')
    table = '<table width="100%" cellspacing="0" cellpadding="5" border="0"><tr><td style="font-size: 12px; color: #7A8595;">用途</td><td style="font-size: 12px; color: #7A8595;">标准字体</td><td style="font-size: 12px; color: #7A8595;">实际使用</td><td style="font-size: 12px; color: #7A8595;">状态</td></tr>' + ''.join(rows) + '</table>'
    warnings = ''.join(('<div style="margin: 4px 0; font-size: 12px; color: #9A5B05;">• ' + _esc(w) + '</div>' for w in resolver.warnings))
    return '<div style="font-size: 12px; color: #5B6676;">' + _esc(intro) + '</div><div style="margin-top: 8px;">' + table + '</div>' + (_section(f'降级说明（{len(resolver.warnings)}）', warnings) if resolver.warnings else '')

