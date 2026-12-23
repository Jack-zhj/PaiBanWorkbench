'''把纯文本解析为结构化 GongwenDoc（三个文体模块共用的解析层）。

输入约定（一行一个语义单元，空行忽略，键值行可出现在任意位置）：

    键：值

独立成行的指令：

    [分页] / [换页]            下一段内容另起一页
    [目录] / [自动目录]        在此处插入自动目录（打开文档后更新域即生成）
    [图片：路径] / [图片：路径|120]   居中插图，可指定宽度（毫米）

管道表格（连续的 `| 单元格 | 单元格 |` 行）自动合并为 table 块：

    | 序号 | 设备名称 | 数量 |
    |---|---|---|
    | 1  | 服务器   | 4  |

可识别的键见 META_KEYS（通用键在 SHARED_META_KEYS；公文的版头/版记/印章键、汇报署名键、
标书封面键分别由 gongwen/modules 下对应模块的 meta_keys 声明后合并），其余非空行进入“正文流”：

1. 未显式写「标题：」时，正文流第一条文本行即标题（标书通常不写标题，由封面承担）；
2. 显式「主送机关：」优先；否则正文流第一条文本行若以冒号结尾（且不像“通知如下：”）则视为主送机关；
3. 正文行自动分级：第X章/篇/部分 → chapter；第X节、一、→ h1；(一) → h2；1. → h3；(1) → h4；其余 → body；
4. 「附件：」行进入附件说明；紧随其后的「2.xxx」式编号续行自动并入同一列表；
5. 形如「（此件公开发布）」的独立行在未显式给「附注：」时自动识别为附注。

导入 Word 时可传入 heading_hints（「行文本 → 层级」提示，由 importer 读取原文档
标题样式 / w:outlineLvl 生成），用 hint_mode 控制与正文序数的关系：
  merge（默认）：序数识别优先，样式只补齐「无序号但设了标题样式」的正文行；
  strict        ：严格按原 Word 大纲级别，忽略中文序数；
  off           ：完全忽略样式，退回纯序数判断。
hint 值为 'title' 时，该行作为文档标题候选（不生成标题块）。编辑器文本无需任何标记。

导入 Word 时还可传入 table_hints（按出现顺序的「原表格首行 → 各列宽度 twips」，由 importer
读 tblGrid/tcW/tblW 生成），用 table_mode 控制如何保留原表格列宽：
  ratio（默认）：按原列宽比例铺满当前文体版心；
  exact        ：保留原表格绝对宽度（twips，超出版心时等比缩小）；
  off          ：忽略原列宽，回到各列等宽。
提示不污染编辑器文本；用户手工调整分隔行短横线数量时以编辑器为准。

文体判定顺序：命令行 --type > 显式「文体：」> 各模块声明的键标记（按 detect_order：
公文 > 汇报材料 > 标书）> 标题关键词（标书 > 汇报材料）> 默认公文。
'''

from __future__ import annotations
import re
from typing import (Dict, List, Optional, Set, Tuple)
from .document import Block, GongwenDoc, table_hint_key
from .modules import (DEFAULT_MODULE, MODULES, get_module)
GENRE_ALIASES: 'Dict[str, str]' = {}
for _module in MODULES.values():
    GENRE_ALIASES[_module.key] = _module.key
    for _alias in _module.aliases:
        GENRE_ALIASES[_alias] = _module.key
GONGWEN_MARKERS = set(MODULES['gongwen'].markers)
REPORT_MARKERS = set(MODULES['report'].markers)
BID_MARKERS = set(MODULES['bid'].markers)
REPORT_TITLE_WORDS = tuple(MODULES['report'].title_words)
BID_TITLE_WORDS = tuple(MODULES['bid'].title_words)
SHARED_META_KEYS: 'Dict[str, str]' = {'文体': 'genre', '文档类型': 'genre', '模板': 'genre', '标题': 'title', '副标题': 'subtitle', '主送机关': 'recipient', '主送': 'recipient', '附件': 'attachment', '发文机关署名': 'signature', '落款': 'signature', '成文日期': 'date', '日期': 'date', '落款日期': 'sign_date', '附注': 'note', '页眉': 'header_text'}
META_KEYS: 'Dict[str, str]' = dict(SHARED_META_KEYS)
for _module in MODULES.values():
    META_KEYS.update(_module.meta_keys)
SHARED_DIRECTIVES: 'Dict[str, str]' = {'[分页]': 'page_break', '[换页]': 'page_break', '[目录]': 'toc', '[自动目录]': 'toc'}
DIRECTIVES: 'Dict[str, str]' = dict(SHARED_DIRECTIVES)
for _module in MODULES.values():
    DIRECTIVES.update(_module.directives)
_META_RE = re.compile('^([^：:]{1,16})[：:](.*)$')
RE_IMAGE_DIRECTIVE = re.compile('^[\\[【]\\s*图片\\s*[：:]\\s*([^\\]】]+?)\\s*[\\]】]$')
RE_CHAPTER = re.compile('^第[一二三四五六七八九十百零〇\\d]+(?:章|篇|部分)')
RE_SECTION = re.compile('^第[一二三四五六七八九十百零〇\\d]+节')
RE_H1 = re.compile('^[一二三四五六七八九十百]+、')
RE_H2 = re.compile('^（[一二三四五六七八九十百]+）')
RE_H3 = re.compile('^\\d+[.．]')
RE_H4 = re.compile('^（\\d+）')
RE_CONT_ITEM = re.compile('^\\d+[.．]')
RE_NOTE = re.compile('^（此件.*）$')
RE_DATE = re.compile('^\\d{4}年\\d{1,2}月\\d{1,2}日$')
RE_DOC_NO_YEAR = re.compile('〔\\d{4}〕')
RE_TABLE_SEP_CELL = re.compile('^(:?)(-{2,})(:?)$')
RE_PURE_NUMBER = re.compile('^\\d+(?:\\.\\d+)?$')
_RECIPIENT_TAIL_BLACKLIST = ('如下：', '如下:', '通知如下：', '通知如下:', '报告如下：', '请示如下：')

def normalize_genre(value: str) -> Optional[str]:
    '''把「通知」「投标文件」「工作汇报」等写法归一为模块标识（gongwen / report / bid）。'''

    text = re.sub('\\s+', '', value or '')
    return GENRE_ALIASES.get(text)

def classify_line(line: str) -> str:
    '''按层次序数判断正文行级别。'''

    if RE_CHAPTER.match(line):
        return 'chapter'
    if RE_SECTION.match(line):
        return 'h1'
    if RE_H4.match(line):
        return 'h4'
    if RE_H2.match(line):
        return 'h2'
    if RE_H3.match(line):
        return 'h3'
    if RE_H1.match(line):
        return 'h1'
    return 'body'

def _looks_like_recipient(line: str) -> bool:
    if len(line) > 40 or '。' in line:
        return False
    if not line.endswith(('：', ':')):
        return False
    return not line.endswith(_RECIPIENT_TAIL_BLACKLIST)

HINT_MODES = ('merge', 'strict', 'off')
TABLE_MODES = ('ratio', 'exact', 'off')
LEVEL_ORDER = {'chapter': 0, 'h1': 1, 'h2': 2, 'h3': 3, 'h4': 4, 'body': 5}


def resolve_heading_kind(line: str, hints: Optional[Dict[str, str]]=None, mode: str='merge') -> str:
    '''把正文序数判断与导入的 Word 样式提示合并为最终层级 kind。'''

    base = classify_line(line)
    if not hints or mode not in HINT_MODES or mode == 'off':
        return base
    hint = hints.get(line)
    if hint not in LEVEL_ORDER:
        return base  # 'title' / 未知值不生成块
    if mode == 'strict':
        return hint
    return base if base != 'body' else hint


def _looks_like_title(line: str, hint: str='') -> bool:
    '''正文流首行是否可能是标题：不能是主送机关或独立附注。

    被原 Word 标记为「标题 / Title」样式时放宽序数限制。
    '''

    if _looks_like_recipient(line) or RE_NOTE.match(line):
        return False
    if hint == 'title':
        return True
    return classify_line(line) == 'body'

def detect_genre(keys_present: Set[str], title: List[str]) -> str:
    '''无显式文体时的启发式判定：先看模块声明的键标记，再看标题关键词。'''

    for module in sorted(MODULES.values(), key=(lambda m: m.detect_order)):
        if not module.markers:
            continue
        if not keys_present & module.markers:
            continue
        return module.key
    joined = ''.join(title)
    for module in sorted(MODULES.values(), key=(lambda m: m.title_order)):
        if not any((word in joined for word in module.title_words)):
            continue
        return module.key
    return DEFAULT_MODULE

def _is_table_row(line: str) -> bool:
    return line.startswith('|') and line.endswith('|') and line.count('|') >= 2

def _split_table_row(line: str) -> List[str]:
    return [cell.strip() for cell in line.strip()[1:-1].split('|')]

def _separator_spec(cells: List[str]) -> Optional[Tuple[List[str], List[float]]]:
    '''解析表头分隔行（如 |:---|---:|:---:|---|）。

    返回 (每列对齐, 每列宽度权重)：冒号控制对齐（:--- 左 / ---: 右 / :---: 居中），
    短横线数量作为列宽比例权重。不是分隔行返回 None。
    '''

    aligns = []
    weights = []
    for cell in cells:
        match = RE_TABLE_SEP_CELL.match(cell.replace(' ', ''))
        if not match:
            return
        left, dashes, right = match.groups()
        if left and right:
            align = 'center'
        elif right:
            align = 'right'
        elif left:
            align = 'left'
        else:
            align = ''
        aligns.append(align)
        weights.append(float(len(dashes)))
    return aligns, weights

def _is_separator_row(cells: List[str]) -> bool:
    return bool(cells) and _separator_spec(cells) is not None

def parse_table(raw_rows: List[str]) -> Tuple[List[List[str]], int, List[str], List[float]]:
    '''把管道行解析为 (单元格矩阵, 表头行数, 每列对齐, 每列宽度权重)。'''

    rows = []
    header_rows = 0
    col_aligns = []
    col_weights = []
    for line in raw_rows:
        cells = _split_table_row(line)
        spec = _separator_spec(cells)
        if spec is not None:
            if rows and header_rows == 0:
                header_rows = len(rows)
                col_aligns, col_weights = spec
            continue
        rows.append(cells)
    ncols = max((len(row) for row in rows), default=0)
    if len(col_aligns) < ncols:
        col_aligns += [''] * (ncols - len(col_aligns))
    if col_weights:
        if len(col_weights) < ncols:
            average = sum(col_weights) / len(col_weights)
            col_weights += [average] * (ncols - len(col_weights))
        col_weights = col_weights[:ncols]
    return rows, header_rows, col_aligns[:ncols], col_weights

def table_columns_for(cells: List[str], ncols: int, hints, cursor: int, mode: str, edited: bool) -> Tuple[Optional[List[float]], Optional[float], int]:
    '''把「原表格列宽」提示应用到第 cursor 个管道表格。

    返回 (列宽权重, 绝对总宽 twips, 下一个 cursor)。hints 为 importer.TableHint
    列表（按出现顺序）；首行文本匹配才生效，改写表头即回退默认，用户手工调整过
    分隔行短横线数量时以编辑器为准。cursor 无论是否命中都前进，避免后续表格错位。
    '''

    next_cursor = cursor + 1
    if not hints or cursor >= len(hints) or mode == 'off' or edited:
        return None, None, next_cursor
    key = table_hint_key(cells)
    hint = hints[cursor]
    if getattr(hint, 'key', '') != key:
        for index in range(cursor + 1, len(hints)):
            if getattr(hints[index], 'key', '') == key:
                hint = hints[index]
                next_cursor = index + 1
                break
        else:
            return None, None, next_cursor
    columns: List[float] = []
    for value in getattr(hint, 'columns', []) or []:
        try:
            columns.append(max(float(value), 0.0))
        except (TypeError, ValueError):
            continue
    if not columns or ncols <= 0:
        return None, None, next_cursor
    if len(columns) > ncols:
        columns = columns[:ncols - 1] + [sum(columns[ncols - 1:])]
    elif len(columns) < ncols:
        average = sum(columns) / len(columns)
        columns += [average] * (ncols - len(columns))
    if sum(columns) <= 0 or max(columns) - min(columns) < 1e-9:
        return None, None, next_cursor
    width = None
    if mode == 'exact':
        try:
            width = float(getattr(hint, 'total', 0.0) or 0.0) or sum(columns)
        except (TypeError, ValueError):
            width = sum(columns)
    return columns, width, next_cursor

def _parse_image_directive(value: str) -> Tuple[str, Optional[float], str]:
    '''解析「图片：」之后的原文：路径 | 宽度(mm) | 图注（宽度与图注顺序可互换）。'''

    parts = [part.strip() for part in value.split('|')]
    path = parts[0] if parts else ''
    width_mm = None
    caption_parts = []
    for part in parts[1:]:
        if not part:
            continue
        if width_mm is None and RE_PURE_NUMBER.match(part):
            width_mm = float(part)
        else:
            caption_parts.append(part)
    return path, width_mm, ' '.join(caption_parts)

def parse_text(text: str, genre: Optional[str]=None, heading_hints: Optional[Dict[str, str]]=None, hint_mode: str='merge', table_hints=None, table_mode: str='ratio') -> GongwenDoc:
    '''把纯文本解析为 GongwenDoc。

    genre 为强制文体（命令行 --type 传入）；为 None 时按「文体：」键或启发式判定。
    heading_hints / hint_mode 用于导入 Word 时按原标题样式映射公文层级；
    table_hints / table_mode 用于保留原表格列宽（见模块说明）。
    不抛异常，无法识别的行一律按正文处理。
    '''

    hints = heading_hints or {}
    mode = hint_mode if hint_mode in HINT_MODES else 'merge'
    col_mode = table_mode if table_mode in TABLE_MODES else 'ratio'
    col_hints = table_hints or []
    table_cursor = 0
    doc = GongwenDoc()
    metas = []
    flow = []
    attachment_pending = False
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        image_match = RE_IMAGE_DIRECTIVE.match(line)
        if image_match:
            flow.append(('directive', 'image:' + image_match.group(1).strip()))
            attachment_pending = False
            continue
        if line in DIRECTIVES:
            flow.append(('directive', DIRECTIVES[line]))
            attachment_pending = False
            continue
        match = _META_RE.match(line)
        key = match.group(1).strip() if match else ''
        if key in META_KEYS:
            metas.append((key, match.group(2).strip()))
            attachment_pending = META_KEYS[key] == 'attachment'
            continue
        if attachment_pending and RE_CONT_ITEM.match(line):
            metas.append(('附件', line))
            continue
        attachment_pending = False
        flow.append(('text', line))
        continue
    explicit_title = [value for key, value in metas if META_KEYS[key] == 'title' if value]
    items = list(flow)
    implicit_title = []
    if not explicit_title:
        first_hint = hints.get(items[0][1], '') if (items and items[0][0] == 'text' and mode != 'off') else ''
        if items and items[0][0] == 'text' and _looks_like_title(items[0][1], first_hint):
            implicit_title = [items[0][1]]
    keys_present = {key for key, value in metas if value}
    explicit_genre = None
    for key, value in metas:
        if META_KEYS[key] != 'genre':
            continue
        if not value:
            continue
        explicit_genre = normalize_genre(value)
        if explicit_genre:
            break
    doc.genre = genre or explicit_genre or detect_genre(keys_present, explicit_title or implicit_title)
    module = get_module(doc.genre)
    if explicit_title:
        doc.title = explicit_title
    elif implicit_title and module.accepts_implicit_title:
        doc.title = implicit_title
        items.pop(0)
    else:
        doc.title = []
    for key, value in metas:
        field_name = META_KEYS[key]
        if field_name in ('genre', 'title'):
            continue
        if field_name == 'attachment':
            if value:
                doc.attachments.append(value)
                continue
            continue
        if field_name == 'cover':
            if value:
                doc.cover_items.append((key, value))
                continue
            continue
        if field_name == 'date' and key == '日期' and module.date_key_as_cover:
            if value:
                doc.cover_items.append((key, value))
                continue
            continue
        if field_name == 'signature':
            if value:
                if not doc.signature:
                    doc.signature = value
                doc.signatures.append(value)
                continue
            continue
        if field_name == 'seal_image':
            if value:
                if not doc.seal_image:
                    doc.seal_image = value
                doc.seal_images.append(value)
                continue
        setattr(doc, field_name, value)
        continue
    if not doc.recipient:
        if items and items[0][0] == 'text' and _looks_like_recipient(items[0][1]):
            doc.recipient = items.pop(0)[1]
    index = 0
    while index < len(items):
        kind, value = items[index]
        if kind == 'directive':
            if value in ('page_break', 'toc'):
                doc.blocks.append(Block(kind=value, text=''))
            elif value.startswith('image:'):
                path, width_mm, caption = _parse_image_directive(value[len('image:'):])
                if path:
                    doc.blocks.append(Block(kind='image', text=path, width_mm=width_mm, caption=caption))
            elif value in DIRECTIVES.values():
                doc.blocks.append(Block(kind=value, text=''))
            index += 1
            continue
        if _is_table_row(value):
            raw_rows = []
            while index < len(items) and items[index][0] == 'text' and _is_table_row(items[index][1]):
                raw_rows.append(items[index][1])
                index += 1
            rows, header_rows, col_aligns, col_weights = parse_table(raw_rows)
            if rows:
                edited = bool(col_weights) and max(col_weights) - min(col_weights) > 1e-09
                widths, width_twips, table_cursor = table_columns_for(rows[0], max((len(row) for row in rows), default=0), col_hints, table_cursor, col_mode, edited)
                if widths:
                    col_weights = widths
                doc.blocks.append(Block(kind='table', text='\n'.join(raw_rows), rows=rows, header_rows=header_rows, col_aligns=col_aligns, col_weights=col_weights, table_width_twips=width_twips))
            continue
        if not doc.note and RE_NOTE.match(value):
            doc.note = value
            index += 1
            continue
        doc.blocks.append(Block(kind=resolve_heading_kind(value, hints, mode), text=value))
        index += 1
    return doc

def validate(doc: GongwenDoc) -> List[str]:
    '''返回非阻塞的排版提示：通用检查 + 当前文体模块自己的检查。'''

    tips = []
    genre = doc.genre or DEFAULT_MODULE
    if any((block.kind == 'toc' for block in doc.blocks)):
        has_heading = any((block.kind in ('chapter', 'h1', 'h2', 'h3', 'h4') for block in doc.blocks))
        if not has_heading:
            tips.append('已插入 [目录]，但正文没有可收录的标题（第X章 / 一、 / （一）等）')
    tips.extend(get_module(genre).validate(doc))
    return tips

