'''把 .txt / .md / .docx / .doc 统一导入为可重新排版的纯文本流。

导入结果直接交给 gongwen.parser.parse_text：键值行、管道表格与层次标题会被
识别为结构化块，再按当前文体模块（公文 / 汇报材料 / 标书）重新排版生成 docx。

- .txt/.md：按 BOM 与 UTF-8 → GB18030 → Big5 → UTF-16 顺序回退，解决中文乱码；
- .docx：直接解析 OOXML（保持正文与表格顺序、修订/超链接文本、可选提取图片），
  并读取 styles.xml 的标题样式 / w:outlineLvl / basedOn 继承链，生成 heading_hints
  供 parser 把原 Word 大纲级别映射到公文层级；同时读 tblGrid/gridCol、tcW、tblW
  与首行 gridSpan，生成 table_hints 保留原表格各列宽度（twips）；
- .doc：纯标准库实现 CFB(OLE2) + FIB/CLX piece table 解析，支持 Word 97-2003
  的 UTF-16LE 与压缩单字节片断（中文 Windows 下按 GB18030 解码），无需安装 Office
  或第三方 COM 组件。
'''

from __future__ import annotations
import re
import struct
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from .document import table_hint_key

SUPPORTED_SUFFIXES = ('.docx', '.doc', '.txt', '.md')
FILE_FILTER = '文档文件 (*.docx *.doc *.txt *.md);;Word 文档 (*.docx *.doc);;文本文件 (*.txt *.md);;所有文件 (*)'

_W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
_A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
_R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def _w(tag: str) -> str:
    return '{%s}%s' % (_W_NS, tag)


@dataclass
class TableHint:
    '''一个原表格的列宽信息（twips）。

    key 为表格首行的规范化文本，用于与编辑器里的管道表格匹配；columns 为按首行
    gridSpan 分组后的各逻辑列宽度，total 为原表格总宽度（tblW 或网格列合计）。
    '''

    key: str
    columns: List[float] = field(default_factory=list)
    total: float = 0.0


@dataclass
class ImportResult:
    '''一次导入的结果：text 为归一化后的纯文本，warnings 为不影响导入的提示。

    heading_hints 保存「原 Word 标题样式 → 公文层级」的映射（键为清洗后的行文本），
    交给 parser.parse_text(heading_hints=...) 使用；不污染编辑器里的可见文本，
    用户小改正文后提示仍能按文本命中，改写了标题文字则自动回退到序数判断。
    table_hints 按出现顺序保存原表格列宽，交给 parser.parse_text(table_hints=...)；
    同样不污染编辑器文本，用户手工调整分隔行短横线时以编辑器为准。
    '''

    text: str
    kind: str
    warnings: List[str] = field(default_factory=list)
    image_count: int = 0
    heading_hints: Dict[str, str] = field(default_factory=dict)
    heading_count: int = 0
    table_hints: List[TableHint] = field(default_factory=list)
    table_count: int = 0


# --------------------------------------------------------------------------- #
# 编码与字符清洗
# --------------------------------------------------------------------------- #

def decode_text_bytes(data: bytes) -> Tuple[str, List[str]]:
    '''按 BOM 与常见中文编码依次尝试解码字节流，返回 (文本, 警告)。'''

    warnings: List[str] = []
    if not data:
        return '', warnings
    if data.startswith(b'\xef\xbb\xbf'):
        return data[3:].decode('utf-8', errors='replace'), warnings
    if data.startswith(b'\xff\xfe\x00\x00') or data.startswith(b'\x00\x00\xfe\xff'):
        return data.decode('utf-32', errors='replace'), warnings
    if data.startswith(b'\xff\xfe'):
        return data[2:].decode('utf-16-le', errors='replace'), warnings
    if data.startswith(b'\xfe\xff'):
        return data[2:].decode('utf-16-be', errors='replace'), warnings
    for encoding in ('utf-8', 'gb18030', 'big5'):
        try:
            return data.decode(encoding), warnings
        except UnicodeDecodeError:
            continue
    null_ratio = data.count(0) / max(1, len(data))
    if null_ratio > 0.2:
        if data[::2].count(0) > len(data) / 4:
            return data.decode('utf-16-le', errors='replace'), warnings
        if data[1::2].count(0) > len(data) / 4:
            return data.decode('utf-16-be', errors='replace'), warnings
    warnings.append('未能确定文本编码，已按 GB18030 容错解码，请检查是否有个别异常字符。')
    return data.decode('gb18030', errors='replace'), warnings


def _clean_line(line: str) -> str:
    line = line.replace('\xa0', ' ').replace('\u3000', ' ')
    line = line.replace('\t', ' ')
    line = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ufeff\u200b-\u200f\u2060]', '', line)
    return line.strip()


def clean_text(text: str) -> str:
    '''清除 Word/网页复制常见的不可见字符、不间断空格与行首缩进空白。'''

    text = text.replace('\r\n', '\n').replace('\r', '\n')
    lines = [_clean_line(line) for line in text.split('\n')]
    out: List[str] = []
    blank = False
    for line in lines:
        if not line:
            if out and not blank:
                out.append('')
                blank = True
            continue
        out.append(line)
        blank = False
    while out and not out[-1]:
        out.pop()
    return '\n'.join(out)


# --------------------------------------------------------------------------- #
# 纯文本
# --------------------------------------------------------------------------- #

def load_text(path: Path) -> ImportResult:
    data = path.read_bytes()
    text, warnings = decode_text_bytes(data)
    return ImportResult(text=clean_text(text), kind='txt', warnings=warnings)


# --------------------------------------------------------------------------- #
# .docx（OOXML）
# --------------------------------------------------------------------------- #

def _iter_word_text(node) -> str:
    '''按 XML 顺序提取 w:t / w:tab / w:br，忽略删除的修订与域指令。'''

    parts: List[str] = []
    stack = [node]
    while stack:
        cur = stack.pop()
        tag = cur.tag
        if tag in (_w('del'), _w('moveFrom'), _w('instrText')):
            continue
        if tag == _w('t'):
            parts.append(cur.text or '')
        elif tag == _w('tab'):
            parts.append(' ')
        elif tag in (_w('br'), _w('cr')):
            parts.append('\n')
        elif tag == _w('noBreakHyphen'):
            parts.append('-')
        elif tag == _w('softHyphen'):
            pass
        else:
            stack.extend(reversed(list(cur)))
    return ''.join(parts)


def _clean_cell(text: str) -> str:
    return re.sub(r'\s+', ' ', text.replace('|', '｜').replace('\n', ' ')).strip()


def _docx_images(doc, elem, image_dir: Optional[Path], counter: List[int]) -> List[Path]:
    if image_dir is None:
        return []
    saved: List[Path] = []
    for blip in elem.iter('{%s}blip' % _A_NS):
        rid = blip.get('{%s}embed' % _R_NS)
        if not rid:
            continue
        part = doc.part.related_parts.get(rid)
        if part is None or not getattr(part, 'blob', None):
            continue
        image_dir.mkdir(parents=True, exist_ok=True)
        ext = Path(str(part.partname)).suffix or '.png'
        target = image_dir / ('imported_%03d%s' % (counter[0], ext))
        counter[0] += 1
        target.write_bytes(part.blob)
        saved.append(target)
    return saved


# --- 原 Word 表格列宽 → 管道表格列宽提示 ----------------------------------- #

def _docx_table_columns(child, text_width_twips: float=0.0) -> Tuple[List[float], float]:
    '''读取 w:tbl 的列宽，返回 (各逻辑列宽度 twips, 表格总宽 twips)；无有效宽度返回 ([], 0)。

    宽度来源：tblW(dxa / pct) 定总宽，tblGrid/gridCol@w:w 定各网格列；首行单元格的
    gridSpan 把相邻网格列合并为一个逻辑列（与导出的管道行列数一致），tcW 可作为
    缺 gridCol 时的回退。Word 中 tblGrid 与 tblW 偶有不一致，按 tblW 归一。
    '''

    def attr(el, name, default=None):
        return el.get(_w(name)) if el is not None else default

    def number(value, default=0.0):
        try:
            return float(value)
        except (TypeError, ValueError):
            return default

    tbl_pr = child.find(_w('tblPr'))
    tbl_w = tbl_pr.find(_w('tblW')) if tbl_pr is not None else None
    tbl_type = attr(tbl_w, 'type', 'auto')
    tbl_value = number(attr(tbl_w, 'w'))
    grid_el = child.find(_w('tblGrid'))
    grid = [number(attr(g, 'w')) for g in grid_el.findall(_w('gridCol'))] if grid_el is not None else []
    total = 0.0
    if tbl_type == 'dxa' and tbl_value > 0:
        total = tbl_value
    elif tbl_type == 'pct' and tbl_value > 0:
        total = text_width_twips * tbl_value / 5000.0
    if total <= 0:
        total = sum(grid)
    first_tr = child.find(_w('tr'))
    groups: List[Tuple[int, float]] = []
    if first_tr is not None:
        for tc in first_tr.findall(_w('tc')):
            tc_pr = tc.find(_w('tcPr'))
            span_el = tc_pr.find(_w('gridSpan')) if tc_pr is not None else None
            span = max(1, int(number(attr(span_el, 'val'), 1)))
            tc_w = tc_pr.find(_w('tcW')) if tc_pr is not None else None
            value = number(attr(tc_w, 'w'))
            width = 0.0
            if attr(tc_w, 'type') == 'dxa' and value > 0:
                width = value
            elif attr(tc_w, 'type') == 'pct' and value > 0:
                width = total * value / 5000.0
            groups.append((span, width))
    if not groups:
        groups = [(1, w) for w in grid]
    columns: List[float] = []
    offset = 0
    for span, cell_width in groups:
        segment = [w for w in grid[offset:offset + span] if w > 0]
        offset += span
        columns.append(sum(segment) if segment else cell_width)
    if not columns:
        return [], 0.0
    known = sum(columns)
    missing = [index for index, width in enumerate(columns) if width <= 0]
    if missing:
        rest = max(total - known, 0.0)
        fill = rest / len(missing) if rest > 0 else known / max(1, len(columns) - len(missing))
        if fill > 0:
            for index in missing:
                columns[index] = fill
    columns = [max(width, 0.0) for width in columns]
    if sum(columns) <= 0:
        return [], 0.0
    if total > 0:
        scale = total / sum(columns)
        if 0.2 < scale < 5.0:
            columns = [width * scale for width in columns]
    return columns, sum(columns)


def _docx_text_width_twips(doc) -> float:
    '''返回文档首页版心宽度（twips），用于把 tblW 的 pct 换算成绝对值。'''

    try:
        section = doc.sections[0]
        emu = int(section.page_width) - int(section.left_margin) - int(section.right_margin)
        return max(emu / 635.0, 0.0)
    except Exception:
        return 0.0


# --- 原 Word 标题样式 → 公文层级 ------------------------------------------- #
# 公文标准层次序数：一、 → （一） → 1. → （1）。Word 的「标题 1~4」依次映射到
# h1~h4；更深的标题 5~9 封顶为 h4（渲染引擎只提供 chapter/h1..h4 五级样式）。
OUTLINE_TO_KIND = ('h1', 'h2', 'h3', 'h4')
_RE_STYLE_HEADING = re.compile(r'^(?:heading|标题|標題)\s*[-_ ]?([0-9１-９一二三四五六七八九])$', re.I)
_RE_STYLE_TITLE = re.compile(r'^(?:title|标题|题名|文档标题|文件标题|标题文字|subtitle|副标题)$', re.I)
_CN_DIGITS = {'一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9}
_FULL_WIDTH_DIGITS = str.maketrans('１２３４５６７８９０', '1234567890')


def style_name_level(name: str) -> Optional[int]:
    '''从样式名 / 样式 ID 解析 0 基的大纲级别（标题1 → 0，标题2 → 1 …）。'''

    text = re.sub(r'\s+', '', name or '').translate(_FULL_WIDTH_DIGITS)
    if not text:
        return None
    match = _RE_STYLE_HEADING.match(text)
    if not match:
        return None
    raw = match.group(1)
    number = _CN_DIGITS.get(raw)
    if number is None and raw.isdigit():
        number = int(raw)
    if number is None or number < 1:
        return None
    return min(number - 1, 8)


def _docx_style_levels(doc) -> Tuple[Dict[str, int], set]:
    '''读 styles.xml：返回 (样式 ID → 大纲级别, 文档标题类样式 ID 集合)。

    级别来源优先级：样式自带 w:outlineLvl > 样式名（Heading 2 / 标题 2）>
    样式 ID > basedOn 继承链。中文 Word / WPS 常把样式 ID 写成 "1"/"a3"，
    因此样式名是更可靠的判据。
    '''

    levels: Dict[str, int] = {}
    title_ids: set = set()
    based_on: Dict[str, str] = {}
    styles_el = getattr(getattr(doc, 'styles', None), 'element', None)
    if styles_el is None:
        return levels, title_ids
    for style in styles_el.findall(_w('style')):
        if style.get(_w('type')) not in (None, 'paragraph'):
            continue
        sid = style.get(_w('styleId')) or ''
        name_el = style.find(_w('name'))
        name = name_el.get(_w('val')) if name_el is not None else ''
        parent = style.find(_w('basedOn'))
        if parent is not None and parent.get(_w('val')):
            based_on[sid] = parent.get(_w('val'))
        clean_name = re.sub(r'\s+', '', name or '')
        if clean_name and _RE_STYLE_TITLE.match(clean_name) or (sid and _RE_STYLE_TITLE.match(sid)):
            title_ids.add(sid)
        ppr = style.find(_w('pPr'))
        ol = ppr.find(_w('outlineLvl')) if ppr is not None else None
        level = None
        if ol is not None:
            try:
                value = int(ol.get(_w('val')))
                if 0 <= value <= 8:
                    level = value
            except (TypeError, ValueError):
                pass
        if level is None:
            level = style_name_level(name)
        if level is None:
            level = style_name_level(sid)
        if level is not None:
            levels[sid] = level
    # basedOn 继承：父样式的大纲级别向下传递（限制深度避免样式表成环）
    for sid in list(based_on):
        if sid in levels:
            continue
        seen = set()
        parent = based_on.get(sid)
        while parent and parent not in seen:
            seen.add(parent)
            if parent in levels:
                levels[sid] = levels[parent]
                break
            parent = based_on.get(parent)
    return levels, title_ids


def _paragraph_outline(p, levels: Dict[str, int], title_ids: set) -> Tuple[str, Optional[int]]:
    '''返回 ('title', None) / ('level', 0 基级别) / ('', None)。'''

    ppr = p.find(_w('pPr'))
    if ppr is None:
        return '', None
    ol = ppr.find(_w('outlineLvl'))
    if ol is not None:
        try:
            value = int(ol.get(_w('val')))
            if 0 <= value <= 8:
                return 'level', value
            return '', None  # 9 = 正文文本
        except (TypeError, ValueError):
            pass
    ps = ppr.find(_w('pStyle'))
    if ps is None:
        return '', None
    sid = ps.get(_w('val')) or ''
    if sid in title_ids:
        return 'title', None
    if sid in levels:
        return 'level', levels[sid]
    fallback = style_name_level(sid)
    if fallback is not None:
        return 'level', fallback
    return '', None


def outline_kind(level: int) -> str:
    '''0 基大纲级别 → 公文层级 kind。'''

    return OUTLINE_TO_KIND[min(max(level, 0), len(OUTLINE_TO_KIND) - 1)]


def _fit_columns(columns: List[float], ncols: int) -> List[float]:
    '''把原表格的网格列宽对齐到导出的管道表格列数（合并单元格/不规则行）。'''

    if ncols <= 0 or not columns:
        return []
    if len(columns) == ncols:
        return columns
    if len(columns) > ncols:
        return columns[:ncols - 1] + [sum(columns[ncols - 1:])]
    average = sum(columns) / len(columns)
    return list(columns) + [average] * (ncols - len(columns))


def load_docx(path: Path, image_dir: Optional[Path]=None, use_styles: bool=True, keep_columns: bool=True) -> ImportResult:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.table import Table

    doc = Document(str(path))
    warnings: List[str] = []
    lines: List[str] = []
    counter = [1]
    image_count = 0
    heading_hints: Dict[str, str] = {}
    heading_count = 0
    table_hints: List[TableHint] = []
    table_count = 0
    try:
        style_levels, title_styles = _docx_style_levels(doc)
    except Exception:
        style_levels, title_styles = {}, set()
    text_width_twips = _docx_text_width_twips(doc) if keep_columns else 0.0
    body = doc.element.body
    for child in body:
        if child.tag == qn('w:p'):
            hint = ''
            if use_styles:
                hint_kind, hint_level = _paragraph_outline(child, style_levels, title_styles)
                if hint_kind == 'title':
                    hint = 'title'
                elif hint_kind == 'level' and hint_level is not None:
                    hint = outline_kind(hint_level)
            text = _iter_word_text(child)
            hit = False
            for line in text.split('\n'):
                cleaned = _clean_line(line)
                if cleaned:
                    lines.append(cleaned)
                    if hint:
                        heading_hints[cleaned] = hint
                        hit = True
            if hit:
                heading_count += 1
            images = _docx_images(doc, child, image_dir, counter)
            image_count += len(images)
            for image in images:
                lines.append('[图片：%s]' % image)
        elif child.tag == qn('w:tbl'):
            table = Table(child, doc)
            rows: List[List[str]] = []
            for row in table.rows:
                cells: List[str] = []
                prev_tc = None
                for cell in row.cells:
                    if cell._tc is prev_tc:
                        continue
                    prev_tc = cell._tc
                    cells.append(_clean_cell(_iter_word_text(cell._tc)))
                if any(cells):
                    rows.append(cells)
            if rows:
                ncols = max(len(row) for row in rows)
                for index, row in enumerate(rows):
                    row += [''] * (ncols - len(row))
                    lines.append('| ' + ' | '.join(row) + ' |')
                    if index == 0:
                        lines.append('|' + '|'.join(['---'] * ncols) + '|')
                if keep_columns:
                    columns, total = _docx_table_columns(child, text_width_twips)
                    columns = _fit_columns(columns, ncols)
                    if columns:
                        table_hints.append(TableHint(key=table_hint_key(rows[0]), columns=columns, total=total))
                        table_count += 1
            images = _docx_images(doc, child, image_dir, counter)
            image_count += len(images)
            for image in images:
                lines.append('[图片：%s]' % image)
    text = clean_text('\n'.join(lines))
    if not text:
        warnings.append('文档中未提取到可见文字（可能为扫描图片或纯图形文档）。')
    return ImportResult(text=text, kind='docx', warnings=warnings, image_count=image_count, heading_hints=heading_hints, heading_count=heading_count, table_hints=table_hints, table_count=table_count)


# --------------------------------------------------------------------------- #
# .doc（Word 97-2003 二进制：CFB / FIB / CLX）
# --------------------------------------------------------------------------- #

_CFB_SIG = b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'
_ENDOFCHAIN = 0xFFFFFFFE
_FREESECT = 0xFFFFFFFF
_MAXREGSECT = 0xFFFFFFFA


class _CFBReader:
    '''最小 CFB(Compound File Binary) 读取器，只实现读取命名流所需的功能。'''

    def __init__(self, data: bytes):
        if len(data) < 512 or data[:8] != _CFB_SIG:
            raise ValueError('不是有效的 OLE2/CFB 复合文档')
        self.data = data
        self.major_version = struct.unpack_from('<H', data, 0x1A)[0]
        self.sector_size = 1 << struct.unpack_from('<H', data, 0x1E)[0]
        self.mini_sector_size = 1 << struct.unpack_from('<H', data, 0x20)[0]
        if self.sector_size not in (512, 4096) or self.mini_sector_size != 64:
            raise ValueError('不支持的 CFB 扇区大小')
        num_fat = struct.unpack_from('<I', data, 0x2C)[0]
        first_dir = struct.unpack_from('<I', data, 0x30)[0]
        self.mini_cutoff = struct.unpack_from('<I', data, 0x38)[0]
        first_minifat = struct.unpack_from('<I', data, 0x3C)[0]
        num_minifat = struct.unpack_from('<I', data, 0x40)[0]
        first_difat = struct.unpack_from('<I', data, 0x44)[0]
        num_difat = struct.unpack_from('<I', data, 0x48)[0]

        fat_sectors = [s for s in struct.unpack_from('<109I', data, 0x4C) if s <= _MAXREGSECT]
        difat_sector = first_difat
        for _ in range(min(num_difat, len(data) // self.sector_size)):
            if difat_sector > _MAXREGSECT:
                break
            entries = struct.unpack('<%dI' % (self.sector_size // 4), self._sector(difat_sector))
            fat_sectors.extend(s for s in entries[:-1] if s <= _MAXREGSECT)
            difat_sector = entries[-1]
        self.fat: List[int] = []
        for sector in fat_sectors[:num_fat]:
            self.fat.extend(struct.unpack('<%dI' % (self.sector_size // 4), self._sector(sector)))

        dir_bytes = self._read_chain(first_dir)
        self.entries: List[Dict[str, object]] = []
        for off in range(0, len(dir_bytes) - 127, 128):
            entry = dir_bytes[off:off + 128]
            obj_type = entry[0x42]
            if obj_type == 0:
                continue
            name_len = struct.unpack_from('<H', entry, 0x40)[0]
            name = entry[:max(0, name_len - 2)].decode('utf-16-le', errors='replace')
            self.entries.append({
                'name': name,
                'type': obj_type,
                'start': struct.unpack_from('<I', entry, 0x74)[0],
                'size': (struct.unpack_from('<Q', entry, 0x78)[0] if self.major_version == 4
                         else struct.unpack_from('<I', entry, 0x78)[0]),
            })
        root = next((e for e in self.entries if e['type'] == 5), None)
        mini_stream = b''
        if root is not None and root['size']:
            mini_stream = self._read_chain(int(root['start']), int(root['size']))
        self.mini_stream = mini_stream
        minifat_bytes = self._read_chain(first_minifat, num_minifat * self.sector_size)
        self.minifat = list(struct.unpack('<%dI' % (len(minifat_bytes) // 4), minifat_bytes)) if minifat_bytes else []

    def _sector(self, sector: int) -> bytes:
        off = (sector + 1) * self.sector_size
        return self.data[off:off + self.sector_size]

    def _read_chain(self, start: int, size: Optional[int]=None) -> bytes:
        out = bytearray()
        cur = start
        steps = 0
        while cur <= _MAXREGSECT and steps <= len(self.fat):
            out.extend(self._sector(cur))
            cur = self.fat[cur] if cur < len(self.fat) else _ENDOFCHAIN
            steps += 1
            if size is not None and len(out) >= size:
                break
        return bytes(out[:size]) if size is not None else bytes(out)

    def _read_mini_chain(self, start: int, size: int) -> bytes:
        out = bytearray()
        cur = start
        steps = 0
        while cur <= _MAXREGSECT and steps <= len(self.minifat) and len(out) < size:
            off = cur * self.mini_sector_size
            out.extend(self.mini_stream[off:off + self.mini_sector_size])
            cur = self.minifat[cur] if cur < len(self.minifat) else _ENDOFCHAIN
            steps += 1
        return bytes(out[:size])

    def read_stream(self, name: str) -> bytes:
        for entry in self.entries:
            if entry['type'] == 2 and str(entry['name']).lower() == name.lower():
                size = int(entry['size'])
                start = int(entry['start'])
                if size < self.mini_cutoff:
                    return self._read_mini_chain(start, size)
                return self._read_chain(start, size)
        raise KeyError(name)


def _read_fib_clx(word: bytes) -> Tuple[int, int, int]:
    '''从 FIB 中定位 CLX（piece table）坐标并返回 (fcClx, lcbClx, ccpText)。'''

    if len(word) < 0x200 or struct.unpack_from('<H', word, 0)[0] != 0xA5EC:
        raise ValueError('不是 Word 97-2003 (.doc) 文档')
    pos = 32
    csw = struct.unpack_from('<H', word, pos)[0]
    pos += 2 + csw * 2
    cslw = struct.unpack_from('<H', word, pos)[0]
    pos += 2
    fib_rg_lw = pos
    pos += cslw * 4
    cb_rg_fc_lcb = struct.unpack_from('<H', word, pos)[0]
    pos += 2
    ccp_text = struct.unpack_from('<I', word, fib_rg_lw + 3 * 4)[0] if cslw > 3 else struct.unpack_from('<I', word, 0x4C)[0]
    if cb_rg_fc_lcb > 33:
        fc_clx, lcb_clx = struct.unpack_from('<II', word, pos + 33 * 8)
    else:
        fc_clx, lcb_clx = struct.unpack_from('<II', word, 0x01A2)
    return fc_clx, lcb_clx, ccp_text


def _read_piece_table(clx: bytes, word_stream: bytes, ccp_text: int) -> str:
    plc_pcd = b''
    pos = 0
    while pos < len(clx):
        clxt = clx[pos]
        pos += 1
        if clxt == 0x01:
            if pos + 2 > len(clx):
                break
            cb = struct.unpack_from('<H', clx, pos)[0]
            pos += 2 + cb
        elif clxt == 0x02:
            if pos + 4 > len(clx):
                break
            lcb = struct.unpack_from('<I', clx, pos)[0]
            pos += 4
            plc_pcd = clx[pos:pos + lcb]
            break
        else:
            break
    if len(plc_pcd) < 16:
        raise ValueError('无法解析 .doc 的 piece table')
    count = (len(plc_pcd) - 4) // 12
    cps = struct.unpack_from('<%dI' % (count + 1), plc_pcd, 0)
    pcd_base = (count + 1) * 4
    pieces: List[str] = []
    for index in range(count):
        cp_start, cp_end = cps[index], cps[index + 1]
        if cp_start >= ccp_text:
            break
        cp_end = min(cp_end, ccp_text)
        pcd = plc_pcd[pcd_base + index * 8:pcd_base + index * 8 + 8]
        fc_raw = struct.unpack_from('<I', pcd, 2)[0]
        compressed = bool(fc_raw & 0x40000000)
        fc = fc_raw & 0x3FFFFFFF
        char_count = cp_end - cp_start
        if compressed:
            # Word 规范中压缩片断为单字节 ANSI；中文 Windows 下需按 GB18030 解码才不乱码。
            raw = word_stream[fc // 2:fc // 2 + char_count]
            pieces.append(raw.decode('gb18030', errors='replace'))
        else:
            raw = word_stream[fc:fc + char_count * 2]
            pieces.append(raw.decode('utf-16-le', errors='replace'))
    return ''.join(pieces)


def _doc_streams_to_lines(raw: str) -> List[Tuple[str, object]]:
    '''把 Word 二进制正文流转为 ('text', 行) / ('table', 单元格列表) 序列。

    Word 用 \\r 结束段落、\\x07 结束单元格（行末额外一个 \\x07 或 \\r）。
    '''

    items: List[Tuple[str, object]] = []
    buf: List[str] = []
    cell: List[str] = []
    row: List[str] = []

    def flush_text() -> None:
        line = _clean_line(''.join(buf))
        if line:
            items.append(('text', line))
        buf.clear()

    def flush_row() -> None:
        row.append(_clean_cell(''.join(cell)))
        cell.clear()
        if any(row):
            items.append(('table', list(row)))
        row.clear()

    i = 0
    size = len(raw)
    while i < size:
        ch = raw[i]
        if ch in '\x13\x14\x15\x01\x08':
            i += 1
            continue
        if ch == '\x07':
            row.append(_clean_cell(''.join(cell)))
            cell.clear()
            j = i + 1
            while j < size and raw[j] in '\x13\x14\x15':
                j += 1
            if j < size and (raw[j] == '\x07' or raw[j] == '\r'):
                if any(row):
                    items.append(('table', list(row)))
                row.clear()
                i = j + 1 if raw[j] == '\x07' else j
                continue
            i += 1
            continue
        if ch == '\r':
            if cell or row:
                cell.append(' ')
            else:
                flush_text()
            i += 1
            continue
        if ch in '\x0b\x0c':
            if ch == '\x0c' and not cell and not row:
                flush_text()
                items.append(('text', '[分页]'))
            else:
                (cell if (cell or row) else buf).append(' ')
            i += 1
            continue
        (cell if (cell or row) else buf).append(ch)
        i += 1
    if cell or row:
        flush_row()
    else:
        flush_text()
    return items


def load_doc(path: Path) -> ImportResult:
    cfb = _CFBReader(path.read_bytes())
    word = cfb.read_stream('WordDocument')
    flags = struct.unpack_from('<H', word, 0x0A)[0]
    table = cfb.read_stream('1Table' if (flags & 0x0200) else '0Table')
    fc_clx, lcb_clx, ccp_text = _read_fib_clx(word)
    raw = _read_piece_table(table[fc_clx:fc_clx + lcb_clx], word, ccp_text)
    items = _doc_streams_to_lines(raw)
    lines: List[str] = []
    table_open = False
    for kind, value in items:
        if kind == 'table':
            cells = list(value)
            ncols = len(cells)
            lines.append('| ' + ' | '.join(cells) + ' |')
            if not table_open:
                lines.append('|' + '|'.join(['---'] * ncols) + '|')
                table_open = True
        else:
            table_open = False
            lines.append(str(value))
    text = clean_text('\n'.join(lines))
    warnings: List[str] = []
    if not text:
        warnings.append('未从 .doc 中提取到正文（可能为纯图片或加密文档）。')
    warnings.append('.doc 为二进制旧格式，不含可读的标题样式表，层级仍按正文序数（一、/（一）/1.）判断；表格列宽按等宽处理，如需保留列宽请另存为 .docx 后导入。')
    return ImportResult(text=text, kind='doc', warnings=warnings)


# --------------------------------------------------------------------------- #
# 统一入口
# --------------------------------------------------------------------------- #

def load_document(path, image_dir: Optional[Path]=None, use_styles: bool=True, keep_columns: bool=True) -> ImportResult:
    '''按扩展名导入文档；image_dir 用于存放从 .docx 提取的图片，
    use_styles 控制是否读取原 Word 标题样式生成层级提示，
    keep_columns 控制是否读取原表格列宽生成列宽提示。'''

    path = Path(path)
    suffix = path.suffix.lower()
    data = path.read_bytes()
    if suffix == '.docx' or data.startswith(b'PK\x03\x04'):
        return load_docx(path, image_dir=image_dir, use_styles=use_styles, keep_columns=keep_columns)
    if suffix == '.doc' or data.startswith(_CFB_SIG):
        if data.startswith(_CFB_SIG):
            return load_doc(path)
        text, warnings = decode_text_bytes(data)
        warnings.append('文件扩展名为 .doc，但内容不是 Word 97-2003 二进制格式，已按纯文本导入。')
        return ImportResult(text=clean_text(text), kind='txt', warnings=warnings)
    text, warnings = decode_text_bytes(data)
    return ImportResult(text=clean_text(text), kind='txt', warnings=warnings)
