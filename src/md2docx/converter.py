"""Markdown 转 Word 公文格式转换器（基于 Word 样式）。"""

from __future__ import annotations

import re
from typing import List

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from .styles import *


# ============================================================
# 内联解析
# ============================================================

class InlineToken:
    """内联元素：纯文本、加粗、斜体、代码。"""

    def __init__(self, type_: str, text: str):
        self.type = type_  # 'text' | 'bold' | 'italic' | 'code'
        self.text = text


_INLINE_PATTERN = re.compile(
    r'\*\*(.+?)\*\*'       # **bold**
    r'|\*(.+?)\*'           # *italic*
    r'|`(.+?)`'             # `code`
)


def parse_inline(text: str) -> List[InlineToken]:
    """解析段落中的加粗、斜体、行内代码等格式。"""
    tokens: List[InlineToken] = []
    pos = 0
    for m in _INLINE_PATTERN.finditer(text):
        start, end = m.start(), m.end()
        if start > pos:
            tokens.append(InlineToken('text', text[pos:start]))
        if m.group(1):
            tokens.append(InlineToken('bold', m.group(1)))
        elif m.group(2):
            tokens.append(InlineToken('italic', m.group(2)))
        elif m.group(3):
            tokens.append(InlineToken('code', m.group(3)))
        pos = end
    if pos < len(text):
        tokens.append(InlineToken('text', text[pos:]))
    return tokens


# ============================================================
# 块级解析
# ============================================================

class Block:
    """基类。"""


class HeadingBlock(Block):
    def __init__(self, level: int, text: str):
        self.level = level
        self.text = text


class ParagraphBlock(Block):
    def __init__(self, text: str):
        self.text = text


class CodeBlock(Block):
    def __init__(self, code: str, lang: str = ''):
        self.code = code
        self.lang = lang


class ListBlock(Block):
    def __init__(self, items: List[str], ordered: bool = False):
        self.items = items
        self.ordered = ordered


class HrBlock(Block):
    """水平分割线。"""


class TableBlock(Block):
    """表格。"""

    def __init__(self, headers: List[str], rows: List[List[str]]):
        self.headers = headers
        self.rows = rows


class BlockquoteBlock(Block):
    """引用：用于主送单位等无缩进段落。"""

    def __init__(self, text: str):
        self.text = text


def parse_blocks(text: str) -> List[Block]:
    """解析 Markdown 文本为块级元素列表。"""
    blocks: List[Block] = []
    lines = text.split('\n')
    i = 0

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        if not stripped:
            i += 1
            continue

        # 标题 # ~ #####
        hm = re.match(r'^(#{1,6})\s+(.+)$', line)
        if hm:
            level = len(hm.group(1))
            blocks.append(HeadingBlock(level, hm.group(2).strip()))
            i += 1
            continue

        # 围栏代码块
        if line.startswith('```'):
            lang = line[3:].strip()
            code_lines: List[str] = []
            i += 1
            while i < len(lines) and not lines[i].startswith('```'):
                code_lines.append(lines[i])
                i += 1
            i += 1
            blocks.append(CodeBlock('\n'.join(code_lines), lang))
            continue

        if line.startswith('~~~'):
            lang = line[3:].strip()
            code_lines = []
            i += 1
            while i < len(lines) and not lines[i].startswith('~~~'):
                code_lines.append(lines[i])
                i += 1
            i += 1
            blocks.append(CodeBlock('\n'.join(code_lines), lang))
            continue

        # 引用 >
        if re.match(r'^>\s+', line):
            quote_lines: List[str] = []
            while i < len(lines):
                m = re.match(r'^>\s*(.*)$', lines[i])
                if not m:
                    break
                quote_lines.append(m.group(1))
                i += 1
            text = ' '.join(q for q in quote_lines if q)
            blocks.append(BlockquoteBlock(text))
            continue

        # 无序列表
        lm = re.match(r'^(\s*)[-*+]\s+(.+)$', line)
        if lm:
            items: List[str] = []
            while i < len(lines):
                m = re.match(r'^(\s*)[-*+]\s+(.+)$', lines[i])
                if not m:
                    break
                items.append(m.group(2))
                i += 1
            blocks.append(ListBlock(items, ordered=False))
            continue

        # 有序列表
        om = re.match(r'^(\s*)\d+\.\s+(.+)$', line)
        if om:
            items = []
            while i < len(lines):
                m = re.match(r'^(\s*)\d+\.\s+(.+)$', lines[i])
                if not m:
                    break
                items.append(m.group(2))
                i += 1
            blocks.append(ListBlock(items, ordered=True))
            continue

        # 水平线
        if re.match(r'^(-{3,}|\*{3,}|_{3,})$', stripped):
            blocks.append(HrBlock())
            i += 1
            continue

        # 表格
        if line.startswith('|') and '|' in line[1:]:
            rows_data: List[List[str]] = []
            sep_idx = -1
            for j in range(i, len(lines)):
                l = lines[j].strip()
                if not l.startswith('|'):
                    break
                if re.match(r'^\|[-:| ]+\|$', l):
                    sep_idx = j - i
                rows_data.append([c.strip() for c in l.strip('|').split('|')])
            if sep_idx >= 0 and len(rows_data) > 1:
                headers = rows_data[0]
                data_rows = [r for idx, r in enumerate(rows_data) if idx > 0 and idx != sep_idx]
                blocks.append(TableBlock(headers, data_rows))
                i += len(rows_data)
                continue

        # 普通段落
        para_lines: List[str] = []
        while i < len(lines):
            l = lines[i]
            if not l.strip():
                break
            if re.match(r'^(#{1,6})\s', l):
                break
            if l.startswith('```') or l.startswith('~~~'):
                break
            if re.match(r'^> ', l):
                break
            if re.match(r'^(\s*)[-*+]\s+', l):
                break
            if re.match(r'^(\s*)\d+\.\s+', l):
                break
            if re.match(r'^(-{3,}|\*{3,}|_{3,})$', l.strip()):
                break
            para_lines.append(l)
            i += 1

        if para_lines:
            text = ' '.join(p.strip() for p in para_lines if p.strip())
            text = re.sub(r'\s+', ' ', text)
            blocks.append(ParagraphBlock(text))

    return blocks


# ============================================================
# 样式定义
# ============================================================

def _set_east_asian_font(run, font_name: str):
    """设置 run 的中文字体。"""
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)


def _set_style_east_asian(style, font_name: str):
    """设置 Word 样式中文字体，并清除主题字体引用。"""
    rPr = style.element.find(qn('w:rPr'))
    if rPr is None:
        rPr = OxmlElement('w:rPr')
        style.element.insert(0, rPr)
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)
    # 清除主题字体引用，确保自定义字体生效
    for attr in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme'):
        key = qn('w:' + attr)
        if key in rFonts.attrib:
            del rFonts.attrib[key]


def _set_style_font_color(style, color: str = '000000'):
    """设置样式字体颜色（默认黑色）。"""
    rPr = style.element.find(qn('w:rPr'))
    if rPr is None:
        rPr = OxmlElement('w:rPr')
        style.element.insert(0, rPr)
    c = rPr.find(qn('w:color'))
    if c is None:
        c = OxmlElement('w:color')
        rPr.append(c)
    c.set(qn('w:val'), color)
    # 清除主题颜色引用
    for attr in ('themeColor', 'themeShade', 'themeTint'):
        key = qn('w:' + attr)
        if key in c.attrib:
            del c.attrib[key]


def _setup_styles(doc: Document, template: str = '公文') -> None:
    """配置 Word 样式，按模板名称派发。"""
    if template == '公文':
        _setup_gongwen_styles(doc)
    else:
        _setup_gongwen_styles(doc)  # 默认公文


def _setup_gongwen_styles(doc: Document) -> None:
    """公文模板样式（依据用户手动调整后的 .docx 精确设置）。"""

    # ---------- Title（# 公文标题）----------
    s = doc.styles['Title']
    s.font.name = FONT_TITLE
    s.font.size = SIZE_TITLE
    s.font.bold = True
    _set_style_east_asian(s, FONT_TITLE)
    _set_style_font_color(s)
    s.paragraph_format.alignment = ALIGN_CENTER
    s.paragraph_format.space_before = Pt(0)
    s.paragraph_format.space_after = Pt(0)
    s.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    s.paragraph_format.line_spacing = LINE_SPACING_BODY
    # 清除内置 Title 样式的底边边框（下划线）
    pPr = s.element.find(qn('w:pPr'))
    if pPr is not None:
        pBdr = pPr.find(qn('w:pBdr'))
        if pBdr is not None:
            pPr.remove(pBdr)

    # ---------- Heading 1（## 一级标题 一、）----------
    s = doc.styles['Heading 1']
    s.font.name = FONT_HEADING_LEVEL1
    s.font.size = SIZE_BODY
    s.font.bold = False
    _set_style_east_asian(s, FONT_HEADING_LEVEL1)
    _set_style_font_color(s)
    s.paragraph_format.first_line_indent = FIRST_LINE_INDENT
    s.paragraph_format.space_before = Pt(0)
    s.paragraph_format.space_after = Pt(0)
    s.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    s.paragraph_format.line_spacing = LINE_SPACING_BODY

    # ---------- Heading 2（### 二级标题 （一））----------
    s = doc.styles['Heading 2']
    s.font.name = FONT_HEADING_LEVEL2
    s.font.size = SIZE_BODY
    s.font.bold = False
    _set_style_east_asian(s, FONT_HEADING_LEVEL2)
    _set_style_font_color(s)
    s.paragraph_format.first_line_indent = FIRST_LINE_INDENT
    s.paragraph_format.space_before = Pt(0)
    s.paragraph_format.space_after = Pt(0)
    s.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    s.paragraph_format.line_spacing = LINE_SPACING_BODY

    # ---------- Heading 3（#### 三级标题 1.）----------
    s = doc.styles['Heading 3']
    s.font.name = FONT_BODY
    s.font.size = SIZE_BODY
    s.font.bold = False
    _set_style_east_asian(s, FONT_BODY)
    _set_style_font_color(s)
    s.paragraph_format.first_line_indent = FIRST_LINE_INDENT
    s.paragraph_format.space_before = Pt(0)
    s.paragraph_format.space_after = Pt(0)
    s.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    s.paragraph_format.line_spacing = LINE_SPACING_BODY

    # ---------- Heading 4（##### 四级标题 （1））----------
    s = doc.styles['Heading 4']
    s.font.name = FONT_BODY
    s.font.size = SIZE_BODY
    s.font.bold = False
    _set_style_east_asian(s, FONT_BODY)
    _set_style_font_color(s)
    s.paragraph_format.first_line_indent = FIRST_LINE_INDENT
    s.paragraph_format.space_before = Pt(0)
    s.paragraph_format.space_after = Pt(0)
    s.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    s.paragraph_format.line_spacing = LINE_SPACING_BODY

    # ---------- 自定义：公文正文 ----------
    s = doc.styles.add_style('公文正文', WD_STYLE_TYPE.PARAGRAPH)
    s.font.name = FONT_BODY
    s.font.size = SIZE_BODY
    s.font.bold = False
    _set_style_east_asian(s, FONT_BODY)
    s.paragraph_format.alignment = ALIGN_JUSTIFY
    s.paragraph_format.first_line_indent = FIRST_LINE_INDENT
    s.paragraph_format.space_before = Pt(0)
    s.paragraph_format.space_after = Pt(0)
    s.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    s.paragraph_format.line_spacing = LINE_SPACING_BODY

    # ---------- 自定义：公文主送（无缩进）----------
    s = doc.styles.add_style('公文主送', WD_STYLE_TYPE.PARAGRAPH)
    s.font.name = FONT_BODY
    s.font.size = SIZE_BODY
    s.font.bold = False
    _set_style_east_asian(s, FONT_BODY)
    s.paragraph_format.first_line_indent = Pt(0)
    s.paragraph_format.space_before = Pt(0)
    s.paragraph_format.space_after = Pt(0)
    s.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    s.paragraph_format.line_spacing = LINE_SPACING_BODY


# ============================================================
# 文档构建
# ============================================================

def _add_styled_paragraph(doc: Document, text: str, style_name: str,
                          **overrides) -> None:
    """添加段落，应用指定样式，并处理内联格式。

    overrides 可覆写段落格式，例如 first_line_indent=None。
    """
    paragraph = doc.add_paragraph(style=style_name)
    pf = paragraph.paragraph_format
    for key, val in overrides.items():
        setattr(pf, key, val)

    tokens = parse_inline(text)
    for token in tokens:
        run = paragraph.add_run(token.text)

        if token.type == 'bold':
            run.font.bold = True
        elif token.type == 'italic':
            run.font.italic = True
        elif token.type == 'code':
            run.font.name = FONT_CODE


def _render_block(doc: Document, block: Block) -> None:
    """渲染一个块级元素到文档。"""

    # ---- 标题 ----
    if isinstance(block, HeadingBlock):
        style_map = {
            1: 'Title',
            2: 'Heading 1',
            3: 'Heading 2',
            4: 'Heading 3',
            5: 'Heading 4',
            6: 'Heading 4',
        }
        style_name = style_map.get(block.level, '公文正文')
        _add_styled_paragraph(doc, block.text, style_name)

    # ---- 正文段落 ----
    elif isinstance(block, ParagraphBlock):
        _add_styled_paragraph(doc, block.text, '公文正文')

    # ---- 引用（主送单位等，无缩进）----
    elif isinstance(block, BlockquoteBlock):
        _add_styled_paragraph(doc, block.text, '公文主送')

    # ---- 代码块 ----
    elif isinstance(block, CodeBlock):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = None
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        run = p.add_run(block.code)
        run.font.name = FONT_CODE
        run.font.size = Pt(10)

    # ---- 列表 ----
    elif isinstance(block, ListBlock):
        for idx, item_text in enumerate(block.items):
            prefix = f'{idx + 1}. ' if block.ordered else '• '
            _add_styled_paragraph(doc, prefix + item_text, '公文正文')

    # ---- 表格 ----
    elif isinstance(block, TableBlock):
        table = doc.add_table(rows=1 + len(block.rows), cols=len(block.headers))
        table.style = 'Table Grid'
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        for ci, h in enumerate(block.headers):
            cell = table.rows[0].cells[ci]
            cell.text = ''
            run = cell.paragraphs[0].add_run(h.strip())
            run.font.bold = True
            run.font.size = SIZE_BODY
            run.font.name = FONT_HEADING_LEVEL1
            _set_east_asian_font(run, FONT_HEADING_LEVEL1)
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        for ri, row in enumerate(block.rows):
            for ci, val in enumerate(row):
                cell = table.rows[ri + 1].cells[ci]
                cell.text = ''
                run = cell.paragraphs[0].add_run(val.strip())
                run.font.size = Pt(10)
                run.font.name = FONT_BODY
                _set_east_asian_font(run, FONT_BODY)

    # ---- 水平线 ----
    elif isinstance(block, HrBlock):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(6)
        pPr = p._element.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single')
        bottom.set(qn('w:sz'), '12')
        bottom.set(qn('w:space'), '4')
        bottom.set(qn('w:color'), '000000')
        pBdr.append(bottom)
        pPr.append(pBdr)


# ============================================================
# 入口
# ============================================================

def md_to_docx(markdown_text: str, output_path: str, template: str = '公文') -> None:
    """将 Markdown 文本转换为格式化的 Word 公文文档。"""
    doc = Document()

    section = doc.sections[0]
    section.page_width = PAGE_WIDTH
    section.page_height = PAGE_HEIGHT
    section.top_margin = MARGIN_TOP
    section.bottom_margin = MARGIN_BOTTOM
    section.left_margin = MARGIN_LEFT
    section.right_margin = MARGIN_RIGHT

    _setup_styles(doc, template)

    blocks = parse_blocks(markdown_text)
    for block in blocks:
        _render_block(doc, block)

    doc.save(output_path)
