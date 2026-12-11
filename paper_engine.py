#!/usr/bin/env python3
"""
paper_engine.py — 通用课程论文格式引擎
适用范围：重庆工商大学派斯学院 各科课程结课论文（WPS .docx）
只需提供 config.py + content.md 即可生成格式化工科论文。
"""
from docx import Document
from docx.shared import Pt, Cm, Inches, Emu, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from dataclasses import dataclass, field
from typing import Optional
import re
import os

# ═══════════════════════════════════════════════════════════════
# CONSTANTS
# ═══════════════════════════════════════════════════════════════

FONT_SONG = '宋体'
FONT_HEI = '黑体'
FONT_FANGSONG = '仿宋'
FONT_TNR = 'Times New Roman'

SIZE_3 = Pt(16)       # 三号
SIZE_XIAO3 = Pt(15)   # 小三号
SIZE_4 = Pt(14)       # 四号
SIZE_XIAO4 = Pt(12)   # 小四号
SIZE_5 = Pt(10.5)     # 五号

LINE_SPACING_22 = Pt(22)
LINE_SPACING_26 = Pt(26)


# ═══════════════════════════════════════════════════════════════
# LOW-LEVEL FORMAT HELPERS
# ═══════════════════════════════════════════════════════════════

def set_font(run, name_cn, name_en=None, size=None, bold=False, color=None):
    """Set font for a run with both East-Asian and Western font names."""
    run.font.size = size
    run.bold = bold
    if color:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} />')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), name_cn)
    if name_en:
        rFonts.set(qn('w:ascii'), name_en)
        rFonts.set(qn('w:hAnsi'), name_en)
        rFonts.set(qn('w:cs'), name_en)
    else:
        rFonts.set(qn('w:ascii'), name_cn)
        rFonts.set(qn('w:hAnsi'), name_cn)


def set_line_spacing(paragraph, spacing):
    """Set exact line spacing, zero before/after."""
    pf = paragraph.paragraph_format
    pf.line_spacing = spacing
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


def set_first_line_indent(paragraph, chars=2, font_size=SIZE_XIAO4):
    """Set first-line indent (default 2 chars = 24pt)."""
    paragraph.paragraph_format.first_line_indent = font_size * chars


def add_paragraph_with_format(doc, text, font_cn, font_en=None, size=SIZE_XIAO4,
                                alignment=None, bold=False, line_spacing=LINE_SPACING_22,
                                first_indent=False, spacing_before=0, spacing_after=0):
    """Add a consistently formatted paragraph."""
    p = doc.add_paragraph()
    if alignment is not None:
        p.alignment = alignment
    pf = p.paragraph_format
    pf.line_spacing = line_spacing
    pf.space_before = Pt(spacing_before)
    pf.space_after = Pt(spacing_after)
    if first_indent:
        pf.first_line_indent = size * 2
    run = p.add_run(text)
    set_font(run, font_cn, font_en, size, bold)
    return p


# ═══════════════════════════════════════════════════════════════
# HEADING BUILDERS
# ═══════════════════════════════════════════════════════════════

def add_heading_h1(doc, number, title, new_page=True):
    """一级标题: 黑体小三号, 居中, 行距22磅, 段前段后0"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.line_spacing = LINE_SPACING_22
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    if new_page:
        pf.page_break_before = True
    text = f'{number} {title}' if number else title
    run = p.add_run(text)
    set_font(run, FONT_HEI, FONT_HEI, SIZE_XIAO3, bold=False)
    # WPS outline level: 0=H1, 1=H2, 2=H3 (OOXML w:outlineLvl is 0-based)
    pPr = p._element.get_or_add_pPr()
    outlineLvl = parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="0"/>')
    pPr.append(outlineLvl)
    return p


def add_heading_h2(doc, number, title):
    """二级标题: 黑体四号, 顶格, 行距22磅"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.line_spacing = LINE_SPACING_22
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Pt(0)
    run = p.add_run(f'{number} {title}')
    set_font(run, FONT_HEI, FONT_HEI, SIZE_4, bold=False)
    pPr = p._element.get_or_add_pPr()
    outlineLvl = parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="1"/>')
    pPr.append(outlineLvl)
    return p


def add_heading_h3(doc, number, title):
    """三级标题: 黑体小四号, 顶格, 行距22磅"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.line_spacing = LINE_SPACING_22
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Pt(0)
    run = p.add_run(f'{number} {title}')
    set_font(run, FONT_HEI, FONT_HEI, SIZE_XIAO4, bold=False)
    pPr = p._element.get_or_add_pPr()
    outlineLvl = parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="2"/>')
    pPr.append(outlineLvl)
    return p


def add_heading_h4(doc, number, title):
    """四级标题: 黑体小四号, 首行缩进, 同正文格式"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.line_spacing = LINE_SPACING_22
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = SIZE_XIAO4 * 2
    run = p.add_run(f'{number} {title}')
    set_font(run, FONT_HEI, FONT_HEI, SIZE_XIAO4, bold=False)
    return p


# ═══════════════════════════════════════════════════════════════
# BODY BUILDERS
# ═══════════════════════════════════════════════════════════════

def add_body(doc, text):
    """正文段落: 宋体小四号, 首行缩进24pt, 行距22磅, 两端对齐"""
    if not text.strip():
        p = doc.add_paragraph()
        set_line_spacing(p, LINE_SPACING_22)
        return p
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    pf.line_spacing = LINE_SPACING_22
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = SIZE_XIAO4 * 2
    run = p.add_run(text)
    set_font(run, FONT_SONG, FONT_TNR, SIZE_XIAO4)
    return p


def add_body_no_indent(doc, text, font_cn=FONT_SONG, font_en=FONT_TNR, size=SIZE_XIAO4,
                       alignment=WD_ALIGN_PARAGRAPH.JUSTIFY):
    """正文段落无首行缩进."""
    p = doc.add_paragraph()
    p.alignment = alignment
    pf = p.paragraph_format
    pf.line_spacing = LINE_SPACING_22
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    run = p.add_run(text)
    set_font(run, font_cn, font_en, size)
    return p


def add_rich_paragraph(doc, segments):
    """
    Mixed-format paragraph.
    segments: list of (text, font_cn, font_en, size, bold)
    """
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    pf.line_spacing = LINE_SPACING_22
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = SIZE_XIAO4 * 2
    for text, font_cn, font_en, size, bold in segments:
        run = p.add_run(text)
        set_font(run, font_cn, font_en, size, bold)
    return p


# ═══════════════════════════════════════════════════════════════
# TABLE BUILDERS
# ═══════════════════════════════════════════════════════════════

def set_cell_font(cell, text, font_cn=FONT_SONG, font_en=FONT_TNR, size=SIZE_XIAO4,
                  alignment=WD_ALIGN_PARAGRAPH.LEFT, bold=False):
    """Set cell text with formatting."""
    for p in cell.paragraphs:
        for r in p.runs:
            r.text = ''
    p = cell.paragraphs[0]
    p.alignment = alignment
    pf = p.paragraph_format
    pf.line_spacing = LINE_SPACING_22
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Pt(0)
    run = p.add_run(str(text))
    set_font(run, font_cn, font_en, size, bold)
    return p


def add_table_caption(doc, chapter_num, table_num, caption_text):
    """表注: 宋体五号加粗, 居中, 表上方"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.line_spacing = LINE_SPACING_22
    pf.space_before = Pt(6)
    pf.space_after = Pt(3)
    pf.first_line_indent = Pt(0)
    run = p.add_run(f'表{chapter_num}-{table_num} {caption_text}')
    set_font(run, FONT_SONG, FONT_TNR, SIZE_5, bold=True)
    return p


def add_figure_caption(doc, chapter_num, fig_num, caption_text):
    """图注: 宋体五号, 居中, 图下方 + 空行"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.line_spacing = LINE_SPACING_22
    pf.space_before = Pt(3)
    pf.space_after = Pt(6)
    pf.first_line_indent = Pt(0)
    run = p.add_run(f'图{chapter_num}-{fig_num} {caption_text}')
    set_font(run, FONT_SONG, FONT_TNR, SIZE_5, bold=False)
    bp = doc.add_paragraph()
    set_line_spacing(bp, LINE_SPACING_22)
    return p


def set_three_line_table(table):
    """Apply 三线表 style: top/bottom thick, header-bottom thin."""
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else parse_xml(f'<w:tblPr {nsdecls("w")} />')
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '  <w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '</w:tblBorders>'
    )
    existing = tblPr.find(qn('w:tblBorders'))
    if existing is not None:
        tblPr.remove(existing)
    tblPr.append(borders)
    if table.rows:
        for cell in table.rows[0].cells:
            tcPr = cell._tc.get_or_add_tcPr()
            tcBorders = parse_xml(
                f'<w:tcBorders {nsdecls("w")}>'
                '  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
                '</w:tcBorders>'
            )
            existing_tc = tcPr.find(qn('w:tcBorders'))
            if existing_tc is not None:
                tcPr.remove(existing_tc)
            tcPr.append(tcBorders)


def add_three_line_table_from_data(doc, headers, rows, col_widths=None):
    """Create a 三线表 from structured data, add trailing blank line."""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.autofit = True
    for i, header in enumerate(headers):
        set_cell_font(table.rows[0].cells[i], header, FONT_SONG, FONT_TNR, SIZE_XIAO4,
                      WD_ALIGN_PARAGRAPH.CENTER, bold=True)
    for r, row_data in enumerate(rows):
        for c, cell_data in enumerate(row_data):
            set_cell_font(table.rows[r + 1].cells[c], cell_data, FONT_SONG, FONT_TNR, SIZE_XIAO4,
                          WD_ALIGN_PARAGRAPH.LEFT, bold=False)
    set_three_line_table(table)
    if col_widths:
        for i, width in enumerate(col_widths):
            for row in table.rows:
                row.cells[i].width = width
    p = doc.add_paragraph()
    set_line_spacing(p, LINE_SPACING_22)
    return table


# ═══════════════════════════════════════════════════════════════
# FIGURE / IMAGE HELPERS
# ═══════════════════════════════════════════════════════════════

def add_image_with_caption(doc, image_path, chapter_num, fig_num, caption_text,
                           max_width_inches=5.2, max_height_inches=6.5):
    """
    Insert image with caption below.
    Image paragraph uses auto line height (Pt(0)) to avoid clipping.
    Falls back to placeholder if image not found.
    max_height_inches caps image height so captions remain visible.
    """
    if not os.path.isabs(image_path):
        full_path = os.path.join(os.path.dirname(__file__), image_path)
    else:
        full_path = image_path

    if os.path.exists(full_path):
        # Calculate width that respects both max_width and max_height
        actual_width = max_width_inches
        try:
            from PIL import Image
            img = Image.open(full_path)
            iw, ih = img.size
            aspect = iw / ih if ih > 0 else 1.0
            # If image would be taller than max_height at max_width, reduce width
            if (max_width_inches / aspect) > max_height_inches:
                actual_width = max_height_inches * aspect
        except ImportError:
            pass  # PIL not available, use default max_width

        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p_img.paragraph_format
        pf.line_spacing = Pt(0)  # auto — prevents image clipping
        pf.space_before = Pt(6)
        pf.space_after = Pt(3)
        pf.first_line_indent = Pt(0)
        run_img = p_img.add_run()
        run_img.add_picture(full_path, width=Inches(actual_width))
    else:
        p_holder = doc.add_paragraph()
        p_holder.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p_holder.paragraph_format
        pf.line_spacing = LINE_SPACING_22
        pf.space_before = Pt(12)
        pf.space_after = Pt(3)
        pf.first_line_indent = Pt(0)
        run_ph = p_holder.add_run(
            f'[ 图片位置：{image_path} — 请放入对应文件后重新生成 ]')
        set_font(run_ph, FONT_SONG, FONT_TNR, SIZE_5, color=RGBColor(0x99, 0x99, 0x99))

    add_figure_caption(doc, chapter_num, fig_num, caption_text)


# ═══════════════════════════════════════════════════════════════
# DRAW.IO EXPORT
# ═══════════════════════════════════════════════════════════════

def export_drawio_to_png(drawio_path, png_path):
    """Export .drawio to PNG via draw.io CLI. Returns True on success."""
    import subprocess
    import shutil

    if not os.path.exists(drawio_path):
        return False
    if os.path.exists(png_path):
        if os.path.getmtime(png_path) >= os.path.getmtime(drawio_path):
            return True  # PNG is up-to-date

    drawio_bin = shutil.which('drawio') or shutil.which('draw.io')
    if drawio_bin:
        try:
            subprocess.run(
                [drawio_bin, '--export', '--format', 'png',
                 '--output', png_path, drawio_path],
                check=True, timeout=30, capture_output=True)
            print(f'  Exported: {os.path.basename(drawio_path)} -> {os.path.basename(png_path)}')
            return True
        except Exception:
            pass

    for base in [
        os.path.expandvars(r'%LOCALAPPDATA%\draw.io\draw.io.exe'),
        os.path.expandvars(r'%PROGRAMFILES%\draw.io\draw.io.exe'),
        r'C:\Program Files\draw.io\draw.io.exe',
    ]:
        if os.path.exists(base):
            try:
                subprocess.run(
                    [base, '--export', '--format', 'png',
                     '--output', png_path, drawio_path],
                    check=True, timeout=30, capture_output=True)
                print(f'  Exported: {os.path.basename(drawio_path)} -> {os.path.basename(png_path)}')
                return True
            except Exception:
                pass
    return False


def auto_export_all_drawio(draw_dir):
    """Export all .drawio files in draw_dir to PNG."""
    if not os.path.isdir(draw_dir):
        return
    drawio_files = [f for f in os.listdir(draw_dir) if f.endswith('.drawio')]
    if not drawio_files:
        return
    print(f'Found {len(drawio_files)} .drawio file(s) in draw/, attempting export...')
    for df in drawio_files:
        src = os.path.join(draw_dir, df)
        dst = os.path.join(draw_dir, df.replace('.drawio', '.png'))
        export_drawio_to_png(src, dst)


# ═══════════════════════════════════════════════════════════════
# PAGE SETUP
# ═══════════════════════════════════════════════════════════════

def setup_page(doc):
    """A4 with standard margins."""
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(3.18)
        section.right_margin = Cm(3.18)


# ═══════════════════════════════════════════════════════════════
# MARKDOWN PARSER (for content.md)
# ═══════════════════════════════════════════════════════════════

_PLACEHOLDER_RE = re.compile(r'【(表|图)(\d+-\d+)】\s*(.*)')

def parse_markdown(md_path):
    """
    Parse content.md into a list of (type, data) tuples.
    Types: 'h1', 'h2', 'h3', 'h4', 'body', 'table', 'figure', 'blank', 'list'
    """
    with open(md_path, 'r', encoding='utf-8') as f:
        lines = [l.rstrip() for l in f.readlines()]

    result = []
    buf = []  # buffer for multi-line paragraphs

    def flush_buf():
        nonlocal buf
        if buf:
            text = ''.join(buf)
            buf = []
            # Detect placeholder
            m = _PLACEHOLDER_RE.match(text.strip())
            if m:
                kind = 'table' if m.group(1) == '表' else 'figure'
                result.append((kind, m.group(2)))
            else:
                result.append(('body', text))

    for line in lines:
        # Blank line → flush paragraph buffer
        if not line.strip():
            flush_buf()
            continue

        # Headings
        if line.startswith('# '):
            flush_buf()
            result.append(('h1', line[2:].strip()))
        elif line.startswith('## '):
            flush_buf()
            result.append(('h2', line[3:].strip()))
        elif line.startswith('### '):
            flush_buf()
            result.append(('h3', line[4:].strip()))
        elif line.startswith('#### '):
            flush_buf()
            result.append(('h4', line[5:].strip()))
        else:
            buf.append(line)

    flush_buf()
    return result


# ═══════════════════════════════════════════════════════════════
# PAPER CONFIG
# ═══════════════════════════════════════════════════════════════

@dataclass
class TableData:
    caption: str
    headers: list
    rows: list


@dataclass
class FigureData:
    caption: str
    file: str  # relative to draw/ or absolute path


@dataclass
class AppendixData:
    title: str          # e.g. "附录一  项目文件结构"
    body_text: str = '' # Optional body text before content
    content: str = ''   # Main appendix content
    is_code: bool = False  # True → use monospace font
    table_headers: list = field(default_factory=list)
    table_rows: list = field(default_factory=list)
    table_caption: str = ''


@dataclass
class PaperConfig:
    """All paper-specific data. Fill per paper in config.py."""
    # Meta
    title: str = ''
    author: str = ''
    major: str = ''
    class_: str = ''
    instructor: str = ''
    header_text: str = ''
    school: str = ''
    grade: str = ''

    # Abstract
    abstract_cn: str = ''
    keywords_cn: str = ''
    abstract_en: str = ''
    keywords_en: str = ''

    # Structured data
    tables: dict = field(default_factory=dict)    # "2-1" → TableData
    figures: dict = field(default_factory=dict)   # "4-1" → FigureData
    references: list = field(default_factory=list)
    acknowledgments: str = ''
    appendices: list = field(default_factory=list)  # [AppendixData, ...]

    # Paths
    paper_dir: str = ''       # paper root dir (e.g. 云计算/)
    draw_dir: str = ''        # draw.io dir
    output_name: str = ''     # output docx filename


# ═══════════════════════════════════════════════════════════════
# PAPER BUILDER — main orchestrator
# ═══════════════════════════════════════════════════════════════

class PaperBuilder:
    """Build a complete course paper .docx from PaperConfig + content.md"""

    def __init__(self, config: PaperConfig):
        self.cfg = config
        self.doc = Document()

        # Default style
        style = self.doc.styles['Normal']
        style.font.name = FONT_SONG
        style.font.size = SIZE_XIAO4
        style.element.rPr.rFonts.set(qn('w:eastAsia'), FONT_SONG)

        setup_page(self.doc)

        # Auto-export draw.io files
        self._draw_dir = config.draw_dir or os.path.join(config.paper_dir, 'draw')
        if os.path.isdir(self._draw_dir):
            auto_export_all_drawio(self._draw_dir)

        # ── SECTIONS ──
        # Section 0: Cover (blank)
        p = self.doc.add_paragraph()
        set_line_spacing(p, LINE_SPACING_22)
        self.doc.add_section()  # → Section 1

        # Section 1: Abstract + TOC
        # Section 2: Main body (created when parse_and_add_body is called)
        self._body_section_added = False

    # ── helpers ───────────────────────────────────────────────

    def _resolve_image(self, filename):
        """Resolve image path: try draw_dir first, then absolute."""
        if os.path.isabs(filename):
            return filename
        return os.path.join(self._draw_dir, filename)

    # ── ABSTRACT ──────────────────────────────────────────────

    def add_abstract(self):
        """Build abstract page."""
        doc = self.doc
        cfg = self.cfg

        # Title: 黑体三号, 居中
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_line_spacing(p, LINE_SPACING_22)
        run = p.add_run(cfg.title)
        set_font(run, FONT_HEI, FONT_HEI, SIZE_3)

        # Blank line
        p = doc.add_paragraph()
        set_line_spacing(p, LINE_SPACING_22)

        # Author info
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_line_spacing(p, LINE_SPACING_22)
        run = p.add_run(f'{cfg.school}  {cfg.major}  {cfg.class_}  {cfg.author}')
        set_font(run, FONT_FANGSONG, FONT_TNR, SIZE_XIAO4)

        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_line_spacing(p, LINE_SPACING_22)
        run = p.add_run(f'指导教师  {cfg.instructor}')
        set_font(run, FONT_FANGSONG, FONT_TNR, SIZE_XIAO4)

        # Blank line
        p = doc.add_paragraph()
        set_line_spacing(p, LINE_SPACING_22)

        # Chinese abstract
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf = p.paragraph_format
        pf.line_spacing = LINE_SPACING_22
        pf.first_line_indent = SIZE_XIAO4 * 2
        run_label = p.add_run('中文摘要：')
        set_font(run_label, FONT_FANGSONG, FONT_FANGSONG, SIZE_XIAO4, bold=True)
        run_body = p.add_run(cfg.abstract_cn)
        set_font(run_body, FONT_FANGSONG, FONT_TNR, SIZE_XIAO4, bold=False)

        # Keywords
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf = p.paragraph_format
        pf.line_spacing = LINE_SPACING_22
        pf.first_line_indent = Pt(0)
        run_label = p.add_run('关键词：')
        set_font(run_label, FONT_FANGSONG, FONT_TNR, SIZE_XIAO4, bold=True)
        run_body = p.add_run(cfg.keywords_cn)
        set_font(run_body, FONT_FANGSONG, FONT_TNR, SIZE_XIAO4, bold=False)

        # Blank line
        p = doc.add_paragraph()
        set_line_spacing(p, LINE_SPACING_22)

        # English abstract
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf = p.paragraph_format
        pf.line_spacing = LINE_SPACING_22
        pf.first_line_indent = SIZE_XIAO4 * 2
        run_label = p.add_run('Abstract: ')
        set_font(run_label, FONT_TNR, FONT_TNR, SIZE_XIAO4, bold=True)
        run_body = p.add_run(cfg.abstract_en)
        set_font(run_body, FONT_TNR, FONT_TNR, SIZE_XIAO4, bold=False)

        # Key Words
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf = p.paragraph_format
        pf.line_spacing = LINE_SPACING_22
        pf.first_line_indent = Pt(0)
        run_label = p.add_run('Key Words: ')
        set_font(run_label, FONT_TNR, FONT_TNR, SIZE_XIAO4, bold=True)
        run_body = p.add_run(cfg.keywords_en)
        set_font(run_body, FONT_TNR, FONT_TNR, SIZE_XIAO4, bold=False)

    # ── TOC ───────────────────────────────────────────────────

    def add_toc(self):
        """Build table of contents page."""
        doc = self.doc
        doc.add_page_break()

        # Title: 目  录 (黑体三号, 居中, 26pt固定值)
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.line_spacing = LINE_SPACING_26
        run = p.add_run('目  录')
        set_font(run, FONT_HEI, FONT_HEI, SIZE_3)

        p = doc.add_paragraph()
        set_line_spacing(p, LINE_SPACING_22)

        # TOC field
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing = LINE_SPACING_22

        run_begin = p.add_run()
        run_begin._element.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))
        run_instr = p.add_run()
        run_instr._element.append(parse_xml(
            f'<w:instrText {nsdecls("w")} xml:space="preserve">TOC \\o "1-3" \\h \\z \\u</w:instrText>'))
        run_sep = p.add_run()
        run_sep._element.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))
        run_hint = p.add_run('（请在WPS中右键此处，选择"更新域"以自动生成目录）')
        set_font(run_hint, FONT_FANGSONG, FONT_TNR, SIZE_XIAO4)
        run_end = p.add_run()
        run_end._element.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))

    # ── BODY ──────────────────────────────────────────────────

    def parse_and_add_body(self, md_path):
        """Parse content.md and add all body content."""
        doc = self.doc

        # Start Section 2 (main body) via section break
        doc.add_section()
        self._body_section_added = True

        elements = parse_markdown(md_path)

        first_h1 = True  # first H1 follows section break, no extra page break

        for elem_type, data in elements:
            if elem_type == 'h1':
                # Parse "1 引言" → number="1", title="引言"
                # Also handles "引言" (no number) or "一、引言" (no space)
                parts = data.split(' ', 1)
                if len(parts) > 1:
                    num, title = parts[0], parts[1]
                else:
                    num, title = '', data
                add_heading_h1(doc, num, title, new_page=not first_h1)
                first_h1 = False
            elif elem_type == 'h2':
                parts = data.split(' ', 1)
                num = parts[0] if parts else ''
                title = parts[1] if len(parts) > 1 else data
                add_heading_h2(doc, num, title)
            elif elem_type == 'h3':
                parts = data.split(' ', 1)
                num = parts[0] if parts else ''
                title = parts[1] if len(parts) > 1 else data
                add_heading_h3(doc, num, title)
            elif elem_type == 'h4':
                parts = data.split(' ', 1)
                num = parts[0] if parts else ''
                title = parts[1] if len(parts) > 1 else data
                add_heading_h4(doc, num, title)
            elif elem_type == 'body':
                add_body(doc, data)
            elif elem_type == 'table':
                self._insert_table(data)
            elif elem_type == 'figure':
                self._insert_figure(data)

    def _insert_table(self, table_id):
        """Look up table_id in config and insert a 三线表."""
        if table_id not in self.cfg.tables:
            p = self.doc.add_paragraph()
            set_line_spacing(p, LINE_SPACING_22)
            run = p.add_run(f'[ 表{table_id} 数据未在 config.py 中定义 ]')
            set_font(run, FONT_SONG, FONT_TNR, SIZE_5, color=RGBColor(0xcc, 0x00, 0x00))
            return

        td = self.cfg.tables[table_id]
        parts = table_id.split('-')
        add_table_caption(self.doc, parts[0], parts[1], td.caption)
        add_three_line_table_from_data(self.doc, td.headers, td.rows)

    def _insert_figure(self, fig_id):
        """Look up fig_id in config and insert an image."""
        if fig_id not in self.cfg.figures:
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_line_spacing(p, LINE_SPACING_22)
            run = p.add_run(f'【此处插入：图{fig_id} — 请将图片放入 draw/ 目录并在 config.py 中配置】')
            set_font(run, FONT_SONG, FONT_TNR, SIZE_5, color=RGBColor(0x99, 0x99, 0x99))
            return

        fd = self.cfg.figures[fig_id]
        parts = fig_id.split('-')
        image_path = self._resolve_image(fd.file)
        add_image_with_caption(self.doc, image_path, parts[0], parts[1], fd.caption)

    # ── REFERENCES ────────────────────────────────────────────

    def add_references(self):
        """Build references section."""
        doc = self.doc
        doc.add_page_break()

        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.line_spacing = LINE_SPACING_22
        pf.space_after = Pt(12)
        pf.first_line_indent = Pt(0)
        run = p.add_run('参考文献')
        set_font(run, FONT_HEI, FONT_TNR, SIZE_4, bold=False)

        for ref in self.cfg.references:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pf = p.paragraph_format
            pf.line_spacing = LINE_SPACING_22
            pf.first_line_indent = Pt(0)
            run = p.add_run(ref)
            set_font(run, FONT_FANGSONG, FONT_TNR, SIZE_XIAO4)

    # ── ACKNOWLEDGMENTS ──────────────────────────────────────

    def add_acknowledgments(self):
        """Build acknowledgments section."""
        doc = self.doc
        doc.add_page_break()

        add_heading_h1(doc, '', '致谢')
        add_body(doc, self.cfg.acknowledgments)

    # ── APPENDICES ────────────────────────────────────────────

    def add_appendices(self):
        """Build appendix sections from config. Appendices are in their own section (no page numbers)."""
        doc = self.doc
        # New section for appendices — no page numbers in footer
        doc.add_section()

        for i, apx in enumerate(self.cfg.appendices):
            if i > 0:
                doc.add_page_break()

            # Appendix title: 黑体小三号, 左对齐
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf = p.paragraph_format
            pf.line_spacing = LINE_SPACING_22
            pf.first_line_indent = Pt(0)
            run = p.add_run(apx.title)
            set_font(run, FONT_HEI, FONT_TNR, SIZE_XIAO3)

            if apx.body_text:
                add_body(doc, apx.body_text)

            if apx.table_headers:
                if apx.table_caption:
                    add_table_caption(doc, 'B' if i == 1 else chr(65 + i), '1', apx.table_caption)
                add_three_line_table_from_data(doc, apx.table_headers, apx.table_rows)

            if apx.content:
                p = doc.add_paragraph()
                pf = p.paragraph_format
                pf.line_spacing = LINE_SPACING_22
                pf.first_line_indent = Pt(0)
                run = p.add_run(apx.content)
                if apx.is_code:
                    set_font(run, 'Consolas', 'Consolas', Pt(9))
                else:
                    set_font(run, FONT_SONG, FONT_TNR, SIZE_XIAO4)

    # ── HEADERS & FOOTERS ─────────────────────────────────────

    def setup_headers_footers(self):
        """Configure headers, footers, and page numbers across 3 sections."""
        doc = self.doc
        header_text = self.cfg.header_text or (
            f'{self.cfg.school}{self.cfg.grade}{self.cfg.major}专业本科期末课程设计')

        # Section 0 (Cover): blank
        sec0 = doc.sections[0]

        # Section 1 (Abstract + TOC): header only, no page numbers
        sec1 = doc.sections[1]
        header1 = sec1.header
        header1.is_linked_to_previous = False
        p_h1 = header1.paragraphs[0]
        p_h1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_h1 = p_h1.add_run(header_text)
        set_font(run_h1, FONT_SONG, FONT_SONG, SIZE_5)
        sec1.footer.is_linked_to_previous = False

        # Section 2 (Main body): header + page numbers starting from 1
        sec2 = doc.sections[2]
        header2 = sec2.header
        header2.is_linked_to_previous = False
        p_h2 = header2.paragraphs[0]
        p_h2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_h2 = p_h2.add_run(header_text)
        set_font(run_h2, FONT_SONG, FONT_SONG, SIZE_5)

        # Footer: "第X页(共X页)"
        footer2 = sec2.footer
        footer2.is_linked_to_previous = False
        p_ft = footer2.paragraphs[0]
        p_ft.alignment = WD_ALIGN_PARAGRAPH.CENTER

        r1 = p_ft.add_run('第')
        set_font(r1, FONT_SONG, FONT_SONG, SIZE_5)
        r2 = p_ft.add_run()
        r2._element.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))
        r3 = p_ft.add_run()
        r3._element.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>'))
        r4 = p_ft.add_run()
        r4._element.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))
        r5 = p_ft.add_run('页(共')
        set_font(r5, FONT_SONG, FONT_SONG, SIZE_5)
        r6 = p_ft.add_run()
        r6._element.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))
        r7 = p_ft.add_run()
        r7._element.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> SECTIONPAGES </w:instrText>'))
        r8 = p_ft.add_run()
        r8._element.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))
        r9 = p_ft.add_run('页)')
        set_font(r9, FONT_SONG, FONT_SONG, SIZE_5)

        # Restart page numbering from 1
        sectPr = sec2._sectPr
        pgNumType = parse_xml(f'<w:pgNumType {nsdecls("w")} w:start="1"/>')
        sectPr.append(pgNumType)

        # Section 3 (Appendices): header only, no footer / no page numbers
        if len(doc.sections) > 3:
            sec3 = doc.sections[3]
            header3 = sec3.header
            header3.is_linked_to_previous = False
            p_h3 = header3.paragraphs[0]
            p_h3.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_h3 = p_h3.add_run(header_text)
            set_font(run_h3, FONT_SONG, FONT_SONG, SIZE_5)
            sec3.footer.is_linked_to_previous = False

    # ── SAVE ──────────────────────────────────────────────────

    def save(self, output_path=None):
        """Save the assembled document."""
        path = output_path or os.path.join(self.cfg.paper_dir, self.cfg.output_name)
        self.doc.save(path)
        print(f'Document saved to: {path}')
        return path


# ═══════════════════════════════════════════════════════════════
# SCAFFOLD: missing figure detection + draw.io template generation
# ═══════════════════════════════════════════════════════════════

DRAWIO_DIAGRAM_KEYWORDS = ['架构图', 'ER图', '流程图', '时序图', '用例图', '类图',
                           '结构图', '框架图', '拓扑图', '部署图', '组件图', '模块图']

SCREENSHOT_KEYWORDS = ['界面', '截图', '首页', '页面', '登录', '注册', '详情',
                       '后台', '移动端', '响应式', '主页', '列表', '表单']


def _is_diagram(caption):
    """Guess if a figure caption refers to a diagram (draw.io) vs screenshot."""
    for kw in DRAWIO_DIAGRAM_KEYWORDS:
        if kw in caption:
            return True
    return False


def _is_screenshot(caption):
    """Guess if a figure caption refers to a screenshot."""
    for kw in SCREENSHOT_KEYWORDS:
        if kw in caption:
            return True
    return False


def generate_drawio_template(output_path, title):
    """Create a minimal .drawio file with a title label, ready for user editing."""
    import html
    title_esc = html.escape(title)
    xml = f'''<?xml version="1.0" encoding="UTF-8"?>
<mxfile host="draw.io" version="21.0.0">
  <diagram name="{title_esc}" id="paper-diagram">
    <mxGraphModel dx="1200" dy="800" grid="1" gridSize="10" guides="1" tooltips="1" connect="1" arrows="1" fold="1" page="1" pageScale="1" pageWidth="827" pageHeight="1169" math="0" shadow="0">
      <root>
        <mxCell id="0" />
        <mxCell id="1" parent="0" />
        <mxCell id="title" value="{title_esc}" style="text;html=1;strokeColor=none;fillColor=none;align=center;verticalAlign=middle;whiteSpace=wrap;rounded=0;fontSize=18;fontStyle=1;" vertex="1" parent="1">
          <mxGeometry x="300" y="30" width="227" height="40" as="geometry" />
        </mxCell>
        <mxCell id="hint" value="（请在此编辑 {title_esc}，完成后导出为同名 .png 放入 draw/ 文件夹）" style="text;html=1;strokeColor=none;fillColor=none;align=center;verticalAlign=middle;whiteSpace=wrap;rounded=0;fontSize=11;fontColor=#999999;" vertex="1" parent="1">
          <mxGeometry x="200" y="70" width="427" height="30" as="geometry" />
        </mxCell>
      </root>
    </mxGraphModel>
  </diagram>
</mxfile>'''
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(xml)
    print(f'  [new] .drawio template → {output_path}')


def scaffold_figures(config: PaperConfig, content_md: str):
    """
    Preflight check: scan content.md for 【图X-X】 markers,
    verify each figure has an image file, generate .drawio templates
    for missing diagrams, and print a checklist for missing screenshots.

    Returns: (num_missing, checklist_lines)
    """
    # Find all figure markers in content.md
    markers = set()
    with open(content_md, 'r', encoding='utf-8') as f:
        for line in f:
            m = _PLACEHOLDER_RE.search(line)
            if m and m.group(1) == '图':
                markers.add(m.group(2))

    if not markers:
        print('\n  [info] No 【图X-X】 markers found in content.md — skipping figure check.\n')
        return 0, []

    draw_dir = config.draw_dir or os.path.join(config.paper_dir, 'draw')
    os.makedirs(draw_dir, exist_ok=True)

    missing = []
    checklist = []
    print(f'\n{"="*60}')
    print(f'  Figure preflight — {len(markers)} marker(s) in content.md')
    print(f'{"="*60}')

    for fig_id in sorted(markers):
        fd = config.figures.get(fig_id)
        if fd is None:
            checklist.append(f'  [WARN] 图{fig_id}: 未在 config.py 的 FIGURES 中定义')
            missing.append(fig_id)
            continue

        img_path = os.path.join(draw_dir, fd.file) if not os.path.isabs(fd.file) else fd.file
        if os.path.exists(img_path):
            print(f'  [OK]图{fig_id} ({fd.caption}): {fd.file} — found')
        else:
            caption = fd.caption
            if _is_diagram(caption):
                # Generate .drawio template
                drawio_name = fd.file.replace('.png', '.drawio').replace('.jpg', '.drawio')
                drawio_path = os.path.join(draw_dir, drawio_name)
                if not os.path.exists(drawio_path):
                    generate_drawio_template(drawio_path, caption)
                checklist.append(f'  📐 图{fig_id} ({caption}): .drawio 模板已生成 → 请用 draw.io 编辑后导出为 {fd.file}')
            elif _is_screenshot(caption):
                checklist.append(f'  📸 图{fig_id} ({caption}): 需要截图，保存为 draw/{fd.file}')
            else:
                checklist.append(f'  🖼 图{fig_id} ({caption}): 缺失图片 draw/{fd.file}，请补充')
            missing.append(fig_id)

    print()
    if checklist:
        print('  ── TODO ──')
        for line in checklist:
            print(line)
    else:
        print('  [OK]All figures present.')
    print()

    return len(missing), checklist


# ═══════════════════════════════════════════════════════════════
# CONVENIENCE: one-shot build
# ═══════════════════════════════════════════════════════════════

def build_paper(config: PaperConfig, content_md: str, output_path: str = None,
                scaffold: bool = True) -> str:
    """
    Build a complete paper from config and content.md. Returns output path.

    If scaffold=True (default), runs a preflight check for missing figures
    and generates .drawio templates where needed.
    """
    if scaffold:
        scaffold_figures(config, content_md)

    builder = PaperBuilder(config)
    builder.add_abstract()
    builder.add_toc()
    builder.parse_and_add_body(content_md)
    builder.add_references()
    builder.add_acknowledgments()
    builder.add_appendices()
    builder.setup_headers_footers()
    return builder.save(output_path)
