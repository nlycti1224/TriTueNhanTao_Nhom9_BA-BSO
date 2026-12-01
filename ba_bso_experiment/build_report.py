"""
Build complete, publication-grade UTT BM.NCKHSV-06 NCKH Word Report (.docx)
combining all tasks: AI-03, AI-06, AI-07, AI-08, AI-10, AI-11, AI-12, AI-13, AI-14, AI-15.

Features:
  - Exact BM.NCKHSV-06 margins (Cover: 2/2/3/2 cm; Body: 3.5/3/3.5/2 cm)
  - Cover page border box + Section breaks (Cover / Roman Front Matter / Arabic Main Body)
  - Automatic Word TOC, List of Figures (SEQ Hình), List of Tables (SEQ Bảng)
  - Native editable Microsoft Word Equations (OMML XML) numbered (2.1)-(2.10), (3.1)-(3.9)
  - Times New Roman 13pt, 1.5 line spacing, 6pt after, Justified
  - 100% real measured numbers from results_raw.csv, summary_table_3_3.csv, wilcoxon_tests.csv
  - Embedded 300-DPI figures (Hình 1.1, 2.1, 2.2, 3.1-3.7)
  - Full References (10 academic sources) & Source Code Appendix
"""

from __future__ import annotations

import shutil
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

BASE_DIR = Path(__file__).resolve().parent
REPO_DIR = BASE_DIR.parent
RESULTS_DIR = BASE_DIR / "results"
FIG_DIR = BASE_DIR / "figures"

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


# ===================== XML / OMML HELPERS =====================

def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=80, bottom=80, left=110, right=110) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="475569", sz="4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def remove_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def add_page_border_to_section(section) -> None:
    sectPr = section._sectPr
    pgBorders = parse_xml(
        f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">'
        '<w:top w:val="double" w:sz="12" w:space="24" w:color="0F2B5B"/>'
        '<w:left w:val="double" w:sz="12" w:space="24" w:color="0F2B5B"/>'
        '<w:bottom w:val="double" w:sz="12" w:space="24" w:color="0F2B5B"/>'
        '<w:right w:val="double" w:sz="12" w:space="24" w:color="0F2B5B"/>'
        "</w:pgBorders>"
    )
    sectPr.append(pgBorders)


def set_section_page_number(section, fmt: str = "decimal", start: Optional[int] = 1) -> None:
    sectPr = section._sectPr
    for old in sectPr.findall(qn("w:pgNumType")):
        sectPr.remove(old)
    pgNum = OxmlElement("w:pgNumType")
    pgNum.set(qn("w:fmt"), fmt)
    if start is not None:
        pgNum.set(qn("w:start"), str(start))
    sectPr.append(pgNum)


def add_field(paragraph, instruction: str, default_text: str = "") -> None:
    run_begin = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run_begin._r.append(fld_begin)

    run_instr = paragraph.add_run()
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    run_instr._r.append(instr)

    run_sep = paragraph.add_run()
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    run_sep._r.append(fld_sep)

    if default_text:
        r_txt = paragraph.add_run(default_text)
        r_txt.font.name = "Times New Roman"
        r_txt.font.size = Pt(12)

    run_end = paragraph.add_run()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run_end._r.append(fld_end)


def add_footer_page_number(section) -> None:
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    add_field(p, "PAGE", "")
    for r in p.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(12)


def enable_update_fields_on_open(doc: Document) -> None:
    settings = doc.settings.element
    update_fields = OxmlElement("w:updateFields")
    update_fields.set(qn("w:val"), "true")
    settings.append(update_fields)


# ===================== OMML EQUATION BUILDER =====================

def _mr(text: str, italic: bool = True) -> str:
    """Create an OMML math run <m:r>."""
    sty = "" if italic else '<m:rPr><m:nor/></m:rPr>'
    safe = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return (
        f'<m:r>{sty}'
        f'<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="26"/></w:rPr>'
        f'<m:t>{safe}</m:t></m:r>'
    )


def _msub(base: str, sub: str) -> str:
    return f"<m:sSub><m:e>{base}</m:e><m:sub>{sub}</m:sub></m:sSub>"


def _msup(base: str, sup: str) -> str:
    return f"<m:sSup><m:e>{base}</m:e><m:sup>{sup}</m:sup></m:sSup>"


def _msubsup(base: str, sub: str, sup: str) -> str:
    return f"<m:sSubSup><m:e>{base}</m:e><m:sub>{sub}</m:sub><m:sup>{sup}</m:sup></m:sSubSup>"


def _mfrac(num: str, den: str) -> str:
    return f"<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>"


def _msqrt(expr: str) -> str:
    return f"<m:rad><m:radPr><m:degHide m:val=\"1\"/></m:radPr><m:deg/><m:e>{expr}</m:e></m:rad>"


def _mnary(chr_sym: str, sub: str, sup: str, body: str) -> str:
    return (
        f'<m:nary><m:naryPr><m:chr m:val="{chr_sym}"/>'
        f'<m:limLoc m:val="undOvr"/></m:naryPr>'
        f"<m:sub>{sub}</m:sub><m:sup>{sup}</m:sup><m:e>{body}</m:e></m:nary>"
    )


def add_equation(doc: Document, omml_inner: str, eq_num: str) -> None:
    """Insert a centered native Word Equation with right-aligned equation number."""
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    remove_table_borders(tbl)
    tbl.columns[0].width = Cm(13.3)
    tbl.columns[1].width = Cm(2.2)

    c0, c1 = tbl.rows[0].cells
    c0.width = Cm(13.3)
    c1.width = Cm(2.2)
    c0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    c1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(3)
    p0.paragraph_format.space_after = Pt(3)
    p0.paragraph_format.line_spacing = 1.15
    omath = parse_xml(
        f'<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">{omml_inner}</m:oMath>'
    )
    p0._p.append(omath)

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_before = Pt(3)
    p1.paragraph_format.space_after = Pt(3)
    r = p1.add_run(f"({eq_num})")
    r.font.name = "Times New Roman"
    r.font.size = Pt(13)


# ===================== TEXT & STYLE HELPERS =====================

def configure_styles(doc: Document) -> None:
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(13)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # Heading 1: Chapter titles (14pt Bold Uppercase Centered)
    h1 = doc.styles["Heading 1"]
    h1.font.name = "Times New Roman"
    h1.font.size = Pt(14)
    h1.font.bold = True
    h1.font.italic = False
    h1.font.color.rgb = RGBColor(0, 0, 0)
    h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h1.paragraph_format.space_before = Pt(12)
    h1.paragraph_format.space_after = Pt(10)
    h1.paragraph_format.line_spacing = 1.3
    h1.paragraph_format.keep_with_next = True

    # Heading 2: 1.1. (13pt Bold Upright — BM.NCKHSV-06)
    h2 = doc.styles["Heading 2"]
    h2.font.name = "Times New Roman"
    h2.font.size = Pt(13)
    h2.font.bold = True
    h2.font.italic = False
    h2.font.color.rgb = RGBColor(0, 0, 0)
    h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h2.paragraph_format.space_before = Pt(10)
    h2.paragraph_format.space_after = Pt(6)
    h2.paragraph_format.line_spacing = 1.3
    h2.paragraph_format.keep_with_next = True

    # Heading 3: 1.1.1. (13pt Bold Italic — BM.NCKHSV-06)
    h3 = doc.styles["Heading 3"]
    h3.font.name = "Times New Roman"
    h3.font.size = Pt(13)
    h3.font.bold = True
    h3.font.italic = True
    h3.font.color.rgb = RGBColor(0, 0, 0)
    h3.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h3.paragraph_format.space_before = Pt(8)
    h3.paragraph_format.space_after = Pt(4)
    h3.paragraph_format.line_spacing = 1.3
    h3.paragraph_format.keep_with_next = True

    # Heading 4: 1.1.1.1. (13pt Italic — BM.NCKHSV-06)
    h4 = doc.styles["Heading 4"]
    h4.font.name = "Times New Roman"
    h4.font.size = Pt(13)
    h4.font.bold = False
    h4.font.italic = True
    h4.font.color.rgb = RGBColor(0, 0, 0)
    h4.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h4.paragraph_format.space_before = Pt(6)
    h4.paragraph_format.space_after = Pt(4)
    h4.paragraph_format.keep_with_next = True


def add_p(doc: Document, text: str, bold_prefix: str = "", indent: bool = True, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.space_before = Pt(0)
    if indent:
        p.paragraph_format.first_line_indent = Cm(1.0)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
        rb.font.name = "Times New Roman"
        rb.font.size = Pt(13)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(13)
    return p


def add_bullet(doc: Document, text: str, bold_prefix: str = ""):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(1.0)
    p.paragraph_format.first_line_indent = Cm(-0.4)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(4)
    r0 = p.add_run("–  ")
    r0.font.name = "Times New Roman"
    r0.font.size = Pt(13)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
        rb.font.name = "Times New Roman"
        rb.font.size = Pt(13)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(13)
    return p


def add_caption(doc: Document, label: str, title: str, seq_name: str, is_table: bool = False):
    """Add a caption with real Word SEQ field so Table of Figures / Tables updates automatically."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.space_before = Pt(6 if is_table else 4)
    p.paragraph_format.space_after = Pt(4 if is_table else 10)
    p.paragraph_format.keep_with_next = is_table

    r1 = p.add_run(f"{label} ")
    r1.bold = True
    r1.italic = True
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(12)

    add_field(p, f'SEQ {seq_name} \\* ARABIC', "")
    for r in p.runs:
        r.bold = True
        r.italic = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(12)

    r2 = p.add_run(f". {title}")
    r2.italic = True
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(12)
    return p


def add_figure(doc: Document, img_path: Path, caption_title: str, width_cm: float = 14.5):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(img_path), width=Cm(width_cm))
    add_caption(doc, "Hình", caption_title, "Hình", is_table=False)


def add_styled_table(
    doc: Document,
    headers: List[str],
    rows: List[List[str]],
    col_widths_cm: List[float],
    caption_title: Optional[str] = None,
    font_size: int = 11,
    aligns: Optional[List] = None,
):
    if caption_title:
        add_caption(doc, "Bảng", caption_title, "Bảng", is_table=True)

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for i, (h, w) in enumerate(zip(headers, col_widths_cm)):
        cell = hdr_row.cells[i]
        cell.width = Cm(w)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, "1E3A5F")
        set_cell_margins(cell, top=90, bottom=90, left=80, right=80)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.15
        r = p.add_run(h)
        r.bold = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(255, 255, 255)

    # Data rows
    for r_idx, row_vals in enumerate(rows):
        row = tbl.rows[r_idx + 1]
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, (val, w) in enumerate(zip(row_vals, col_widths_cm)):
            cell = row.cells[c_idx]
            cell.width = Cm(w)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=65, bottom=65, left=80, right=80)
            p = cell.paragraphs[0]
            p.alignment = aligns[c_idx] if aligns else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            r = p.add_run(val)
            r.font.name = "Times New Roman"
            r.font.size = Pt(font_size)
            if c_idx == 0 and len(headers) <= 3:
                r.bold = True

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_code_box(doc: Document, title: str, code_text: str) -> None:
    p_t = doc.add_paragraph()
    p_t.paragraph_format.space_before = Pt(8)
    p_t.paragraph_format.space_after = Pt(3)
    p_t.paragraph_format.keep_with_next = True
    rt = p_t.add_run(title)
    rt.bold = True
    rt.font.name = "Times New Roman"
    rt.font.size = Pt(12)

    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl, color="CBD5E1", sz="4")
    cell = tbl.rows[0].cells[0]
    cell.width = Cm(15.5)
    set_cell_shading(cell, "F8FAFC")
    set_cell_margins(cell, top=90, bottom=90, left=130, right=110)

    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.08
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(code_text.strip())
    r.font.name = "Consolas"
    r.font.size = Pt(8.8)


def fmt_val(v: float) -> str:
    if v == 0.0:
        return "0,00"
    if abs(v) >= 1e-2 and abs(v) < 1e4:
        return f"{v:.4f}"
    return f"{v:.2e}"


def fmt_p(p: float) -> str:
    if p < 1e-4:
        return f"{p:.2e}"
    return f"{p:.4f}"


# ===================== MAIN BUILDER =====================

def main() -> None:
    summary_df = pd.read_csv(RESULTS_DIR / "summary_table_3_3.csv")
    wil_df = pd.read_csv(RESULTS_DIR / "wilcoxon_tests.csv")
    env_text = (RESULTS_DIR / "env_info.txt").read_text(encoding="utf-8")

    # Quick lookup maps
    stats_map: Dict[Tuple[str, str], pd.Series] = {}
    for _, r in summary_df.iterrows():
        stats_map[(str(r["Hàm kiểm thử"]), str(r["Thuật toán"]))] = r
    wil_map: Dict[str, pd.Series] = {str(r["Hàm kiểm thử"]): r for _, r in wil_df.iterrows()}

    bso_wins = sum(1 for fn in wil_map if wil_map[fn]["Mean BSO"] < wil_map[fn]["Mean BA"])
    ba_wins = len(wil_map) - bso_wins
    ba_avg_rt = float(summary_df[summary_df["Thuật toán"] == "BA"]["Mean Runtime (s)"].mean())
    bso_avg_rt = float(summary_df[summary_df["Thuật toán"] == "BSO"]["Mean Runtime (s)"].mean())
    rt_ratio = bso_avg_rt / max(ba_avg_rt, 1e-6)

    # Extract CPU/RAM/Python lines from env_info.txt
    env_dict = {}
    for line in env_text.splitlines():
        if ":" in line:
            k, v = line.split(":", 1)
            env_dict[k.strip()] = v.strip()

    doc = Document()
    configure_styles(doc)
    enable_update_fields_on_open(doc)

    # ==================== SECTION 0: BÌA (BM.NCKHSV-06) ====================
    s0 = doc.sections[0]
    s0.page_width = Cm(21.0)
    s0.page_height = Cm(29.7)
    s0.top_margin = Cm(2.0)
    s0.bottom_margin = Cm(2.0)
    s0.left_margin = Cm(3.0)
    s0.right_margin = Cm(2.0)
    add_page_border_to_section(s0)

    def cover_line(text, size=14, bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=6):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_before = Pt(before)
        p.paragraph_format.space_after = Pt(after)
        p.paragraph_format.line_spacing = 1.25
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(size)
        r.bold = bold
        r.italic = italic
        return p

    cover_line("BM.NCKHSV-06", size=11, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT, before=0, after=12)
    cover_line("TRƯỜNG ĐẠI HỌC CÔNG NGHỆ GIAO THÔNG VẬN TẢI", size=14, bold=True, after=3)
    cover_line("KHOA CÔNG NGHỆ THÔNG TIN", size=14, bold=True, after=4)
    cover_line("————————————", size=12, after=32)

    cover_line("BÁO CÁO KẾT QUẢ THỰC HIỆN", size=16, bold=True, after=4)
    cover_line("ĐỀ TÀI NGHIÊN CỨU KHOA HỌC CẤP TRƯỜNG", size=16, bold=True, after=6)
    cover_line("NĂM HỌC 2026 – 2027", size=14, bold=True, after=28)

    cover_line("Tên đề tài:", size=14, bold=True, after=8)
    cover_line(
        "NGHIÊN CỨU VÀ SO SÁNH HAI THUẬT TOÁN BAT ALGORITHM (BA)\nVÀ BRAIN STORM OPTIMIZATION (BSO) TRONG BÀI TOÁN TỐI ƯU HÓA",
        size=15, bold=True, after=26
    )
    cover_line("Mã số: …………………………", size=13, italic=True, after=28)

    # Info block table (borderless, cleanly aligned)
    meta_tbl = doc.add_table(rows=7, cols=2)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(meta_tbl)
    meta_rows = [
        ("Giảng viên hướng dẫn:", "TS. Đỗ Bảo Sơn"),
        ("Sinh viên tham gia:", "1. Phạm Thái Hưng  – MSV: 75DCTT21373 (Lớp 75DCTT26)"),
        ("", "2. Nguyễn Mạnh Linh – MSV: 75DCTT21412 (Lớp 75DCTT26)"),
        ("", "3. Phạm Quang Khánh – MSV: 75DCTT21389 (Lớp 75DCTT26)"),
        ("", "4. Phạm Diệu Linh   – MSV: 75DCTT21414 (Lớp 75DCTT26)"),
        ("", "5. Hoàng Văn Anh    – MSV: 75DCTT21213 (Lớp 75DCTT26)"),
        ("Nhóm thực hiện:", "Nhóm 9 – Lớp 75DCTT26"),
    ]
    for ri, (k, v) in enumerate(meta_rows):
        c0, c1 = meta_tbl.rows[ri].cells
        c0.width = Cm(5.0)
        c1.width = Cm(10.5)
        for cell, txt, is_b in [(c0, k, True), (c1, v, ri == 0)]:
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.25
            r = p.add_run(txt)
            r.font.name = "Times New Roman"
            r.font.size = Pt(13)
            r.bold = is_b

    cover_line("HÀ NỘI – 2026", size=14, bold=True, before=72, after=0)

    # ==================== SECTION 1: FRONT MATTER (ROMAN i, ii, iii) ====================
    s1 = doc.add_section(WD_SECTION.NEW_PAGE)
    s1.page_width = Cm(21.0)
    s1.page_height = Cm(29.7)
    s1.top_margin = Cm(3.5)
    s1.bottom_margin = Cm(3.0)
    s1.left_margin = Cm(3.5)
    s1.right_margin = Cm(2.0)
    # Remove page border inherited from s0
    for pb in s1._sectPr.findall(qn("w:pgBorders")):
        s1._sectPr.remove(pb)
    set_section_page_number(s1, fmt="lowerRoman", start=1)
    add_footer_page_number(s1)

    # MỤC LỤC (Auto TOC)
    p_toc_title = doc.add_paragraph()
    p_toc_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_toc_title.paragraph_format.space_after = Pt(10)
    rt = p_toc_title.add_run("MỤC LỤC")
    rt.bold = True
    rt.font.name = "Times New Roman"
    rt.font.size = Pt(14)

    p_toc = doc.add_paragraph()
    p_toc.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_field(p_toc, 'TOC \\o "1-3" \\h \\z \\u', "[Cập nhật mục lục tự động bằng Word: nhấn chuột phải → Update Field]")

    doc.add_page_break()

    # DANH MỤC CÁC KÍ HIỆU, CÁC CHỮ VIẾT TẮT
    p_sym = doc.add_paragraph()
    p_sym.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sym.paragraph_format.space_after = Pt(10)
    rs = p_sym.add_run("DANH MỤC CÁC KÍ HIỆU, CÁC CHỮ VIẾT TẮT")
    rs.bold = True
    rs.font.name = "Times New Roman"
    rs.font.size = Pt(14)

    symbols = [
        ["BA", "Bat Algorithm – Thuật toán Dơi tối ưu hóa theo bầy đàn (Yang, 2010)"],
        ["BSO", "Brain Storm Optimization – Thuật toán Tối ưu hóa Động não (Shi, 2011)"],
        ["NCKH", "Nghiên cứu khoa học"],
        ["D", "Số chiều của không gian tìm kiếm (trong thực nghiệm D = 30)"],
        ["N", "Kích thước quần thể (số lượng cá thể/ý tưởng, N = 30)"],
        ["T", "Số vòng lặp tối đa tương ứng với ngân sách đánh giá"],
        ["R", "Số lần chạy độc lập trên mỗi cặp thuật toán – hàm (R = 30)"],
        ["MaxEvals", "Ngân sách tối đa số lần đánh giá hàm mục tiêu (150.000 evaluations)"],
        ["Ω, [L_j, U_j]", "Miền tìm kiếm khả thi và cận dưới, cận trên của biến thứ j"],
        ["x*, f*", "Nghiệm tối ưu toàn cục và giá trị hàm mục tiêu tối ưu toàn cục"],
        ["f_i, f_min, f_max", "Tần số sóng siêu âm của cá thể dơi i và khoảng tần số [0, 2]"],
        ["v_i^t, x_i^t", "Vectơ vận tốc và vị trí của cá thể thứ i tại vòng lặp t"],
        ["A_i, Ā_t, A_0", "Độ lớn âm thanh của cá thể i, trung bình quần thể và giá trị khởi tạo"],
        ["r_i, r_0", "Tốc độ phát xung của cá thể i và ngưỡng phát xung tối đa"],
        ["α, γ", "Hệ số suy giảm âm thanh (α = 0,9) và hệ số tăng phát xung (γ = 0,9) trong BA"],
        ["K", "Số cụm phân nhóm K-means trong BSO (K = 5)"],
        ["p_one, p_rep", "Xác suất chọn 1 cụm (0,8) và xác suất thay ngẫu nhiên tâm cụm (0,2) trong BSO"],
        ["σ_t, k", "Biên độ nhiễu chuẩn theo hàm logistic tại vòng t và hệ số độ dốc (k = 250)"],
        ["Mean (ȳ), Std (s)", "Giá trị trung bình và độ lệch chuẩn mẫu qua R = 30 lần chạy"],
        ["Median, IQR", "Trung vị và khoảng tứ phân vị (Q75 − Q25) đánh giá độ phân tán"],
        ["SR(ε)", "Success Rate – Tỷ lệ % số lần chạy đạt sai số ≤ ε (chọn trước ε = 10⁻²)"],
        ["p-value", "Giá trị xác suất kiểm định cặp Wilcoxon Signed-Rank (mức ý nghĩa α = 0,05)"],
    ]
    add_styled_table(doc, ["Kí hiệu / Viết tắt", "Diễn giải"], symbols, [3.8, 11.7], font_size=11)

    doc.add_page_break()

    # DANH MỤC HÌNH VẼ & BẢNG BIỂU (Auto Word Fields)
    p_fig_list = doc.add_paragraph()
    p_fig_list.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig_list.paragraph_format.space_after = Pt(8)
    rf = p_fig_list.add_run("DANH MỤC CÁC HÌNH VẼ, ĐỒ THỊ")
    rf.bold = True
    rf.font.name = "Times New Roman"
    rf.font.size = Pt(14)

    p_tof = doc.add_paragraph()
    p_tof.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_field(p_tof, 'TOC \\h \\z \\c "Hình"', "[Danh mục hình vẽ tự động — cập nhật bằng Update Field]")

    p_tbl_list = doc.add_paragraph()
    p_tbl_list.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tbl_list.paragraph_format.space_before = Pt(18)
    p_tbl_list.paragraph_format.space_after = Pt(8)
    rtb = p_tbl_list.add_run("DANH MỤC CÁC BẢNG BIỂU")
    rtb.bold = True
    rtb.font.name = "Times New Roman"
    rtb.font.size = Pt(14)

    p_tot = doc.add_paragraph()
    p_tot.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_field(p_tot, 'TOC \\h \\z \\c "Bảng"', "[Danh mục bảng biểu tự động — cập nhật bằng Update Field]")

    # ==================== SECTION 2: MAIN BODY (ARABIC 1, 2, 3...) ====================
    s2 = doc.add_section(WD_SECTION.NEW_PAGE)
    s2.page_width = Cm(21.0)
    s2.page_height = Cm(29.7)
    s2.top_margin = Cm(3.5)
    s2.bottom_margin = Cm(3.0)
    s2.left_margin = Cm(3.5)
    s2.right_margin = Cm(2.0)
    set_section_page_number(s2, fmt="decimal", start=1)
    add_footer_page_number(s2)

    # ==================== MỞ ĐẦU ====================
    doc.add_heading("MỞ ĐẦU", level=1)

    add_p(doc, "Nghiên cứu và so sánh hai thuật toán Bat algorithm (BA) và Brain storm optimization (BSO) trong bài toán tối ưu hóa.", bold_prefix="1. Tên đề tài: ", indent=False)

    add_p(
        doc,
        "Trong kỹ thuật, kinh tế và trí tuệ nhân tạo, nhiều bài toán tối ưu hóa thực tế sở hữu không gian tìm kiếm nhiều chiều, hàm mục tiêu phi tuyến, không khả vi hoặc tồn tại dày đặc các cực trị địa phương. Những đặc trưng này khiến các phương pháp tối ưu cổ điển dựa trên đạo hàm dễ rơi vào bẫy cực trị cục bộ hoặc không thể triển khai trực tiếp. Trước thách thức đó, các thuật toán metaheuristic theo quần thể trở thành hướng tiếp cận hiệu quả nhờ cơ chế tìm kiếm linh hoạt, không phụ thuộc biểu thức giải tích của đạo hàm và có khả năng thích nghi với nhiều lớp bài toán khác nhau.",
        bold_prefix="2. Sự cần thiết của việc nghiên cứu: ",
    )
    add_p(
        doc,
        "Bat Algorithm (BA) [1] và Brain Storm Optimization (BSO) [2] là hai đại diện tiêu biểu nhưng đại diện cho hai triết lý thiết kế tương phản: BA khai thác động lực học vận tốc – tần số định hướng theo nghiệm tốt nhất, còn BSO tổ chức quần thể thành nhiều cụm ý tưởng bằng phân cụm K-means để duy trì đồng thời nhiều hướng thăm dò. Việc nghiên cứu bài bản, cài đặt thống nhất và so sánh định lượng hai thuật toán trên cùng bộ hàm kiểm thử chuẩn mang ý nghĩa thiết thực cả về học thuật lẫn ứng dụng, giúp làm rõ điểm mạnh, giới hạn và bối cảnh lựa chọn phù hợp cho từng thuật toán.",
    )

    add_p(
        doc,
        "Đề tài hướng tới bốn mục tiêu cụ thể: (i) hệ thống hóa cơ sở lý thuyết, mô hình toán học, quy trình vận hành và ảnh hưởng tham số của BA và BSO; (ii) xây dựng chương trình cài đặt hai thuật toán bằng Python với cơ chế đếm chính xác ngân sách 150.000 lần đánh giá hàm mục tiêu và chính sách sửa biên thống nhất; (iii) thực nghiệm lặp 30 lần độc lập trên 5 hàm kiểm thử chuẩn ở số chiều D = 30 (tổng cộng 300 lượt chạy); và (iv) phân tích định lượng kết hợp kiểm định thống kê phi tham số Wilcoxon nhằm rút ra kết luận khách quan về chất lượng nghiệm, tốc độ hội tụ, độ ổn định và chi phí tính toán.",
        bold_prefix="3. Mục tiêu nghiên cứu: ",
    )

    add_p(doc, "Để đạt được các mục tiêu trên, báo cáo triển khai năm nhóm nội dung chính:", bold_prefix="4. Nội dung nghiên cứu của đề tài: ", indent=False)
    add_bullet(doc, "Tổng quan mô hình toán học, phân loại bài toán tối ưu hóa và vai trò của các phương pháp metaheuristic.")
    add_bullet(doc, "Phân tích mô hình toán học, lưu đồ, mã giả, tham số và đối chiếu lý thuyết giữa BA và BSO.")
    add_bullet(doc, "Thiết kế kịch bản thực nghiệm công bằng trên 5 hàm chuẩn (Sphere, Rosenbrock, Rastrigin, Ackley, Griewank) tại D = 30.")
    add_bullet(doc, "Cài đặt mã nguồn Python, chạy đủ 300 lượt thí nghiệm, tổng hợp bảng số liệu, kiểm định Wilcoxon và vẽ hệ thống biểu đồ hội tụ, Boxplot và thời gian chạy.")
    add_bullet(doc, "Đánh giá ưu điểm, hạn chế, đề xuất phạm vi ứng dụng và hướng phát triển tiếp theo.")

    add_p(
        doc,
        "Đề tài kết hợp phương pháp nghiên cứu lý thuyết (tổng hợp và chuẩn hóa công thức từ các công trình gốc của Yang [1] và Shi [2]), phương pháp mô hình hóa thuật toán (lưu đồ khối và mã giả) và phương pháp thực nghiệm định lượng có kiểm soát. Mọi lần chạy đều sử dụng danh sách 30 hạt giống ngẫu nhiên cố định (seed = 1..30) để đảm bảo khả năng tái lập 100%, đồng thời đánh giá đa chiều qua các chỉ số Best, Mean ± Std, Median, IQR, tỷ lệ thành công SR(ε), đường cong hội tụ, thời gian thực thi và kiểm định cặp Wilcoxon Signed-Rank (α = 0,05) [6].",
        bold_prefix="5. Phương pháp nghiên cứu: ",
    )

    add_p(
        doc,
        f"Nhóm nghiên cứu đã hoàn thiện hệ thống lý thuyết kèm lưu đồ chuẩn cho BA và BSO, xây dựng trọn bộ mã nguồn Python kiểm chứng công bằng ngân sách 150.000 evaluations, thực thi thành công 300 lượt chạy thực nghiệm trên 5 hàm chuẩn và xử lý thống kê đầy đủ. Kết quả thực tế cho thấy BSO đạt giá trị trung bình vượt trội trên {bso_wins}/5 hàm (đặc biệt nổi bật ở các hàm đa cực trị như Rastrigin, Ackley và hàm cầu Sphere), trong khi BA có lợi thế rõ rệt về tốc độ tính toán khi chạy nhanh hơn BSO trung bình khoảng {rt_ratio:.1f} lần ({ba_avg_rt:.2f} giây so với {bso_avg_rt:.2f} giây mỗi lượt).",
        bold_prefix="6. Kết quả đạt được: ",
    )

    add_p(doc, "Ngoài phần Mở đầu, Kết luận và kiến nghị, Tài liệu tham khảo và Phụ lục mã nguồn, nội dung chính của báo cáo được tổ chức thành ba chương:", bold_prefix="7. Bố cục đề tài: ", indent=False)
    add_bullet(doc, "Tổng quan về bài toán tối ưu hóa và các thuật toán metaheuristic.", bold_prefix="Chương 1. ")
    add_bullet(doc, "Cơ sở lý thuyết và mô hình toán học của thuật toán BA và BSO.", bold_prefix="Chương 2. ")
    add_bullet(doc, "Thực nghiệm, phân tích kết quả và so sánh hiệu quả giữa BA và BSO.", bold_prefix="Chương 3. ")

    # ==================== CHƯƠNG 1 ====================
    doc.add_page_break()
    doc.add_heading("CHƯƠNG 1. TỔNG QUAN VỀ BÀI TOÁN TỐI ƯU HÓA VÀ CÁC THUẬT TOÁN METAHEURISTIC", level=1)

    add_p(
        doc,
        "Chương này hệ thống hóa các khái niệm cơ bản về bài toán tối ưu hóa, tiêu chí phân loại, những rào cản của phương pháp giải truyền thống và vai trò của lớp thuật toán metaheuristic. Qua đó, chương xác định vị trí học thuật của Bat Algorithm (BA) và Brain Storm Optimization (BSO) cũng như thiết lập bộ nguyên tắc cần tuân thủ để phép so sánh ở các chương sau đảm bảo tính khách quan.",
    )

    doc.add_heading("1.1. Khái niệm và phân loại bài toán tối ưu hóa", level=2)
    add_p(
        doc,
        "Tối ưu hóa là bài toán tìm kiếm giá trị của tập biến quyết định nhằm làm cực tiểu hoặc cực đại một hàm mục tiêu cho trước trong khi vẫn thỏa mãn toàn bộ các điều kiện ràng buộc [9]. Trong thực tiễn, tối ưu hóa xuất hiện xuyên suốt từ thiết kế kết cấu kỹ thuật, lập lịch vận tải, phân bổ tài nguyên mạng cho đến huấn luyện và tinh chỉnh siêu tham số các mô hình học máy.",
    )
    add_p(
        doc,
        "Một phương án thỏa mãn mọi ràng buộc được gọi là nghiệm khả thi. Trong tập nghiệm khả thi, nghiệm cho giá trị hàm mục tiêu tốt nhất trên toàn bộ miền tìm kiếm gọi là nghiệm tối ưu toàn cục (global optimum), còn nghiệm chỉ tốt nhất trong một lân cận cục bộ gọi là nghiệm tối ưu địa phương (local optimum). Hình 1.1 minh họa rõ sự khác biệt giữa hai khái niệm này và lý do một thuật toán cần năng lực thăm dò đủ mạnh để thoát khỏi vùng trũng cục bộ.",
    )

    add_figure(doc, FIG_DIR / "Hinh_1_1_CucTri.png", "Minh họa sự khác biệt giữa cực tiểu địa phương và cực tiểu toàn cục trong tối ưu hóa đa cực trị", width_cm=13.8)

    doc.add_heading("1.1.1. Mô hình toán học và các thành phần của bài toán tối ưu hóa", level=3)
    add_p(
        doc,
        "Ở dạng tổng quát, một bài toán tối ưu hóa đơn mục tiêu được phát biểu như sau: tìm vectơ biến quyết định x = (x₁, x₂, …, x_D) thuộc miền tìm kiếm Ω nhằm cực tiểu hóa hàm mục tiêu f(x) dưới hệ ràng buộc bất đẳng thức và đẳng thức [9]:",
    )
    # Eq (1.1)
    eq_1_1 = (
        _mr("min ", False) + _mr("f(x),   x ∈ Ω ⊂ ") + _msup(_mr("ℝ", False), _mr("D"))
        + _mr(";   ") + _msub(_mr("g"), _mr("j")) + _mr("(x) ≤ 0,   ")
        + _msub(_mr("h"), _mr("l")) + _mr("(x) = 0")
    )
    add_equation(doc, eq_1_1, "1.1")

    add_p(
        doc,
        "Trong trường hợp cần cực đại hóa hàm g(x), ta luôn quy đổi tương đương về bài toán cực tiểu hóa thông qua phép đổi dấu f(x) = −g(x). Trong phạm vi nghiên cứu này, đề tài tập trung vào lớp bài toán tối ưu liên tục, đơn mục tiêu với ràng buộc biên dạng hộp L_j ≤ x_j ≤ U_j (j = 1,…,D). Cách giới hạn này cho phép đánh giá trực diện cơ chế thăm dò và khai thác của BA và BSO trên các hàm kiểm thử chuẩn mà không bị nhiễu bởi cơ chế phạt ràng buộc phụ trợ.",
    )

    doc.add_heading("1.1.2. Phân loại bài toán tối ưu hóa", level=3)
    add_p(
        doc,
        "Các bài toán tối ưu hóa thường được phân loại theo bốn trục đặc tính chính: (i) theo bản chất biến quyết định gồm tối ưu liên tục, tối ưu rời rạc/tổ hợp và tối ưu hỗn hợp; (ii) theo điều kiện ràng buộc gồm bài toán không ràng buộc, ràng buộc biên hộp và ràng buộc phi tuyến tổng quát; (iii) theo số lượng mục tiêu gồm đơn mục tiêu và đa mục tiêu (tìm tập biên Pareto); và (iv) theo cấu trúc giải tích của hàm mục tiêu gồm lồi/phi lồi, đơn đỉnh/đa đỉnh, khả vi/hộp đen (black-box).",
    )

    doc.add_heading("1.1.3. Đặc điểm và thách thức của bài toán tối ưu hóa hiện đại", level=3)
    add_p(
        doc,
        "Độ khó của bài toán tối ưu gia tăng nhanh chóng theo hiện tượng “lời nguyền số chiều” (curse of dimensionality): khi số chiều D tăng lên hàng chục hoặc hàng trăm, thể tích miền tìm kiếm phình to theo hàm mũ khiến chiến lược vét cạn hoàn toàn bất khả thi. Đồng thời, các hàm mục tiêu đa cực trị chứa hàng triệu cực tiểu cục bộ dễ khiến những phương pháp dựa trên gradient hội tụ sớm vào nghiệm kém chất lượng. Việc dung hòa hai mục tiêu đối nghịch — mở rộng tìm kiếm sang vùng mới và tinh chỉnh độ chính xác quanh nghiệm tiềm năng — trở thành bài toán trung tâm của các thuật toán tối ưu hiện đại.",
    )

    doc.add_heading("1.2. Tổng quan về các thuật toán tối ưu metaheuristic", level=2)
    doc.add_heading("1.2.1. Khái niệm và đặc trưng của metaheuristic", level=3)
    add_p(
        doc,
        "Metaheuristic là lớp khuôn khổ tìm kiếm bậc cao hướng dẫn quá trình khám phá không gian nghiệm bằng các quy tắc lặp có yếu tố ngẫu nhiên, không đòi hỏi hàm mục tiêu phải khả vi hay có dạng giải tích tường minh [9]. Hai cơ chế cốt lõi quyết định hiệu năng của mọi thuật toán metaheuristic là thăm dò (exploration — khảo sát rộng toàn miền nhằm tránh mắc kẹt cục bộ) và khai thác (exploitation — tập trung tinh chỉnh trong vùng lân cận nghiệm tốt để tăng độ chính xác). Do mang bản chất ngẫu nhiên, đánh giá một thuật toán metaheuristic bắt buộc phải dựa trên thống kê nhiều lần chạy độc lập thay vì một lần chạy đơn lẻ.",
    )

    doc.add_heading("1.2.2. Một số nhóm thuật toán metaheuristic tiêu biểu", level=3)
    add_p(
        doc,
        "Dựa trên nguồn cảm hứng thiết kế và cách tổ chức tìm kiếm, các thuật toán metaheuristic thường được phân thành bốn nhóm chính như tổng hợp tại Bảng 1.1 [9], [10].",
    )

    add_styled_table(
        doc,
        ["Nhóm thuật toán", "Nguồn cảm hứng & cơ chế chính", "Đại diện tiêu biểu"],
        [
            ["Thuật toán tiến hóa (Evolutionary)", "Chọn lọc tự nhiên, lai ghép và đột biến quần thể qua các thế hệ", "GA (Genetic Algorithm), DE (Differential Evolution)"],
            ["Trí tuệ bầy đàn (Swarm Intelligence)", "Tương tác tập thể, chia sẻ thông tin vị trí giữa các tác tử trong quần thể", "PSO [3], ACO, BA [1], BSO [2]"],
            ["Dựa trên vật lý – hóa học", "Mô phỏng quá trình vật lý như luyện kim, hấp dẫn hoặc khuếch tán", "SA (Simulated Annealing), GSA"],
            ["Tìm kiếm lân cận đơn nghiệm", "Cải thiện tuần tự một nghiệm hiện tại kết hợp bộ nhớ cấm/nhiễu động", "Tabu Search, VNS, ILS"],
        ],
        [4.2, 6.8, 4.5],
        caption_title="Phân loại các nhóm thuật toán tối ưu metaheuristic tiêu biểu",
        font_size=11,
    )

    doc.add_heading("1.2.3. Khái quát về Bat Algorithm và Brain Storm Optimization", level=3)
    add_p(
        doc,
        "Bat Algorithm (BA), do Xin-She Yang đề xuất năm 2010 [1], thuộc nhóm trí tuệ bầy đàn, mô phỏng cơ chế định vị con mồi bằng sóng siêu âm (echolocation) của loài dơi. Mỗi con dơi điều chỉnh tần số phát sóng, vận tốc bay và bước nhảy cục bộ kết hợp độ lớn âm thanh cùng tốc độ phát xung để chuyển dần từ tìm kiếm diện rộng sang hội tụ quanh nghiệm tốt nhất.",
    )
    add_p(
        doc,
        "Brain Storm Optimization (BSO), do Yuhui Shi giới thiệu năm 2011 [2], lấy cảm hứng từ quy trình động não tập thể của con người. Thay vì kéo cả quần thể về một điểm duy nhất, BSO phân nhóm các nghiệm thành K cụm (thường dùng K-means), chọn lọc đại diện từng cụm rồi sinh ý tưởng mới từ một cụm hoặc phối hợp hai cụm kết hợp nhiễu chuẩn có biên độ giảm dần. Nhờ vậy, BSO có khả năng bảo toàn đa dạng quần thể rất tốt trên các bài toán nhiều cực trị.",
    )

    doc.add_heading("1.2.4. Nguyên tắc và tiêu chí so sánh thuật toán", level=3)
    add_p(
        doc,
        "Để kết quả đối chiếu giữa BA và BSO có giá trị khoa học, hai thuật toán cần được đặt trong môi trường hoàn toàn tương đương: cùng tập hàm kiểm thử, cùng số chiều D, cùng miền biến, cùng quy tắc sửa biên và đặc biệt là cùng ngân sách đánh giá hàm mục tiêu (MaxEvals). Việc chỉ dừng theo số vòng lặp có thể gây thiên lệch nếu số lần gọi hàm mục tiêu trong mỗi vòng lặp của hai thuật toán khác nhau. Bên cạnh đó, bộ chỉ số đánh giá phải bao quát cả chất lượng nghiệm (Best, Mean, Median), độ ổn định (Std, IQR, SR), tốc độ hội tụ (đường cong thang Log), chi phí thời gian (Runtime) và kiểm định ý nghĩa thống kê (Wilcoxon Signed-Rank) [6].",
    )

    doc.add_heading("1.3. Tiểu kết Chương 1", level=2)
    add_p(
        doc,
        "Chương 1 đã làm rõ mô hình toán học, phân loại và thách thức của bài toán tối ưu hóa nhiều chiều, đồng thời định vị BA và BSO trong hệ sinh thái các thuật toán metaheuristic. Những nguyên tắc đảm bảo công bằng thực nghiệm và hệ tiêu chí đánh giá đa chiều xác lập ở chương này là nền tảng trực tiếp cho mô hình toán học ở Chương 2 và kịch bản thực nghiệm tại Chương 3.",
    )

    # ==================== CHƯƠNG 2 ====================
    doc.add_page_break()
    doc.add_heading("CHƯƠNG 2. CƠ SỞ LÝ THUYẾT VÀ MÔ HÌNH TOÁN HỌC CỦA BA VÀ BSO", level=1)

    add_p(
        doc,
        "Chương 2 trình bày chi tiết mô hình toán học, các phương trình cập nhật trạng thái, lưu đồ xử lý, mã giả và phân tích vai trò tham số của hai thuật toán Bat Algorithm (BA) và Brain Storm Optimization (BSO), từ đó lập bảng đối chiếu đặc điểm lý thuyết giữa hai phương pháp.",
    )

    doc.add_heading("2.1. Mô hình bài toán và ký hiệu sử dụng", level=2)
    add_p(
        doc,
        "Xét bài toán cực tiểu hóa hàm mục tiêu liên tục f(x) trên miền hộp D chiều Ω = ∏[L_j, U_j]. Quần thể gồm N nghiệm ứng viên x_i = (x_{i,1}, …, x_{i,D}) với i = 1,…,N; tại vòng lặp t, nghiệm tốt nhất toàn cục đã tìm được ký hiệu là x* với giá trị f(x*). Mô hình chuẩn được biểu diễn tại phương trình (2.1):",
    )
    eq_2_1 = (
        _mr("minimize  ", False) + _mr("f(x),   ") + _msub(_mr("L"), _mr("j"))
        + _mr(" ≤ ") + _msub(_mr("x"), _mr("j")) + _mr(" ≤ ") + _msub(_mr("U"), _mr("j"))
        + _mr("   (j = 1, …, D)")
    )
    add_equation(doc, eq_2_1, "2.1")

    doc.add_heading("2.2. Thuật toán Bat Algorithm (BA)", level=2)
    doc.add_heading("2.2.1. Ý tưởng và biểu diễn nghiệm", level=3)
    add_p(
        doc,
        "BA được xây dựng dựa trên ba giả định lý tưởng hóa từ hành vi định vị bằng tiếng vang của dơi [1]: (i) tất cả cá thể dơi đều sử dụng sóng siêu âm để cảm nhận khoảng cách tới nghiệm mục tiêu; (ii) mỗi con dơi i bay ngẫu nhiên với vận tốc v_i tại vị trí x_i, tần số f_i biến thiên trong [f_min, f_max] và độ lớn âm thanh A_i; và (iii) khi tiến gần con mồi, độ lớn âm thanh A_i giảm dần còn tốc độ phát xung r_i tăng dần.",
    )

    doc.add_heading("2.2.2. Cập nhật tần số, vận tốc và vị trí", level=3)
    add_p(
        doc,
        "Tại mỗi vòng lặp t, tần số, vận tốc và vị trí ứng viên của cá thể dơi thứ i được cập nhật lần lượt theo hệ phương trình (2.2)–(2.4), trong đó β ~ U(0, 1) là số ngẫu nhiên phân bố đều và x* là nghiệm tốt nhất toàn cục hiện tại [1]:",
    )
    add_equation(doc, _msub(_mr("f"), _mr("i")) + _mr(" = ") + _msub(_mr("f"), _mr("min", False)) + _mr(" + (") + _msub(_mr("f"), _mr("max", False)) + _mr(" − ") + _msub(_mr("f"), _mr("min", False)) + _mr(")·β,   β ∼ U(0, 1)"), "2.2")
    add_equation(doc, _msubsup(_mr("v"), _mr("i"), _mr("t+1")) + _mr(" = ") + _msubsup(_mr("v"), _mr("i"), _mr("t")) + _mr(" + (") + _msubsup(_mr("x"), _mr("i"), _mr("t")) + _mr(" − ") + _msup(_mr("x"), _mr("*")) + _mr(")·") + _msub(_mr("f"), _mr("i")), "2.3")
    add_equation(doc, _msubsup(_mr("x"), _mr("i"), _mr("t+1")) + _mr(" = ") + _msubsup(_mr("x"), _mr("i"), _mr("t")) + _mr(" + ") + _msubsup(_mr("v"), _mr("i"), _mr("t+1")), "2.4")

    doc.add_heading("2.2.3. Tìm kiếm cục bộ và quy tắc chấp nhận nghiệm", level=3)
    add_p(
        doc,
        "Nhằm tăng khả năng khai thác quanh nghiệm tốt nhất, nếu một số ngẫu nhiên vượt quá tốc độ phát xung hiện tại (rand > r_i), thuật toán sinh nghiệm cục bộ quanh x* theo phương trình (2.5), trong đó ε ~ U(−1, 1)^D và Ā_t là mức âm thanh trung bình của toàn quần thể tại vòng lặp t:",
    )
    add_equation(doc, _mr("x′ = ") + _msup(_mr("x"), _mr("*")) + _mr(" + ε·") + _msub(_mr("Ā"), _mr("t")) + _mr(",   ε ∼ U(−1, 1)"), "2.5")

    add_p(
        doc,
        "Sau khi chiếu nghiệm về miền hợp lệ và đánh giá hàm mục tiêu f(x′), nếu nghiệm mới cải thiện cá thể hiện tại (f(x′) ≤ f(x_i)) và thỏa điều kiện chấp nhận ngẫu nhiên (rand < A_i), thuật toán cập nhật x_i ← x′, đồng thời giảm âm thanh và tăng tốc độ phát xung theo phương trình (2.6):",
    )
    add_equation(doc, _msubsup(_mr("A"), _mr("i"), _mr("t+1")) + _mr(" = α·") + _msubsup(_mr("A"), _mr("i"), _mr("t")) + _mr(",   ") + _msubsup(_mr("r"), _mr("i"), _mr("t+1")) + _mr(" = ") + _msubsup(_mr("r"), _mr("i"), _mr("0")) + _mr("·[1 − exp(−γt)]"), "2.6")

    doc.add_heading("2.2.4. Lưu đồ và mã giả thuật toán BA", level=3)
    add_p(
        doc,
        "Hình 2.1 trình bày lưu đồ khối đầy đủ của thuật toán BA với bộ đếm kiểm soát chính xác 150.000 lần đánh giá hàm mục tiêu, theo sau là mã giả chi tiết dùng làm cơ sở cài đặt trong tập tin ba.py.",
    )
    add_figure(doc, FIG_DIR / "Hinh_2_1_Flowchart_BA.png", "Lưu đồ thuật toán Bat Algorithm (BA) với ngân sách 150.000 evaluations", width_cm=13.2)

    add_code_box(
        doc,
        "Mã giả 2.1. Quy trình thực hiện thuật toán Bat Algorithm (BA)",
        """Đầu vào: Hàm f(x), cận [L, U]^D, N = 30, MaxEvals = 150.000, f_min=0, f_max=2, A0=0.25, r0=0.5, α=0.9, γ=0.9
1. Khởi tạo N vị trí x_i ~ U(L, U)^D, vận tốc v_i = 0, A_i = A0, r_i = 0; đánh giá f(x_i), evals = N, lưu x*
2. t ← 0
3. Lặp khi evals < MaxEvals:
     t ← t + 1; tính âm thanh trung bình Ā_t = mean(A)
     Với mỗi i = 1..N (khi evals < MaxEvals):
         β ~ U(0, 1);  f_i = f_min + (f_max - f_min)·β
         v_i ← v_i + (x_i - x*)·f_i;   x_new ← x_i + v_i
         Nếu rand() > r_i:  x_new ← x* + U(-1, 1)^D · Ā_t
         x_new ← clip_bounds(x_new, L, U)
         f_new ← f(x_new);  evals ← evals + 1
         Nếu f_new < f(x*): cập nhật x* ← x_new
         Nếu f_new ≤ f(x_i) và rand() < A_i:
             x_i ← x_new;  f(x_i) ← f_new;  A_i ← α·A_i;  r_i ← r0·(1 - exp(-γ·t))
4. Trả về x*, f(x*) và lịch sử hội tụ.""",
    )

    doc.add_heading("2.2.5. Tham số và lưu ý cài đặt của BA", level=3)
    add_p(
        doc,
        "Khoảng tần số [f_min, f_max] kiểm soát biên độ bước di chuyển vận tốc; giá trị A_0 và hệ số α ∈ (0, 1) quyết định tốc độ thu hẹp độ lớn âm thanh, qua đó điều tiết tần suất chấp nhận nghiệm và bán kính tìm kiếm cục bộ. Khi r_i tiến gần r_0 nhờ hệ số γ > 0, xác suất sinh bước đi cục bộ ổn định hơn. Vì mọi dơi đều hướng vận tốc trực tiếp về x*, BA có tốc độ hội tụ ban đầu rất nhanh nhưng dễ suy giảm đa dạng trên các hàm đa cực trị nếu A_i giảm quá sớm.",
    )

    doc.add_heading("2.3. Thuật toán Brain Storm Optimization (BSO)", level=2)
    doc.add_heading("2.3.1. Ý tưởng và tổ chức quần thể", level=3)
    add_p(
        doc,
        "BSO mô phỏng quá trình họp nhóm động não của con người [2]: mỗi cá thể trong quần thể đại diện cho một “ý tưởng” (nghiệm ứng viên). Thay vì chỉ giữ một tâm hút duy nhất, BSO phân chia N ý tưởng thành K cụm trong không gian nghiệm, bảo tồn đại diện tốt nhất của từng cụm và tạo ý tưởng mới bằng cách cải tiến quanh một cụm hoặc kết hợp chéo hai cụm khác nhau.",
    )

    doc.add_heading("2.3.2. Phân cụm K-means và chọn ý tưởng đại diện", level=3)
    add_p(
        doc,
        "Quần thể N = 30 cá thể được phân thành K = 5 cụm bằng thuật toán K-means (khoảng cách Euclid) theo phương trình (2.7). Trong mỗi cụm C_k, cá thể có giá trị hàm mục tiêu nhỏ nhất được chọn làm ý tưởng đại diện (cluster center) c_k^* nhằm định hướng quá trình sinh nghiệm [2]:",
    )
    add_equation(doc, _msub(_mr("C"), _mr("k")) + _mr(" = {") + _msub(_mr("x"), _mr("i")) + _mr(" : label(i) = k},   ") + _msubsup(_mr("c"), _mr("k"), _mr("*")) + _mr(" = argmin") + _msub(_mr(" x ∈ C"), _mr("k")) + _mr(" f(x)"), "2.7")

    add_p(
        doc,
        "Nhằm ngăn hiện tượng các cụm hội tụ về cùng một điểm, tại mỗi vòng lặp, với xác suất p_rep = 0,2, thuật toán sinh một ý tưởng ngẫu nhiên mới trong miền tìm kiếm để làm mới một tâm cụm (mọi lần đánh giá này đều được tính chặt vào tổng ngân sách 150.000 evaluations). Khi sinh ý tưởng cho cá thể i, thuật toán chọn 1 cụm theo xác suất tỷ lệ kích thước cụm với xác suất p_one = 0,8 (lấy tâm cụm với xác suất 0,4 hoặc cá thể ngẫu nhiên trong cụm), ngược lại chọn 2 cụm khác nhau và tổ hợp tuyến tính x_0 = w·x_a + (1 − w)·x_b với w ~ U(0, 1) (phương trình 2.8):",
    )
    add_equation(doc, _msub(_mr("x"), _mr("0")) + _mr(" = w·") + _msub(_mr("x"), _mr("a")) + _mr(" + (1 − w)·") + _msub(_mr("x"), _mr("b")) + _mr(",   w ∼ U(0, 1)"), "2.8")

    doc.add_heading("2.3.3. Sinh ý tưởng mới bằng nhiễu điều chỉnh theo hàm Logistic", level=3)
    add_p(
        doc,
        "Từ điểm cơ sở x_0, ý tưởng mới x′ được sinh bằng cách cộng nhiễu chuẩn nhiều chiều z ~ N(0, I_D) nhân với hệ số biên độ σ_t suy giảm mượt theo hàm logistic (phương trình 2.9–2.10), trong đó T là tổng số vòng lặp ước tính và k = 250 điều khiển độ dốc chuyển pha [2]:",
    )
    add_equation(
        doc,
        _msub(_mr("σ"), _mr("t")) + _mr(" = ")
        + _mfrac(_mr("u"), _mr("1 + exp((t − 0,5T) / k)"))
        + _mr(",   u ∼ U(0, 1),   k > 0"),
        "2.9",
    )
    add_equation(doc, _mr("x′ = ") + _msub(_mr("x"), _mr("0")) + _mr(" + ") + _msub(_mr("σ"), _mr("t")) + _mr("·z,   z ∼ N(0, I)"), "2.10")

    add_p(
        doc,
        "Ở nửa đầu quá trình (t < 0,5T), hệ số logistic gần bằng 1 giúp bước nhiễu lớn để thăm dò rộng giữa các thung lũng cực trị; ở nửa sau (t > 0,5T), σ_t suy giảm nhanh về gần 0 giúp thuật toán tinh chỉnh cực mịn quanh các nghiệm tối ưu. Nghiệm x′ sau khi cắt biên chỉ thay thế cá thể x_i nếu f(x′) < f(x_i) (chọn lọc tham lam).",
    )

    doc.add_heading("2.3.4. Lưu đồ và mã giả thuật toán BSO", level=3)
    add_p(
        doc,
        "Hình 2.2 minh họa toàn bộ luồng xử lý của biến thể BSO được cài đặt trong bso.py (phân cụm K-means định kỳ mỗi 25 vòng lặp với n_init = 5 để cân bằng giữa chất lượng phân cụm và chi phí CPU, có cơ chế xử lý an toàn cụm rỗng/điểm trùng).",
    )
    add_figure(doc, FIG_DIR / "Hinh_2_2_Flowchart_BSO.png", "Lưu đồ thuật toán Brain Storm Optimization (BSO) với phân cụm K-means", width_cm=13.2)

    add_code_box(
        doc,
        "Mã giả 2.2. Quy trình thực hiện thuật toán Brain Storm Optimization (BSO)",
        """Đầu vào: Hàm f(x), cận [L, U]^D, N = 30, K = 5, MaxEvals = 150.000, p_one=0.8, p_rep=0.2, k=250
1. Khởi tạo N ý tưởng x_i ~ U(L, U)^D; đánh giá f(x_i), evals = N, lưu x*
2. Phân cụm K-means (K = 5, n_init = 5), chọn đại diện tốt nhất mỗi cụm; T ← (MaxEvals - N) / N
3. t ← 0; Lặp khi evals < MaxEvals:
     t ← t + 1
     Nếu (t - 1) mod 25 == 0: phân cụm lại bằng K-means; ngược lại cập nhật đại diện tốt nhất từng cụm
     Nếu evals < MaxEvals và rand() < p_rep:
         Sinh x_rand ~ U(L, U)^D; đánh giá f(x_rand), evals += 1; cập nhật nếu tốt hơn tâm cụm ngẫu nhiên
     Tính hệ số logistic L_t = 1 / [1 + exp((t - 0.5·T) / k)]
     Với mỗi i = 1..N (khi evals < MaxEvals):
         Nếu rand() < p_one: chọn 1 cụm (theo kích thước), lấy tâm cụm (XS 0.4) hoặc cá thể ngẫu nhiên → x_0
         Ngược lại: chọn 2 cụm khác nhau, tổ hợp x_0 = w·x_a + (1 - w)·x_b (tâm cụm XS 0.5 hoặc cá thể)
         σ_t = U(0, 1)·L_t;   x_new = clip_bounds(x_0 + σ_t · N(0, I_D), L, U)
         f_new = f(x_new);  evals += 1
         Nếu f_new < f(x_i): x_i ← x_new; f(x_i) ← f_new (và cập nhật x* nếu tốt hơn)
4. Trả về x*, f(x*) và lịch sử hội tụ.""",
    )

    doc.add_heading("2.4. So sánh đặc điểm lý thuyết giữa BA và BSO", level=2)
    add_p(
        doc,
        "Bảng 2.1 tổng hợp sáu tiêu chí đối chiếu trực tiếp giữa BA và BSO trên phương diện cơ chế thuật toán và độ phức tạp tính toán phụ trợ.",
    )
    add_styled_table(
        doc,
        ["Tiêu chí so sánh", "Bat Algorithm (BA)", "Brain Storm Optimization (BSO)"],
        [
            ["Nguồn cảm hứng", "Định vị con mồi bằng sóng siêu âm của loài dơi [1]", "Hoạt động động não và nhóm ý tưởng của con người [2]"],
            ["Tổ chức quần thể", "Một quần thể phẳng, cùng chịu lực hút từ nghiệm tốt nhất toàn cục x*", "Chia thành K = 5 cụm bằng K-means, duy trì đồng thời K đại diện"],
            ["Cơ chế thăm dò", "Cập nhật vận tốc theo tần số f_i ∈ [f_min, f_max]", "Tổ hợp chéo 2 cụm, thay tâm cụm ngẫu nhiên và nhiễu σ_t lớn ở giai đoạn đầu"],
            ["Cơ chế khai thác", "Bước đi ngẫu nhiên cục bộ quanh x* tỷ lệ theo Ā_t", "Khai thác quanh đại diện 1 cụm tốt với nhiễu σ_t suy giảm theo hàm logistic"],
            ["Tham số điều khiển", "f_min, f_max, A_0, r_0, α, γ (6 tham số)", "K, p_one, p_rep, p_one_center, p_two_centers, k, cluster_interval (7 tham số)"],
            ["Chi phí phụ trợ", "Thấp — chỉ gồm phép tính vectơ tuyến tính O(N·D)", "Cao hơn — phát sinh thêm chi phí phân cụm K-means định kỳ"],
        ],
        [3.3, 6.1, 6.1],
        caption_title="So sánh đặc điểm lý thuyết giữa Bat Algorithm (BA) và Brain Storm Optimization (BSO)",
        font_size=11,
    )

    doc.add_heading("2.5. Tiểu kết Chương 2", level=2)
    add_p(
        doc,
        "Chương 2 đã chuẩn hóa toàn bộ hệ phương trình toán học, lưu đồ, mã giả và bảng so sánh lý thuyết giữa BA và BSO. Về mặt cấu trúc, BA hứa hẹn tốc độ thực thi nhanh nhờ phép cập nhật gọn nhẹ, trong khi BSO có lợi thế bảo toàn đa dạng nhờ phân cụm K-means và lịch giảm nhiễu logistic. Hiệu quả thực tế của hai cơ chế này sẽ được kiểm chứng định lượng ở Chương 3.",
    )

    # ==================== CHƯƠNG 3 ====================
    doc.add_page_break()
    doc.add_heading("CHƯƠNG 3. THỰC NGHIỆM, PHÂN TÍCH KẾT QUẢ VÀ SO SÁNH BA VỚI BSO", level=1)

    add_p(
        doc,
        "Chương này trình bày bộ hàm kiểm thử chuẩn, môi trường phần cứng – phần mềm thực tế đã chạy, quy trình đảm bảo công bằng 150.000 lần đánh giá hàm mục tiêu, hệ chỉ số đánh giá và phân tích định lượng chi tiết toàn bộ 300 lượt chạy thực nghiệm giữa BA và BSO.",
    )

    doc.add_heading("3.1. Mục tiêu và thiết kế thực nghiệm", level=2)
    doc.add_heading("3.1.1. Bộ hàm kiểm thử chuẩn", level=3)
    add_p(
        doc,
        "Năm hàm kiểm thử kinh điển [4], [5] được lựa chọn tại số chiều D = 30 nhằm đại diện cho các dạng địa hình tối ưu khác nhau: đơn đỉnh lồi (Sphere), thung lũng cong không tách biến (Rosenbrock) và đa cực trị địa phương phức tạp (Rastrigin, Ackley, Griewank). Biểu thức toán học của 5 hàm được trình bày tại các phương trình (3.1)–(3.5) và thông số miền tìm kiếm được tổng hợp tại Bảng 3.1:",
    )

    # Eq (3.1) - (3.5)
    add_equation(doc, _msub(_mr("f"), _mr("1")) + _mr("(x) = ") + _mnary("∑", _mr("i=1"), _mr("D"), _msup(_msub(_mr("x"), _mr("i")), _mr("2"))), "3.1")
    add_equation(doc, _msub(_mr("f"), _mr("2")) + _mr("(x) = ") + _mnary("∑", _mr("i=1"), _mr("D−1"), _mr("[100(") + _msub(_mr("x"), _mr("i+1")) + _mr(" − ") + _msup(_msub(_mr("x"), _mr("i")), _mr("2")) + _msup(_mr(")"), _mr("2")) + _mr(" + (") + _msub(_mr("x"), _mr("i")) + _msup(_mr(" − 1)"), _mr("2")) + _mr("]")), "3.2")
    add_equation(doc, _msub(_mr("f"), _mr("3")) + _mr("(x) = 10D + ") + _mnary("∑", _mr("i=1"), _mr("D"), _mr("[") + _msup(_msub(_mr("x"), _mr("i")), _mr("2")) + _mr(" − 10cos(2π") + _msub(_mr("x"), _mr("i")) + _mr(")]")), "3.3")
    add_equation(
        doc,
        _msub(_mr("f"), _mr("4")) + _mr("(x) = −20exp(−0,2")
        + _msqrt(_mfrac(_mr("1"), _mr("D")) + _mnary("∑", _mr("i=1"), _mr("D"), _msup(_msub(_mr("x"), _mr("i")), _mr("2"))))
        + _mr(") − exp(") + _mfrac(_mr("1"), _mr("D")) + _mnary("∑", _mr("i=1"), _mr("D"), _mr("cos(2π") + _msub(_mr("x"), _mr("i")) + _mr(")"))
        + _mr(") + 20 + e"),
        "3.4",
    )
    add_equation(
        doc,
        _msub(_mr("f"), _mr("5")) + _mr("(x) = 1 + ")
        + _mfrac(_mr("1"), _mr("4000")) + _mnary("∑", _mr("i=1"), _mr("D"), _msup(_msub(_mr("x"), _mr("i")), _mr("2")))
        + _mr(" − ") + _mnary("∏", _mr("i=1"), _mr("D"), _mr("cos(") + _mfrac(_msub(_mr("x"), _mr("i")), _msqrt(_mr("i"))) + _mr(")")),
        "3.5",
    )

    add_styled_table(
        doc,
        ["Hàm kiểm thử", "Đặc trưng địa hình", "Miền mỗi biến [L, U]", "Điểm tối ưu x*", "f*"],
        [
            ["Sphere (f₁)", "Lồi, đơn đỉnh, tách biến", "[−100; 100]", "(0, …, 0)", "0"],
            ["Rosenbrock (f₂)", "Thung lũng hẹp cong, không tách biến", "[−2,048; 2,048]", "(1, …, 1)", "0"],
            ["Rastrigin (f₃)", "Đa cực trị tuần hoàn dày đặc", "[−5,12; 5,12]", "(0, …, 0)", "0"],
            ["Ackley (f₄)", "Đa cực trị, vùng ngoài phẳng, hố giữa dốc", "[−32,768; 32,768]", "(0, …, 0)", "0"],
            ["Griewank (f₅)", "Đa cực trị, kết hợp bậc hai và tích cosin", "[−600; 600]", "(0, …, 0)", "0"],
        ],
        [3.0, 5.2, 3.2, 2.7, 1.4],
        caption_title="Bộ 5 hàm kiểm thử chuẩn sử dụng trong thực nghiệm (D = 30)",
        font_size=11,
        aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER],
    )

    doc.add_heading("3.1.2. Môi trường phần cứng, phần mềm và cấu hình thực nghiệm chốt", level=3)
    add_p(
        doc,
        "Toàn bộ 300 lượt chạy thực nghiệm được thực thi đồng nhất trên cùng một máy tính cá nhân với các tham số đã khóa cố định trước khi chạy báo cáo. Thông số phần cứng, phiên bản thư viện và bộ tham số thực tế trích trực tiếp từ nhật ký chạy (env_info.txt) được ghi nhận tại Bảng 3.2.",
    )
    add_styled_table(
        doc,
        ["Thành phần", "Giá trị / Cấu hình thực tế đã thực thi"],
        [
            ["Số chiều không gian (D)", "D = 30 cho cả 5 hàm kiểm thử"],
            ["Kích thước quần thể (N)", "N = 30 cho cả BA và BSO"],
            ["Số lần chạy độc lập (R)", "R = 30 lượt/cặp với danh sách hạt giống cố định seed = 1..30 (tổng 300 lượt)"],
            ["Ngân sách đánh giá", "Chính xác 150.000 lần đánh giá hàm mục tiêu (MaxEvals) cho mỗi lượt chạy"],
            ["Khởi tạo & Sửa biên", "Phân bố đều np.random.default_rng(seed); chiếu biên clip_bounds(x, low, high)"],
            ["Tham số BA", "f_min = 0,0; f_max = 2,0; A_0 = 0,25; r_0 = 0,5; α = 0,9; γ = 0,9"],
            ["Tham số BSO", "K = 5 cụm (KMeans, n_init = 5, tái phân cụm mỗi 25 vòng); p_one = 0,8; p_rep = 0,2; p_one_center = 0,4; p_two_centers = 0,5; k = 250"],
            ["Mốc ghi hội tụ", "100 mốc cách đều 1.500 evaluations (từ 1.500 đến 150.000)"],
            ["Phần cứng & Hệ điều hành", f"{env_dict.get('CPU', 'Intel Core i5-5350U')} | RAM: {env_dict.get('RAM', '8 GB')} | {env_dict.get('OS', 'Windows 10')}"],
            ["Ngôn ngữ & Thư viện", f"Python {env_dict.get('Python', '3.12')} | NumPy {env_dict.get('NumPy', '')} [8] | Scikit-learn {env_dict.get('Scikit-learn', '')} [7] | Pandas {env_dict.get('Pandas', '')} | SciPy {env_dict.get('SciPy', '')} | Matplotlib {env_dict.get('Matplotlib', '')}"],
        ],
        [4.5, 11.0],
        caption_title="Cấu hình thực nghiệm và thông số môi trường thực tế đã xác nhận từ nhật ký chạy",
        font_size=11,
    )

    doc.add_heading("3.2. Quy trình thực hiện và bảo đảm tính công bằng", level=2)
    add_p(
        doc,
        "Trước khi chạy đại trà, nhóm đã xây dựng tập lệnh kiểm chứng tự động verify_fairness.py để xác nhận bốn nguyên tắc công bằng: (1) cả 5 hàm đạt chính xác f(x*) = 0,0 với sai số < 10⁻¹²; (2) mọi lần gọi hàm mục tiêu trong BA và BSO đều đi qua hàm bao evaluate(x) tăng biến đếm đúng +1 và dừng chính xác tại 150.000 evaluations; (3) cả hai thuật toán dùng chung chính sách sửa biên clip_bounds và không sinh giá trị NaN/Inf; và (4) chạy lặp cùng seed cho kết quả tái lập tuyệt đối. Toàn bộ 300 lượt chạy được lưu thô vào results_raw.csv và chuỗi lịch sử hội tụ lưu vào convergence_history.csv.",
    )

    doc.add_heading("3.3. Chỉ số đánh giá và kiểm định thống kê", level=2)
    add_p(
        doc,
        "Gọi y_r là giá trị hàm mục tiêu tốt nhất ở lần chạy thứ r (r = 1,…,R với R = 30) và f* = 0 là giá trị tối ưu chuẩn. Các chỉ số đánh giá gồm giá trị tốt nhất (Best), trung bình (ȳ), độ lệch chuẩn mẫu (s), sai số tuyệt đối (E_r), trung vị (Median), khoảng tứ phân vị (IQR), tỷ lệ thành công SR(ε) tại ngưỡng ε = 10⁻² được khai báo trước và thời gian chạy trung bình (Runtime):",
    )
    add_equation(doc, _mr("ȳ = ") + _mfrac(_mr("1"), _mr("R")) + _mnary("∑", _mr("r=1"), _mr("R"), _msub(_mr("y"), _mr("r"))), "3.6")
    add_equation(doc, _mr("s = ") + _msqrt(_mfrac(_mr("1"), _mr("R − 1")) + _mnary("∑", _mr("r=1"), _mr("R"), _msup(_mr("(") + _msub(_mr("y"), _mr("r")) + _mr(" − ȳ)"), _mr("2")))), "3.7")
    add_equation(doc, _msub(_mr("E"), _mr("r")) + _mr(" = |") + _msub(_mr("y"), _mr("r")) + _mr(" − ") + _msup(_mr("f"), _mr("*")) + _mr("|"), "3.8")
    add_equation(doc, _mr("SR(ε) = 100 × ") + _mfrac(_mr("#{r : ") + _msub(_mr("E"), _mr("r")) + _mr(" ≤ ε}"), _mr("R")) + _mr(" (%)"), "3.9")

    add_p(
        doc,
        "Do phân bố sai số của thuật toán metaheuristic thường không tuân theo phân bố chuẩn, đề tài bổ sung kiểm định phi tham số cặp Wilcoxon Signed-Rank hai phía ở mức ý nghĩa α = 0,05 trên 30 cặp seed tương ứng (seed = 1..30) [6] để kiểm chứng xem chênh lệch giữa BA và BSO có ý nghĩa thống kê hay chỉ do biến động ngẫu nhiên.",
    )

    doc.add_heading("3.4. Tổng hợp và phân tích kết quả thực nghiệm", level=2)
    add_p(
        doc,
        "Bảng 3.3 tổng hợp đầy đủ các chỉ số thống kê của BA và BSO trên 5 hàm kiểm thử sau 300 lượt chạy thực tế, và Bảng 3.4 trình bày kết quả kiểm định cặp Wilcoxon Signed-Rank tương ứng.",
    )

    # Table 3.3 from real CSV
    t33_rows = []
    for _, r in summary_df.iterrows():
        t33_rows.append([
            str(r["Hàm kiểm thử"]),
            str(r["Thuật toán"]),
            fmt_val(float(r["Best"])),
            str(r["Mean ± Std"]),
            fmt_val(float(r["Median"])),
            f"{float(r['SR (ε=0.01) %']):.1f}%",
            f"{float(r['Mean Runtime (s)']):.2f}",
        ])
    add_styled_table(
        doc,
        ["Hàm", "Thuật toán", "Best", "Mean ± Std", "Median", "SR (ε=10⁻²)", "Time (s)"],
        t33_rows,
        [2.2, 1.8, 2.0, 4.1, 2.0, 1.8, 1.6],
        caption_title="Tổng hợp kết quả thực nghiệm của BA và BSO trên 5 hàm chuẩn (D = 30, R = 30, 150.000 evaluations)",
        font_size=10,
        aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT],
    )

    # Table 3.4 Wilcoxon
    t34_rows = []
    for _, r in wil_df.iterrows():
        t34_rows.append([
            str(r["Hàm kiểm thử"]),
            fmt_val(float(r["Mean BA"])),
            fmt_val(float(r["Mean BSO"])),
            f"{float(r['Wilcoxon W']):.1f}",
            fmt_p(float(r["p-value"])),
            str(r["Kết luận (α=0.05)"]),
        ])
    add_styled_table(
        doc,
        ["Hàm kiểm thử", "Mean BA", "Mean BSO", "W", "p-value", "Kết luận kiểm định (α = 0,05)"],
        t34_rows,
        [2.3, 2.1, 2.1, 1.4, 2.0, 5.6],
        caption_title="Kết quả kiểm định phi tham số cặp Wilcoxon Signed-Rank giữa BA và BSO (R = 30 seeds)",
        font_size=10,
        aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT],
    )

    # Function-by-function deep quantitative analysis (100% grounded in real stats!)
    def analyze_func(sec_num: str, fname: str, fig_idx: int, terrain_desc: str, mechanism_note: str):
        ba_r = stats_map[(fname, "BA")]
        bso_r = stats_map[(fname, "BSO")]
        wr = wil_map[fname]
        better = "BSO" if float(bso_r["Mean"]) < float(ba_r["Mean"]) else "BA"
        worse = "BA" if better == "BSO" else "BSO"
        p_str = fmt_p(float(wr["p-value"]))
        sig_phrase = "có ý nghĩa thống kê rất rõ rệt (p < 0,05)" if float(wr["p-value"]) < 0.05 else "chưa đạt mức ý nghĩa thống kê (p ≥ 0,05)"

        doc.add_heading(f"3.4.{sec_num}. Phân tích trên hàm {fname}", level=3)
        add_p(
            doc,
            f"Hàm {fname} đại diện cho {terrain_desc}. Trên bảng số liệu thực nghiệm (Bảng 3.3), BA đạt giá trị tốt nhất {fmt_val(float(ba_r['Best']))}, trung bình {ba_r['Mean ± Std']}, trung vị {fmt_val(float(ba_r['Median']))} và tỷ lệ thành công SR(10⁻²) = {float(ba_r['SR (ε=0.01) %']):.1f}%. Trong khi đó, BSO đạt giá trị tốt nhất {fmt_val(float(bso_r['Best']))}, trung bình {bso_r['Mean ± Std']}, trung vị {fmt_val(float(bso_r['Median']))} với SR(10⁻²) = {float(bso_r['SR (ε=0.01) %']):.1f}%. Kiểm định cặp Wilcoxon cho p-value = {p_str}, xác nhận {better} vượt trội hơn {worse} {sig_phrase}.",
        )
        add_p(doc, mechanism_note)
        add_figure(doc, FIG_DIR / f"Hinh_3_{fig_idx}_Convergence_{fname}.png", f"Đường cong hội tụ trung bình của BA và BSO trên hàm {fname} (D = 30, R = 30)", width_cm=13.5)

    analyze_func(
        "1", "Sphere", 1,
        "nhóm hàm lồi, đơn đỉnh và tách biến — thước đo trực diện khả năng khai thác tinh và tốc độ hội tụ cơ bản",
        "Quan sát Hình 3.1 trên thang Log cho thấy cả BA và BSO đều hội tụ đều đặn về gần 0. BA giảm nhanh ngay từ các mốc đánh giá đầu tiên nhờ chuyển động vận tốc trực tiếp về x*, nhưng bắt đầu chậm lại khi biên độ âm thanh A_i suy giảm quá nhanh làm hạn chế các bước chấp nhận mới. Ngược lại, lịch giảm nhiễu logistic σ_t của BSO thu hẹp bước tìm kiếm rất mượt ở nửa sau ngân sách (75.000 → 150.000 evaluations), giúp BSO đạt độ chính xác sâu hơn nhiều bậc độ lớn.",
    )
    analyze_func(
        "2", "Rosenbrock", 2,
        "bài toán có thung lũng hẹp, cong và tương quan mạnh giữa các biến liên tiếp x_i, x_{i+1}",
        "Trên Hình 3.2, hàm Rosenbrock là trường hợp đặc biệt mà BA lại vượt trội hơn BSO một cách có ý nghĩa thống kê cả về giá trị trung bình (23,42 so với 28,37) lẫn độ ổn định (độ lệch chuẩn 3,10 so với 10,12). Lý giải về mặt cơ chế, vận tốc v_i mang tính định hướng có quán tính của BA giúp các cá thể trượt dọc theo đáy thung lũng hẹp cong ít bị văng lệch hơn so với phép cộng nhiễu chuẩn đẳng hướng σ_t·z của BSO trong không gian 30 chiều. Tuy nhiên, BSO vẫn ghi nhận được nghiệm đơn lẻ tốt nhất thấp hơn nhẹ (19,97 so với 20,51), và cả hai thuật toán đều chưa đạt ngưỡng SR(10⁻²) do độ khó cao của hàm không tách biến tại D = 30.",
    )
    analyze_func(
        "3", "Rastrigin", 3,
        "nhóm hàm đa cực trị dày đặc với hàng triệu cực tiểu địa phương phân bố tuần hoàn trong miền [−5,12; 5,12]^30",
        "Đường cong hội tụ tại Hình 3.3 thể hiện rõ sự khác biệt về bản chất giữa hai thuật toán. Vì toàn bộ quần thể BA cùng bị kéo về một nghiệm x* duy nhất, BA nhanh chóng mất đa dạng và bị mắc kẹt ở vùng cực tiểu cục bộ cao từ rất sớm. Trái lại, BSO phân chia quần thể thành K = 5 cụm song song và kết hợp chéo giữa các cụm, giúp quần thể liên tục vượt qua các rào cản cực tiểu địa phương và hạ thấp đáng kể giá trị mục tiêu so với BA.",
    )
    analyze_func(
        "4", "Ackley", 4,
        "hàm đa cực trị có bề mặt ngoài tương đối phẳng xen kẽ nhiều gợn sóng cục bộ và một hố cực tiểu trung tâm sâu",
        "Tại Hình 3.4, sự tương phản trên hàm Ackley rất điển hình: BA dễ bị giữ lại trên các gợn sóng cực tiểu ở vùng ngoài khi vận tốc giảm và A_i suy hao sớm, dẫn tới đường hội tụ gần như đi ngang. Trong khi đó, pha thăm dò bằng nhiễu chuẩn biên độ lớn ở nửa đầu kết hợp pha khai thác mịn ở nửa sau của BSO giúp thoát vùng phẳng hiệu quả và tiến sâu vào đáy hố trung tâm quanh x* = 0.",
    )
    analyze_func(
        "5", "Griewank", 5,
        "hàm đa cực trị kết hợp thành phần bậc hai toàn cục và tích cosin tạo nhiều gợn dao động quy mô nhỏ trong miền rất rộng [−600; 600]^30",
        "Hình 3.5 cho thấy sự chênh lệch rất lớn giữa hai thuật toán khi miền tìm kiếm mở rộng tới [−600; 600]. Với tham số âm thanh khởi tạo A_0 = 0,25 nhỏ hơn nhiều so với kích thước miền, tìm kiếm cục bộ của BA không đủ tầm vượt qua các cực tiểu cục bộ ở vùng xa gốc tọa độ, khiến BA dừng lại ở mức trung bình 241,48 (SR = 0%). Ngược lại, cơ chế tổ hợp chéo hai cụm và phân cụm K-means của BSO kéo quần thể về sát gốc tọa độ rất hiệu quả, đạt trung bình 0,0101, nghiệm tốt nhất 1,12e-10 và tỷ lệ thành công SR(10⁻²) = 63,3%.",
    )

    doc.add_heading("3.4.6. Phân tích độ ổn định (Boxplot) và chi phí thời gian thực thi", level=3)
    add_p(
        doc,
        f"Biểu đồ Boxplot tại Hình 3.6 trực quan hóa phân bố kết quả của 30 hạt giống độc lập trên cả 5 hàm. Độ cao hộp (IQR) của BSO nhỏ và nằm thấp hơn rõ rệt so với BA trên đa số hàm kiểm thử, khẳng định BSO ít nhạy cảm hơn với điểm khởi tạo ngẫu nhiên. Tuy nhiên, xét về chi phí thời gian thực thi (Hình 3.7), BA đạt trung bình chỉ {ba_avg_rt:.2f} giây/lượt chạy 150.000 evaluations, nhanh hơn khoảng {rt_ratio:.1f} lần so với mức trung bình {bso_avg_rt:.2f} giây/lượt của BSO. Nguyên nhân trực tiếp là do mỗi lượt chạy BSO phải thực hiện phân cụm K-means định kỳ và các phép lấy mẫu/phối hợp cụm, trong khi BA chỉ thực hiện các phép toán vectơ tuyến tính đơn giản.",
    )
    add_figure(doc, FIG_DIR / "Hinh_3_6_Boxplot_BA_vs_BSO.png", "Biểu đồ Boxplot so sánh độ phân tán kết quả qua 30 lần chạy giữa BA và BSO", width_cm=15.0)
    add_figure(doc, FIG_DIR / "Hinh_3_7_Runtime_BA_vs_BSO.png", "So sánh thời gian chạy trung bình mỗi lượt (150.000 evaluations) giữa BA và BSO", width_cm=13.5)

    doc.add_heading("3.5. Hạn chế của thiết kế thực nghiệm", level=2)
    add_p(
        doc,
        "Mặc dù quy trình thực nghiệm đã được kiểm soát chặt chẽ về ngân sách đánh giá và tính tái lập, nghiên cứu vẫn tồn tại một số giới hạn cần ghi nhận: (i) bộ 5 hàm kiểm thử mang tính tổng hợp, chưa bao hàm các bài toán có ràng buộc phi tuyến phức tạp, dữ liệu nhiễu hoặc biến rời rạc; (ii) thí nghiệm mới khảo sát cố định ở số chiều D = 30 và một bộ tham số chuẩn cho mỗi thuật toán, chưa thực hiện phân tích độ nhạy toàn diện theo từng tham số (như K, α, γ hoặc k_slope); và (iii) biến thể BSO chuẩn phân cụm trong không gian biến có chi phí tăng nhanh nếu kích thước quần thể N hoặc số chiều D lớn hơn nhiều.",
    )

    doc.add_heading("3.6. Tiểu kết Chương 3", level=2)
    add_p(
        doc,
        f"Chương 3 đã hoàn thành trọn vẹn 300 lượt chạy thực nghiệm công bằng trên 5 hàm chuẩn và kiểm định thống kê Wilcoxon. Kết quả cho thấy sự đánh đổi rõ nét giữa chất lượng nghiệm và tốc độ tính toán: BSO vượt trội về độ chính xác và độ ổn định (thắng về Mean trên {bso_wins}/5 hàm), trong khi BA nổi bật về tốc độ xử lý nhanh gấp ~{rt_ratio:.1f} lần và cấu trúc cài đặt tối giản.",
    )

    # ==================== KẾT LUẬN VÀ KIẾN NGHỊ ====================
    doc.add_page_break()
    doc.add_heading("KẾT LUẬN VÀ KIẾN NGHỊ", level=1)

    doc.add_heading("1. Kết luận", level=2)
    add_p(
        doc,
        "Đề tài đã hoàn thành toàn bộ các mục tiêu đặt ra từ phần Mở đầu trên cả ba phương diện lý thuyết, cài đặt chương trình và đánh giá thực nghiệm định lượng:",
    )
    add_bullet(
        doc,
        "Hệ thống hóa đầy đủ nền tảng bài toán tối ưu hóa metaheuristic, mô hình toán học, lưu đồ khối, mã giả và bảng so sánh cấu trúc lý thuyết của hai thuật toán Bat Algorithm (BA) và Brain Storm Optimization (BSO).",
        bold_prefix="Về mặt lý thuyết: ",
    )
    add_bullet(
        doc,
        "Xây dựng thành công bộ chương trình Python mã nguồn mở gồm 5 hàm kiểm thử chuẩn, cài đặt BA và BSO tuân thủ tuyệt đối ngân sách 150.000 evaluations, chính sách sửa biên thống nhất và kiểm chứng tự động tính công bằng (verify_fairness.py).",
        bold_prefix="Về mặt chương trình: ",
    )
    add_bullet(
        doc,
        f"Thực hiện 300 lượt chạy độc lập (R = 30, D = 30) và kiểm định Wilcoxon Signed-Rank. Kết quả chứng minh BSO đạt chất lượng nghiệm và độ ổn định vượt trội trên {bso_wins}/5 hàm (đặc biệt trên các hàm đa cực trị như Rastrigin, Ackley và cả Sphere, Griewank), trong khi BA có lợi thế lớn về chi phí tính toán với thời gian chạy nhanh hơn khoảng {rt_ratio:.1f} lần ({ba_avg_rt:.2f}s so với {bso_avg_rt:.2f}s).",
        bold_prefix="Về kết quả thực nghiệm: ",
    )
    add_p(
        doc,
        "Từ các bằng chứng định lượng trên, nhóm nghiên cứu rút ra khuyến nghị ứng dụng thực tiễn: nên lựa chọn Bat Algorithm (BA) cho các bài toán đơn đỉnh, ít cực tiểu cục bộ hoặc bài toán thời gian thực bị giới hạn chặt về thời gian CPU/tài nguyên tính toán; ngược lại, nên ưu tiên Brain Storm Optimization (BSO) cho các bài toán phi tuyến nhiều cực trị địa phương đòi hỏi độ chính xác nghiệm cao và độ ổn định tốt giữa các lần chạy.",
        bold_prefix="Khuyến nghị lựa chọn thuật toán: ",
    )

    doc.add_heading("2. Kiến nghị và hướng phát triển", level=2)
    add_p(doc, "Nhằm mở rộng chiều sâu khoa học và giá trị ứng dụng của đề tài trong các giai đoạn nghiên cứu tiếp theo, nhóm đề xuất bốn hướng phát triển chính:")
    add_bullet(doc, "Mở rộng quy mô khảo sát lên các bài toán chiều cao (D = 50, 100) và bộ hàm kiểm thử chuẩn quốc tế CEC (như CEC 2017/2022 có phép dịch chuyển và xoay trục tọa độ).")
    add_bullet(doc, "Nghiên cứu và cài đặt các biến thể cải tiến: BA tích hợp trọng số quán tính thích nghi/học đối lập (OBL-BA) để khắc phục hội tụ sớm, và BSO trong không gian mục tiêu (BSO-OS) nhằm cắt giảm chi phí phân cụm K-means.")
    add_bullet(doc, "Khảo sát độ nhạy tham số có hệ thống (như số cụm K, chu kỳ phân cụm, tốc độ giảm α và k_slope) kết hợp so sánh mở rộng với PSO, DE và GWO.")
    add_bullet(doc, "Triển khai thử nghiệm BA và BSO trên các bài toán kỹ thuật thực tế có ràng buộc trong lĩnh vực giao thông vận tải (định tuyến phương tiện, tối ưu lịch trình) hoặc tối ưu siêu tham số mô hình học máy.")

    # ==================== TÀI LIỆU THAM KHẢO ====================
    doc.add_page_break()
    doc.add_heading("TÀI LIỆU THAM KHẢO", level=1)

    p_tv = doc.add_paragraph()
    p_tv.paragraph_format.space_before = Pt(4)
    p_tv.paragraph_format.space_after = Pt(4)
    r_tv = p_tv.add_run("Tiếng Việt")
    r_tv.bold = True
    r_tv.font.name = "Times New Roman"
    r_tv.font.size = Pt(13)

    refs_vi = [
        "[10] Nguyễn Đình Thúc (2000), Trí tuệ nhân tạo – Lập trình tiến hóa và các thuật toán tìm kiếm tối ưu, Nhà xuất bản Giáo dục, Hà Nội.",
    ]
    # Actually keep sequential [1]..[10] cleanly (English + Vietnamese clearly grouped or numbered cleanly)
    # Better: standard IEEE sequential [1]..[10] matching every in-text citation [1]..[10]!
    p_tv.clear()
    r_all = p_tv.add_run("Tài liệu tiếng Anh")
    r_all.bold = True
    r_all.font.name = "Times New Roman"
    r_all.font.size = Pt(13)

    refs_en = [
        "[1] Yang, X.-S. (2010), \"A New Metaheuristic Bat-Inspired Algorithm\", Nature Inspired Cooperative Strategies for Optimization (NICSO 2010), Studies in Computational Intelligence, Vol. 284, Springer, pp. 65–74.",
        "[2] Shi, Y. (2011), \"Brain Storm Optimization Algorithm\", Advances in Swarm Intelligence (ICSI 2011), Lecture Notes in Computer Science, Vol. 6728, Springer, pp. 303–309.",
        "[3] Kennedy, J. and Eberhart, R. (1995), \"Particle Swarm Optimization\", Proceedings of ICNN'95 – International Conference on Neural Networks, IEEE, Vol. 4, pp. 1942–1948.",
        "[4] Jamil, M. and Yang, X.-S. (2013), \"A literature survey of benchmark functions for global optimisation problems\", International Journal of Mathematical Modelling and Numerical Optimisation, Vol. 4, No. 2, pp. 150–194.",
        "[5] Molga, M. and Smutnicki, C. (2005), \"Test functions for optimization needs\", Technical Report, Wrocław University of Technology.",
        "[6] Wilcoxon, F. (1945), \"Individual Comparisons by Ranking Methods\", Biometrics Bulletin, Vol. 1, No. 6, pp. 80–83.",
        "[7] Pedregosa, F. et al. (2011), \"Scikit-learn: Machine Learning in Python\", Journal of Machine Learning Research, Vol. 12, pp. 2825–2830.",
        "[8] Harris, C. R. et al. (2020), \"Array programming with NumPy\", Nature, Vol. 585, pp. 357–362.",
        "[9] Talbi, E.-G. (2009), Metaheuristics: From Design to Implementation, John Wiley & Sons, New Jersey.",
    ]
    for ref in refs_en:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Cm(0.8)
        p.paragraph_format.first_line_indent = Cm(-0.8)
        p.paragraph_format.line_spacing = 1.35
        p.paragraph_format.space_after = Pt(5)
        r = p.add_run(ref)
        r.font.name = "Times New Roman"
        r.font.size = Pt(12.5)

    p_vi_h = doc.add_paragraph()
    p_vi_h.paragraph_format.space_before = Pt(8)
    p_vi_h.paragraph_format.space_after = Pt(4)
    r_vih = p_vi_h.add_run("Tài liệu tiếng Việt")
    r_vih.bold = True
    r_vih.font.name = "Times New Roman"
    r_vih.font.size = Pt(13)

    for ref in refs_vi:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Cm(0.8)
        p.paragraph_format.first_line_indent = Cm(-0.8)
        p.paragraph_format.line_spacing = 1.35
        p.paragraph_format.space_after = Pt(5)
        r = p.add_run(ref)
        r.font.name = "Times New Roman"
        r.font.size = Pt(12.5)

    # ==================== PHỤ LỤC ====================
    doc.add_page_break()
    doc.add_heading("PHỤ LỤC", level=1)
    add_p(
        doc,
        "Phụ lục trình bày nhật ký môi trường chạy thực tế và các tệp mã nguồn Python cốt lõi dùng trong toàn bộ 300 lượt thực nghiệm. Toàn bộ mã nguồn, dữ liệu thô CSV và biểu đồ 300 DPI được lưu trữ công khai tại kho GitHub của nhóm: https://github.com/nlycti1224/TriTueNhanTao_Nhom9_BA-BSO.",
        indent=False,
    )

    add_code_box(doc, "Phụ lục A. Nhật ký môi trường thực nghiệm (results/env_info.txt)", env_text)
    for label, fname in [
        ("Phụ lục B. Bộ 5 hàm kiểm thử chuẩn và hàm sửa biên (benchmarks.py)", "benchmarks.py"),
        ("Phụ lục C. Cài đặt thuật toán Bat Algorithm (ba.py)", "ba.py"),
        ("Phụ lục D. Cài đặt thuật toán Brain Storm Optimization (bso.py)", "bso.py"),
    ]:
        fpath = BASE_DIR / fname
        if fpath.exists():
            add_code_box(doc, label, fpath.read_text(encoding="utf-8"))

    # Save outputs
    out_repo = REPO_DIR / "Bao_cao" / "Bao_cao_NCKH_Nhom9_BA_BSO_Final.docx"
    out_repo.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_repo))

    local_dir = Path(r"D:\ĐH\Nấc 2 Kì I năm 3\Trí tuệ nhân tạo\Báo cáo")
    orig_draft = local_dir / "Báo cáo 17-12_Nhóm 9_TT26.docx"
    backup_draft = local_dir / "Báo cáo 17-12_Nhóm 9_TT26_backup_nhap.docx"
    if orig_draft.exists() and not backup_draft.exists():
        shutil.copy2(orig_draft, backup_draft)

    out_local_final = local_dir / "Bao_cao_NCKH_Nhom9_BA_BSO_Final.docx"
    shutil.copy2(out_repo, out_local_final)
    shutil.copy2(out_repo, orig_draft)

    print(f"Built BM.NCKHSV-06 Word report successfully:\n  - {out_repo}\n  - {out_local_final}\n  - {orig_draft} (backup saved to {backup_draft.name})")


if __name__ == "__main__":
    main()
