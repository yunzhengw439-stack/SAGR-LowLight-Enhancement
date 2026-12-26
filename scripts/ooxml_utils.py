"""
OOXML helper utilities for strictly formatting a Chinese Journal of Computers (《计算机学报》)
academic manuscript in Microsoft Word (.docx) using python-docx.

Provides:
  - Paired East-Asian (SimSun / SimHei / FangSong) + Western (Times New Roman) run typography
  - Continuous section breaks switching cleanly between 1-column (title/abstract/wide figures) and 2-column body
  - Standard academic three-line tables (1.5pt top/bottom borders, 0.5pt header rule, no vertical rules)
  - Native editable Word OMML equations (m:oMathPara / m:oMath) with right-aligned equation numbering
  - Superscript GB/T 7714 citation parsing (e.g., `^[1,2]` inline tokens)
  - Journal-style running header with bottom border and centered page number footer
"""

import re
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls


def set_run_font(
    run,
    cn_font: str = "宋体",
    en_font: str = "Times New Roman",
    size_pt: float = 10.5,
    bold: bool = False,
    italic: bool = False,
    color_rgb=None,
    superscript: bool = False,
    subscript: bool = False,
):
    """Apply exact East-Asian + ASCII/hAnsi paired fonts and styling to a python-docx Run."""
    run.font.name = en_font
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.superscript = superscript
    run.font.subscript = subscript
    if color_rgb is not None:
        run.font.color.rgb = RGBColor(*color_rgb)

    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), en_font)
    rFonts.set(qn("w:hAnsi"), en_font)
    rFonts.set(qn("w:cs"), en_font)
    rFonts.set(qn("w:eastAsia"), cn_font)


def add_rich_runs(
    p,
    text: str,
    cn_font: str = "宋体",
    en_font: str = "Times New Roman",
    size_pt: float = 10.5,
    bold: bool = False,
    color_rgb=None,
):
    """
    Parse clean, unambiguous inline markup inside paragraph text:
      - `^[...]`: superscript citation, e.g. `^[1,2]` -> [1,2] superscript
      - `_{...}`: native Word subscript, e.g. `τ_{target}` -> τ with subscript target
      - `^{...}`: native Word superscript, e.g. `I^{R}` -> I with superscript R
      - `**...**`: bold emphasis (never nests single `*`)
      - `~...~`: italic math variable (avoids collision with literal `*` in L*a*b* or bold `**`)
    """
    token_pat = re.compile(r"(\^\[[^\]]+\]|_\{[^}]+\}|\^\{[^}]+\}|\*\*[^*]+\*\*|~[^~]+~)")
    parts = token_pat.split(text)
    for part in parts:
        if not part:
            continue
        if part.startswith("^[") and part.endswith("]"):
            r = p.add_run(part[1:])
            set_run_font(r, cn_font, en_font, size_pt, bold=bold, color_rgb=color_rgb, superscript=True)
        elif part.startswith("_{") and part.endswith("}"):
            r = p.add_run(part[2:-1])
            set_run_font(r, cn_font, en_font, size_pt, bold=bold, color_rgb=color_rgb, subscript=True)
        elif part.startswith("^{") and part.endswith("}"):
            r = p.add_run(part[2:-1])
            set_run_font(r, cn_font, en_font, size_pt, bold=bold, color_rgb=color_rgb, superscript=True)
        elif part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            set_run_font(r, cn_font, en_font, size_pt, bold=True, color_rgb=color_rgb)
        elif part.startswith("~") and part.endswith("~"):
            r = p.add_run(part[1:-1])
            set_run_font(r, cn_font, en_font, size_pt, bold=bold, italic=True, color_rgb=color_rgb)
        else:
            r = p.add_run(part)
            set_run_font(r, cn_font, en_font, size_pt, bold=bold, color_rgb=color_rgb)


def set_section_columns(section, num_cols: int = 2, space_cm: float = 0.70):
    """Set number of columns and inter-column gap on a section."""
    sectPr = section._sectPr
    cols = sectPr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sectPr.append(cols)
    cols.set(qn("w:num"), str(num_cols))
    cols.set(qn("w:space"), str(int(space_cm * 567)))  # 1 cm ≈ 567 twips
    cols.set(qn("w:equalWidth"), "1")


def switch_columns(doc: Document, num_cols: int, space_cm: float = 0.70):
    """Insert a continuous section break and configure column count while keeping margins & headers."""
    prev = doc.sections[-1]
    new_sec = doc.add_section(WD_SECTION_START.CONTINUOUS)
    new_sec.page_width = prev.page_width
    new_sec.page_height = prev.page_height
    new_sec.top_margin = prev.top_margin
    new_sec.bottom_margin = prev.bottom_margin
    new_sec.left_margin = prev.left_margin
    new_sec.right_margin = prev.right_margin
    new_sec.header_distance = prev.header_distance
    new_sec.footer_distance = prev.footer_distance
    new_sec.header.is_linked_to_previous = True
    new_sec.footer.is_linked_to_previous = True
    # CRITICAL: Strip any inherited <w:pgNumType w:start="1"/> so page numbers continue seamlessly!
    pg_num = new_sec._sectPr.find(qn("w:pgNumType"))
    if pg_num is not None:
        new_sec._sectPr.remove(pg_num)
    set_section_columns(new_sec, num_cols=num_cols, space_cm=space_cm)
    return new_sec


def configure_page_header_footer(doc: Document, journal_title: str = "计  算  机  学  报", paper_short: str = "计算机视觉课程大作业 · 低光照图像增强"):
    """Configure 《计算机学报》 style header with thin bottom rule and centered page number footer."""
    sec = doc.sections[0]
    sec.different_first_page_header_footer = False

    # Header
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hp.paragraph_format.space_after = Pt(2)
    r1 = hp.add_run(f"{journal_title}          {paper_short}")
    set_run_font(r1, cn_font="宋体", en_font="Times New Roman", size_pt=8.5, color_rgb=(60, 60, 60))

    # Thin bottom border on header paragraph
    pPr = hp._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="3" w:color="333333"/></w:pBdr>'
    )
    pPr.append(pBdr)

    # Footer with centered page number field
    ftr = sec.footer
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.paragraph_format.space_before = Pt(2)

    r_pre = fp.add_run("— ")
    set_run_font(r_pre, cn_font="宋体", en_font="Times New Roman", size_pt=9.0, color_rgb=(60, 60, 60))

    fldSimple = OxmlElement("w:fldSimple")
    fldSimple.set(qn("w:instr"), "PAGE")
    r_pg = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")  # 9pt
    rPr.append(rFonts)
    rPr.append(sz)
    r_pg.append(rPr)
    fldSimple.append(r_pg)
    fp._p.append(fldSimple)

    r_post = fp.add_run(" —")
    set_run_font(r_post, cn_font="宋体", en_font="Times New Roman", size_pt=9.0, color_rgb=(60, 60, 60))


def add_body_paragraph(doc: Document, text: str, first_line_indent_pt: float = 21.0, space_after_pt: float = 3.0):
    """Add a 5-hao (10.5pt) SimSun + Times New Roman body paragraph with 2-char Chinese indent."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    pf.first_line_indent = Pt(first_line_indent_pt)
    pf.line_spacing = Pt(14.5)
    pf.space_before = Pt(0)
    pf.space_after = Pt(space_after_pt)
    add_rich_runs(p, text, cn_font="宋体", en_font="Times New Roman", size_pt=10.5)
    return p


def add_heading_1(doc: Document, num_str: str, title: str):
    """Level-1 heading: 4-hao (14pt) SimHei bold, Journal of Computers style."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(10)
    pf.space_after = Pt(4)
    pf.line_spacing = Pt(17)
    pf.keep_with_next = True
    r = p.add_run(f"{num_str}  {title}")
    set_run_font(r, cn_font="黑体", en_font="Times New Roman", size_pt=14.0, bold=True)
    return p


def add_heading_2(doc: Document, num_str: str, title: str):
    """Level-2 heading: 5-hao (10.5pt) SimHei bold."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(6)
    pf.space_after = Pt(2.5)
    pf.line_spacing = Pt(14.5)
    pf.keep_with_next = True
    r = p.add_run(f"{num_str}  {title}")
    set_run_font(r, cn_font="黑体", en_font="Times New Roman", size_pt=10.5, bold=True)
    return p


def add_heading_3(doc: Document, num_str: str, title: str):
    """Level-3 heading: 5-hao (10.5pt) SimSun bold."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(4)
    pf.space_after = Pt(2)
    pf.line_spacing = Pt(14.5)
    pf.keep_with_next = True
    r = p.add_run(f"{num_str}  {title}")
    set_run_font(r, cn_font="宋体", en_font="Times New Roman", size_pt=10.5, bold=True)
    return p


def add_omml_equation(doc: Document, omml_inner_xml: str, eq_num: str, col_width_cm: float = 8.15):
    """
    Insert a native editable Word OMML equation centered in a borderless 2-cell table
    with right-aligned equation number `(1)`, `(2)`, etc.
    """
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    # Remove all table borders
    tblPr = tbl._tbl.tblPr
    tblBorders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
    )
    tblPr.append(tblBorders)

    c0, c1 = tbl.rows[0].cells
    c0.width = Cm(col_width_cm - 1.05)
    c1.width = Cm(1.05)
    c0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    c1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Tight cell padding
    for c in (c0, c1):
        tcPr = c._tc.get_or_add_tcPr()
        tcMar = parse_xml(
            f'<w:tcMar {nsdecls("w")}>'
            '<w:top w:w="30" w:type="dxa"/><w:bottom w:w="30" w:type="dxa"/>'
            '<w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>'
            '</w:tcMar>'
        )
        tcPr.append(tcMar)

    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(2)
    p0.paragraph_format.space_after = Pt(2)

    omath_xml = (
        f'<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
        f'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f'{omml_inner_xml}</m:oMath>'
    )
    p0._p.append(parse_xml(omath_xml))

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_before = Pt(2)
    p1.paragraph_format.space_after = Pt(2)
    r_num = p1.add_run(f"({eq_num})")
    set_run_font(r_num, cn_font="宋体", en_font="Times New Roman", size_pt=10.0)


def omml_r(text: str, italic: bool = True, bold: bool = False) -> str:
    """Helper to emit a single OMML math run <m:r> with Cambria Math 10pt."""
    sty = "bi" if (bold and italic) else ("b" if bold else ("p" if not italic else "i"))
    esc = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return (
        f'<m:r><m:rPr><m:sty m:val="{sty}"/></m:rPr>'
        f'<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="20"/></w:rPr>'
        f'<m:t>{esc}</m:t></m:r>'
    )


def omml_frac(num_xml: str, den_xml: str) -> str:
    return f'<m:f><m:num>{num_xml}</m:num><m:den>{den_xml}</m:den></m:f>'


def omml_sub(base_xml: str, sub_xml: str) -> str:
    return f'<m:sSub><m:e>{base_xml}</m:e><m:sub>{sub_xml}</m:sub></m:sSub>'


def omml_sup(base_xml: str, sup_xml: str) -> str:
    return f'<m:sSup><m:e>{base_xml}</m:e><m:sup>{sup_xml}</m:sup></m:sSup>'


def omml_subsup(base_xml: str, sub_xml: str, sup_xml: str) -> str:
    return f'<m:sSubSup><m:e>{base_xml}</m:e><m:sub>{sub_xml}</m:sub><m:sup>{sup_xml}</m:sup></m:sSubSup>'


def omml_nary(sym: str, sub_xml: str, sup_xml: str, expr_xml: str) -> str:
    return (
        f'<m:nary><m:naryPr><m:chr m:val="{sym}"/><m:limLoc m:val="undOvr"/></m:naryPr>'
        f'<m:sub>{sub_xml}</m:sub><m:sup>{sup_xml}</m:sup><m:e>{expr_xml}</m:e></m:nary>'
    )


def add_three_line_table(
    doc: Document,
    title_cn: str,
    title_en: str,
    headers: list,
    rows: list,
    col_widths_cm: list = None,
    highlight_last_row: bool = True,
    font_pt: float = 8.5,
):
    """Add a 《计算机学报》 standard bilingual three-line academic table."""
    # Bilingual caption above table (supports rich subscript/italic markup)
    p_cn = doc.add_paragraph()
    p_cn.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cn.paragraph_format.space_before = Pt(10)
    p_cn.paragraph_format.space_after = Pt(1.5)
    p_cn.paragraph_format.keep_with_next = True
    add_rich_runs(p_cn, title_cn, cn_font="黑体", en_font="Times New Roman", size_pt=9.0, bold=True)

    p_en = doc.add_paragraph()
    p_en.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_en.paragraph_format.space_before = Pt(0)
    p_en.paragraph_format.space_after = Pt(3.5)
    p_en.paragraph_format.keep_with_next = True
    add_rich_runs(p_en, title_en, cn_font="宋体", en_font="Times New Roman", size_pt=8.5, bold=False)

    n_rows = len(rows) + 1
    n_cols = len(headers)
    tbl = doc.add_table(rows=n_rows, cols=n_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    # Clear default borders, add top 1.5pt (sz=12) and bottom 1.5pt (sz=12)
    tblPr = tbl._tbl.tblPr
    tblBorders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '<w:left w:val="none"/><w:right w:val="none"/>'
        '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
    )
    tblPr.append(tblBorders)

    # Header row with 0.5pt (sz=4) bottom rule
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

    for j, htext in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths_cm:
            cell.width = Cm(col_widths_cm[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        tcPr = cell._tc.get_or_add_tcPr()
        tcPr.append(parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '</w:tcBorders>'
        ))
        tcPr.append(parse_xml(
            f'<w:tcMar {nsdecls("w")}>'
            '<w:top w:w="55" w:type="dxa"/><w:bottom w:w="55" w:type="dxa"/>'
            '<w:left w:w="45" w:type="dxa"/><w:right w:w="45" w:type="dxa"/>'
            '</w:tcMar>'
        ))
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = Pt(11.5)
        add_rich_runs(p, str(htext), cn_font="黑体", en_font="Times New Roman", size_pt=font_pt, bold=True)

    # Data rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        is_last = (i == len(rows) - 1) and highlight_last_row
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if col_widths_cm:
                cell.width = Cm(col_widths_cm[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            tcPr = cell._tc.get_or_add_tcPr()
            if is_last:
                tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="F1F8E9"/>'))
            tcPr.append(parse_xml(
                f'<w:tcMar {nsdecls("w")}>'
                '<w:top w:w="40" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/>'
                '<w:left w:w="45" w:type="dxa"/><w:right w:w="45" w:type="dxa"/>'
                '</w:tcMar>'
            ))
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = Pt(11.5)
            txt = str(val)
            if txt.startswith("**") and txt.endswith("**"):
                r = p.add_run(txt[2:-2])
                set_run_font(r, cn_font="宋体", en_font="Times New Roman", size_pt=font_pt, bold=True)
            else:
                r = p.add_run(txt)
                set_run_font(r, cn_font="宋体", en_font="Times New Roman", size_pt=font_pt, bold=is_last)

    # Spacer paragraph after table
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    sp.paragraph_format.line_spacing = Pt(4)


def add_figure_block(doc: Document, img_path: str, width_cm: float, cap_cn: str, cap_en: str):
    """Insert a centered figure with bilingual Journal of Computers captions beneath it."""
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(img_path), width=Cm(width_cm))

    p_cn = doc.add_paragraph()
    p_cn.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cn.paragraph_format.space_before = Pt(1.5)
    p_cn.paragraph_format.space_after = Pt(1)
    p_cn.paragraph_format.keep_with_next = True
    add_rich_runs(p_cn, cap_cn, cn_font="宋体", en_font="Times New Roman", size_pt=9.0, bold=False)

    p_en = doc.add_paragraph()
    p_en.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_en.paragraph_format.space_before = Pt(0)
    p_en.paragraph_format.space_after = Pt(6)
    add_rich_runs(p_en, cap_en, cn_font="宋体", en_font="Times New Roman", size_pt=8.5, bold=False)
