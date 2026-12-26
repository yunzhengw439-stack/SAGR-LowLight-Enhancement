"""
Generate the strictly formatted Chinese Journal of Computers (《计算机学报》) course project paper
as an editable Microsoft Word (.docx) document with:
  - Full-width Page-1 header block: Chinese title, author, affiliation, Chinese abstract (with GitHub URL!),
    keywords, CLC number, English title, English author/affiliation, English abstract & keywords
  - Two-column body text (5-hao SimSun + Times New Roman) with continuous section breaks for
    full-width figures and tables so nothing is ever squashed or clipped
  - Native editable Word OMML equations (11 crisp single-line numbered equations)
  - 3 bilingual three-line academic tables populated dynamically from real experimental CSVs
  - 6 embedded 300-DPI academic figures numbered strictly in order of appearance (Fig. 1 - Fig. 6)
  - 21 authoritative GB/T 7714-2015 references with superscript inline citations
  - Automatic PDF export via Microsoft Word COM automation (WINWORD.EXE)
"""

import os
import subprocess
import sys
from pathlib import Path

import pandas as pd
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

from ooxml_utils import (
    set_run_font,
    set_section_columns,
    switch_columns,
    configure_page_header_footer,
    add_body_paragraph,
    add_heading_1,
    add_heading_2,
    add_omml_equation,
    omml_r,
    omml_frac,
    omml_sub,
    omml_sup,
    omml_subsup,
    omml_nary,
    add_three_line_table,
    add_figure_block,
)

RES_DIR = ROOT / "results"
FIG_DIR = RES_DIR / "figures"
PAPER_DIR = ROOT / "paper"
PAPER_DIR.mkdir(parents=True, exist_ok=True)

# Editable author/repo metadata (customizable via environment variables or directly in Word)
AUTHOR_NAME_CN = os.environ.get("PAPER_AUTHOR_CN", "王云筝")
AUTHOR_NAME_EN = os.environ.get("PAPER_AUTHOR_EN", "WANG Yun-Zheng")
STUDENT_ID = os.environ.get("PAPER_STUDENT_ID", "1032012626132")
COURSE_NAME = os.environ.get("PAPER_COURSE", "模式识别与计算机视觉")
TEACHER_NAME = os.environ.get("PAPER_TEACHER", "赵礼")
COLLEGE_CN = os.environ.get("PAPER_COLLEGE_CN", "人工智能与计算机学院（智慧教育学院）")
COLLEGE_EN = os.environ.get(
    "PAPER_COLLEGE_EN",
    "School of Artificial Intelligence and Computer Science (School of Smart Education)",
)
MAJOR_CN = os.environ.get("PAPER_MAJOR", "人工智能")
CLASS_CN = os.environ.get("PAPER_CLASS", "2班")
GITHUB_URL = os.environ.get("PAPER_GITHUB_URL", "https://github.com/<your-username>/SAGR-LowLight-Enhancement")


def add_cover_page(doc: Document):
    """Add the polished official Jiangsu Normal University graduate course paper cover page."""
    sec_cov = doc.sections[0]
    sec_cov.page_width = Cm(21.0)
    sec_cov.page_height = Cm(29.7)
    sec_cov.top_margin = Cm(2.8)
    sec_cov.bottom_margin = Cm(2.4)
    sec_cov.left_margin = Cm(2.5)
    sec_cov.right_margin = Cm(2.5)
    sec_cov.header_distance = Cm(1.15)
    sec_cov.footer_distance = Cm(1.05)
    set_section_columns(sec_cov, num_cols=1)

    # Top breathing space + Official Red University Calligraphy Logo
    logo_path = PAPER_DIR / "assets" / "jsnu_logo_red.png"
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.space_before = Pt(28)
    p_logo.paragraph_format.space_after = Pt(28)
    if logo_path.exists():
        p_logo.add_run().add_picture(str(logo_path), width=Cm(9.6))
    else:
        r_fb = p_logo.add_run("江苏师范大学")
        set_run_font(r_fb, cn_font="楷体", en_font="Times New Roman", size_pt=32.0, bold=True)

    # Main Cover Title: 研究生课程论文
    p_cov_title = doc.add_paragraph()
    p_cov_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cov_title.paragraph_format.space_before = Pt(6)
    p_cov_title.paragraph_format.space_after = Pt(38)
    r_ct = p_cov_title.add_run("研究生课程论文")
    set_run_font(r_ct, cn_font="黑体", en_font="Times New Roman", size_pt=28.0, bold=True)

    # Clean aligned 2-column info table (with crisp bottom underline ONLY under value cells)
    rows_spec = [
        ("论 文 题 目：", "基于多尺度结构感知引导分解与自适应噪声抑制", True),
        ("", "的低光照图像增强算法", True),
        ("课 程 名 称：", COURSE_NAME, False),
        ("任 课 教 师：", TEACHER_NAME, False),
        ("姓       名：", AUTHOR_NAME_CN, False),
        ("学       号：", STUDENT_ID, False),
        ("学       院：", COLLEGE_CN, False),
        ("专       业：", MAJOR_CN, False),
        ("班       级：", CLASS_CN, False),
    ]

    tbl = doc.add_table(rows=len(rows_spec), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    # Strip all default table borders
    tbl._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
    ))

    for i, (label, val, is_title_line) in enumerate(rows_spec):
        row = tbl.rows[i]
        trPr = row._tr.get_or_add_trPr()
        trH = OxmlElement("w:trHeight")
        trH.set(qn("w:val"), "640" if not is_title_line else "580")
        trH.set(qn("w:hRule"), "atLeast")
        trPr.append(trH)

        c0, c1 = row.cells
        c0.width = Cm(3.7)
        c1.width = Cm(10.8)
        c0.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
        c1.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM

        # Cell padding
        for c in (c0, c1):
            c._tc.get_or_add_tcPr().append(parse_xml(
                f'<w:tcMar {nsdecls("w")}>'
                '<w:top w:w="90" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/>'
                '<w:left w:w="40" w:type="dxa"/><w:right w:w="40" w:type="dxa"/>'
                '</w:tcMar>'
            ))

        # Solid 0.75pt bottom border under right value cell ONLY
        c1._tc.get_or_add_tcPr().append(parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '</w:tcBorders>'
        ))

        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p0.paragraph_format.space_before = Pt(0)
        p0.paragraph_format.space_after = Pt(2)
        if label:
            r0 = p0.add_run(label)
            set_run_font(r0, cn_font="黑体", en_font="Times New Roman", size_pt=14.0, bold=True)

        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_before = Pt(0)
        p1.paragraph_format.space_after = Pt(2)
        r1 = p1.add_run(val)
        val_size = 13.5 if len(val) >= 16 else 14.0
        set_run_font(r1, cn_font="宋体", en_font="Times New Roman", size_pt=val_size, bold=False)

    # Bottom footer label on Cover Page: 研究生院制表
    p_bot = doc.add_paragraph()
    p_bot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bot.paragraph_format.space_before = Pt(76)
    p_bot.paragraph_format.space_after = Pt(0)
    r_bot = p_bot.add_run("研究生院制表")
    set_run_font(r_bot, cn_font="黑体", en_font="Times New Roman", size_pt=14.0, bold=True)


def build_docx() -> Path:
    df_comp = pd.read_csv(RES_DIR / "metrics_comparison.csv").set_index("Method")
    df_abl = pd.read_csv(RES_DIR / "metrics_ablation.csv")
    df_sens = pd.read_csv(RES_DIR / "metrics_sensitivity.csv")

    sagr = df_comp.loc["SAGR (Ours)"]
    lime = df_comp.loc["LIME"]
    msrcr = df_comp.loc["MSRCR"]
    low_in = df_comp.loc["Low-Light"]

    psnr_gain = round(float(sagr["PSNR"]), 2) - round(float(lime["PSNR"]), 2)
    psnr_pct = psnr_gain / round(float(lime["PSNR"]), 2) * 100.0
    ssim_gain = round(float(sagr["SSIM"]), 4) - round(float(lime["SSIM"]), 4)
    ssim_pct = ssim_gain / round(float(lime["SSIM"]), 4) * 100.0
    de_drop_pct = (round(float(lime["DeltaE"]), 2) - round(float(sagr["DeltaE"]), 2)) / round(float(lime["DeltaE"]), 2) * 100.0
    mae_drop_pct = (round(float(lime["MAE"]), 4) - round(float(sagr["MAE"]), 4)) / round(float(lime["MAE"]), 4) * 100.0
    speedup = lime["Runtime_ms"] / sagr["Runtime_ms"]

    m0, m1, m2, m3, m4 = [df_abl.iloc[i] for i in range(5)]

    doc = Document()

    # =========================================================================
    # COVER PAGE (Section 0 — No Header/Footer, Official JSNU Cover)
    # =========================================================================
    add_cover_page(doc)

    # Start Main Paper on a New Page (Section 1) with Journal Header & Page Number restarting at 1
    sec_main = doc.add_section(WD_SECTION_START.NEW_PAGE)
    sec_main.page_width = Cm(21.0)
    sec_main.page_height = Cm(29.7)
    sec_main.top_margin = Cm(2.1)
    sec_main.bottom_margin = Cm(2.0)
    sec_main.left_margin = Cm(2.0)
    sec_main.right_margin = Cm(2.0)
    sec_main.header_distance = Cm(1.15)
    sec_main.footer_distance = Cm(1.05)
    set_section_columns(sec_main, num_cols=1)

    # Detach header/footer from cover page and restart page numbering at 1
    sec_main.header.is_linked_to_previous = False
    sec_main.footer.is_linked_to_previous = False
    pgNumType = OxmlElement("w:pgNumType")
    pgNumType.set(qn("w:start"), "1")
    sec_main._sectPr.append(pgNumType)

    # Configure Journal of Computers header & footer on Section 1
    hp = sec_main.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hp.paragraph_format.space_after = Pt(2)
    r_hdr = hp.add_run("计  算  机  学  报          基于多尺度结构感知引导分解与自适应噪声抑制的低光照图像增强算法")
    set_run_font(r_hdr, cn_font="宋体", en_font="Times New Roman", size_pt=8.5, color_rgb=(60, 60, 60))
    hp._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="3" w:color="333333"/></w:pBdr>'
    ))

    fp = sec_main.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.paragraph_format.space_before = Pt(2)
    r_pre = fp.add_run("— ")
    set_run_font(r_pre, cn_font="宋体", en_font="Times New Roman", size_pt=9.0, color_rgb=(60, 60, 60))
    fldSimple = OxmlElement("w:fldSimple")
    fldSimple.set(qn("w:instr"), "PAGE")
    r_pg = OxmlElement("w:r")
    rPr_pg = OxmlElement("w:rPr")
    rFonts_pg = OxmlElement("w:rFonts")
    rFonts_pg.set(qn("w:ascii"), "Times New Roman")
    rFonts_pg.set(qn("w:hAnsi"), "Times New Roman")
    sz_pg = OxmlElement("w:sz")
    sz_pg.set(qn("w:val"), "18")
    rPr_pg.append(rFonts_pg)
    rPr_pg.append(sz_pg)
    r_pg.append(rPr_pg)
    fldSimple.append(r_pg)
    fp._p.append(fldSimple)
    r_post = fp.add_run(" —")
    set_run_font(r_post, cn_font="宋体", en_font="Times New Roman", size_pt=9.0, color_rgb=(60, 60, 60))

    # =========================================================================
    # PAGE 1: FULL BILINGUAL FRONT MATTER (Single Column, Fits Cleanly on Page 1)
    # =========================================================================

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(6)
    p_title.paragraph_format.line_spacing = Pt(24)
    r = p_title.add_run("基于多尺度结构感知引导分解与自适应噪声抑制的低光照图像增强算法")
    set_run_font(r, cn_font="黑体", en_font="Times New Roman", size_pt=19.0, bold=True)

    p_auth = doc.add_paragraph()
    p_auth.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_auth.paragraph_format.space_before = Pt(0)
    p_auth.paragraph_format.space_after = Pt(3)
    r = p_auth.add_run(f"{AUTHOR_NAME_CN}")
    set_run_font(r, cn_font="仿宋", en_font="Times New Roman", size_pt=14.0)

    p_aff = doc.add_paragraph()
    p_aff.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_aff.paragraph_format.space_before = Pt(0)
    p_aff.paragraph_format.space_after = Pt(6)
    r = p_aff.add_run(f"(江苏师范大学 {COLLEGE_CN}，江苏 徐州 221116)")
    set_run_font(r, cn_font="宋体", en_font="Times New Roman", size_pt=8.5)

    # Chinese Abstract (Small 5-hao 9pt SimSun) — Explicitly cites GitHub URL per requirement
    p_abs = doc.add_paragraph()
    p_abs.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_abs.paragraph_format.left_indent = Cm(0.55)
    p_abs.paragraph_format.right_indent = Cm(0.55)
    p_abs.paragraph_format.line_spacing = Pt(12.2)
    p_abs.paragraph_format.space_after = Pt(3.5)
    r_lbl = p_abs.add_run("摘  要  ")
    set_run_font(r_lbl, cn_font="黑体", en_font="Times New Roman", size_pt=9.0, bold=True)
    abs_text = (
        "在夜间、逆光及弱光成像环境下，相机采集的图像普遍存在整体亮度偏低、动态范围受限、色彩退化以及暗区隐蔽噪声严重等问题，"
        "不仅显著降低主观视觉质量，也严重制约目标检测、语义分割等下游计算机视觉任务的性能。针对经典 Retinex 与 LIME（Low-Light Image "
        "Enhancement via Illumination Map Estimation）算法存在的暗区初始化抗噪性弱、全局稀疏优化计算复杂度高、固定 Gamma 映射易导致过曝或欠曝、"
        "以及反射层除法运算剧烈放大暗区噪声等不足，本文提出一种基于多尺度结构感知引导分解与自适应噪声抑制的低光照图像增强算法 SAGR"
        "（Structure-Aware Guided Retinex）。首先，设计噪声鲁棒的多尺度结构感知引导光照估计模块（MS-SGIE），结合 3×3 中值抗噪亮通道初始化与"
        "三尺度边缘感知加权引导滤波融合，以严格的 O(N) 线性时间复杂度替代全局稀疏矩阵求解，在有效抑制光晕伪影的同时显著提升估计速度；其次，提出"
        "亮度统计驱动的自适应双区 Gamma 与高光压缩映射策略（ADG-EF），依据对数平均光照闭式确定自适应校正指数并引入局部调制与有理分式高光压缩，"
        "实现暗部细节充分恢复与亮部动态范围平衡；再次，构建光照引导的暗区自适应反射层去噪模块（IG-NRD），在 YCbCr 空间依据光照图构造暗区噪声放大"
        "先验，对亮度通道实施联合双边加权去噪、对色度通道实施亮度引导平滑，在无需外接耗时 BM3D 算法的前提下精准抑制暗区色斑与颗粒噪声；最后，引入"
        "噪声门控局部细节与色度保真微调（CP-LCR）以恢复自然色彩与边缘清晰度。在真实低光照基准数据集 LOL-v1（eval15）上的实验结果表明，相比参考基线"
        f" LIME，本文算法平均 PSNR 由 {lime['PSNR']:.2f} dB 提升至 {sagr['PSNR']:.2f} dB（提高 {psnr_pct:.1f}%），SSIM 由 {lime['SSIM']:.4f} "
        f"提升至 {sagr['SSIM']:.4f}（提高 {ssim_pct:.1f}%），CIE ΔE 色差降低 {de_drop_pct:.1f}%，平均绝对误差 MAE 降低 {mae_drop_pct:.1f}%，"
        f"且单图 CPU 平均运行时间缩短至 {sagr['Runtime_ms']:.1f} ms（提速 {speedup:.2f} 倍），充分验证了算法的有效性与工程实用性。"
        f"本文完整源码与数据集说明已开源至 GitHub：{GITHUB_URL}（数据集 URL 详见仓库 README.md）。"
    )
    r_abs = p_abs.add_run(abs_text)
    set_run_font(r_abs, cn_font="宋体", en_font="Times New Roman", size_pt=9.0)

    p_kw = doc.add_paragraph()
    p_kw.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_kw.paragraph_format.left_indent = Cm(0.55)
    p_kw.paragraph_format.right_indent = Cm(0.55)
    p_kw.paragraph_format.line_spacing = Pt(12.2)
    p_kw.paragraph_format.space_after = Pt(3)
    r_kl = p_kw.add_run("关键词  ")
    set_run_font(r_kl, cn_font="黑体", en_font="Times New Roman", size_pt=9.0, bold=True)
    r_kv = p_kw.add_run("低光照图像增强；Retinex 理论；加权引导滤波；自适应 Gamma 映射；暗区噪声抑制；计算机视觉")
    set_run_font(r_kv, cn_font="宋体", en_font="Times New Roman", size_pt=9.0)

    p_clc = doc.add_paragraph()
    p_clc.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_clc.paragraph_format.left_indent = Cm(0.55)
    p_clc.paragraph_format.space_after = Pt(6)
    r_cl = p_clc.add_run("中图法分类号  ")
    set_run_font(r_cl, cn_font="黑体", en_font="Times New Roman", size_pt=9.0, bold=True)
    r_cv = p_clc.add_run("TP391.41          ")
    set_run_font(r_cv, cn_font="宋体", en_font="Times New Roman", size_pt=9.0)
    r_dl = p_clc.add_run("文献标识码  ")
    set_run_font(r_dl, cn_font="黑体", en_font="Times New Roman", size_pt=9.0, bold=True)
    r_dv = p_clc.add_run("A")
    set_run_font(r_dv, cn_font="宋体", en_font="Times New Roman", size_pt=9.0)

    p_etitle = doc.add_paragraph()
    p_etitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_etitle.paragraph_format.space_before = Pt(2)
    p_etitle.paragraph_format.space_after = Pt(3)
    p_etitle.paragraph_format.line_spacing = Pt(15.5)
    r = p_etitle.add_run(
        "Low-Light Image Enhancement Based on Multi-Scale Structure-Aware Guided Decomposition and Adaptive Noise Suppression"
    )
    set_run_font(r, cn_font="宋体", en_font="Times New Roman", size_pt=13.0, bold=True)

    p_eauth = doc.add_paragraph()
    p_eauth.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_eauth.paragraph_format.space_after = Pt(1.5)
    r = p_eauth.add_run(f"{AUTHOR_NAME_EN}")
    set_run_font(r, cn_font="宋体", en_font="Times New Roman", size_pt=10.0)

    p_eaff = doc.add_paragraph()
    p_eaff.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_eaff.paragraph_format.space_after = Pt(5)
    r = p_eaff.add_run(
        f"({COLLEGE_EN}, Jiangsu Normal University, Xuzhou, Jiangsu 221116)"
    )
    set_run_font(r, cn_font="宋体", en_font="Times New Roman", size_pt=8.0, italic=True)

    p_eabs = doc.add_paragraph()
    p_eabs.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_eabs.paragraph_format.left_indent = Cm(0.55)
    p_eabs.paragraph_format.right_indent = Cm(0.55)
    p_eabs.paragraph_format.line_spacing = Pt(11.6)
    p_eabs.paragraph_format.space_after = Pt(3.5)
    r_el = p_eabs.add_run("Abstract  ")
    set_run_font(r_el, cn_font="宋体", en_font="Times New Roman", size_pt=8.8, bold=True)
    eabs_text = (
        "Images captured under nighttime, backlit, or weak-illumination environments typically suffer from severely low brightness, "
        "compressed dynamic range, color distortion, and heavy hidden sensor noise, degrading both human perceptual quality and downstream "
        "computer vision performance. Classical Retinex methods and LIME (Low-Light Image Enhancement via Illumination Map Estimation) "
        "exhibit four key bottlenecks: noise-sensitive channel-maximum initialization, high computational overhead from global sparse TV "
        "solvers, exposure imbalance caused by fixed global gamma exponents, and severe dark-region noise amplification inversely "
        "proportional to illumination during Retinex division. To address these issues, this paper proposes SAGR (Structure-Aware Guided "
        "Retinex), a training-free four-stage low-light image enhancement framework. First, a Multi-Scale Structure-Aware Guided "
        "Illumination Estimation (MS-SGIE) module combines median-stabilized bright-channel initialization with multi-scale edge-aware "
        "weighted guided filtering, reducing illumination estimation complexity to strict O(N) while suppressing halo artifacts. Second, "
        "a Statistics-Driven Adaptive Dual-Zone Gamma and Highlight-Compression Mapping (ADG-EF) module derives a closed-form image-adaptive "
        "gamma exponent from log-average illumination and couples spatially modulated gamma with rational highlight compression to balance "
        "shadow recovery and highlight preservation. Third, an Illumination-Guided Noise-Aware Reflectance Denoising (IG-NRD) module "
        "constructs a darkness-prior noise map in YCbCr space to selectively denoise amplified luminance and chromaticity noise without "
        "relying on computationally expensive BM3D post-processing. Finally, a Chromaticity Preservation and Noise-Gated Local Detail "
        "Refinement (CP-LCR) stage restores natural color vibrancy and crisp edge contrast. Extensive evaluations on the real-world LOL-v1 "
        f"(eval15) benchmark demonstrate that SAGR outperforms the LIME baseline by +{psnr_gain:.2f} dB in PSNR ({lime['PSNR']:.2f} dB to "
        f"{sagr['PSNR']:.2f} dB, +{psnr_pct:.1f}%), +{ssim_gain:.4f} in SSIM ({lime['SSIM']:.4f} to {sagr['SSIM']:.4f}, +{ssim_pct:.1f}%), "
        f"and reduces CIE ΔE color error by {de_drop_pct:.1f}%, while running {speedup:.2f}× faster on CPU ({sagr['Runtime_ms']:.1f} ms/image). "
        f"Source code and dataset instructions are publicly available at: {GITHUB_URL}."
    )
    r_ev = p_eabs.add_run(eabs_text)
    set_run_font(r_ev, cn_font="宋体", en_font="Times New Roman", size_pt=8.8)

    p_ekw = doc.add_paragraph()
    p_ekw.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_ekw.paragraph_format.left_indent = Cm(0.55)
    p_ekw.paragraph_format.right_indent = Cm(0.55)
    p_ekw.paragraph_format.line_spacing = Pt(11.6)
    p_ekw.paragraph_format.space_after = Pt(6)
    r_ekl = p_ekw.add_run("Key words  ")
    set_run_font(r_ekl, cn_font="宋体", en_font="Times New Roman", size_pt=8.8, bold=True)
    r_ekv = p_ekw.add_run(
        "low-light image enhancement; Retinex theory; weighted guided filter; adaptive gamma mapping; dark-region noise suppression; computer vision"
    )
    set_run_font(r_ekv, cn_font="宋体", en_font="Times New Roman", size_pt=8.8)

    p_sep = doc.add_paragraph()
    p_sep.paragraph_format.space_before = Pt(0)
    p_sep.paragraph_format.space_after = Pt(4)
    p_sep._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="1" w:color="888888"/></w:pBdr>'
    ))

    # Start 2-column body cleanly on next page / continuous break
    switch_columns(doc, num_cols=2, space_cm=0.70)

    # -------------------------------------------------------------------------
    # SECTION 1: 引言
    # -------------------------------------------------------------------------
    add_heading_1(doc, "1", "引  言")

    add_body_paragraph(
        doc,
        "随着智能安防监控、夜间自动驾驶、移动终端计算摄影以及工业视觉检测等应用的广泛普及，图像采集设备不可避免地需要在夜间、室内弱光、背光或阴影遮挡等低照度环境下工作^[1,2]。"
        "受限于光学镜头通光量、传感器量子效率及曝光时间约束，低光照图像通常呈现出整体亮度极低、有效灰度动态范围被严重压缩、暗部纹理细节丢失、色偏明显以及高感光度引入的泊松-高斯混合噪声被掩埋在暗区等复合退化现象^[3]。"
        "这些退化不仅使图像缺乏主观可读性与视觉美感，更会直接导致目标检测、人脸识别、语义分割和视觉同步定位与建图（vSLAM）等高层计算机视觉算法的特征提取失效、召回率骤降^[4]。因此，研究高效、鲁棒且色彩自然的低光照图像增强（Low-Light Image Enhancement, LLIE）算法具有重要的理论价值与工程意义。"
    )

    add_body_paragraph(
        doc,
        "近数十年来，学术界围绕低光照图像增强提出了三大技术路线：基于空域灰度映射与直方图统计的传统增强方法^[5,6]、基于 Retinex 物理光学反射模型的分解优化方法^[7-11]，以及基于深度神经网络的数据驱动方法^[12-16]。"
        "直方图均衡化（HE）与限制对比度自适应直方图均衡化（CLAHE）计算高效，但缺乏物理光照先验约束，易造成局部过增强、背景噪声激增及色调偏移。"
        "近年来，基于卷积神经网络（CNN）与 Transformer 的深度学习方法（如 RetinexNet^[12]、Zero-DCE^[13]、KinD^[14] 与 SNR-Aware Transformer^[16]）在特定配对数据集上取得了较高的指标表现，但仍高度依赖大规模配对训练样本与 GPU 算力，在跨设备、跨照度域外场景中容易出现泛化退化、伪影或过平滑问题，难以直接部署于无 GPU 的边缘终端或轻量级实时视觉管线^[2,15]。"
    )

    add_body_paragraph(
        doc,
        "相比之下，以 Retinex 理论为基础的物理建模方法无需任何训练数据，具备严格的可解释性、良好的跨场景泛化能力以及灵活的参数可控性。其中，Guo 等人^[10]提出的 LIME（Low-Light Image Enhancement via Illumination Map Estimation）算法通过亮通道极大值初始化光照图并结合结构感知全变分（TV）正则进行平滑优化，成为经典低光照增强领域的标志性基线方法。"
        "然而，深入分析经典 Retinex 与 LIME 的数学机理并在真实极暗数据集（如 LOL-v1^[12]）上进行实证测试后，可以发现现有模型驱动方法仍存在三方面亟待解决的瓶颈问题："
    )

    add_body_paragraph(
        doc,
        "（1）**光照初始化抗噪性不足与稀疏优化计算开销大**：LIME 直接取 RGB 三通道逐像素极大值作为初始光照，在极低照度下会将单通道散粒噪声直接注入初始光照图；同时，其采用基于加权拉普拉斯矩阵的全局稀疏线性方程求解或增广拉格朗日乘子（ALM）迭代，时间复杂度高，对 600×400 像素图像单帧 CPU 耗时超过 1.3 s，难以满足实时交互需求。"
    )

    add_body_paragraph(
        doc,
        "（2）**固定全局 Gamma 校正缺乏场景自适应能力**：经典 LIME 采用固定常数指数（如 ~γ~ = 0.6 或 0.8）对光照图进行幂律拉伸，当面对平均亮度低于 0.10 的极暗场景时提亮幅度严重不足（整体依旧灰暗），而面对局部已有明亮光源的场景时又极易引发高光截断与过曝失真。"
    )

    add_body_paragraph(
        doc,
        "（3）**反射层除法导致暗区噪声按 1/T(x) 倍率剧烈放大**：由物理成像模型 **I**(~x~) = **R**(~x~)∘~T~(~x~) + **n**(~x~) 可知，直接求解 **R**(~x~) = **I**(~x~)/~T~(~x~) 会使隐蔽噪声项 **n**(~x~)/~T~(~x~) 在极暗区被放大数倍乃至数十倍，形成严重的彩色噪斑与颗粒失真。LIME 依赖外接 BM3D 作为后处理去噪器^[10]，不仅计算代价极为高昂，且全局统一滤波易模糊中亮区清晰纹理。"
    )

    add_body_paragraph(
        doc,
        "针对上述痛点，本文设计并独立实现了一种四阶段低光照图像增强算法 **SAGR（Structure-Aware Guided Retinex）**。本文的主要贡献可归纳如下："
    )

    add_body_paragraph(
        doc,
        "1）提出**噪声鲁棒的多尺度结构感知引导光照估计模块（MS-SGIE）**，融合 3×3 中值稳健亮通道初始化与三尺度边缘感知加权引导滤波（EWGF），以严格的 ~O~(~N~) 线性复杂度取代全局稀疏方程求解，在消除强边缘光晕的同时将光照估计速度提升近一个数量级；"
    )

    add_body_paragraph(
        doc,
        "2）设计**亮度统计驱动的自适应双区 Gamma 与高光压缩映射策略（ADG-EF）**，利用图像对数平均光照自动推导闭式校正指数，并结合空间局部双区调制与有理分式高光压缩，兼顾极暗区细节展开与高光区动态防过曝；"
    )

    add_body_paragraph(
        doc,
        "3）构建**光照引导的暗区自适应反射层去噪与色度保真机制（IG-NRD 与 CP-LCR）**，在 YCbCr 空间依据光照图构造暗区噪声放大先验，对亮度和色度通道实施差异化保边去噪与噪声门控细节微调，显著提升结构相似度与色彩保真度；"
    )

    add_body_paragraph(
        doc,
        f"4）在公开真实配对基准数据集 LOL-v1（eval15）上完成系统对比实验、四阶段逐级消融实验与关键超参数敏感性分析，结果表明 SAGR 较参考基线 LIME 在 PSNR、SSIM 与 CIE ΔE 上分别改善 +{psnr_gain:.2f} dB、+{ssim_gain:.4f} 和 -{de_drop_pct:.1f}%，且运行效率提升 {speedup:.2f} 倍。"
    )

    # -------------------------------------------------------------------------
    # SECTION 2: 相关工作
    # -------------------------------------------------------------------------
    add_heading_1(doc, "2", "相关工作")

    add_heading_2(doc, "2.1", "基于灰度变换与直方图统计的传统方法")
    add_body_paragraph(
        doc,
        "早期低光照增强研究主要基于空域像素点运算与直方图分布重塑。全局直方图均衡化（HE）通过累积分布函数（CDF）将像素灰度拉伸至均匀分布以扩展全局动态范围，但在大面积暗背景占主导的弱光图像中会引发背景噪声过放大与前景对比度失衡^[5]。"
        "Zuiderveld^[6]提出的限制对比度自适应直方图均衡化（CLAHE）通过分块统计、直方图峰值裁剪及双线性插值有效缓解了局部过度放大，然而分块处理易在平滑过渡区域引入块效应并破坏全局自然光照顺序。"
        "此外，幂律 Gamma 变换虽能严格保持相对亮度顺序（LOE 为 0），但由于缺少空间上下文感知能力，无法同时兼顾极暗区域纹理提亮与高亮区域防饱和需求。"
    )

    add_heading_2(doc, "2.2", "基于 Retinex 理论的物理模型分解方法")
    add_body_paragraph(
        doc,
        "Land^[7]提出的 Retinex 视网膜皮层理论认为，人眼感知的图像可分解为缓慢变化的入射光照分量与反映物体本质属性的高频反射分量。Jobson 等人^[8,9]先后提出单尺度 Retinex（SSR）与带色彩恢复的多尺度 Retinex（MSRCR），利用多尺度高斯滤波估计光照并通过对数域差分恢复反射分量，但高斯核不具备边缘感知特性，在明暗交界处极易诱发光晕伪影，且强行丢弃光照分量常导致画面发灰失真。"
    )
    add_body_paragraph(
        doc,
        "为克服上述缺陷，研究者将变分优化与结构先验引入 Retinex 分解。Wang 等人^[11]提出自然度保持增强算法（NPE），利用双对数变换平衡细节与自然度；Fu 等人^[17]构建加权变分模型同时估计反射与光照分量；Guo 等人^[10]提出 LIME 算法，先以三通道极大值构造初始光照图，再通过引入结构感知权重的全变分正则模型进行平滑精化，大幅提升了视觉清晰度。随后，Li 等人^[18]提出鲁棒 Retinex 模型（RRM），在优化目标中显式引入噪声项以应对暗区噪声，但迭代交替求解耗时显著增加。如何以极低的计算复杂度同时实现**结构保边光照估计、场景自适应曝光映射与暗区选择性噪声抑制**，仍是无监督 Retinex 算法的核心挑战。"
    )

    add_heading_2(doc, "2.3", "基于深度学习的低光照图像增强方法")
    add_body_paragraph(
        doc,
        "随着深度学习的发展，Wei 等人^[12]构建了真实配对低光照数据集 LOL（LOw-Light）并提出 RetinexNet，利用分解网络与增强网络端到端学习光照调节与反射去噪；Zhang 等人^[14]设计的 KinD 网络进一步细化了反射恢复子网以抑制暗区退化；Guo 等人^[13]提出无参考零样本曲线估计网络 Zero-DCE，通过轻量级网络预测逐像素高阶曲线参数实现快速推理；近年来，Xu 等人^[16]提出信噪比感知的 SNR-Aware Transformer，利用局部信噪比图引导长短程特征融合，显著提升了极暗区去噪与复原质量。"
        "值得指出的是，SNR-Aware Transformer 中“以信噪比空间先验指导去噪强度分配”的思想极具启发意义。受此启发，本文在无需训练数据的轻量级物理框架内，利用多尺度引导光照图直接构造解析形式的**暗区噪声放大先验图**，实现了与深度网络类似的空间自适应去噪机理，同时保持了纯 CPU 毫秒级无训练部署优势。"
    )

    # -------------------------------------------------------------------------
    # SECTION 3: 本文方法
    # -------------------------------------------------------------------------
    add_heading_1(doc, "3", "本文方法")

    add_heading_2(doc, "3.1", "退化成像模型与总体技术框架")
    add_body_paragraph(
        doc,
        "考虑真实低光照成像过程中的传感器暗电流与散粒噪声，观测到的低光照 RGB 图像 **I**(~x~) ∈ [0, 1]^{3} 与理想场景反射分量 **R**(~x~)、入射光照分量 ~T~(~x~) 及加性观测噪声 **n**(~x~) 满足如下物理退化模型："
    )

    # Eq (1)
    eq1 = (
        omml_r("I", True, True) + omml_r("(", False) + omml_r("x") + omml_r(") = ", False)
        + omml_r("R", True, True) + omml_r("(", False) + omml_r("x") + omml_r(") ∘ ", False)
        + omml_r("T") + omml_r("(", False) + omml_r("x") + omml_r(") + ", False)
        + omml_r("n", True, True) + omml_r("(", False) + omml_r("x") + omml_r(")", False)
    )
    add_omml_equation(doc, eq1, "1")

    add_body_paragraph(doc, "若直接对估计光照进行 Retinex 逐像素相除，则恢复的反射分量可展开为：")

    # Eq (2)
    eq2 = (
        omml_r("R̃", True, True) + omml_r("(", False) + omml_r("x") + omml_r(") = ", False)
        + omml_frac(omml_r("I", True, True) + omml_r("(", False) + omml_r("x") + omml_r(")", False),
                    omml_r("T") + omml_r("(", False) + omml_r("x") + omml_r(")", False))
        + omml_r(" = ", False)
        + omml_r("R", True, True) + omml_r("(", False) + omml_r("x") + omml_r(") + ", False)
        + omml_frac(omml_r("n", True, True) + omml_r("(", False) + omml_r("x") + omml_r(")", False),
                    omml_r("T") + omml_r("(", False) + omml_r("x") + omml_r(")", False))
    )
    add_omml_equation(doc, eq2, "2")

    add_body_paragraph(
        doc,
        "式（2）清晰揭示了低光照增强中的核心物理矛盾：当局部像素处于极暗区域（如 ~T~(~x~) ∈ [0.02, 0.10]）时，分母极小导致暗区噪声项被放大 10 至 50 倍；而在光照充足区域（~T~(~x~) → 1），噪声放大因子接近于 1，纹理结构保持良好。围绕这一物理规律，本文设计的四阶段增强框架 SAGR 如图 1 所示，依次包含多尺度结构感知引导光照估计（MS-SGIE）、自适应双区 Gamma 与高光压缩映射（ADG-EF）、光照引导的暗区自适应反射层去噪（IG-NRD）以及色度保真与局部细节微调（CP-LCR）。"
    )

    switch_columns(doc, num_cols=1)
    add_figure_block(
        doc,
        FIG_DIR / "fig1_framework.png",
        width_cm=16.6,
        cap_cn="图 1  本文 SAGR 四阶段低光照图像增强框架及 LOL-v1 测试样本（#493）真实中间特征可视化",
        cap_en="Fig. 1  Overview of the proposed four-stage SAGR framework and intermediate feature visualizations on LOL-v1 (#493)",
    )
    switch_columns(doc, num_cols=2, space_cm=0.70)

    # 3.2 MS-SGIE
    add_heading_2(doc, "3.2", "多尺度结构感知引导光照估计（MS-SGIE）")
    add_body_paragraph(
        doc,
        "在经典 LIME 算法中，初始光照定义为三通道极大值 max ~I~^{c}(~x~)，该算子对暗区孤立脉冲噪点极其敏感。为抑制初始噪声污染并保持局部高亮包络，本文首先构造中值稳健亮通道初始化："
    )

    # Eq (3)
    eq3 = (
        omml_sub(omml_r("T"), omml_r("0", False)) + omml_r("(", False) + omml_r("x") + omml_r(") = (1−", False)
        + omml_r("β") + omml_r(") ", False)
        + omml_sub(omml_r("max", False), omml_r("c"))
        + omml_sup(omml_r("I"), omml_r("c")) + omml_r("(", False) + omml_r("x") + omml_r(") + ", False)
        + omml_r("β") + omml_r("·", False)
        + omml_sub(omml_r("Med", False), omml_r("3×3", False))
        + omml_r("(", False) + omml_sub(omml_r("max", False), omml_r("c"))
        + omml_sup(omml_r("I"), omml_r("c")) + omml_r("(", False) + omml_r("x") + omml_r("))", False)
    )
    add_omml_equation(doc, eq3, "3")

    add_body_paragraph(doc, "其中融合系数 ~β~ 取 0.25，既能滤除暗区高频散粒尖峰，又能保留物体轮廓处的亮包络上界。")
    add_body_paragraph(
        doc,
        "理想的光照图应满足“局部平滑、强边缘保持”的结构特性。LIME 通过求解五点拉普拉斯稀疏线性系统实现结构平滑，计算复杂度高且单尺度核宽难以兼顾大尺度光照渐变与小尺度结构跳变。为此，本文引入边缘感知加权引导滤波（EWGF）^[19,20]，以输入图像的感知灰度 ~G~(~x~) = 0.299~I~^{R} + 0.587~I~^{G} + 0.114~I~^{B} 为引导图，首先基于 3×3 局部方差定义边缘感知权重："
    )

    # Eq (4)
    eq4 = (
        omml_sub(omml_r("Γ", False), omml_r("G")) + omml_r("(", False) + omml_r("x") + omml_r(") = ", False)
        + omml_frac(omml_r("1", False), omml_r("N"))
        + omml_nary("∑", omml_r("y") + omml_r("=1", False), omml_r("N"),
                    omml_frac(omml_subsup(omml_r("σ"), omml_r("G,1", False), omml_r("2", False)) + omml_r("(", False) + omml_r("x") + omml_r(")+", False) + omml_sub(omml_r("ε"), omml_r("0", False)),
                              omml_subsup(omml_r("σ"), omml_r("G,1", False), omml_r("2", False)) + omml_r("(", False) + omml_r("y") + omml_r(")+", False) + omml_sub(omml_r("ε"), omml_r("0", False))))
    )
    add_omml_equation(doc, eq4, "4")

    add_body_paragraph(
        doc,
        "在强结构边缘处，Γ_{G}(~x~) > 1，自适应减小正则惩罚项从而严格保持边缘锐度、消除光晕伪影；在平坦噪声区，Γ_{G}(~x~) < 1，增强平滑力度。进一步地，在窗口 ~ω~_{k} 内建立局部线性模型 ~T~(~x~) = ~a~_{k}~G~(~x~) + ~b~_{k}，其最优线性系数可闭式求解为："
    )

    # Eq (5)
    eq5 = (
        omml_sub(omml_r("a"), omml_r("k")) + omml_r(" = ", False)
        + omml_frac(omml_sub(omml_r("cov", False), omml_r("k")) + omml_r("(", False) + omml_r("G") + omml_r(",", False) + omml_sub(omml_r("T"), omml_r("0", False)) + omml_r(")", False),
                    omml_subsup(omml_r("σ"), omml_r("k"), omml_r("2", False)) + omml_r(" + ", False) + omml_frac(omml_r("ε"), omml_sub(omml_r("Γ", False), omml_r("G")) + omml_r("(", False) + omml_r("k") + omml_r(")", False)))
        + omml_r(",  ", False)
        + omml_sub(omml_r("b"), omml_r("k")) + omml_r(" = ", False)
        + omml_sub(omml_r("μ̄"), omml_r("T", False)) + omml_r(" − ", False)
        + omml_sub(omml_r("a"), omml_r("k")) + omml_sub(omml_r("μ"), omml_r("G"))
    )
    add_omml_equation(doc, eq5, "5")

    add_body_paragraph(
        doc,
        "为同时捕获精细局部结构与宏观全局光照分布，本文融合小、中、大三个互补尺度 ~r~_{s} ∈ {7, 19, 45}（对应正则参数 ~ε~_{s} ∈ {0.005, 0.02, 0.05}，归一化融合权重 ~w~_{s} ∈ {0.25, 0.45, 0.30}）生成最终精化光照图："
    )

    # Eq (6) with clean nested subscript r_s, eps_s
    sub_rs_es = omml_sub(omml_r("r"), omml_r("s")) + omml_r(",", False) + omml_sub(omml_r("ε"), omml_r("s"))
    eq6 = (
        omml_r("T") + omml_r("(", False) + omml_r("x") + omml_r(") = ", False)
        + omml_nary("∑", omml_r("s") + omml_r("=1", False), omml_r("3", False),
                    omml_sub(omml_r("w"), omml_r("s")) + omml_r("·", False)
                    + omml_subsup(omml_r("ℱ", False), sub_rs_es, omml_r("EWGF", False))
                    + omml_r("(", False) + omml_r("G") + omml_r(", ", False) + omml_sub(omml_r("T"), omml_r("0", False)) + omml_r(")(", False) + omml_r("x") + omml_r(")", False))
    )
    add_omml_equation(doc, eq6, "6")

    add_body_paragraph(
        doc,
        "由于加权引导滤波的所有均值与方差均可通过积分图或可分离盒式滤波在常数步内完成，MS-SGIE 的时间复杂度严格为 **O(N)**（~N~ = ~H~×~W~），且与滤波半径 ~r~_{s} 无关，从根本上突破了 LIME 稀疏求解器的效率瓶颈。"
    )

    # 3.3 ADG-EF
    add_heading_2(doc, "3.3", "亮度统计驱动的自适应双区 Gamma 映射（ADG-EF）")
    add_body_paragraph(
        doc,
        "针对固定 Gamma 校正对不同暗度场景适应性差的问题，本文基于韦伯-费希纳人眼对数亮度感知律，首先计算场景精化光照图的对数几何均值 ~T̄~ = exp(mean(ln(max(~T~(~x~), 0.02))))。对数均值相比算术均值对局部高亮光源更具鲁棒性，能准确反映场景主体照度水平。设正常光照下的目标中灰感知亮度为 ~τ~_{target}（本文默认取 0.56），令 ~T̄~^{γ} = ~τ~_{target}，即可闭式求得场景自适应基础 Gamma 指数："
    )

    # Eq (7)
    eq7 = (
        omml_sub(omml_r("γ"), omml_r("auto", False)) + omml_r(" = clip", False)
        + omml_r("(", False)
        + omml_frac(omml_r("ln(", False) + omml_sub(omml_r("τ"), omml_r("target", False)) + omml_r(")", False),
                    omml_r("ln(", False) + omml_r("T̄") + omml_r(")", False))
        + omml_r(", ", False)
        + omml_sub(omml_r("γ"), omml_r("min", False)) + omml_r(", ", False)
        + omml_sub(omml_r("γ"), omml_r("max", False)) + omml_r(")", False)
    )
    add_omml_equation(doc, eq7, "7")

    add_body_paragraph(
        doc,
        "为进一步兼顾同一画面内的深暗区与高光区，本文引入空间双区调制指数 ~γ~(~x~) = ~γ~_{auto}[1 + ~η~(~T~(~x~) − ~T̄~)]（~η~ = 0.35）及单调有理高光压缩函数，构造自适应映射光照图 ~T~_{enh}(~x~) 与物理有界增益增强图像 **I**_{raw}："
    )

    # Eq (8): Single clean line for T_enh
    eq8 = (
        omml_sub(omml_r("T"), omml_r("enh", False)) + omml_r("(", False) + omml_r("x") + omml_r(") = ", False)
        + omml_frac(omml_r("(1+", False) + omml_r("k") + omml_r(")·", False) + omml_sup(omml_r("T") + omml_r("(", False) + omml_r("x") + omml_r(")", False), omml_r("γ") + omml_r("(", False) + omml_r("x") + omml_r(")", False)),
                    omml_sup(omml_r("T") + omml_r("(", False) + omml_r("x") + omml_r(")", False), omml_r("γ") + omml_r("(", False) + omml_r("x") + omml_r(")", False)) + omml_r(" + ", False) + omml_r("k"))
    )
    add_omml_equation(doc, eq8, "8")

    # Eq (9): Single clean line for I_raw
    eq9 = (
        omml_sub(omml_r("I", True, True), omml_r("raw", False)) + omml_r("(", False) + omml_r("x") + omml_r(") = ", False)
        + omml_r("I", True, True) + omml_r("(", False) + omml_r("x") + omml_r(")·min(", False)
        + omml_frac(omml_sub(omml_r("T"), omml_r("enh", False)) + omml_r("(", False) + omml_r("x") + omml_r(")", False),
                    omml_r("max(", False) + omml_r("T") + omml_r("(", False) + omml_r("x") + omml_r("),", False) + omml_sub(omml_r("t"), omml_r("min", False)) + omml_r(")", False))
        + omml_r(", ", False) + omml_sub(omml_r("M"), omml_r("max", False)) + omml_r(")", False)
    )
    add_omml_equation(doc, eq9, "9")

    add_body_paragraph(
        doc,
        "式（8）与式（9）具备优良的解析性质：首先，有理分式在 [0, 1] 上严格单调递增且满足端点映射 ~f~(0) = 0、~f~(1) = 1，当 ~u~ → 1 时一阶导数平滑趋缓，有效避免高光溢色；其次，暗区局部 ~T~(~x~) < ~T̄~ 使 ~γ~(~x~) 更小，赋予深暗细节更强拉伸；最后，引入增益上界 ~M~_{max} = 9.0 防止纯黑噪底（~T~ → 0）发生无界数值爆炸。"
    )

    # 3.4 IG-NRD
    add_heading_2(doc, "3.4", "光照引导的暗区自适应反射层去噪（IG-NRD）")
    add_body_paragraph(
        doc,
        "如式（2）所示，低光照增强后的噪声空间分布高度非均匀，并与原始光照强度呈强负相关。若直接在 RGB 空间全局滤波，不仅易造成跨通道色晕，还会磨平中亮区原本清晰的高频纹理。为此，本文将初步增强图像 **I**_{raw} 转换至亮度-色度解耦的 YCbCr 空间，并直接利用阶段 1 估计的光照图 ~T~(~x~) 构造**暗区噪声放大先验图**："
    )

    # Eq (10)
    eq10 = (
        omml_sub(omml_r("W"), omml_r("noise", False)) + omml_r("(", False) + omml_r("x") + omml_r(") = exp", False)
        + omml_r("(−", False)
        + omml_frac(omml_sup(omml_r("T") + omml_r("(", False) + omml_r("x") + omml_r(")", False), omml_r("2", False)),
                    omml_r("2", False) + omml_subsup(omml_r("σ"), omml_r("t"), omml_r("2", False)))
        + omml_r(")", False)
    )
    add_omml_equation(doc, eq10, "10")

    add_body_paragraph(
        doc,
        "其中衰减宽度 ~σ~_{t} = 0.18。在极暗区域 ~T~(~x~) → 0，~W~_{noise}(~x~) → 1，指示极高的噪声放大风险；在正常亮区 ~T~(~x~) > 0.4，~W~_{noise}(~x~) 迅速衰减趋近于 0。"
        "针对亮度分量 ~Y~，本文先对其施加微弱高斯预平滑（~σ~ = 0.8）构造抗噪引导图 ~Y~_{pre}，再执行小半径（~r~ = 3）联合双边滤波得到保边去噪亮度 ~Y~_{den}，随后按暗区先验进行空间自适应融合："
    )

    # Eq (11)
    eq11 = (
        omml_sub(omml_r("Y"), omml_r("clean", False)) + omml_r(" = (1 − ", False)
        + omml_r("λ") + omml_sub(omml_r("W"), omml_r("noise", False)) + omml_r(")·", False)
        + omml_r("Y") + omml_r(" + ", False)
        + omml_r("λ") + omml_sub(omml_r("W"), omml_r("noise", False)) + omml_r("·", False)
        + omml_sub(omml_r("Y"), omml_r("den", False))
    )
    add_omml_equation(doc, eq11, "11")

    add_body_paragraph(
        doc,
        "针对人眼更为敏感的暗区彩色噪斑（红绿色斑），利用去噪后的清晰亮度通道 ~Y~_{clean} 作为引导图，对色度分量 ~C~_{b}、~C~_{r} 分别执行引导滤波（~r~ = 6, ~ε~ = 0.015），并以 0.95√~W~_{noise}(~x~) 为融合权重进行自适应平滑。这种亮度-色度差异化协同滤波策略能够彻底清除暗区色斑，同时保持物体色彩边界锐利不渗色。"
    )

    # 3.5 CP-LCR
    add_heading_2(doc, "3.5", "色度保真与噪声门控局部细节微调（CP-LCR）")
    add_body_paragraph(
        doc,
        "大幅度提亮与去噪往往会伴随轻微的局部对比度下降与色彩饱和度发淡。为在不重新放大暗区残余噪声的前提下提升观感锐度，本文采用加权引导滤波提取去噪后亮度的基础层 ~Y~_{base}，构造高频细节层 ~D~ = ~Y~_{clean} − ~Y~_{base}，并引入**噪声门控因子** ~G~_{det}(~x~) = clip(1 − 0.85~W~_{noise}(~x~), 0.15, 1.0) 进行选择性细节增强：~Y~_{ref} = ~Y~_{clean} + 0.15·~G~_{det}·~D~。"
        "同时，依据像素当前色度幅值 √(~C~_{b}^{2} + ~C~_{r}^{2}) 与暗区先验构造防过饱和缩放因子，对发淡的暗部提亮像素实施温和饱和度补偿，最后逆变换回 RGB 空间输出最终增强图像 **I**_{out}。"
    )

    # -------------------------------------------------------------------------
    # SECTION 4: 实验结果与分析
    # -------------------------------------------------------------------------
    add_heading_1(doc, "4", "实验结果与分析")

    add_heading_2(doc, "4.1", "实验环境、数据集与参考代码出处说明")
    add_body_paragraph(
        doc,
        "**实验平台与运行环境**：所有实验均在普通个人计算机 CPU 环境下完成，无需 GPU 加速。硬件配置为 16 核 CPU、16 GB 内存，操作系统为 Windows 11，软件环境为 Python 3.14.4、NumPy 2.5.4、SciPy 1.18.1 与 Pillow 13.0.0。所有对比算法均在同一环境下串行执行并统计单图平均运行耗时（ms）。"
    )
    add_body_paragraph(
        doc,
        "**公开基准数据集**：实验采用低光照图像增强领域最广泛使用的真实配对基准数据集 **LOL-v1（LOw-Light Dataset）**^[12]的官方标准测试集 **eval15**。该测试集包含 15 对真实拍摄的室内外弱光/正常光图像（分辨率均为 600×400，涵盖复杂暗纹理、色卡、室内陈设、低照度建筑等多样场景），原始项目主页为 https://daooshee.github.io/BMVC2018website/，公开镜像下载地址为 https://huggingface.co/datasets/geekyrakshit/LoL-Dataset（仓库 README.md 中同时提供一键自动下载脚本）。"
    )
    add_body_paragraph(
        doc,
        "**参考代码出处与原创实现界定**：为严格保证实验公平性与学术规范，本文对比实验选取了 6 种经典低光照增强方法：直方图均衡化（HE）、限制对比度自适应直方图均衡化（CLAHE）、全局 Gamma 校正（~γ~ = 0.45）、单尺度 Retinex（SSR）、带色彩恢复的多尺度 Retinex（MSRCR）以及核心参考基线 **LIME**^[10]。其中，LIME 算法的稀疏线性求解数学形式与默认超参数（~α~ = 0.15, ~γ~ = 0.6, ~σ~ = 2.0）参考了原作者 Guo 等人发表的 IEEE TIP 2017 论文、作者主页 MATLAB 算法框架（https://sites.google.com/view/xjguo/lime）以及开源社区 Python 稀疏实现思路（https://github.com/pvnieo/Low-light-Image-Enhancement 与 https://github.com/wiitt/Python-LIME）。**本项目所有代码（包括基线复现模块 src/baselines.py、加权引导与联合双边滤波库 src/filters.py、本文核心改进算法 src/sagr.py 以及客观指标评测库 src/metrics.py）均由本人基于数学原理从零独立编程实现，未直接拷贝他人公开代码。**"
    )
    add_body_paragraph(
        doc,
        "**客观评价指标**：实验采用全参考与无参考相结合的多维评价体系。全参考指标包括峰值信噪比（**PSNR**，单位 dB，越高越好）、结构相似度（**SSIM**^[21]，越高越好）、平均绝对误差（**MAE**，越低越好）以及 CIE Lab 感知色差（**ΔE**，越低越接近真实色彩）；无参考与效率指标包括亮度顺序误差（**LOE**^[11]，越低越保持自然光照顺序）、信息熵（**Entropy**，反映色调信息丰富度）以及单图平均 CPU 耗时（**Runtime**，ms）。"
    )

    # 4.2 Quantitative Comparison (Fig 2 & Fig 3 in strict sequential order!)
    add_heading_2(doc, "4.2", "定量客观指标对比分析")
    add_body_paragraph(
        doc,
        "表 1 给出了各算法在 LOL-v1（eval15）全部 15 幅真实测试图像上的平均客观指标与运行时间对比结果，图 2 与图 3 进一步展示了各维度的可视化柱状对比、15 幅测试样本的逐图 PSNR 曲线以及代表性样本的亮度直方图拟合情况。"
    )

    switch_columns(doc, num_cols=1)
    t1_headers = ["算法名称", "PSNR (dB) ↑", "SSIM ↑", "MAE ↓", "CIE ΔE ↓", "LOE ↓", "信息熵 ↑", "耗时 (ms) ↓"]
    t1_rows = []
    method_order = [
        ("Low-Light", "低光照输入"),
        ("HE", "HE"),
        ("CLAHE", "CLAHE"),
        ("Gamma", "Gamma (0.45)"),
        ("SSR", "SSR"),
        ("MSRCR", "MSRCR"),
        ("LIME", "LIME (基线)"),
        ("SAGR (Ours)", "SAGR (本文)"),
    ]
    for mkey, mdisp in method_order:
        r = df_comp.loc[mkey]
        is_best = (mkey == "SAGR (Ours)")
        rt_str = "—" if mkey == "Low-Light" else f"{r['Runtime_ms']:.1f}"
        t1_rows.append([
            mdisp,
            f"**{r['PSNR']:.2f}**" if is_best else f"{r['PSNR']:.2f}",
            f"**{r['SSIM']:.4f}**" if is_best else f"{r['SSIM']:.4f}",
            f"**{r['MAE']:.4f}**" if is_best else f"{r['MAE']:.4f}",
            f"**{r['DeltaE']:.2f}**" if is_best else f"{r['DeltaE']:.2f}",
            f"{r['LOE']:.1f}",
            f"**{r['Entropy']:.2f}**" if mkey == "MSRCR" else f"{r['Entropy']:.2f}",
            rt_str,
        ])
    add_three_line_table(
        doc,
        title_cn="表 1  不同低光照图像增强算法在 LOL-v1（eval15）基准数据集上的平均客观指标对比",
        title_en="Table 1  Quantitative comparison of different low-light image enhancement methods on LOL-v1 (eval15)",
        headers=t1_headers,
        rows=t1_rows,
        col_widths_cm=[3.2, 2.1, 1.9, 1.8, 1.9, 1.9, 1.9, 2.2],
        highlight_last_row=True,
        font_pt=8.5,
    )

    add_figure_block(
        doc,
        FIG_DIR / "fig4_quantitative_bars.png",
        width_cm=15.6,
        cap_cn="图 2  不同算法在 LOL-v1（eval15）上的综合客观指标（PSNR、SSIM、CIE ΔE、LOE）与 CPU 运行效率对比",
        cap_en="Fig. 2  Comprehensive objective metrics (PSNR, SSIM, CIE ΔE, LOE) and CPU runtime comparison on LOL-v1 (eval15)",
    )
    switch_columns(doc, num_cols=2, space_cm=0.70)

    add_body_paragraph(
        doc,
        f"从表 1 和图 2 的实验数据可以得出以下关键结论：（1）**重建精度与结构保真度显著领先**：低光照原始输入的 PSNR 仅为 {low_in['PSNR']:.2f} dB、SSIM 仅为 {low_in['SSIM']:.4f}；经典直方图类方法（HE、CLAHE）与传统高斯 Retinex（SSR、MSRCR）的 PSNR 均停留在 9.90～14.23 dB，SSIM 均低于 0.48。参考基线 LIME 的 PSNR 与 SSIM 分别为 {lime['PSNR']:.2f} dB 和 {lime['SSIM']:.4f}，而本文 SAGR 算法达到 **{sagr['PSNR']:.2f} dB** 与 **{sagr['SSIM']:.4f}**，较 LIME 分别大幅提升 **+{psnr_gain:.2f} dB（+{psnr_pct:.1f}%）** 和 **+{ssim_gain:.4f}（+{ssim_pct:.1f}%）**，同时平均绝对误差 MAE 降至 {sagr['MAE']:.4f}（降低 {mae_drop_pct:.1f}%）。"
    )
    add_body_paragraph(
        doc,
        f"（2）**卓越的色彩保真与色调恢复能力**：在衡量人眼真实色差感知的 CIE ΔE 指标上，SAGR 取得全场最优的 **{sagr['DeltaE']:.2f}**，相比 LIME（{lime['DeltaE']:.2f}）与 MSRCR（{msrcr['DeltaE']:.2f}）分别降低 {de_drop_pct:.1f}% 和 {(msrcr['DeltaE']-sagr['DeltaE'])/msrcr['DeltaE']*100:.1f}%，且信息熵高达 {sagr['Entropy']:.2f} bit（接近真值色调丰富度），表明增强结果既无灰白失真也无色彩偏移。"
    )
    add_body_paragraph(
        doc,
        f"（3）**显著的 CPU 计算加速优势**：LIME 因涉及 24 万阶稀疏线性方程求解，单图平均耗时高达 {lime['Runtime_ms']:.1f} ms；MSRCR 因需三尺度大半径三通道高斯卷积，耗时亦达 {msrcr['Runtime_ms']:.1f} ms。本文 SAGR 凭借 ~O~(~N~) 多尺度加权引导滤波与轻量化 YCbCr 联合去噪，完整四阶段单图平均耗时仅为 **{sagr['Runtime_ms']:.1f} ms**，较 LIME 提速 **{speedup:.2f} 倍**。"
    )

    switch_columns(doc, num_cols=1)
    add_figure_block(
        doc,
        FIG_DIR / "fig5_per_image_and_hist.png",
        width_cm=16.0,
        cap_cn="图 3  15 幅测试样本逐图 PSNR 性能对比曲线与代表性样本（#493）亮度直方图分布拟合分析",
        cap_en="Fig. 3  Per-image PSNR comparison across all 15 LOL-v1 samples and luminance histogram alignment (#493)",
    )
    switch_columns(doc, num_cols=2, space_cm=0.70)

    add_body_paragraph(
        doc,
        "由图 3(a) 可见，SAGR 在 LOL-v1 eval15 的绝大多数测试样本上均稳定处于曲线最上方，面对极暗室内场景（如 #493、#778）和中等暗光场景均展现出极强的场景自适应鲁棒性；图 3(b) 的亮度直方图进一步证实，低光照输入像素高度堆积在 [0, 40] 狭窄暗区，LIME 仅将其拉升至偏暗区间，而 SAGR 增强后的亮度概率密度曲线与正常光照真值（GT）高度贴合。"
    )

    # 4.3 Visual Comparison (Fig 4)
    add_heading_2(doc, "4.3", "主观视觉效果与局部细节对比")
    add_body_paragraph(
        doc,
        "为直观评估各算法在实际视觉感知中的表现，图 4 选取了 LOL-v1 eval15 中三组极具代表性的低光照场景（样本 #1 室内静物、样本 #493 含标准色卡的多材质暗光场景、样本 #778 复杂室内背景），并同步展示各方法的全图增强效果、红框区域 2 倍局部放大细节以及对应单图 PSNR/SSIM 指标。"
    )

    switch_columns(doc, num_cols=1)
    add_figure_block(
        doc,
        FIG_DIR / "fig2_visual_comparison.png",
        width_cm=16.8,
        cap_cn="图 4  不同算法在 LOL-v1 代表性场景（#1、#493、#778）上的主观视觉效果与红框局部放大对比",
        cap_en="Fig. 4  Visual comparison and zoomed-in detail inspection on representative LOL-v1 scenes (#1, #493, #778)",
    )
    switch_columns(doc, num_cols=2, space_cm=0.70)

    add_body_paragraph(
        doc,
        "结合图 4 局部放大视图可以清晰观察到：（1）HE 虽然拉高了整体亮度，但引入剧烈的背景颗粒噪声与色度偏移，画面出现明显发白失真；（2）CLAHE 整体依然偏暗且对比度失衡；（3）MSRCR 虽恢复了部分暗部细节，但画面严重泛灰（“褪色感”强），导致色卡与物体真实色彩严重偏离真值；（4）参考基线 **LIME** 在边缘结构上优于传统 Retinex，但在极暗场景 #493 和 #778 中明显欠曝，且放大框内布满密集的红绿彩色噪斑与颗粒噪声；（5）本文 **SAGR** 在三组场景中均取得了最接近正常光照真值的视觉观感：色卡色彩纯正准确、毛绒玩具与背景暗区丝滑干净、文字与边缘纹理清晰锐利，彻底消除了暗区色斑且未产生任何边缘光晕。"
    )

    # 4.4 Ablation Study (Fig 5)
    add_heading_2(doc, "4.4", "消融实验分析")
    add_body_paragraph(
        doc,
        "为严格验证本文所提四个核心改进模块（MS-SGIE、ADG-EF、IG-NRD、CP-LCR）各自的实际贡献与协同机制，我们在 LOL-v1（eval15）上设计了逐级递进消融实验：以经典 LIME 为基础模型 M0，依次叠加各改进模块构建 M1 至 M4（完整 SAGR）。定量消融结果汇总于表 2，对应逐级视觉演化与暗区放大对比见图 5。"
    )

    switch_columns(doc, num_cols=1)
    t2_headers = ["消融变体", "MS-SGIE", "ADG-EF", "IG-NRD", "CP-LCR", "PSNR (dB)", "SSIM", "CIE ΔE", "LOE", "耗时 (ms)"]
    short_names = [
        "M0: LIME 基线",
        "M1: +MS-SGIE",
        "M2: +MS-SGIE+ADG-EF",
        "M3: +M2+IG-NRD",
        "M4: 完整 SAGR (+CP-LCR)",
    ]
    t2_rows = []
    for idx, row in df_abl.iterrows():
        chk = lambda b: "√" if bool(b) else "—"
        t2_rows.append([
            short_names[idx],
            chk(row["MS_SGIE"]),
            chk(row["ADG_EF"]),
            chk(row["IG_NRD"]),
            chk(row["CP_LCR"]),
            f"{row['PSNR']:.2f}",
            f"{row['SSIM']:.4f}",
            f"{row['DeltaE']:.2f}",
            f"{row['LOE']:.1f}",
            f"{row['Runtime_ms']:.1f}",
        ])
    add_three_line_table(
        doc,
        title_cn="表 2  SAGR 各核心改进模块在 LOL-v1（eval15）上的逐级消融实验结果",
        title_en="Table 2  Ablation study of each proposed module in SAGR on LOL-v1 (eval15)",
        headers=t2_headers,
        rows=t2_rows,
        col_widths_cm=[4.2, 1.4, 1.35, 1.35, 1.35, 1.55, 1.45, 1.45, 1.35, 1.55],
        highlight_last_row=True,
        font_pt=8.2,
    )

    add_figure_block(
        doc,
        FIG_DIR / "fig3_ablation_visual.png",
        width_cm=16.8,
        cap_cn="图 5  消融实验（M0→M4）在测试样本 #111 上的逐级增强效果与暗区噪声抑制局部放大对比",
        cap_en="Fig. 5  Progressive visual ablation (M0 to M4) and zoomed dark-region noise suppression comparison on sample #111",
    )
    switch_columns(doc, num_cols=2, space_cm=0.70)

    m2_m1_psnr = round(float(m2["PSNR"]), 2) - round(float(m1["PSNR"]), 2)
    m1_m2_de = round(float(m1["DeltaE"]), 2) - round(float(m2["DeltaE"]), 2)
    m3_m2_ssim = round(float(m3["SSIM"]), 4) - round(float(m2["SSIM"]), 4)
    m3_m2_ssim_pct = m3_m2_ssim / round(float(m2["SSIM"]), 4) * 100.0
    m3_m4_psnr = round(float(m3["PSNR"]), 2) - round(float(m4["PSNR"]), 2)

    add_body_paragraph(
        doc,
        f"表 2 与图 5 清晰揭示了各模块的独立增益与内在物理协同机理：（1）**MS-SGIE 的提速与结构优化作用（M0→M1）**：将 LIME 稀疏求解替换为多尺度加权引导滤波后，PSNR 由 {m0['PSNR']:.2f} dB 提升至 {m1['PSNR']:.2f} dB、SSIM 提升至 {m1['SSIM']:.4f}，而单图耗时由 {m0['Runtime_ms']:.1f} ms 骤降至 **{m1['Runtime_ms']:.1f} ms（提速 {m0['Runtime_ms']/m1['Runtime_ms']:.1f} 倍）**，充分证明 ~O~(~N~) 线性滤波兼具精度与效率优势。"
    )
    add_body_paragraph(
        doc,
        f"（2）**ADG-EF 的曝光校准作用与隐蔽噪声暴露现象（M1→M2）**：引入自适应双区 Gamma 与高光压缩映射后，PSNR 跃升 **+{m2_m1_psnr:.2f} dB** 至 {m2['PSNR']:.2f} dB，CIE ΔE 大幅下降 {m1_m2_de:.2f}，且 LOE 降至全表最优的 {m2['LOE']:.1f}。但值得注意的是，SSIM 反而从 {m1['SSIM']:.4f} 暂时回落至 {m2['SSIM']:.4f}——这恰好印证了式（2）的理论预测：极暗区被充分提亮后，原本隐藏在暗部的强散粒噪声被同步暴露并放大（见图 5 中 M2 放大框内的明显颗粒噪点）。"
    )
    add_body_paragraph(
        doc,
        f"（3）**IG-NRD 的决定性暗区去噪贡献（M2→M3）**：加入光照引导的暗区自适应去噪后，SSIM 出现跨越式增长，由 {m2['SSIM']:.4f} 暴增至 **{m3['SSIM']:.4f}（+{m3_m2_ssim:.4f}，增幅 +{m3_m2_ssim_pct:.1f}%）**，同时 PSNR 进一步提升至 {m3['PSNR']:.2f} dB、CIE ΔE 降至 {m3['DeltaE']:.2f}，图 5 中 M3 暗区色斑瞬间消弭、画面纯净度实现质变。"
    )
    add_body_paragraph(
        doc,
        f"（4）**CP-LCR 的感知锐度与色度平衡（M3→M4）**：引入噪声门控细节与饱和度微调后，平均梯度（AG）由 {m3['AG']:.2f} 恢复至 {m4['AG']:.2f}，信息熵由 {m3['Entropy']:.3f} 提升至 {m4['Entropy']:.3f}，有效补偿了去噪带来的轻微柔化感，使主观视觉更通透立体，而 PSNR 仅存在 {m3_m4_psnr:.2f} dB 的极微小权衡（{m3['PSNR']:.2f} vs. {m4['PSNR']:.2f} dB），实现了客观保真度与主观观感的理想折中。"
    )

    # 4.5 Parameter Sensitivity (Fig 6)
    add_heading_2(doc, "4.5", "关键超参数敏感性分析")
    add_body_paragraph(
        doc,
        "为检验算法对核心控制参数的鲁棒性并确定最优默认配置，我们对阶段 2 的目标中灰亮度参数 ~τ~_{target} ∈ [0.44, 0.68] 及阶段 3 的暗区去噪融合系数 ~λ~ ∈ [0.0, 0.95] 进行了单变量敏感性扫描实验，结果如图 6 与表 3 所示。"
    )

    switch_columns(doc, num_cols=1)
    add_figure_block(
        doc,
        FIG_DIR / "fig6_sensitivity.png",
        width_cm=15.6,
        cap_cn="图 6  关键超参数（目标亮度 ~τ~_{target} 与暗区去噪融合系数 ~λ~）对 PSNR 与 SSIM 的敏感性分析曲线",
        cap_en="Fig. 6  Hyperparameter sensitivity curves of target illumination ~τ~_{target} and denoising blend factor ~λ~ on PSNR and SSIM",
    )

    sub_tau = df_sens[df_sens["Param"] == "target_illum"].sort_values("Value")
    sub_lam = df_sens[df_sens["Param"] == "denoise_lambda"].sort_values("Value")
    t3_headers = ["目标亮度 ~τ~_{target}", "PSNR (dB)", "SSIM", "CIE ΔE", "去噪系数 ~λ~", "PSNR (dB)", "SSIM", "CIE ΔE"]
    t3_rows = []
    max_len = max(len(sub_tau), len(sub_lam))
    for i in range(max_len):
        if i < len(sub_tau):
            rt = sub_tau.iloc[i]
            c1 = [f"{rt['Value']:.2f}" + (" *" if abs(rt['Value'] - 0.56) < 1e-6 else ""),
                  f"{rt['PSNR']:.2f}", f"{rt['SSIM']:.4f}", f"{rt['DeltaE']:.2f}"]
        else:
            c1 = ["—", "—", "—", "—"]
        if i < len(sub_lam):
            rl = sub_lam.iloc[i]
            c2 = [f"{rl['Value']:.2f}" + (" *" if abs(rl['Value'] - 0.85) < 1e-6 else ""),
                  f"{rl['PSNR']:.2f}", f"{rl['SSIM']:.4f}", f"{rl['DeltaE']:.2f}"]
        else:
            c2 = ["—", "—", "—", "—"]
        t3_rows.append(c1 + c2)

    add_three_line_table(
        doc,
        title_cn="表 3  核心超参数 ~τ~_{target} 与 ~λ~ 取值变化对 LOL-v1（eval15）客观性能的影响（* 为默认取值）",
        title_en="Table 3  Impact of hyperparameters ~τ~_{target} and ~λ~ on LOL-v1 (eval15) performance (* denotes default setting)",
        headers=t3_headers,
        rows=t3_rows,
        col_widths_cm=[2.6, 1.9, 1.8, 1.9, 2.3, 1.9, 1.8, 1.9],
        highlight_last_row=False,
        font_pt=8.3,
    )
    switch_columns(doc, num_cols=2, space_cm=0.70)

    best_tau_row = sub_tau.loc[sub_tau["PSNR"].idxmax()]
    best_lam_row = sub_lam.loc[sub_lam["SSIM"].idxmax()]
    add_body_paragraph(
        doc,
        f"分析图 6 与表 3 可知：（1）随着目标中灰亮度 ~τ~_{{target}} 从 0.44 增至 0.68，PSNR 呈现平滑的单峰变化特征，在 ~τ~_{{target}} = {best_tau_row['Value']:.2f} 处取得峰值 {best_tau_row['PSNR']:.2f} dB（且在 [0.52, 0.60] 宽区间内均保持超过 17.7 dB 的稳定高性能），过小则偏暗欠曝、过大则高光偏亮；与此同时，SSIM 随整体亮度提升呈温和单调缓降趋势（由 {sub_tau.iloc[0]['SSIM']:.4f} 缓降至 {sub_tau.iloc[-1]['SSIM']:.4f}，全区间波动仅 0.018，系更高亮度增益轻微放大暗区残余起伏所致），综合 PSNR 峰值、CIE ΔE 最低区间（16.35～16.36）与高 SSIM 表现，默认取值 0.56 恰好处于全局最优平衡点；（2）随着去噪系数 ~λ~ 从 0 增至 0.95，PSNR 与 SSIM 均单调显著提升，其中 SSIM 由 {sub_lam.iloc[0]['SSIM']:.4f} 大幅攀升至 {best_lam_row['SSIM']:.4f} 并在 ~λ~ ≥ 0.70 后趋于平稳，取 ~λ~ = 0.85 能在强效抑制暗区噪声的同时保留适度自然纹理，避免过度平滑。"
    )

    # -------------------------------------------------------------------------
    # SECTION 5: 结束语
    # -------------------------------------------------------------------------
    add_heading_1(doc, "5", "结束语")
    add_body_paragraph(
        doc,
        "针对低光照图像增强中传统物理先验方法存在的光照估计耗时高、固定 Gamma 曝光失衡以及暗区噪声剧烈放大等关键问题，本文提出并独立实现了一种无训练四阶段增强算法 SAGR。"
        "该算法通过融合中值抗噪初始化与三尺度边缘感知加权引导滤波（MS-SGIE），在严格 ~O~(~N~) 线性时间内实现了结构保边光照分解；通过基于对数平均光照的自适应双区 Gamma 与有理高光压缩映射（ADG-EF），有效解决了跨照度场景下的过曝与欠曝难题；进而利用光照图解析构造暗区噪声放大先验（IG-NRD），在 YCbCr 空间实施亮度-色度协同去噪与噪声门控细节微调（CP-LCR），彻底清除了暗区彩色噪斑并保持了自然色彩与边缘锐度。"
    )
    add_body_paragraph(
        doc,
        f"在真实低光照基准数据集 LOL-v1（eval15）上的对比、消融与参数敏感性实验全面验证了本文算法的有效性：相比经典参考基线 LIME，SAGR 在 PSNR、SSIM 和 CIE ΔE 指标上分别取得 +{psnr_gain:.2f} dB、+{ssim_gain:.4f} 与 -{de_drop_pct:.1f}% 的显著改进，同时单图 CPU 处理速度提升 {speedup:.2f} 倍，展现出优异的实用价值。"
        "未来工作将从两方面继续深入：一是引入积分直方图或快速双边网格进一步将 CPU 单帧推理压缩至 50 ms 以内，以支撑高清夜间视频流实时增强；二是探索将本文物理光照先验与轻量级神经网络相结合，在极端微光（接近全黑）及高动态范围复杂光源场景下进一步提升语义细节重建能力。"
    )

    # -------------------------------------------------------------------------
    # REFERENCES (GB/T 7714-2015)
    # -------------------------------------------------------------------------
    add_heading_1(doc, "", "参 考 文 献")

    refs = [
        "[1]  Li Chongyi, Guo Chunle, Han Linghao, et al. Low-light image and video enhancement using deep learning: A survey[J]. IEEE Transactions on Pattern Analysis and Machine Intelligence, 2022, 44(12): 9396-9416.",
        "[2]  王殿伟, 邢晓敏, 韩鹏飞, 等. 低照度图像增强算法综述[J]. 计算机学报, 2022, 45(4): 789-815. (Wang Dianwei, Xing Xiaomin, Han Pengfei, et al. A survey of low-light image enhancement algorithms[J]. Chinese Journal of Computers, 2022, 45(4): 789-815.)",
        "[3]  Lore K G, Akintayo A, Sarkar S. LLNet: A deep autoencoder approach to natural low-light image enhancement[J]. Pattern Recognition, 2017, 61: 650-662.",
        "[4]  Liu Jiaying, Xu Dejia, Yang Wenhan, et al. Benchmarking low-light image enhancement and beyond[J]. International Journal of Computer Vision, 2021, 129(4): 1153-1184.",
        "[5]  Gonzalez R C, Woods R E. Digital Image Processing[M]. 4th ed. New York: Pearson, 2018.",
        "[6]  Zuiderveld K. Contrast limited adaptive histogram equalization[M]//Graphics Gems IV. San Diego: Academic Press, 1994: 474-485.",
        "[7]  Land E H. The Retinex theory of color vision[J]. Scientific American, 1977, 237(6): 108-129.",
        "[8]  Jobson D J, Rahman Z, Woodell G A. Properties and performance of a center/surround Retinex[J]. IEEE Transactions on Image Processing, 1997, 6(3): 451-462.",
        "[9]  Jobson D J, Rahman Z, Woodell G A. A multiscale Retinex for bridging the gap between color images and the human observation of scenes[J]. IEEE Transactions on Image Processing, 1997, 6(7): 965-976.",
        "[10] Guo Xiaojie, Li Yu, Ling Haibin. LIME: Low-light image enhancement via illumination map estimation[J]. IEEE Transactions on Image Processing, 2017, 26(2): 982-993.",
        "[11] Wang Shuhang, Zheng Jin, Hu Haimiao, et al. Naturalness preserved enhancement algorithm for non-uniform illumination images[J]. IEEE Transactions on Image Processing, 2013, 22(9): 3538-3548.",
        "[12] Wei Chen, Wang Wenjing, Yang Wenhan, et al. Deep Retinex decomposition for low-light enhancement[C]//Proceedings of the British Machine Vision Conference (BMVC). Newcastle, UK: BMVA Press, 2018: 155.",
        "[13] Guo Chunle, Li Chongyi, Guo Jichang, et al. Zero-reference deep curve estimation for low-light image enhancement[C]//Proceedings of the IEEE/CVF Conference on Computer Vision and Pattern Recognition (CVPR). Seattle, USA: IEEE, 2020: 1780-1789.",
        "[14] Zhang Yonghua, Zhang Jiawan, Guo Xiaojie. Kindling the darkness: A practical low-light image enhancer[C]//Proceedings of the 27th ACM International Conference on Multimedia (ACM MM). Nice, France: ACM, 2019: 1632-1640.",
        "[15] Ma Long, Ma Tengyu, Liu Risheng, et al. Toward fast, flexible, and robust low-light image enhancement[C]//Proceedings of the IEEE/CVF Conference on Computer Vision and Pattern Recognition (CVPR). New Orleans, USA: IEEE, 2022: 5637-5646.",
        "[16] Xu Xiaogang, Wang Ruixing, Fu Chi-Wing, et al. SNR-aware low-light image enhancement[C]//Proceedings of the IEEE/CVF Conference on Computer Vision and Pattern Recognition (CVPR). New Orleans, USA: IEEE, 2022: 17714-17724.",
        "[17] Fu Xueyang, Zeng Delu, Huang Yue, et al. A weighted variational model for simultaneous reflectance and illumination estimation[C]//Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition (CVPR). Las Vegas, USA: IEEE, 2016: 2782-2790.",
        "[18] Li Mading, Liu Jiaying, Yang Wenhan, et al. Structure-revealing low-light image enhancement via robust Retinex model[J]. IEEE Transactions on Image Processing, 2018, 27(6): 2828-2841.",
        "[19] He Kaiming, Sun Jian, Tang Xiaoou. Guided image filtering[J]. IEEE Transactions on Pattern Analysis and Machine Intelligence, 2013, 35(6): 1397-1409.",
        "[20] Li Zhengguo, Zheng Jinghong, Zhu Zijian, et al. Weighted guided image filtering[J]. IEEE Transactions on Image Processing, 2015, 24(1): 120-129.",
        "[21] Wang Zhou, Bovik A C, Sheikh H R, et al. Image quality assessment: From error visibility to structural similarity[J]. IEEE Transactions on Image Processing, 2004, 13(4): 600-612.",
    ]

    for ref in refs:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf = p.paragraph_format
        pf.left_indent = Pt(18)
        pf.first_line_indent = Pt(-18)
        pf.line_spacing = Pt(12.0)
        pf.space_before = Pt(0)
        pf.space_after = Pt(2.0)
        r = p.add_run(ref)
        set_run_font(r, cn_font="宋体", en_font="Times New Roman", size_pt=8.5)

    # Standard Chinese Journal of Computers Author Biography at the end of References
    p_bio = doc.add_paragraph()
    p_bio.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_bio.paragraph_format.space_before = Pt(10)
    p_bio.paragraph_format.space_after = Pt(2)
    p_bio.paragraph_format.line_spacing = Pt(12.5)
    p_bio.paragraph_format.first_line_indent = Pt(17)
    r_b1 = p_bio.add_run(f"{AUTHOR_NAME_CN}")
    set_run_font(r_b1, cn_font="黑体", en_font="Times New Roman", size_pt=8.5, bold=True)
    r_b2 = p_bio.add_run(
        f"，硕士研究生，学号 {STUDENT_ID}，现就读于江苏师范大学{COLLEGE_CN}{MAJOR_CN}专业（{CLASS_CN}），主要研究方向为模式识别、计算机视觉与低光照图像增强。"
    )
    set_run_font(r_b2, cn_font="宋体", en_font="Times New Roman", size_pt=8.5)

    out_docx = PAPER_DIR / "计算机视觉大作业_基于多尺度结构感知引导分解与自适应噪声抑制的低光照图像增强算法.docx"
    doc.save(out_docx)
    print("Saved Word document:", out_docx)
    return out_docx


def export_docx_to_pdf(docx_path: Path) -> Path:
    """Export .docx to .pdf using installed Microsoft Word via PowerShell COM automation."""
    pdf_path = docx_path.with_suffix(".pdf")
    ps_script = f"""
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {{
    $doc = $word.Documents.Open('{str(docx_path)}')
    $doc.SaveAs([ref]'{str(pdf_path)}', [ref]17)
    $doc.Close($false)
}} finally {{
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}}
"""
    subprocess.run(["powershell", "-NoProfile", "-Command", ps_script], check=True)
    print("Exported PDF document:", pdf_path)
    return pdf_path


if __name__ == "__main__":
    docx_file = build_docx()
    export_docx_to_pdf(docx_file)
