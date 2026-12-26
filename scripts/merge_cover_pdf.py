"""
Utility script to merge the instructor-provided cover page PDF with the generated
Journal of Computers formatted main paper PDF.

Usage:
    python scripts/merge_cover_pdf.py <path_to_filled_cover.pdf> [output_merged.pdf]
"""

import sys
from pathlib import Path
import fitz  # PyMuPDF


def merge_pdfs(cover_pdf: Path, body_pdf: Path, out_pdf: Path):
    doc_out = fitz.open()
    with fitz.open(cover_pdf) as d_cov:
        doc_out.insert_pdf(d_cov)
    with fitz.open(body_pdf) as d_body:
        doc_out.insert_pdf(d_body)
    doc_out.save(out_pdf)
    doc_out.close()
    print(f"Merged cover ({cover_pdf.name}) + body ({body_pdf.name}) -> {out_pdf}")


if __name__ == "__main__":
    root = Path(__file__).resolve().parent.parent
    body = root / "paper" / "计算机视觉大作业_基于多尺度结构感知引导分解与自适应噪声抑制的低光照图像增强算法.pdf"
    if len(sys.argv) < 2:
        print("Usage: python scripts/merge_cover_pdf.py <cover.pdf> [output.pdf]")
        sys.exit(1)
    cover = Path(sys.argv[1])
    out = Path(sys.argv[2]) if len(sys.argv) >= 3 else root / "paper" / "计算机视觉大作业_含封皮最终提交版.pdf"
    merge_pdfs(cover, body, out)
