"""Office 2024 PDF export + PyMuPDF PNG page renderer + blank-page detector."""

from __future__ import annotations

from pathlib import Path

import pymupdf
import numpy as np

from word_craft.com_engine import update_fields_and_export_pdf


def _is_page_blank(page: pymupdf.Page, pix: pymupdf.Pixmap) -> tuple[bool, int]:
    """Detect whether a page's body region (ignoring top/bottom 10% header/footer) is blank."""
    rect = page.rect
    body_clip = pymupdf.Rect(
        rect.x0,
        rect.y0 + rect.height * 0.10,
        rect.x1,
        rect.y1 - rect.height * 0.10,
    )
    body_text = page.get_text("text", clip=body_clip).strip()
    text_chars = len(body_text)
    if text_chars > 0:
        return False, text_chars

    # Check pixel content inside the same body band to catch embedded images/equations
    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
    y0 = int(pix.height * 0.10)
    y1 = int(pix.height * 0.90)
    band = arr[y0:y1, :, :3]
    # Count pixels significantly darker than pure white (< 245 in any RGB channel)
    non_white = np.any(band < 245, axis=2)
    white_ratio = 1.0 - float(np.mean(non_white))
    return white_ratio > 0.996, text_chars


def render_preview(
    docx_path: str,
    output_dir: str | None = None,
    dpi: int = 150,
    pages: list[int] | None = None,
    update_fields: bool = True,
    save_updated_docx: bool = True,
) -> dict:
    """Refresh Word 2024 fields/TOC, export PDF, render per-page PNGs, and detect blank pages."""
    src = Path(docx_path).resolve()
    out_dir = Path(output_dir).resolve() if output_dir else src.parent / ".word_craft_preview" / src.stem
    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = out_dir / f"{src.stem}.pdf"

    export_info = update_fields_and_export_pdf(
        str(src),
        pdf_path=str(pdf_path),
        save_updated_docx=save_updated_docx,
        update_fields=update_fields,
    )

    zoom = float(dpi) / 72.0
    matrix = pymupdf.Matrix(zoom, zoom)
    selected = set(pages) if pages else None

    rendered_pages: list[dict] = []
    blank_pages: list[int] = []

    with pymupdf.open(str(pdf_path)) as pdf_doc:
        page_count = pdf_doc.page_count
        for idx in range(page_count):
            page_num = idx + 1
            page = pdf_doc.load_page(idx)
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            is_blank, text_chars = _is_page_blank(page, pix)
            if is_blank:
                blank_pages.append(page_num)

            if selected is None or page_num in selected:
                png_path = out_dir / f"page_{page_num:03d}.png"
                pix.save(str(png_path))
                rendered_pages.append(
                    {
                        "page": page_num,
                        "png_path": str(png_path),
                        "text_chars": text_chars,
                        "is_blank": is_blank,
                    }
                )

    return {
        "ok": True,
        "docx_path": str(src),
        "pdf_path": str(pdf_path),
        "output_dir": str(out_dir),
        "dpi": dpi,
        "page_count": page_count,
        "toc_count": export_info["toc_count"],
        "blank_pages": blank_pages,
        "rendered_pages": rendered_pages,
    }
