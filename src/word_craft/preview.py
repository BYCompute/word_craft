"""Office 2024 PDF export + PyMuPDF PNG renderer + incremental page diff + anti-downscale contact sheets."""

from __future__ import annotations

import hashlib
import json
import math
from pathlib import Path
from typing import Literal

import numpy as np
import pymupdf
from PIL import Image, ImageDraw, ImageFont

from word_craft.com_engine import update_fields_and_export_pdf

_LAYOUT_SPECS: dict[str, tuple[int, int, int]] = {
    # layout -> (cols, rows, default_max_edge_px)
    "2x1": (2, 1, 1560),
    "2x2": (2, 2, 1600),
}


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

    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
    y0 = int(pix.height * 0.10)
    y1 = int(pix.height * 0.90)
    band = arr[y0:y1, :, :3]
    non_white = np.any(band < 245, axis=2)
    white_ratio = 1.0 - float(np.mean(non_white))
    return white_ratio > 0.996, text_chars


def _page_fingerprint(page: pymupdf.Page, pix: pymupdf.Pixmap, is_blank: bool) -> dict:
    """Compute a stable lightweight fingerprint combining extracted text and 16x16 visual hash."""
    full_text = page.get_text("text").strip()
    text_hash = hashlib.sha1(full_text.encode("utf-8")).hexdigest()[:16]

    im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    thumb = im.convert("L").resize((16, 16), Image.Resampling.BILINEAR)
    thumb_bytes = thumb.tobytes()
    img_hash = hashlib.sha1(thumb_bytes).hexdigest()[:16]

    is_toc_like = ("目录" in full_text.replace(" ", "")[:80]) or (full_text.count("...") >= 2)
    return {
        "text_hash": text_hash,
        "img_hash": img_hash,
        "is_blank": is_blank,
        "is_toc_like": is_toc_like,
    }


def _load_banner_font(size: int) -> ImageFont.ImageFont:
    for cand in (
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        r"C:\Windows\Fonts\arial.ttf",
    ):
        if Path(cand).exists():
            try:
                return ImageFont.truetype(cand, size=size)
            except Exception:
                pass
    return ImageFont.load_default()


def build_contact_sheets(
    rendered_pages: list[dict],
    output_dir: str | Path,
    layout: Literal["2x1", "2x2"] = "2x1",
    max_edge: int | None = None,
    jpeg_quality: int = 82,
    changed_pages: list[int] | None = None,
    blank_pages: list[int] | None = None,
    target_pages: list[int] | None = None,
) -> list[dict]:
    """Stitch selected rendered pages into compact labeled JPEG contact sheets bounded by max_edge."""
    if layout not in _LAYOUT_SPECS:
        raise ValueError(f"Unsupported layout {layout!r}. Expected one of {sorted(_LAYOUT_SPECS)}")

    cols, rows, default_max = _LAYOUT_SPECS[layout]
    cap_edge = int(max_edge if max_edge is not None else default_max)
    changed_set = set(changed_pages or [])
    blank_set = set(blank_pages or [])
    target_set = set(target_pages) if target_pages is not None else None

    selected = [
        p
        for p in rendered_pages
        if (target_set is None or p["page"] in target_set) and Path(p["png_path"]).exists()
    ]
    if not selected:
        return []

    sheets_dir = Path(output_dir).resolve() / "sheets"
    sheets_dir.mkdir(parents=True, exist_ok=True)
    # Remove stale sheet files from prior runs with a different page count
    for old_f in sheets_dir.glob("sheet_*.jpg"):
        try:
            old_f.unlink()
        except OSError:
            pass

    # Derive tile size from A4 aspect ratio so final stitched canvas strictly fits within cap_edge
    pad = 12
    banner_h = 28
    # Reference tile aspect ratio from first image
    with Image.open(selected[0]["png_path"]) as sample_im:
        src_w, src_h = sample_im.size
    aspect = src_h / max(1, src_w)

    # Initial tile width solving for max(total_w, total_h) <= cap_edge
    # total_w = cols * tw + (cols + 1) * pad
    # total_h = rows * (th + banner_h) + (rows + 1) * pad
    tw_from_w = (cap_edge - (cols + 1) * pad) / cols
    th_from_h = (cap_edge - (rows + 1) * pad) / rows - banner_h
    tw_from_h = th_from_h / max(0.1, aspect)
    tile_w = max(120, int(math.floor(min(tw_from_w, tw_from_h))))
    tile_h = max(120, int(math.floor(tile_w * aspect)))

    per_sheet = cols * rows
    font = _load_banner_font(16)
    results: list[dict] = []

    for s_idx in range(0, len(selected), per_sheet):
        chunk = selected[s_idx : s_idx + per_sheet]
        # Keep canvas compact even when a 2x1 sheet holds only 1 trailing page
        actual_cols = cols if len(chunk) >= cols else max(1, len(chunk))
        actual_rows = max(1, math.ceil(len(chunk) / actual_cols))
        canvas_w = actual_cols * tile_w + (actual_cols + 1) * pad
        canvas_h = actual_rows * (tile_h + banner_h) + (actual_rows + 1) * pad
        canvas = Image.new("RGB", (canvas_w, canvas_h), color=(236, 238, 242))
        draw = ImageDraw.Draw(canvas)

        sheet_pages: list[int] = []
        for idx, pinfo in enumerate(chunk):
            r = idx // actual_cols
            c = idx % actual_cols
            x = pad + c * (tile_w + pad)
            y = pad + r * (tile_h + banner_h + pad)
            pnum = int(pinfo["page"])
            sheet_pages.append(pnum)

            tags = []
            banner_color = (45, 55, 72)
            if pnum in blank_set:
                tags.append("BLANK")
                banner_color = (185, 28, 28)
            elif pnum in changed_set:
                tags.append("CHANGED")
                banner_color = (29, 78, 216)

            label = f"Page {pnum}" + (f" [{' '.join(tags)}]" if tags else "")
            draw.rectangle([x - 1, y - 1, x + tile_w, y + banner_h + tile_h], outline=(180, 185, 195), width=1)
            draw.rectangle([x, y, x + tile_w - 1, y + banner_h - 1], fill=banner_color)
            draw.text((x + 8, y + 5), label, fill=(255, 255, 255), font=font)

            with Image.open(pinfo["png_path"]) as im:
                resized = im.convert("RGB").resize((tile_w, tile_h), Image.Resampling.LANCZOS)
                canvas.paste(resized, (x, y + banner_h))

        # Safety clamp in case rounding pushed 1px over cap_edge
        if max(canvas.width, canvas.height) > cap_edge:
            scale = cap_edge / max(canvas.width, canvas.height)
            canvas = canvas.resize(
                (int(canvas.width * scale), int(canvas.height * scale)),
                Image.Resampling.LANCZOS,
            )

        sheet_num = (s_idx // per_sheet) + 1
        out_path = sheets_dir / f"sheet_{sheet_num:02d}_{layout}.jpg"
        canvas.save(str(out_path), format="JPEG", quality=jpeg_quality, optimize=True)
        size_kb = round(out_path.stat().st_size / 1024.0, 1)
        results.append(
            {
                "sheet_index": sheet_num,
                "layout": layout,
                "path": str(out_path),
                "pages": sheet_pages,
                "width": canvas.width,
                "height": canvas.height,
                "size_kb": size_kb,
            }
        )

    return results


def render_preview(
    docx_path: str,
    output_dir: str | None = None,
    dpi: int = 150,
    pages: list[int] | None = None,
    update_fields: bool = True,
    save_updated_docx: bool = True,
    sheet_layout: Literal["none", "2x1", "2x2"] = "2x1",
    sheet_scope: Literal["all", "changed"] = "all",
    use_warm_pool: bool = True,
) -> dict:
    """Refresh Word 2024 fields/TOC, export PDF, render PNGs, diff changed pages, and stitch contact sheets."""
    src = Path(docx_path).resolve()
    out_dir = Path(output_dir).resolve() if output_dir else src.parent / ".word_craft_preview" / src.stem
    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = out_dir / f"{src.stem}.pdf"
    state_path = out_dir / "render_state.json"

    prev_pages: dict[str, dict] = {}
    if state_path.exists():
        try:
            prev_pages = json.loads(state_path.read_text(encoding="utf-8")).get("pages", {})
        except Exception:
            prev_pages = {}

    export_info = update_fields_and_export_pdf(
        str(src),
        pdf_path=str(pdf_path),
        save_updated_docx=save_updated_docx,
        update_fields=update_fields,
        use_warm_pool=use_warm_pool,
    )

    zoom = float(dpi) / 72.0
    matrix = pymupdf.Matrix(zoom, zoom)
    selected = set(pages) if pages else None

    rendered_pages: list[dict] = []
    blank_pages: list[int] = []
    toc_pages: list[int] = []
    changed_pages: list[int] = []
    new_state_pages: dict[str, dict] = {}

    with pymupdf.open(str(pdf_path)) as pdf_doc:
        page_count = pdf_doc.page_count
        for idx in range(page_count):
            page_num = idx + 1
            page = pdf_doc.load_page(idx)
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            is_blank, text_chars = _is_page_blank(page, pix)
            if is_blank:
                blank_pages.append(page_num)

            fp = _page_fingerprint(page, pix, is_blank)
            new_state_pages[str(page_num)] = fp
            if export_info["toc_count"] > 0 and fp["is_toc_like"]:
                toc_pages.append(page_num)

            old_fp = prev_pages.get(str(page_num))
            if (
                old_fp is None
                or old_fp.get("text_hash") != fp["text_hash"]
                or old_fp.get("img_hash") != fp["img_hash"]
                or old_fp.get("is_blank") != fp["is_blank"]
            ):
                changed_pages.append(page_num)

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

    # If document shrank, flag the last surviving page so layout tail is reviewed
    if len(prev_pages) > page_count and page_count > 0 and page_count not in changed_pages:
        changed_pages.append(page_count)
        changed_pages.sort()

    state_path.write_text(
        json.dumps({"page_count": page_count, "pages": new_state_pages}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    rec_set = set(changed_pages) | set(blank_pages)
    if changed_pages:
        rec_set |= set(toc_pages)
    recommended_review_pages = sorted(rec_set)

    contact_sheets: list[dict] = []
    if sheet_layout != "none":
        target_pages = None
        if sheet_scope == "changed":
            target_pages = recommended_review_pages
        if target_pages is None or len(target_pages) > 0:
            contact_sheets = build_contact_sheets(
                rendered_pages,
                output_dir=out_dir,
                layout=sheet_layout,
                changed_pages=changed_pages,
                blank_pages=blank_pages,
                target_pages=target_pages,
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
        "changed_pages": changed_pages,
        "toc_pages": toc_pages,
        "recommended_review_pages": recommended_review_pages,
        "contact_sheets": contact_sheets,
        "rendered_pages": rendered_pages,
    }
