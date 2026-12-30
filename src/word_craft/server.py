"""word_craft MCP Server (mcp 2.x MCPServer stdio transport) exposing 20 precision Word tools."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Literal

from mcp.server.mcpserver import Image, MCPServer
from PIL import Image as PILImage

from word_craft.audit import audit_format, fix_audit_issues
from word_craft.com_engine import (
    LiveWordController,
    list_open_word_docs,
    update_fields_and_export_pdf,
)
from word_craft.ooxml_academic import (
    configure_sections_and_headers,
    insert_equation,
    insert_figure,
    insert_table,
    insert_toc_field,
)
from word_craft.ooxml_edit import (
    apply_format_spec,
    clean_template_prompts,
    create_document,
    delete_paragraphs,
    fill_template,
    format_paragraph_range,
    insert_blocks,
)
from word_craft.ooxml_inspect import extract_format_spec, inspect_document
from word_craft.preview import render_preview
from word_craft.session import SessionManager

mcp = MCPServer("word-craft")
_sessions = SessionManager(max_snapshots=10)


def _check_not_live_locked(docx_path: str, tool_name: str) -> None:
    open_info = _sessions.is_open_in_word(docx_path)
    if open_info is not None:
        raise RuntimeError(
            f"{open_info['name']!r} is currently open in Microsoft Word. "
            f"Close it before calling OOXML-level {tool_name}, or use live-supported tools "
            "(word_insert_blocks / word_fill_template / word_format_range / word_insert_or_update_toc)."
        )


# ---------------------------------------------------------------------------
# 1. Session & Live Control (4 tools)
# ---------------------------------------------------------------------------


@mcp.tool()
def word_list_open_docs() -> dict:
    """List documents currently open in the running Microsoft Word 2024 window (read-only)."""
    docs = list_open_word_docs()
    return {"count": len(docs), "documents": docs}


@mcp.tool()
def word_open_or_attach(
    target: str,
    mode: Literal["auto", "file", "live"] = "auto",
    create_working_copy: bool = True,
) -> dict:
    """Attach to an open Word window or open a disk .docx (backing up / creating a working copy)."""
    return _sessions.open_or_attach(target, mode=mode, create_working_copy=create_working_copy)


@mcp.tool()
def word_save_and_snapshot(docx_path: str, label: str = "manual") -> dict:
    """Save (via COM if open live) and create a timestamped snapshot copy (keeps last 10)."""
    return _sessions.save_and_snapshot(docx_path, label=label)


@mcp.tool()
def word_restore_snapshot(snapshot_path: str, target_path: str) -> dict:
    """Restore a previously saved snapshot back onto target_path."""
    return _sessions.restore_snapshot(snapshot_path, target_path)


# ---------------------------------------------------------------------------
# 2. Template Inspection (2 tools)
# ---------------------------------------------------------------------------


@mcp.tool()
def word_inspect_document(docx_path: str, max_paragraphs: int = 300) -> dict:
    """Map sections, headers/footers, outline, tables, placeholders, yellow/blue/red markers, and word count."""
    return inspect_document(docx_path, max_paragraphs=max_paragraphs)


@mcp.tool()
def word_extract_format_spec(docx_path: str, name: str = "extracted") -> dict:
    """Reverse-extract a FormatSpec JSON constitution from an existing Word template."""
    return extract_format_spec(docx_path, name=name).model_dump()


# ---------------------------------------------------------------------------
# 3. FormatSpec & Styling (2 tools)
# ---------------------------------------------------------------------------


@mcp.tool()
def word_apply_format_spec(
    docx_path: str,
    format_spec: str | dict = "cn_course_report_default",
    exclude_paragraphs: list[int] | None = None,
    exclude_sections: list[int] | None = None,
) -> dict:
    """Enforce FormatSpec dual fonts, sizes, line spacing, and char indents across non-excluded areas."""
    _check_not_live_locked(docx_path, "word_apply_format_spec")
    return apply_format_spec(
        docx_path,
        format_spec=format_spec,
        exclude_paragraphs=exclude_paragraphs,
        exclude_sections=exclude_sections,
    )


@mcp.tool()
def word_format_range(
    docx_path: str,
    start_index: int,
    end_index: int,
    role_override: dict,
    base_format_spec: str | dict = "cn_course_report_default",
    mode: Literal["auto", "file", "live"] = "auto",
) -> dict:
    """Adjust font, size (supports Chinese aliases like '小四'), spacing, or indent on a paragraph range."""
    is_live = _sessions.is_open_in_word(docx_path) is not None
    if mode == "live" or (mode == "auto" and is_live):
        with LiveWordController() as ctrl:
            return ctrl.live_format_range(
                docx_path, start_index, end_index, role_override, base_format_spec=base_format_spec
            )
    _check_not_live_locked(docx_path, "word_format_range")
    return format_paragraph_range(
        docx_path,
        start_index=start_index,
        end_index=end_index,
        role_override=role_override,
        base_format_spec=base_format_spec,
    )


# ---------------------------------------------------------------------------
# 4. Creation & Lossless Editing (5 tools)
# ---------------------------------------------------------------------------


@mcp.tool()
def word_create_document(
    output_path: str,
    format_spec: str | dict = "cn_course_report_default",
) -> dict:
    """Create a new .docx initialized with FormatSpec page setup, docDefaults, and heading/body styles."""
    return create_document(output_path, format_spec=format_spec)


@mcp.tool()
def word_insert_blocks(
    docx_path: str,
    blocks: list[dict],
    format_spec: str | dict = "cn_course_report_default",
    insert_after_paragraph: int | None = None,
    insert_after_text: str | None = None,
    mode: Literal["auto", "file", "live"] = "auto",
) -> dict:
    """Insert heading/paragraph/page_break blocks bound to FormatSpec (supports live Word UndoRecord)."""
    is_live = _sessions.is_open_in_word(docx_path) is not None
    if mode == "live" or (mode == "auto" and is_live):
        with LiveWordController() as ctrl:
            return ctrl.live_insert_blocks(docx_path, blocks, format_spec=format_spec)
    _check_not_live_locked(docx_path, "word_insert_blocks")
    return insert_blocks(
        docx_path,
        blocks=blocks,
        format_spec=format_spec,
        insert_after_paragraph=insert_after_paragraph,
        insert_after_text=insert_after_text,
    )


@mcp.tool()
def word_delete_paragraphs(
    docx_path: str,
    paragraph_indices: list[int] | None = None,
    start_index: int | None = None,
    end_index: int | None = None,
    match_text: str | None = None,
    include_preceding_figure: bool = False,
    include_following_caption: bool = False,
    max_matches: int | None = None,
) -> dict:
    """Atomically delete paragraphs by index, range, or text match (supports removing paired figure/caption)."""
    _check_not_live_locked(docx_path, "word_delete_paragraphs")
    return delete_paragraphs(
        docx_path,
        paragraph_indices=paragraph_indices,
        start_index=start_index,
        end_index=end_index,
        match_text=match_text,
        include_preceding_figure=include_preceding_figure,
        include_following_caption=include_following_caption,
        max_matches=max_matches,
    )


@mcp.tool()
def word_fill_template(
    docx_path: str,
    replacements: dict[str, str],
    table_cells: list[dict] | None = None,
    preserve_run_format: bool = True,
    mode: Literal["auto", "file", "live"] = "auto",
) -> dict:
    """Losslessly replace placeholders (even split across runs) and fill table cells preserving cover fonts."""
    is_live = _sessions.is_open_in_word(docx_path) is not None
    if mode == "live" or (mode == "auto" and is_live):
        with LiveWordController() as ctrl:
            return ctrl.live_replace_text(docx_path, replacements)
    _check_not_live_locked(docx_path, "word_fill_template")
    return fill_template(
        docx_path,
        replacements=replacements,
        table_cells=table_cells,
        preserve_run_format=preserve_run_format,
    )


@mcp.tool()
def word_clean_template_prompts(
    docx_path: str,
    remove_yellow: bool = True,
    remove_blue: bool = True,
    preserve_red: bool = True,
    remove_empty_paragraphs: bool = True,
) -> dict:
    """Remove yellow-highlighted and blue instructional template prompts while preserving mandatory red text."""
    _check_not_live_locked(docx_path, "word_clean_template_prompts")
    return clean_template_prompts(
        docx_path,
        remove_yellow=remove_yellow,
        remove_blue=remove_blue,
        preserve_red=preserve_red,
        remove_empty_paragraphs=remove_empty_paragraphs,
    )


# ---------------------------------------------------------------------------
# 5. Academic Elements (5 tools)
# ---------------------------------------------------------------------------


@mcp.tool()
def word_insert_equation(
    docx_path: str,
    latex: str,
    mode: Literal["display", "inline", "numbered"] = "display",
    equation_number: str | None = None,
    insert_after_paragraph: int | None = None,
    format_spec: str | dict = "cn_course_report_default",
) -> dict:
    """Convert LaTeX to a native editable Word OMML equation via Office 2024 MML2OMML.XSL (no Pandoc)."""
    _check_not_live_locked(docx_path, "word_insert_equation")
    return insert_equation(
        docx_path,
        latex=latex,
        mode=mode,
        equation_number=equation_number,
        insert_after_paragraph=insert_after_paragraph,
        format_spec=format_spec,
    )


@mcp.tool()
def word_insert_table(
    docx_path: str,
    headers: list[str],
    rows: list[list[str]],
    style: Literal["three_line", "grid"] = "three_line",
    caption: str | None = None,
    insert_after_paragraph: int | None = None,
    format_spec: str | dict = "cn_course_report_default",
) -> dict:
    """Insert an academic three-line or grid table with repeating header, cantSplit rows, and top caption."""
    _check_not_live_locked(docx_path, "word_insert_table")
    return insert_table(
        docx_path,
        headers=headers,
        rows=rows,
        style=style,
        caption=caption,
        insert_after_paragraph=insert_after_paragraph,
        format_spec=format_spec,
    )


@mcp.tool()
def word_insert_figure(
    docx_path: str,
    image_path: str,
    caption: str | None = None,
    width_cm: float | None = None,
    width_ratio: float | None = None,
    rotate_90: bool = False,
    insert_after_paragraph: int | None = None,
    format_spec: str | dict = "cn_course_report_default",
) -> dict:
    """Insert a standalone centered figure (by cm or printable-width ratio, optional 90-deg rotate) with bottom caption."""
    _check_not_live_locked(docx_path, "word_insert_figure")
    return insert_figure(
        docx_path,
        image_path=image_path,
        caption=caption,
        width_cm=width_cm,
        width_ratio=width_ratio,
        rotate_90=rotate_90,
        insert_after_paragraph=insert_after_paragraph,
        format_spec=format_spec,
    )


@mcp.tool()
def word_configure_sections_and_headers(
    docx_path: str,
    section_index: int,
    header_text: str | None = None,
    show_page_number: bool = True,
    page_number_format: Literal["decimal", "upperRoman", "lowerRoman"] = "decimal",
    restart_page_number_at: int | None = None,
    unlink_previous: bool = True,
    header_border_bottom: bool = True,
    add_section_break_after_paragraph: int | None = None,
    format_spec: str | dict = "cn_course_report_default",
) -> dict:
    """Configure section break, header text/border, footer PAGE field, numbering format, and page 1 restart."""
    _check_not_live_locked(docx_path, "word_configure_sections_and_headers")
    return configure_sections_and_headers(
        docx_path,
        section_index=section_index,
        header_text=header_text,
        show_page_number=show_page_number,
        page_number_format=page_number_format,
        restart_page_number_at=restart_page_number_at,
        unlink_previous=unlink_previous,
        header_border_bottom=header_border_bottom,
        add_section_break_after_paragraph=add_section_break_after_paragraph,
        format_spec=format_spec,
    )


@mcp.tool()
def word_insert_or_update_toc(
    docx_path: str,
    title: str = "目 录",
    levels: str = "1-3",
    insert_after_paragraph: int | None = None,
    refresh_now: bool = True,
    update_only: bool = False,
    format_spec: str | dict = "cn_course_report_default",
) -> dict:
    """Insert a native Word TOC field and/or refresh all TOC/page-number fields via Office 2024 COM."""
    if _sessions.is_open_in_word(docx_path) is not None:
        if update_only:
            return LiveWordController().live_update_fields(docx_path)
        raise RuntimeError(
            "Document is open in Word. Close it to insert a new TOC field, or pass update_only=True to refresh live."
        )

    res = {}
    if not update_only:
        res = insert_toc_field(
            docx_path,
            title=title,
            levels=levels,
            insert_after_paragraph=insert_after_paragraph,
            format_spec=format_spec,
        )
    if refresh_now:
        com_info = update_fields_and_export_pdf(docx_path, save_updated_docx=True, update_fields=True)
        res["refreshed"] = True
        res["toc_count"] = com_info["toc_count"]
    else:
        res["refreshed"] = False
    res["ok"] = True
    return res


# ---------------------------------------------------------------------------
# 6. Two-Layer QA & Visual Preview (5 tools)
# ---------------------------------------------------------------------------


@mcp.tool()
def word_audit_format(
    docx_path: str,
    format_spec: str | dict = "cn_course_report_default",
    exclude_sections: list[int] | None = None,
    exclude_paragraphs: list[int] | None = None,
    rendered_page_count: int | None = None,
) -> dict:
    """Run zero-tolerance inheritance-aware OOXML audit (fonts, theme leaks, sizes, spacing, prompts, placeholders, words)."""
    return audit_format(
        docx_path,
        format_spec=format_spec,
        exclude_sections=exclude_sections,
        exclude_paragraphs=exclude_paragraphs,
        rendered_page_count=rendered_page_count,
    )


@mcp.tool()
def word_fix_audit_issues(
    docx_path: str,
    format_spec: str | dict = "cn_course_report_default",
    exclude_sections: list[int] | None = None,
    exclude_paragraphs: list[int] | None = None,
    clean_prompts: bool = False,
) -> dict:
    """Safely auto-fix typography, theme leaks, line spacing, and indents (optionally removing yellow/blue prompts)."""
    _check_not_live_locked(docx_path, "word_fix_audit_issues")
    return fix_audit_issues(
        docx_path,
        format_spec=format_spec,
        exclude_sections=exclude_sections,
        exclude_paragraphs=exclude_paragraphs,
        clean_prompts=clean_prompts,
    )


@mcp.tool()
def word_render_preview(
    docx_path: str,
    output_dir: str | None = None,
    dpi: int = 120,
    pages: list[int] | None = None,
    update_fields: bool = True,
    sheet_layout: Literal["none", "2x1", "2x2"] = "2x1",
    sheet_scope: Literal["all", "changed"] = "all",
) -> dict:
    """Refresh fields/TOC in warm Office 2024, export PDF, render PNGs, detect changed/blank pages, and stitch contact sheets."""
    _check_not_live_locked(docx_path, "word_render_preview")
    return render_preview(
        docx_path,
        output_dir=output_dir,
        dpi=dpi,
        pages=pages,
        update_fields=update_fields,
        sheet_layout=sheet_layout,
        sheet_scope=sheet_scope,
    )


@mcp.tool()
def word_verify_document(
    docx_path: str,
    format_spec: str | dict = "cn_course_report_default",
    exclude_sections: list[int] | None = None,
    exclude_paragraphs: list[int] | None = None,
    scope: Literal["changed", "all"] = "changed",
    sheet_layout: Literal["2x1", "2x2", "none"] = "2x1",
    dpi: int = 120,
    output_dir: str | None = None,
    update_fields: bool = True,
) -> dict:
    """One-shot QA gate: refresh fields/TOC (warm Word 2024), detect blank/changed pages, build contact sheets, and audit OOXML."""
    _check_not_live_locked(docx_path, "word_verify_document")
    preview = render_preview(
        docx_path,
        output_dir=output_dir,
        dpi=dpi,
        update_fields=update_fields,
        sheet_layout=sheet_layout,
        sheet_scope=scope,
        use_warm_pool=True,
    )
    audit = audit_format(
        docx_path,
        format_spec=format_spec,
        exclude_sections=exclude_sections,
        exclude_paragraphs=exclude_paragraphs,
        rendered_page_count=preview["page_count"],
    )
    return {
        "ok": True,
        "docx_path": preview["docx_path"],
        "pdf_path": preview["pdf_path"],
        "audit_passed": audit["passed"],
        "violation_count": audit["summary"]["violation_count"],
        "violations": audit["violations"],
        "word_stats": audit["summary"]["word_stats"],
        "page_count": preview["page_count"],
        "toc_count": preview["toc_count"],
        "blank_pages": preview["blank_pages"],
        "changed_pages": preview["changed_pages"],
        "recommended_review_pages": preview["recommended_review_pages"],
        "contact_sheets": preview["contact_sheets"],
        "rendered_pages": preview["rendered_pages"],
    }


_ALLOWED_PREVIEW_EXTS = {".png", ".jpg", ".jpeg", ".webp"}


@mcp.tool()
def word_get_preview_image(
    image_path: str,
    max_edge: int = 1600,
    jpeg_quality: int = 85,
    lossless: bool = False,
) -> Image:
    """Return a rendered preview image as lightweight JPEG (or lossless PNG) MCP ImageContent."""
    p = Path(image_path).resolve()
    if not p.exists() or not p.is_file():
        raise FileNotFoundError(f"Preview image not found: {p}")
    ext = p.suffix.lower()
    if ext not in _ALLOWED_PREVIEW_EXTS:
        raise ValueError(f"Unsupported preview image format {ext!r}. Allowed: {sorted(_ALLOWED_PREVIEW_EXTS)}")
    if lossless:
        return Image(path=p)

    with PILImage.open(p) as im:
        rgb = im.convert("RGB")
        if max_edge > 0 and max(rgb.width, rgb.height) > max_edge:
            scale = max_edge / max(rgb.width, rgb.height)
            rgb = rgb.resize(
                (max(1, int(rgb.width * scale)), max(1, int(rgb.height * scale))),
                PILImage.Resampling.LANCZOS,
            )
        buf = BytesIO()
        rgb.save(buf, format="JPEG", quality=jpeg_quality, optimize=True)
        return Image(data=buf.getvalue(), format="jpeg")


def main() -> None:
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
