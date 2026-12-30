from pathlib import Path
import pytest
from PIL import Image
from word_craft import server


def test_e2e_mcp_tools_build_audit_and_render_full_cn_report(tmp_path):
    tool_names = set(server.mcp._tool_manager._tools.keys())
    expected_tools = {
        "word_list_open_docs",
        "word_open_or_attach",
        "word_save_and_snapshot",
        "word_restore_snapshot",
        "word_inspect_document",
        "word_extract_format_spec",
        "word_apply_format_spec",
        "word_format_range",
        "word_create_document",
        "word_insert_blocks",
        "word_delete_paragraphs",
        "word_fill_template",
        "word_clean_template_prompts",
        "word_insert_equation",
        "word_insert_table",
        "word_insert_figure",
        "word_configure_sections_and_headers",
        "word_insert_or_update_toc",
        "word_audit_format",
        "word_fix_audit_issues",
        "word_render_preview",
        "word_get_preview_image",
        "word_verify_document",
    }
    assert expected_tools == tool_names

    img = tmp_path / "circuit.png"
    Image.new("RGB", (600, 350), color=(230, 240, 255)).save(img)
    out = tmp_path / "full_report.docx"

    server.word_create_document(str(out), format_spec="cn_course_report_default")
    server.word_insert_blocks(
        str(out),
        [{"type": "paragraph", "text": "中原工学院 课程设计封面（保护区）", "role": "heading_1"}],
    )
    server.word_configure_sections_and_headers(
        str(out),
        section_index=0,
        header_text="",
        show_page_number=False,
        add_section_break_after_paragraph=0,
    )
    server.word_insert_or_update_toc(str(out), title="目 录", levels="1-3", refresh_now=False)
    server.word_configure_sections_and_headers(
        str(out),
        section_index=1,
        header_text="",
        show_page_number=True,
        page_number_format="upperRoman",
        restart_page_number_at=1,
        add_section_break_after_paragraph=-1,
    )
    server.word_insert_blocks(
        str(out),
        [
            {"type": "heading", "level": 1, "text": "1 任务和要求"},
            {"type": "heading", "level": 2, "text": "1.1 课设设计的目的"},
            {
                "type": "paragraph",
                "text": "本课程设计基于 Altium Designer 完成飞控硬件电路原理图与 PCB 设计，验证宋体小四与 Times New Roman 小四 1.5 倍行距混排。",
            },
        ],
    )
    server.word_insert_equation(
        str(out), r"f_0 = \frac{1}{2\pi\sqrt{LC}}", mode="numbered", equation_number="(1-1)"
    )
    server.word_insert_table(
        str(out),
        headers=["元件", "封装", "数量"],
        rows=[["STM32F405", "LQFP64", "1"], ["AMS1117-3.3", "SOT-223", "1"]],
        style="three_line",
        caption="表 1-1 主要元器件参数表",
    )
    server.word_insert_figure(str(out), str(img), caption="图 1-1 飞控硬件原理图", width_ratio=0.8)
    server.word_configure_sections_and_headers(
        str(out),
        section_index=2,
        header_text="中原工学院实习报告",
        show_page_number=True,
        page_number_format="decimal",
        restart_page_number_at=1,
    )

    preview = server.word_render_preview(str(out), output_dir=str(tmp_path / "preview"), dpi=120)
    assert preview["page_count"] >= 3
    assert preview["blank_pages"] == []
    assert all(Path(p["png_path"]).exists() for p in preview["rendered_pages"])

    img_obj = server.word_get_preview_image(preview["rendered_pages"][0]["png_path"])
    ic = img_obj.to_image_content()
    assert ic.type == "image"
    assert ic.mime_type == "image/jpeg"
    assert len(ic.data) > 100

    img_png = server.word_get_preview_image(preview["rendered_pages"][0]["png_path"], lossless=True)
    ic_png = img_png.to_image_content()
    assert ic_png.type == "image"
    assert ic_png.mime_type == "image/png"

    with pytest.raises(FileNotFoundError):
        server.word_get_preview_image(str(tmp_path / "missing.png"))

    audit = server.word_audit_format(
        str(out),
        format_spec="cn_course_report_default",
        exclude_sections=[0, 1],
        rendered_page_count=preview["page_count"],
    )
    assert audit["passed"] is True, f"Audit failed: {audit['violations']}"
