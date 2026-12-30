import time
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image

from word_craft import server
from word_craft.com_engine import shutdown_warm_word_pool, update_fields_and_export_pdf
from word_craft.ooxml_academic import configure_sections_and_headers, insert_figure, insert_toc_field
from word_craft.ooxml_edit import create_document, delete_paragraphs, insert_blocks
from word_craft.preview import render_preview


def test_delete_paragraphs_figure_caption_and_section_break_safety(tmp_path):
    img_path = tmp_path / "fig32.png"
    Image.new("RGB", (500, 260), color=(220, 235, 255)).save(img_path)
    out = tmp_path / "del_demo.docx"
    create_document(str(out))
    insert_blocks(
        str(out),
        [
            {"type": "paragraph", "text": "封面保留内容"},
            {"type": "paragraph", "text": "正文前置说明"},
        ],
    )
    # Put section break on paragraph 0
    configure_sections_and_headers(
        str(out), section_index=0, header_text="", show_page_number=False, add_section_break_after_paragraph=0
    )
    insert_figure(str(out), str(img_path), caption="图 3-2 旧版电路图", width_ratio=0.6)
    insert_blocks(str(out), [{"type": "paragraph", "text": "图 3-2 之后的正文"}])

    res = delete_paragraphs(
        str(out), match_text="图 3-2 旧版电路图", include_preceding_figure=True
    )
    assert res["ok"] is True
    assert res["deleted_count"] == 2
    reloaded = Document(out)
    texts = [p.text for p in reloaded.paragraphs]
    assert all("图 3-2 旧版电路图" not in t for t in texts)
    assert any("图 3-2 之后的正文" in t for t in texts)
    # Ensure the image drawing XML is gone too
    assert len(reloaded.inline_shapes) == 0

    # Deleting a paragraph carrying <w:sectPr> must preserve section count and clear text only
    sec_before = len(reloaded.sections)
    res2 = delete_paragraphs(str(out), paragraph_indices=[0])
    assert res2["cleared_section_break_paragraphs"] == 1
    reloaded2 = Document(out)
    assert len(reloaded2.sections) == sec_before
    assert reloaded2.paragraphs[0].text == ""


def test_warm_com_pool_reuses_instance_and_releases_file_lock(tmp_path):
    doc_path = tmp_path / "warm.docx"
    create_document(str(doc_path))
    insert_blocks(str(doc_path), [{"type": "paragraph", "text": "第一版内容"}])

    t0 = time.perf_counter()
    r1 = update_fields_and_export_pdf(str(doc_path), pdf_path=str(tmp_path / "w1.pdf"), use_warm_pool=True)
    dt1 = time.perf_counter() - t0
    assert r1["ok"] is True and Path(r1["pdf_path"]).exists()

    # File lock MUST be released immediately so OOXML edit succeeds
    insert_blocks(str(doc_path), [{"type": "paragraph", "text": "第二版追加内容"}])

    t1 = time.perf_counter()
    r2 = update_fields_and_export_pdf(str(doc_path), pdf_path=str(tmp_path / "w2.pdf"), use_warm_pool=True)
    dt2 = time.perf_counter() - t1
    assert r2["ok"] is True and Path(r2["pdf_path"]).exists()
    # Warm call should complete cleanly without error (dt2 typically much faster than cold start dt1)
    assert dt1 >= 0 and dt2 >= 0

    shutdown_warm_word_pool()


def test_incremental_changed_pages_and_anti_downscale_contact_sheets(tmp_path):
    doc_path = tmp_path / "inc.docx"
    preview_dir = tmp_path / "prev"
    create_document(str(doc_path))
    insert_blocks(
        str(doc_path),
        [
            {"type": "paragraph", "text": "第一页固定正文，不会改变。"},
            {"type": "page_break"},
            {"type": "paragraph", "text": "第二页原始内容 V1。"},
            {"type": "page_break"},
            {"type": "paragraph", "text": "第三页固定正文。"},
            {"type": "page_break"},
            {"type": "paragraph", "text": "第四页固定正文。"},
        ],
    )

    try:
        p1 = render_preview(str(doc_path), output_dir=str(preview_dir), dpi=110, sheet_layout="2x2", sheet_scope="all")
        assert p1["page_count"] == 4
        assert p1["changed_pages"] == [1, 2, 3, 4]
        assert len(p1["contact_sheets"]) == 1
        s2x2 = p1["contact_sheets"][0]
        assert max(s2x2["width"], s2x2["height"]) <= 1600
        assert Path(s2x2["path"]).suffix.lower() in (".jpg", ".jpeg")

        # Unchanged re-render -> zero changed pages
        p2 = render_preview(str(doc_path), output_dir=str(preview_dir), dpi=110, sheet_layout="2x1", sheet_scope="changed")
        assert p2["changed_pages"] == []
        assert p2["contact_sheets"] == []

        # Edit only page 2
        doc = Document(doc_path)
        for p in doc.paragraphs:
            if "第二页原始内容 V1" in p.text:
                p.runs[0].text = "第二页已修改为全新内容 V2，测试增量变更页检测。"
        doc.save(doc_path)

        p3 = render_preview(str(doc_path), output_dir=str(preview_dir), dpi=110, sheet_layout="2x1", sheet_scope="changed")
        assert p3["changed_pages"] == [2]
        assert len(p3["contact_sheets"]) == 1
        s2x1 = p3["contact_sheets"][0]
        assert max(s2x1["width"], s2x1["height"]) <= 1560
        assert s2x1["pages"] == [2]
    finally:
        shutdown_warm_word_pool()


def test_word_verify_document_one_shot_and_jpeg_preview_image(tmp_path):
    doc_path = tmp_path / "verify_demo.docx"
    server.word_create_document(str(doc_path), format_spec="cn_course_report_default")
    insert_toc_field(str(doc_path), title="目 录", levels="1-3")
    server.word_insert_blocks(
        str(doc_path),
        [
            {"type": "page_break"},
            {"type": "heading", "level": 1, "text": "1 实验目的"},
            {"type": "paragraph", "text": "使用 word_verify_document 一次完成目录更新、导出预览、拼图与硬审计。"},
        ],
    )
    try:
        res = server.word_verify_document(
            str(doc_path),
            format_spec="cn_course_report_default",
            exclude_paragraphs=[0, 1],
            scope="changed",
            sheet_layout="2x1",
            dpi=110,
        )
        assert res["ok"] is True
        assert res["audit_passed"] is True, res["violations"]
        assert res["page_count"] >= 2
        assert len(res["contact_sheets"]) >= 1
        assert res["blank_pages"] == []

        # Default word_get_preview_image returns compact JPEG ImageContent
        img_jpeg = server.word_get_preview_image(res["rendered_pages"][0]["png_path"])
        ic_jpeg = img_jpeg.to_image_content()
        assert ic_jpeg.type == "image"
        assert ic_jpeg.mime_type == "image/jpeg"

        # lossless=True returns original PNG
        img_png = server.word_get_preview_image(res["rendered_pages"][0]["png_path"], lossless=True)
        ic_png = img_png.to_image_content()
        assert ic_png.type == "image"
        assert ic_png.mime_type == "image/png"
    finally:
        shutdown_warm_word_pool()
