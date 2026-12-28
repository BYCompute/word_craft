from pathlib import Path
import pytest
from word_craft.com_engine import WordBackgroundRunner, list_open_word_docs
from word_craft.ooxml_academic import insert_equation, insert_toc_field
from word_craft.ooxml_edit import create_document, insert_blocks
from word_craft.preview import render_preview


def test_com_renders_equation_and_updates_toc_to_pdf(tmp_path):
    doc_path = tmp_path / "academic.docx"
    create_document(str(doc_path), "cn_course_report_default")
    insert_toc_field(str(doc_path), title="目 录", levels="1-3")
    insert_blocks(
        str(doc_path),
        [
            {"type": "page_break"},
            {"type": "heading", "level": 1, "text": "1 绪论"},
            {"type": "paragraph", "text": "测试 Word 2024 自动更新目录页码与原生公式渲染。"},
        ],
    )
    insert_equation(str(doc_path), r"E = mc^2", mode="numbered", equation_number="(1-1)")

    res = render_preview(str(doc_path), output_dir=str(tmp_path / "preview"), dpi=120)
    assert res["page_count"] >= 2
    assert Path(res["pdf_path"]).exists()
    assert all(Path(p["png_path"]).exists() for p in res["rendered_pages"])


def test_preview_detects_blank_page_and_reports_page_count(tmp_path):
    doc_path = tmp_path / "blank.docx"
    create_document(str(doc_path), "cn_course_report_default")
    insert_blocks(
        str(doc_path),
        [
            {"type": "paragraph", "text": "第一页内容"},
            {"type": "page_break"},
            {"type": "page_break"},
            {"type": "paragraph", "text": "第三页内容"},
        ],
    )
    res = render_preview(str(doc_path), output_dir=str(tmp_path / "preview_blank"), dpi=100)
    assert res["page_count"] == 3
    assert 2 in res["blank_pages"]


def test_com_background_quits_owned_instance_on_error(tmp_path):
    with pytest.raises(RuntimeError):
        with WordBackgroundRunner() as runner:
            assert runner.app is not None
            raise RuntimeError("simulated failure")
    assert isinstance(list_open_word_docs(), list)
