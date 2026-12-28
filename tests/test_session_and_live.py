from pathlib import Path
from unittest.mock import MagicMock

import pytest
from docx import Document
from word_craft.com_engine import LiveWordController
from word_craft.ooxml_edit import create_document, insert_blocks
from word_craft.session import SessionManager


def test_session_snapshot_and_restore_roundtrip(tmp_path):
    doc_path = tmp_path / "draft.docx"
    create_document(str(doc_path))
    insert_blocks(str(doc_path), [{"type": "paragraph", "text": "版本一"}])

    mgr = SessionManager()
    snap = mgr.save_and_snapshot(str(doc_path), label="v1")
    assert Path(snap["snapshot_path"]).exists()

    insert_blocks(str(doc_path), [{"type": "paragraph", "text": "版本二"}])
    restored = mgr.restore_snapshot(snap["snapshot_path"], str(doc_path))
    assert restored["ok"] is True
    texts = [p.text for p in Document(doc_path).paragraphs]
    assert "版本一" in texts and "版本二" not in texts


def test_session_open_or_attach_creates_working_copy_and_prunes_snapshots(tmp_path):
    tpl = tmp_path / "teacher_tpl.docx"
    create_document(str(tpl))
    mgr = SessionManager(max_snapshots=3)

    res = mgr.open_or_attach(str(tpl), mode="file", create_working_copy=True)
    assert res["mode"] == "file"
    assert Path(res["active_path"]).exists()
    assert res["active_path"] != str(tpl.resolve())

    for i in range(5):
        mgr.save_and_snapshot(str(tpl), label=f"s{i}")
    snaps = mgr.list_snapshots(str(tpl))
    assert len(snaps) == 3


def test_live_undo_record_closes_on_exception():
    fake_app = MagicMock()
    ctrl = LiveWordController(app=fake_app)
    with pytest.raises(ValueError):
        with ctrl.undo_group("test edit"):
            raise ValueError("boom")
    fake_app.UndoRecord.StartCustomRecord.assert_called_once_with("test edit")
    fake_app.UndoRecord.EndCustomRecord.assert_called_once()
