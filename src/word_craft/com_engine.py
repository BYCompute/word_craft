"""Office LTSC 2024 COM engine: isolated background runner + live window controller."""

from __future__ import annotations

import atexit
import gc
import queue
import threading
from contextlib import contextmanager
from pathlib import Path
from typing import Callable, Iterator, TypeVar

from word_craft.models import FormatSpec, RoleStyleSpec, load_format_spec

_T = TypeVar("_T")

_WD_EXPORT_FORMAT_PDF = 17
_WD_DO_NOT_SAVE_CHANGES = 0
_WD_ALERTS_NONE = 0
_MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3
_WD_LINE_SPACE_MULTIPLE = 5
_WD_LINE_SPACE_EXACTLY = 4
_WD_ALIGN_MAP = {
    "left": 0,
    "center": 1,
    "right": 2,
    "justify": 3,
}


class WordBackgroundRunner:
    """Isolated headless Office 2024 COM instance guaranteed to quit cleanly on exit."""

    def __init__(self) -> None:
        self.app = None
        self._opened_docs: list = []
        self._co_initialized = False

    def __enter__(self) -> "WordBackgroundRunner":
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        self._co_initialized = True
        try:
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = False
            app.DisplayAlerts = _WD_ALERTS_NONE
            try:
                app.AutomationSecurity = _MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            except Exception:
                pass
            try:
                app.Options.UpdateLinksAtOpen = False
            except Exception:
                pass
            self.app = app
            return self
        except Exception:
            self._cleanup()
            raise

    def open_document(self, docx_path: str, read_only: bool = False):
        abs_path = str(Path(docx_path).resolve())
        doc = self.app.Documents.Open(
            FileName=abs_path,
            ConfirmConversions=False,
            ReadOnly=read_only,
            AddToRecentFiles=False,
            Visible=False,
        )
        self._opened_docs.append(doc)
        return doc

    def _cleanup(self) -> None:
        for doc in reversed(self._opened_docs):
            try:
                doc.Close(SaveChanges=_WD_DO_NOT_SAVE_CHANGES)
            except Exception:
                pass
            del doc
        self._opened_docs.clear()

        if self.app is not None:
            app_ref = self.app
            self.app = None
            try:
                # Word 2024 may drop the RPC connection mid-Quit (0x800706be), which is expected
                app_ref.Quit(_WD_DO_NOT_SAVE_CHANGES)
            except Exception:
                pass
            del app_ref

        if self._co_initialized:
            try:
                import gc
                import pythoncom

                gc.collect()
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self._co_initialized = False

    def __exit__(self, exc_type, exc, tb) -> bool:
        self._cleanup()
        return False


def _update_all_word_fields(doc) -> None:
    """Update body fields, TOCs, headers, and footers in real Office 2024 layout engine."""
    try:
        doc.Repaginate()
    except Exception:
        pass
    try:
        doc.Fields.Update()
    except Exception:
        pass
    try:
        for i in range(1, doc.TablesOfContents.Count + 1):
            doc.TablesOfContents(i).Update()
    except Exception:
        pass
    try:
        for sec_idx in range(1, doc.Sections.Count + 1):
            sec = doc.Sections(sec_idx)
            for j in range(1, sec.Headers.Count + 1):
                try:
                    sec.Headers(j).Range.Fields.Update()
                except Exception:
                    pass
            for j in range(1, sec.Footers.Count + 1):
                try:
                    sec.Footers(j).Range.Fields.Update()
                except Exception:
                    pass
    except Exception:
        pass
    try:
        doc.Repaginate()
    except Exception:
        pass


class _WarmWordPool:
    """Dedicated STA-thread warm headless Office 2024 COM instance with idle auto-quit."""

    def __init__(self, keep_alive_sec: float = 60.0) -> None:
        self.keep_alive_sec = float(keep_alive_sec)
        self._lock = threading.Lock()
        self._thread: threading.Thread | None = None
        self._tasks: queue.Queue = queue.Queue()

    def _ensure_thread(self) -> None:
        with self._lock:
            if self._thread is None or not self._thread.is_alive():
                self._thread = threading.Thread(
                    target=self._worker_loop,
                    name="word-craft-com-sta",
                    daemon=True,
                )
                self._thread.start()

    def _spawn_app(self):
        import win32com.client

        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = _WD_ALERTS_NONE
        try:
            app.AutomationSecurity = _MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        except Exception:
            pass
        try:
            app.Options.UpdateLinksAtOpen = False
        except Exception:
            pass
        return app

    def _quit_app(self, app) -> None:
        if app is None:
            return
        try:
            app.Quit(_WD_DO_NOT_SAVE_CHANGES)
        except Exception:
            pass
        del app
        gc.collect()

    def _worker_loop(self) -> None:
        import pythoncom

        pythoncom.CoInitialize()
        app = None
        try:
            while True:
                try:
                    item = self._tasks.get(timeout=self.keep_alive_sec)
                except queue.Empty:
                    if app is not None:
                        self._quit_app(app)
                        app = None
                    continue

                if item is None:
                    break

                fn, done_evt, holder = item
                if isinstance(fn, str) and fn == "__QUIT__":
                    if app is not None:
                        self._quit_app(app)
                        app = None
                    holder["result"] = True
                    done_evt.set()
                    continue

                last_exc: Exception | None = None
                for attempt in range(2):
                    try:
                        if app is None:
                            app = self._spawn_app()
                        holder["result"] = fn(app)
                        last_exc = None
                        break
                    except Exception as exc:
                        last_exc = exc
                        # Discard potentially broken COM instance and retry once
                        if app is not None:
                            self._quit_app(app)
                            app = None
                        if attempt == 1:
                            break
                if last_exc is not None:
                    holder["error"] = last_exc
                done_evt.set()
        finally:
            if app is not None:
                self._quit_app(app)
                app = None
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    def run(self, fn: Callable[..., _T]) -> _T:
        self._ensure_thread()
        done_evt = threading.Event()
        holder: dict = {}
        self._tasks.put((fn, done_evt, holder))
        done_evt.wait()
        if "error" in holder:
            raise holder["error"]
        return holder["result"]

    def shutdown(self, stop_thread: bool = False) -> None:
        with self._lock:
            t = self._thread
        if t is None or not t.is_alive():
            return
        if stop_thread:
            self._tasks.put(None)
            t.join(timeout=10.0)
        else:
            done_evt = threading.Event()
            holder: dict = {}
            self._tasks.put(("__QUIT__", done_evt, holder))
            done_evt.wait(timeout=10.0)


_WARM_POOL = _WarmWordPool(keep_alive_sec=60.0)


def shutdown_warm_word_pool(stop_thread: bool = False) -> None:
    """Quit the warm background Word 2024 instance cleanly (no effect on user Word windows)."""
    _WARM_POOL.shutdown(stop_thread=stop_thread)


atexit.register(lambda: shutdown_warm_word_pool(stop_thread=True))


def _export_with_app(
    app,
    src: Path,
    out_pdf: Path,
    save_updated_docx: bool,
    update_fields: bool,
) -> int:
    doc = app.Documents.Open(
        FileName=str(src),
        ConfirmConversions=False,
        ReadOnly=not save_updated_docx,
        AddToRecentFiles=False,
        Visible=False,
    )
    try:
        if update_fields:
            _update_all_word_fields(doc)
        if save_updated_docx:
            doc.Save()
        toc_count = 0
        try:
            toc_count = int(doc.TablesOfContents.Count)
        except Exception:
            pass
        doc.ExportAsFixedFormat(
            OutputFileName=str(out_pdf),
            ExportFormat=_WD_EXPORT_FORMAT_PDF,
            OpenAfterExport=False,
            OptimizeFor=0,
            CreateBookmarks=1,
        )
        return toc_count
    finally:
        try:
            doc.Close(SaveChanges=_WD_DO_NOT_SAVE_CHANGES)
        except Exception:
            pass
        del doc
        gc.collect()


def update_fields_and_export_pdf(
    docx_path: str,
    pdf_path: str | None = None,
    save_updated_docx: bool = True,
    update_fields: bool = True,
    use_warm_pool: bool = True,
) -> dict:
    """Open docx in isolated Word 2024, refresh all fields/TOCs, optionally save, and export PDF."""
    src = Path(docx_path).resolve()
    if not src.exists():
        raise FileNotFoundError(f"DOCX file not found: {src}")
    out_pdf = Path(pdf_path).resolve() if pdf_path else src.with_suffix(".pdf")
    out_pdf.parent.mkdir(parents=True, exist_ok=True)

    if use_warm_pool:
        toc_count = _WARM_POOL.run(
            lambda app: _export_with_app(app, src, out_pdf, save_updated_docx, update_fields)
        )
    else:
        with WordBackgroundRunner() as runner:
            toc_count = _export_with_app(
                runner.app, src, out_pdf, save_updated_docx, update_fields
            )

    return {
        "ok": True,
        "docx_path": str(src),
        "pdf_path": str(out_pdf),
        "toc_count": toc_count,
        "updated_fields": update_fields,
        "used_warm_pool": use_warm_pool,
    }


def list_open_word_docs() -> list[dict]:
    """List documents currently open in the user's running Microsoft Word window (read-only)."""
    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        try:
            app = win32com.client.GetActiveObject("Word.Application")
        except Exception:
            return []

        docs = []
        count = int(app.Documents.Count)
        for idx in range(1, count + 1):
            d = app.Documents(idx)
            full_name = ""
            saved = True
            try:
                full_name = str(d.FullName)
                saved = bool(d.Saved)
            except Exception:
                pass
            docs.append(
                {
                    "index": idx,
                    "name": str(d.Name),
                    "full_name": full_name,
                    "saved": saved,
                }
            )
        return docs
    except Exception:
        return []
    finally:
        try:
            import pythoncom

            pythoncom.CoUninitialize()
        except Exception:
            pass


def _apply_role_to_com_range(rng, role: RoleStyleSpec, apply_paragraph_props: bool = True) -> None:
    font = rng.Font
    font.NameFarEast = role.cn_font
    font.NameAscii = role.en_font
    font.NameOther = role.en_font
    font.Name = role.en_font
    font.Size = role.font_size_pt
    font.Bold = -1 if role.bold else 0
    font.Italic = -1 if role.italic else 0
    if role.color_hex:
        r = int(role.color_hex[0:2], 16)
        g = int(role.color_hex[2:4], 16)
        b = int(role.color_hex[4:6], 16)
        font.Color = r + (g << 8) + (b << 16)

    if apply_paragraph_props:
        pf = rng.ParagraphFormat
        pf.Alignment = _WD_ALIGN_MAP.get(role.alignment, 3)
        pf.SpaceBefore = role.space_before_pt
        pf.SpaceAfter = role.space_after_pt
        pf.KeepWithNext = -1 if role.keep_with_next else 0
        if role.line_spacing_type == "multiple":
            pf.LineSpacingRule = _WD_LINE_SPACE_MULTIPLE
            pf.LineSpacing = role.line_spacing_value * 12.0
        else:
            pf.LineSpacingRule = _WD_LINE_SPACE_EXACTLY
            pf.LineSpacing = role.line_spacing_value
        pf.CharacterUnitFirstLineIndent = role.first_line_chars


class LiveWordController:
    """Attach to an active Word 2024 window and execute edits wrapped in native UndoRecord."""

    def __init__(self, app=None) -> None:
        if app is not None:
            self.app = app
            self._owns_coinit = False
        else:
            import pythoncom
            import win32com.client

            pythoncom.CoInitialize()
            self._owns_coinit = True
            self.app = win32com.client.GetActiveObject("Word.Application")

    def close(self) -> None:
        self.app = None
        if self._owns_coinit:
            try:
                import pythoncom

                pythoncom.CoUninitialize()
            except Exception:
                pass
            self._owns_coinit = False

    def __enter__(self) -> "LiveWordController":
        return self

    def __exit__(self, exc_type, exc, tb) -> bool:
        self.close()
        return False

    @contextmanager
    def undo_group(self, label: str = "word_craft edit") -> Iterator[None]:
        undo_rec = self.app.UndoRecord
        undo_rec.StartCustomRecord(label)
        try:
            yield
        finally:
            try:
                undo_rec.EndCustomRecord()
            except Exception:
                pass

    def get_document(self, name_or_path: str | None = None):
        if not name_or_path:
            if int(self.app.Documents.Count) == 0:
                raise RuntimeError("No open documents in Microsoft Word.")
            return self.app.ActiveDocument

        target_norm = str(name_or_path).strip().lower()
        target_path = None
        try:
            target_path = str(Path(name_or_path).resolve()).lower()
        except Exception:
            pass

        for idx in range(1, int(self.app.Documents.Count) + 1):
            d = self.app.Documents(idx)
            d_name = str(d.Name).lower()
            d_full = str(d.FullName).lower()
            if d_name == target_norm or d_full == target_norm or (target_path and d_full == target_path):
                return d
        raise FileNotFoundError(f"Document {name_or_path!r} is not currently open in Word.")

    def live_insert_blocks(
        self,
        name_or_path: str,
        blocks: list[dict],
        format_spec: str | dict | FormatSpec = "cn_course_report_default",
    ) -> dict:
        spec = load_format_spec(format_spec)
        doc = self.get_document(name_or_path)
        inserted = 0
        with self.undo_group("word_craft: insert blocks"):
            for block in blocks:
                end_pos = max(0, doc.Content.End - 1)
                rng = doc.Range(end_pos, end_pos)
                btype = block.get("type", "paragraph")
                if btype == "page_break":
                    rng.InsertBreak(7)  # wdPageBreak = 7
                    inserted += 1
                    continue
                text = str(block.get("text", ""))
                rng.InsertAfter(text + "\r")
                rng.End = rng.Start + len(text)
                if btype == "heading":
                    level = int(block.get("level", 1))
                    role = spec.roles.get(f"heading_{level}") or spec.roles.get("heading_1") or spec.roles["body"]
                    try:
                        rng.Style = -1 - level  # wdStyleHeading1=-2, 2=-3, 3=-4, 4=-5
                    except Exception:
                        pass
                else:
                    role = spec.roles.get(str(block.get("role", "body"))) or spec.roles.get("body") or RoleStyleSpec()
                _apply_role_to_com_range(rng, role, apply_paragraph_props=True)
                inserted += 1
        return {"ok": True, "mode": "live", "document": str(doc.Name), "inserted_count": inserted}

    def live_replace_text(self, name_or_path: str, replacements: dict[str, str]) -> dict:
        doc = self.get_document(name_or_path)
        replaced = 0
        with self.undo_group("word_craft: fill template"):
            for old, new in replacements.items():
                find = doc.Content.Find
                find.ClearFormatting()
                find.Replacement.ClearFormatting()
                # wdReplaceAll = 2
                ok = find.Execute(
                    FindText=old,
                    MatchCase=False,
                    MatchWholeWord=False,
                    ReplaceWith=new,
                    Replace=2,
                )
                if ok:
                    replaced += 1
        return {"ok": True, "mode": "live", "document": str(doc.Name), "replacements_made": replaced}

    def live_format_range(
        self,
        name_or_path: str,
        start_index: int,
        end_index: int,
        role_override: dict,
        base_format_spec: str | dict | FormatSpec = "cn_course_report_default",
    ) -> dict:
        spec = load_format_spec(base_format_spec)
        doc = self.get_document(name_or_path)
        base_role = spec.roles.get("body", RoleStyleSpec())
        merged = RoleStyleSpec.model_validate(base_role.model_copy(update=role_override).model_dump())
        total = int(doc.Paragraphs.Count)
        lo = max(1, start_index + 1)
        hi = min(total, end_index + 1)
        updated = 0
        with self.undo_group("word_craft: format range"):
            for idx in range(lo, hi + 1):
                p_rng = doc.Paragraphs(idx).Range
                _apply_role_to_com_range(p_rng, merged, apply_paragraph_props=True)
                updated += 1
        return {"ok": True, "mode": "live", "document": str(doc.Name), "updated_paragraphs": updated}

    def live_update_fields(self, name_or_path: str) -> dict:
        doc = self.get_document(name_or_path)
        with self.undo_group("word_craft: update fields"):
            _update_all_word_fields(doc)
        return {"ok": True, "mode": "live", "document": str(doc.Name)}

    def live_save(self, name_or_path: str) -> dict:
        doc = self.get_document(name_or_path)
        doc.Save()
        return {"ok": True, "mode": "live", "document": str(doc.FullName)}
