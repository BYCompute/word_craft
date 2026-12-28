"""Dual-mode session manager: backup snapshots, working copies, and live/file routing."""

from __future__ import annotations

import shutil
from datetime import datetime
from pathlib import Path
from typing import Literal

from word_craft.com_engine import LiveWordController, list_open_word_docs


class SessionManager:
    """Manage document backups, working copies, and routing between file and live Word modes."""

    def __init__(self, max_snapshots: int = 10) -> None:
        self.max_snapshots = max(1, int(max_snapshots))

    def _snapshot_dir(self, docx_path: Path) -> Path:
        d = docx_path.parent / ".word_craft_snapshots" / docx_path.stem
        d.mkdir(parents=True, exist_ok=True)
        return d

    def is_open_in_word(self, docx_path: str) -> dict | None:
        """Return matching open-document metadata if docx_path is currently open in Word."""
        target_name = str(docx_path).strip().lower()
        target_resolved = None
        try:
            target_resolved = str(Path(docx_path).resolve()).lower()
        except Exception:
            pass
        for item in list_open_word_docs():
            if item["name"].lower() == target_name:
                return item
            if target_resolved and item["full_name"].lower() == target_resolved:
                return item
        return None

    def open_or_attach(
        self,
        target: str,
        mode: Literal["auto", "file", "live"] = "auto",
        create_working_copy: bool = True,
    ) -> dict:
        """Attach to a live Word window or open a disk file (optionally via a working copy)."""
        open_info = self.is_open_in_word(target)
        resolved_mode = mode
        if mode == "auto":
            resolved_mode = "live" if open_info is not None else "file"

        if resolved_mode == "live":
            if open_info is None:
                raise FileNotFoundError(
                    f"Target {target!r} is not currently open in Microsoft Word. "
                    "Open it in Word first or pass mode='file'."
                )
            ctrl = LiveWordController()
            doc = ctrl.get_document(open_info["full_name"] or open_info["name"])
            return {
                "ok": True,
                "mode": "live",
                "active_path": str(doc.FullName),
                "name": str(doc.Name),
                "saved": bool(doc.Saved),
            }

        src = Path(target).resolve()
        if not src.exists():
            raise FileNotFoundError(f"DOCX file not found: {src}")

        backup_info = self.save_and_snapshot(str(src), label="open_backup")
        active_path = src
        if create_working_copy:
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            working_copy = src.with_name(f"{src.stem}.working_{stamp}{src.suffix}")
            shutil.copy2(src, working_copy)
            active_path = working_copy

        return {
            "ok": True,
            "mode": "file",
            "source_path": str(src),
            "active_path": str(active_path),
            "backup_snapshot": backup_info["snapshot_path"],
            "created_working_copy": create_working_copy,
        }

    def save_and_snapshot(self, docx_path: str, label: str = "manual") -> dict:
        """Save (if open live in Word) and write a timestamped snapshot copy."""
        open_info = self.is_open_in_word(docx_path)
        if open_info is not None:
            ctrl = LiveWordController()
            ctrl.live_save(open_info["full_name"] or open_info["name"])
            src = Path(open_info["full_name"]).resolve()
        else:
            src = Path(docx_path).resolve()

        if not src.exists():
            raise FileNotFoundError(f"Cannot snapshot missing file: {src}")

        snap_dir = self._snapshot_dir(src)
        safe_label = "".join(c if c.isalnum() or c in ("-", "_") else "_" for c in label)[:32] or "snap"
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        snap_path = snap_dir / f"{stamp}_{safe_label}{src.suffix}"
        shutil.copy2(src, snap_path)

        # Prune old snapshots beyond max_snapshots
        existing = sorted(snap_dir.glob(f"*{src.suffix}"), key=lambda p: p.name)
        while len(existing) > self.max_snapshots:
            oldest = existing.pop(0)
            try:
                oldest.unlink()
            except OSError:
                pass

        return {
            "ok": True,
            "source_path": str(src),
            "snapshot_path": str(snap_path),
            "label": safe_label,
            "snapshot_count": len(existing),
        }

    def list_snapshots(self, docx_path: str) -> list[str]:
        """Return sorted snapshot paths (oldest -> newest) for docx_path."""
        src = Path(docx_path).resolve()
        snap_dir = src.parent / ".word_craft_snapshots" / src.stem
        if not snap_dir.exists():
            return []
        return [str(p) for p in sorted(snap_dir.glob(f"*{src.suffix}"), key=lambda p: p.name)]

    def restore_snapshot(self, snapshot_path: str, target_path: str) -> dict:
        """Restore a snapshot file back onto target_path (fails if target is currently open in Word)."""
        snap = Path(snapshot_path).resolve()
        if not snap.exists():
            raise FileNotFoundError(f"Snapshot not found: {snap}")
        target = Path(target_path).resolve()
        if self.is_open_in_word(str(target)) is not None:
            raise RuntimeError(
                f"Target {target.name!r} is currently open in Microsoft Word. "
                "Close it or use Ctrl+Z in Word before restoring a snapshot."
            )
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(snap, target)
        return {
            "ok": True,
            "restored_from": str(snap),
            "target_path": str(target),
        }
