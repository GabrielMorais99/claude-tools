"""Stateful session: one workbook file, one private Excel instance.

The workbook file on disk is the project state. Read commands open it
read-only; the first mutation reopens it for writing (failing loudly if
another program holds the file) and marks the session modified. With
dry_run the mutation happens on the read-only copy in memory and the
original is never opened for writing. Saving copies the committed file into
history first (removed again if the save fails), so undo always restores a
version that was really on disk.
"""

import atexit
import os

from cli_anything.excel.core import history
from cli_anything.excel.utils.excel_backend import WORKBOOK_EXTENSIONS, ExcelApp, WorkbookLocked


class DryRunUnsupported(RuntimeError):
    """The command writes files by itself and cannot be simulated."""


def same_file(a: str, b: str) -> bool:
    """True if two paths name the same file (resolves aliases when both exist)."""
    try:
        if os.path.exists(a) and os.path.exists(b):
            return os.path.samefile(a, b)
    except OSError:
        pass
    return os.path.normcase(os.path.realpath(a)) == os.path.normcase(os.path.realpath(b))


class Session:
    """Holds the current workbook path, Excel instance and modification state."""

    def __init__(self, visible: bool = False):
        self.path = None
        self.visible = visible
        self.dry_run = False
        self._xl = None
        self._wb = None
        self._wb_read_only = None
        self._modified = False
        self._reason = ""
        self._atexit_registered = False

    def has_workbook(self) -> bool:
        """True once a workbook path has been selected."""
        return self.path is not None

    def is_modified(self) -> bool:
        """True when there are in-memory changes not yet saved to disk."""
        return self._modified

    @property
    def name(self) -> str:
        """File name of the current workbook (empty if none)."""
        return os.path.basename(self.path) if self.path else ""

    def set_workbook(self, path: str) -> None:
        """Select a workbook file; closes any previously open one without saving."""
        full = os.path.abspath(path)
        if not os.path.exists(full):
            raise FileNotFoundError(f"Workbook not found: {full}")
        if os.path.splitext(full)[1].lower() not in WORKBOOK_EXTENSIONS:
            raise ValueError(
                f"Not a workbook: {full}. Supported: {', '.join(WORKBOOK_EXTENSIONS)}"
            )
        if self.path and same_file(self.path, full):
            return
        if self._modified:
            raise RuntimeError(
                f"Unsaved changes in {self.name}. Run 'workbook save' or 'workbook close --discard' first."
            )
        self._close_wb()
        self.path = full

    def require_path(self) -> str:
        """Return the workbook path or raise a clear error."""
        if not self.path:
            raise ValueError(
                "No workbook selected. Pass --workbook/-w PATH (or 'workbook open PATH' in the REPL)."
            )
        return self.path

    def excel(self) -> ExcelApp:
        """The private Excel instance, started on first use."""
        if self._xl is None:
            self._xl = ExcelApp(visible=self.visible)
            if not self._atexit_registered:
                atexit.register(self.shutdown)
                self._atexit_registered = True
        self._xl.start()
        return self._xl

    def workbook(self, write: bool = False):
        """Return the open Workbook COM object, (re)opening it in the needed mode."""
        path = self.require_path()
        if self._wb is not None and (not write or not self._wb_read_only):
            return self._wb
        if self._wb is not None:
            self._close_wb()
        wb = self.excel().open(path, read_only=not write)
        if write and wb.ReadOnly:
            wb.Close(False)
            wb = None
            raise WorkbookLocked(
                f"{os.path.basename(path)} is locked by another program (probably open in Excel). "
                "Close it there and try again."
            )
        self._wb = wb
        self._wb_read_only = not write
        return wb

    def begin_mutation(self, reason: str = ""):
        """Open for writing (or, in dry-run, keep the read-only copy) and mark modified."""
        wb = self.workbook(write=not self.dry_run)
        if not self._modified:
            self._reason = reason
        self._modified = True
        return wb

    def worksheet(self, name: str = None):
        """Return a worksheet by name, or the active worksheet when name is None."""
        wb = self.workbook()
        if name is None:
            ws = wb.ActiveSheet
            try:
                ws.UsedRange
                return ws
            except Exception:
                return wb.Worksheets(1)
        names = [ws.Name for ws in wb.Worksheets]
        for ws in wb.Worksheets:
            if ws.Name.lower() == str(name).lower():
                return ws
        raise ValueError(f"Sheet '{name}' not found. Sheets: {', '.join(names)}")

    def save(self) -> dict:
        """Snapshot the committed file, save in-memory changes, record the new head."""
        self.require_path()
        if self.dry_run:
            raise DryRunUnsupported("Refusing to save in --dry-run mode")
        if self._wb is None or not self._modified:
            return {"saved": False, "path": self.path, "reason": "no changes"}
        if self._wb_read_only:
            raise WorkbookLocked("Workbook is open read-only; cannot save")
        entry = history.snapshot(self.path, reason=getattr(self, "_reason", ""))
        try:
            self._wb.Save()
        except Exception:
            history.drop_latest(self.path, entry["file"])
            raise
        self._modified = False
        result = {"saved": True, "path": self.path, "snapshot": entry["file"]}
        try:
            history.commit(self.path)
        except Exception as e:
            result["warning"] = f"Saved, but history was not updated: {e}"
        return result

    def save_as(self, new_path: str, overwrite: bool = False) -> dict:
        """Save the current workbook to a new file and switch the session to it."""
        from cli_anything.excel.utils.excel_backend import file_format_for

        if self.dry_run:
            raise DryRunUnsupported("--dry-run cannot be used with 'workbook save --as' (it writes a file)")
        full = os.path.abspath(new_path)
        fmt = file_format_for(full)
        if os.path.splitext(full)[1].lower() not in WORKBOOK_EXTENSIONS:
            raise ValueError("save --as needs a workbook extension (.xlsx, .xlsm, .xlsb, .xls)")
        if same_file(full, self.require_path()):
            raise ValueError("save --as target is the current workbook; use 'workbook save'")
        entry = None
        if os.path.exists(full):
            if not overwrite:
                raise FileExistsError(f"File exists: {full} (use --overwrite)")
            history.assert_not_locked(full)
        wb = self.workbook()
        if os.path.exists(full):
            entry = history.snapshot(full, reason="overwritten by save --as")
        try:
            wb.SaveAs(Filename=full, FileFormat=fmt)
        except Exception:
            if entry:
                history.drop_latest(full, entry["file"])
            raise
        self.path = full
        self._wb_read_only = bool(wb.ReadOnly)
        self._modified = False
        result = {"saved": True, "path": full}
        try:
            history.commit(full)
        except Exception as e:
            result["warning"] = f"Saved, but history was not updated: {e}"
        return result

    def revert(self) -> dict:
        """Discard unsaved in-memory changes by closing without saving."""
        had = self._modified
        self._close_wb()
        self._modified = False
        return {"reverted": had, "path": self.path}

    def undo(self, force: bool = False) -> dict:
        """Undo: drop unsaved changes if any, otherwise restore the last saved version."""
        self.require_path()
        if self.dry_run:
            raise DryRunUnsupported("--dry-run cannot be used with 'history undo' (it rewrites the file)")
        if self._modified:
            result = self.revert()
            result["undone"] = "unsaved changes discarded"
            return result
        self._close_wb()
        entry = history.restore_latest(self.path, force=force)
        entry["undone"] = "restored previous saved version"
        return entry

    def close(self, discard: bool = False) -> dict:
        """Close the workbook; refuses to drop unsaved changes unless discard=True."""
        if self._modified and not discard:
            raise RuntimeError("Unsaved changes. Use 'workbook save' or 'workbook close --discard'.")
        path = self.path
        self._close_wb()
        self._modified = False
        self.path = None
        return {"closed": path}

    def _close_wb(self) -> None:
        if self._wb is not None:
            try:
                self._wb.Close(False)
            except Exception:
                pass
        self._wb = None
        self._wb_read_only = None

    def shutdown(self) -> None:
        """Close the workbook without saving and quit the private Excel instance."""
        self._close_wb()
        if self._xl is not None:
            self._xl.quit()
            self._xl = None

    def status(self) -> dict:
        """Introspection for agents: what is selected and whether it is dirty."""
        return {
            "workbook": self.path,
            "open": self._wb is not None,
            "mode": None if self._wb is None else ("read-only" if self._wb_read_only else "read-write"),
            "modified": self._modified,
            "dry_run": self.dry_run,
            "excel_running": self._xl is not None and self._xl.app is not None,
            "snapshots": len(history.list_snapshots(self.path)) if self.path else 0,
        }
