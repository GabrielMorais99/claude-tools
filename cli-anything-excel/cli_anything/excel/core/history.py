"""Committed-version history behind 'history list' and 'history undo'.

A snapshot is the file as it was on disk right before a save actually
happens, so failed, discarded or dry-run commands never create one. All index
changes for a workbook run under an exclusive lock file and the index itself
is replaced atomically. Restores go through a temporary copy in the same
folder and an atomic os.replace, after checking nobody holds the workbook.
"""

import contextlib
import datetime as _dt
import hashlib
import json
import os
import re
import shutil
import time
import uuid

DEFAULT_KEEP = 20
_SNAPSHOT_NAME = re.compile(r"^[0-9]{8}-[0-9]{6}-[0-9]{6}\.(xlsx|xlsm|xlsb|xls)$", re.IGNORECASE)


class HistoryError(ValueError):
    """History is missing, corrupt or cannot be applied."""


def harness_home() -> str:
    """Root folder for harness state (override with CLI_ANYTHING_EXCEL_HOME)."""
    root = os.environ.get("CLI_ANYTHING_EXCEL_HOME")
    if not root:
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
        root = os.path.join(base, "cli-anything-excel")
    return root


def _key(path: str) -> str:
    """Stable folder key for a workbook (resolved, case-insensitive path)."""
    norm = os.path.normcase(os.path.realpath(os.path.abspath(path)))
    return hashlib.sha1(norm.encode("utf-8")).hexdigest()[:16]


def history_dir(path: str) -> str:
    """Folder holding the snapshots of one workbook."""
    return os.path.join(harness_home(), "history", _key(path))


def _index_path(path: str) -> str:
    return os.path.join(history_dir(path), "index.json")


@contextlib.contextmanager
def _locked(path: str, timeout: float = 15.0):
    """Exclusive per-workbook lock (a lock file in its history folder)."""
    folder = history_dir(path)
    os.makedirs(folder, exist_ok=True)
    lock_path = os.path.join(folder, ".lock")
    f = open(lock_path, "a+b")
    locked = False
    try:
        deadline = time.time() + timeout
        while True:
            try:
                import msvcrt

                f.seek(0)
                msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
                locked = "msvcrt"
                break
            except ImportError:
                import fcntl

                fcntl.flock(f.fileno(), fcntl.LOCK_EX)
                locked = "fcntl"
                break
            except OSError:
                if time.time() > deadline:
                    raise HistoryError("History is busy (another cli-anything-excel is using it)")
                time.sleep(0.1)
        yield
    finally:
        if locked == "msvcrt":
            import msvcrt

            f.seek(0)
            try:
                msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
            except OSError:
                pass
        elif locked == "fcntl":
            import fcntl

            fcntl.flock(f.fileno(), fcntl.LOCK_UN)
        f.close()


def _atomic_write_json(path: str, data) -> None:
    """Write JSON to a temp file in the same folder, then os.replace it."""
    folder = os.path.dirname(path)
    os.makedirs(folder, exist_ok=True)
    tmp = os.path.join(folder, f".index-{uuid.uuid4().hex}.tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp, path)


def file_digest(path: str) -> str:
    """SHA-256 of a file's bytes."""
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _read_raw(path: str) -> dict:
    idx = _index_path(path)
    if not os.path.exists(idx):
        return {}
    try:
        with open(idx, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, UnicodeDecodeError, json.JSONDecodeError) as e:
        raise HistoryError(f"History index is unreadable ({e}). Inspect or delete: {idx}")
    if not isinstance(data, dict):
        raise HistoryError(f"History index has an unexpected shape. Inspect or delete: {idx}")
    return data


def commit(path: str, keep: int = DEFAULT_KEEP) -> None:
    """After a successful save: record the new head digest, then apply retention."""
    src = os.path.abspath(path)
    with _locked(src):
        snapshots = _load_index(src)
        dropped = []
        while len(snapshots) > max(1, keep):
            dropped.append(snapshots.pop(0))
        _save_index(src, snapshots, head=file_digest(src))
        folder = history_dir(src)
        for old in dropped:
            try:
                os.remove(os.path.join(folder, old["file"]))
            except OSError:
                pass


def mark_head(path: str) -> None:
    """Record the digest of the file just saved by the CLI (used by undo)."""
    commit(path)


def _load_index(path: str) -> list:
    """Read the index; a corrupt index is an error, not an empty history."""
    idx = _index_path(path)
    if not os.path.exists(idx):
        return []
    try:
        with open(idx, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, UnicodeDecodeError, json.JSONDecodeError) as e:
        raise HistoryError(f"History index is unreadable ({e}). Inspect or delete: {idx}")
    snapshots = data.get("snapshots") if isinstance(data, dict) else None
    if not isinstance(snapshots, list):
        raise HistoryError(f"History index has an unexpected shape. Inspect or delete: {idx}")
    for s in snapshots:
        if not isinstance(s, dict) or not _SNAPSHOT_NAME.match(str(s.get("file", ""))):
            raise HistoryError(f"History index has an invalid entry. Inspect or delete: {idx}")
    return snapshots


def _save_index(path: str, snapshots: list, head: str = "keep") -> None:
    if head == "keep":
        head = _read_raw(path).get("head") if os.path.exists(_index_path(path)) else None
    _atomic_write_json(
        _index_path(path), {"workbook": os.path.abspath(path), "head": head, "snapshots": snapshots}
    )


def snapshot(path: str, reason: str = "", keep: int = None) -> dict:
    """Copy the committed workbook file into history and return the new entry.

    Retention is not applied here (see commit), so a failed save followed by
    drop_latest never loses an older version. keep is only for direct callers.
    """
    src = os.path.abspath(path)
    if not os.path.exists(src):
        raise FileNotFoundError(f"Cannot snapshot missing workbook: {src}")
    with _locked(src):
        folder = history_dir(src)
        snapshots = _load_index(src)
        ext = os.path.splitext(src)[1].lower()
        name = _dt.datetime.now().strftime("%Y%m%d-%H%M%S-%f") + ext
        dest = os.path.join(folder, name)
        shutil.copy2(src, dest)
        entry = {
            "file": name,
            "created": _dt.datetime.now().isoformat(timespec="seconds"),
            "size": os.path.getsize(dest),
            "reason": reason,
        }
        snapshots.append(entry)
        dropped = []
        while keep is not None and len(snapshots) > max(1, keep):
            dropped.append(snapshots.pop(0))
        _save_index(src, snapshots)
        for old in dropped:
            try:
                os.remove(os.path.join(folder, old["file"]))
            except OSError:
                pass
    return dict(entry, path=dest)


def drop_latest(path: str, expected_file: str) -> None:
    """Remove the newest snapshot if it is expected_file (rollback of a failed save)."""
    src = os.path.abspath(path)
    with _locked(src):
        snapshots = _load_index(src)
        if snapshots and snapshots[-1]["file"] == expected_file:
            snapshots.pop()
            _save_index(src, snapshots)
            try:
                os.remove(os.path.join(history_dir(src), expected_file))
            except OSError:
                pass


def list_snapshots(path: str) -> list:
    """Snapshots for a workbook, oldest first, with absolute paths."""
    folder = history_dir(path)
    return [dict(s, path=os.path.join(folder, s["file"])) for s in _load_index(path)]


def assert_not_locked(path: str) -> None:
    """Raise if another program holds the file (Excel denies write sharing)."""
    from cli_anything.excel.utils.excel_backend import WorkbookLocked

    try:
        with open(path, "r+b"):
            pass
    except PermissionError:
        raise WorkbookLocked(
            f"{os.path.basename(path)} is locked by another program (probably open in Excel). "
            "Close it there and try again."
        )


def restore_latest(path: str, force: bool = False) -> dict:
    """Atomically replace the workbook with its newest snapshot and drop it from history.

    The workbook must not be open anywhere; the current bytes stay intact
    until the atomic swap succeeds.
    """
    src = os.path.abspath(path)
    with _locked(src):
        snapshots = _load_index(src)
        if not snapshots:
            raise HistoryError("Nothing to undo: no saved versions recorded for this workbook")
        entry = snapshots[-1]
        folder = history_dir(src)
        snap = os.path.join(folder, entry["file"])
        if not os.path.exists(snap):
            raise HistoryError(f"Snapshot file is missing: {snap}. Inspect or delete {_index_path(src)}")
        if os.path.exists(src):
            assert_not_locked(src)
            head = _read_raw(src).get("head")
            if not force:
                if not isinstance(head, str) or len(head) != 64:
                    raise HistoryError(
                        "No record of the workbook's last saved version; cannot prove undo is safe. "
                        "Use 'history undo --force' to restore anyway."
                    )
                if file_digest(src) != head:
                    raise HistoryError(
                        "The workbook changed outside cli-anything-excel since its last save; "
                        "undo would discard those changes. Use 'history undo --force' to restore anyway."
                    )
        tmp = os.path.join(os.path.dirname(src), f".~cli-anything-undo-{uuid.uuid4().hex}{os.path.splitext(src)[1]}")
        shutil.copy2(snap, tmp)
        try:
            os.replace(tmp, src)
        except OSError:
            try:
                os.remove(tmp)
            except OSError:
                pass
            raise
        snapshots.pop()
        _save_index(src, snapshots, head=file_digest(src))
        try:
            os.remove(snap)
        except OSError:
            pass
    return dict(entry, restored_to=src, remaining=len(snapshots))
