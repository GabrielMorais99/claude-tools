"""Backend that drives the real Microsoft Excel through COM automation.

Every workbook operation in this harness goes through a private, hidden Excel
instance started with ``DispatchEx``. The instance never attaches to an Excel
window the user already has open, macros are force-disabled when files are
opened, external links are not refreshed, and the process is shut down (and,
as a last resort, terminated by its own PID) when the harness finishes.
"""

import os
import sys
import time

XL_FILE_FORMATS = {
    ".xlsx": 51,
    ".xlsm": 52,
    ".xlsb": 50,
    ".xls": 56,
    ".csv": 62,
}

WORKBOOK_EXTENSIONS = (".xlsx", ".xlsm", ".xlsb", ".xls")

MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3

_XL_CVERR = {
    2000: "#NULL!", 2007: "#DIV/0!", 2015: "#VALUE!", 2023: "#REF!", 2029: "#NAME?",
    2036: "#NUM!", 2042: "#N/A", 2043: "#GETTING_DATA", 2045: "#SPILL!", 2046: "#CONNECT!",
    2047: "#BLOCKED!", 2048: "#UNKNOWN!", 2049: "#FIELD!", 2050: "#CALC!",
}
CELL_ERROR_CODES = {code - 2146828288: text for code, text in _XL_CVERR.items()}

INSTALL_HINT = (
    "Microsoft Excel (desktop, Windows) is required. Install Microsoft 365 / "
    "Office with Excel, then run 'pip install pywin32'."
)


def file_format_for(path: str) -> int:
    """Return the XlFileFormat code for a file extension or raise ValueError."""
    ext = os.path.splitext(path)[1].lower()
    if ext not in XL_FILE_FORMATS:
        raise ValueError(
            f"Unsupported extension '{ext}'. Use one of: "
            + ", ".join(sorted(XL_FILE_FORMATS))
        )
    return XL_FILE_FORMATS[ext]


def com_error_message(exc) -> str:
    """Extract the human-readable description from a pywintypes.com_error."""
    try:
        excepinfo = exc.args[2]
        if excepinfo and excepinfo[2]:
            return str(excepinfo[2]).strip()
        return str(exc.args[1])
    except Exception:
        return str(exc)


LCID_EN_US = 1033


def put_property(obj, name: str, value) -> None:
    """Set a COM property with the en-US locale.

    win32com dynamic dispatch sets properties with LCID 0, which Excel treats
    as the user's locale: on pt-BR '#,##0.00' would be read as a localized
    number format. Locale-sensitive properties go through this helper.
    """
    import pythoncom

    ole = obj._oleobj_
    dispid = ole.GetIDsOfNames(name)
    ole.Invoke(dispid, LCID_EN_US, pythoncom.DISPATCH_PROPERTYPUT, 0, value)


def get_property(obj, name: str):
    """Read a COM property with the en-US locale (see put_property)."""
    import pythoncom

    ole = obj._oleobj_
    dispid = ole.GetIDsOfNames(name)
    return ole.Invoke(dispid, LCID_EN_US, pythoncom.DISPATCH_PROPERTYGET, 1)


def _require_windows():
    """Raise RuntimeError on platforms where Excel COM is unavailable."""
    if sys.platform != "win32":
        raise RuntimeError("cli-anything-excel only runs on Windows. " + INSTALL_HINT)


def find_excel() -> dict:
    """Locate the Excel COM server and executable through the registry.

    Raises RuntimeError with install instructions when Excel is missing.
    """
    _require_windows()
    import winreg

    info = {"progid": "Excel.Application", "clsid": None, "exe": None}
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CLSID") as key:
            info["clsid"] = winreg.QueryValue(key, None)
    except OSError:
        raise RuntimeError("Excel COM server (Excel.Application) not registered. " + INSTALL_HINT)
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(
                hive, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe"
            ) as key:
                info["exe"] = winreg.QueryValue(key, None)
                break
        except OSError:
            continue
    import importlib.util

    if importlib.util.find_spec("win32com") is None:
        raise RuntimeError("pywin32 is not installed. Run 'pip install pywin32'.")
    return info


def _pid_alive(pid: int) -> bool:
    """Return True if a process with this PID is still running."""
    import ctypes

    process_query_limited_information = 0x1000
    still_active = 259
    handle = ctypes.windll.kernel32.OpenProcess(process_query_limited_information, False, pid)
    if not handle:
        return False
    try:
        code = ctypes.c_ulong()
        ctypes.windll.kernel32.GetExitCodeProcess(handle, ctypes.byref(code))
        return code.value == still_active
    finally:
        ctypes.windll.kernel32.CloseHandle(handle)


class WorkbookLocked(RuntimeError):
    """The workbook file is held by another program (e.g. the user's Excel)."""


_SYNCHRONIZE = 0x00100000
_PROCESS_TERMINATE = 0x0001
_PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
_WAIT_OBJECT_0 = 0


class ExcelApp:
    """A private, hidden Excel instance owned by this harness."""

    def __init__(self, visible: bool = False):
        self.visible = visible
        self.app = None
        self.pid = None
        self._proc = None
        self.last_quit = None

    def start(self):
        """Start Excel (idempotent) and return the Application COM object.

        The instance is owned from the moment DispatchEx returns: a process
        handle is opened right away, so cleanup never depends on a reusable PID.
        """
        if self.app is not None:
            return self.app
        find_excel()
        import pythoncom
        import win32com.client
        import win32process

        pythoncom.CoInitialize()
        self.app = win32com.client.DispatchEx("Excel.Application")
        try:
            _, self.pid = win32process.GetWindowThreadProcessId(self.app.Hwnd)
            self._proc = _open_process(self.pid)
        except Exception:
            self.pid, self._proc = None, None
        try:
            app = self.app
            app.Visible = bool(self.visible)
            app.DisplayAlerts = False
            app.ScreenUpdating = bool(self.visible)
            app.AskToUpdateLinks = False
            app.EnableEvents = False
            app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            app = None
        except Exception:
            self.quit()
            raise
        return self.app

    @property
    def version(self) -> str:
        """Excel version string, e.g. '16.0'."""
        return str(self.start().Version)

    def open(self, path: str, read_only: bool = False):
        """Open a workbook with macros disabled, links not refreshed and AutoSave off."""
        app = self.start()
        full = os.path.abspath(path)
        if not os.path.exists(full):
            raise FileNotFoundError(f"Workbook not found: {full}")
        wb = app.Workbooks.Open(
            Filename=full,
            UpdateLinks=0,
            ReadOnly=bool(read_only),
            IgnoreReadOnlyRecommended=True,
            AddToMru=False,
        )
        disable_autosave(wb)
        return wb

    def add_workbook(self):
        """Create a new blank workbook in this instance."""
        return self.start().Workbooks.Add()

    def quit(self, timeout: float = 6.0) -> str:
        """Close every workbook without saving and shut Excel down.

        Excel only exits once every COM proxy held by Python is released, so
        references are dropped and garbage is collected before waiting on the
        process handle; if it is still alive after the timeout, that same
        handle is terminated. Returns 'clean', 'terminated' or 'unknown'.
        """
        if self.app is None and self._proc is None:
            return "none"
        app, self.app = self.app, None
        import gc

        if app is not None:
            try:
                books = app.Workbooks
                for i in range(int(books.Count), 0, -1):
                    try:
                        books.Item(i).Close(False)
                    except Exception:
                        pass
                books = None
            except Exception:
                pass
            try:
                app.Quit()
            except Exception:
                pass
        app = None
        gc.collect()
        try:
            import pythoncom

            pythoncom.CoFreeUnusedLibraries()
        except Exception:
            pass
        outcome = "unknown"
        proc, self._proc = self._proc, None
        if proc:
            outcome = _wait_or_terminate(proc, timeout)
        self.pid = None
        self.last_quit = outcome
        return outcome

    def __enter__(self):
        self.start()
        return self

    def __exit__(self, exc_type, exc, tb):
        self.quit()
        return False


def disable_autosave(wb) -> None:
    """Turn off AutoSave (OneDrive/SharePoint) so nothing persists before a commit.

    If the property cannot be read the Excel build has no AutoSave. If it is on
    and cannot be turned off, the workbook is closed and an error raised.
    """
    try:
        on = bool(wb.AutoSaveOn)
    except Exception:
        return
    if not on:
        return
    try:
        wb.AutoSaveOn = False
        still_on = bool(wb.AutoSaveOn)
    except Exception:
        still_on = True
    if still_on:
        try:
            wb.Close(False)
        except Exception:
            pass
        raise RuntimeError("AutoSave is on for this workbook and could not be turned off; refusing to edit it")


def _open_process(pid: int):
    """Open a handle to a process for waiting and, if needed, termination."""
    import ctypes

    access = _SYNCHRONIZE | _PROCESS_TERMINATE | _PROCESS_QUERY_LIMITED_INFORMATION
    handle = ctypes.windll.kernel32.OpenProcess(access, False, int(pid))
    return handle or None


def _wait_or_terminate(handle, timeout: float) -> str:
    """Wait on our own process handle; terminate it after the timeout."""
    import ctypes

    k32 = ctypes.windll.kernel32
    try:
        if k32.WaitForSingleObject(handle, int(timeout * 1000)) == _WAIT_OBJECT_0:
            return "clean"
        if not k32.TerminateProcess(handle, 1):
            return "terminate_failed"
        if k32.WaitForSingleObject(handle, 5000) != _WAIT_OBJECT_0:
            return "terminate_unconfirmed"
        return "terminated"
    finally:
        k32.CloseHandle(handle)


def backend_status() -> dict:
    """Probe Excel availability and version without opening any file."""
    info = find_excel()
    xl = ExcelApp()
    try:
        info["version"] = xl.version
        info["build"] = str(xl.app.Build)
    finally:
        xl.quit()
    info["available"] = True
    return info
