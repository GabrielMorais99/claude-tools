"""E2E tests against the real Microsoft Excel and the installed CLI.

No graceful degradation: if Excel or pywin32 is missing these tests fail.
Outputs are verified independently (openpyxl, magic bytes, ZIP structure).
"""

import csv
import json
import os
import shutil
import subprocess
import sys
import zipfile

import openpyxl
import pytest

from cli_anything.excel.core import cells, export, formatting, objects, sheets, workbook
from cli_anything.excel.core.session import Session
from cli_anything.excel.utils.excel_backend import ExcelApp, _pid_alive


def _resolve_cli(name):
    """Resolve installed CLI command; falls back to python -m for dev.

    Set env CLI_ANYTHING_FORCE_INSTALLED=1 to require the installed command.
    """
    force = os.environ.get("CLI_ANYTHING_FORCE_INSTALLED", "").strip() == "1"
    path = shutil.which(name)
    if path:
        print(f"[_resolve_cli] Using installed command: {path}")
        return [path]
    if force:
        raise RuntimeError(f"{name} not found in PATH. Install with: pip install .")
    module = "cli_anything.excel"
    print(f"[_resolve_cli] Falling back to: {sys.executable} -m {module}")
    return [sys.executable, "-m", module]


@pytest.fixture(scope="module")
def xl():
    app = ExcelApp()
    app.start()
    yield app
    app.quit()


@pytest.fixture
def tmp_dir(tmp_path, monkeypatch):
    monkeypatch.setenv("CLI_ANYTHING_EXCEL_HOME", str(tmp_path / "home"))
    return tmp_path


SALES = [
    ["Mes", "Receita", "Custo"],
    ["Jan", 1000, 600],
    ["Fev", 1500, 700],
    ["Mar", 1200, 650],
]


def _make_book(xl, path, sheets_=("Dados", "Resumo")):
    return workbook.new_workbook(xl, str(path), sheets=list(sheets_))


def _session_for(path):
    s = Session()
    s.set_workbook(str(path))
    return s


class TestWorkbookAndCells:
    def test_new_workbook_sheets(self, xl, tmp_dir):
        path = tmp_dir / "novo.xlsx"
        info = _make_book(xl, path, ("A", "B", "C"))
        assert info["sheet_count"] == 3
        assert openpyxl.load_workbook(path).sheetnames == ["A", "B", "C"]
        with zipfile.ZipFile(path) as z:
            assert "xl/workbook.xml" in z.namelist()

    def test_formulas_calculated_by_excel(self, xl, tmp_dir):
        path = tmp_dir / "calc.xlsx"
        _make_book(xl, path)
        s = _session_for(path)
        try:
            s.begin_mutation("test")
            ws = s.worksheet("Dados")
            cells.write_block(ws, "A1", SALES)
            cells.set_value(ws, "D1", "Lucro")
            cells.set_value(ws, "D2:D4", "=B2-C2")
            cells.set_value(s.worksheet("Resumo"), "A1", "=SUM(Dados!D2:D4)")
            got = cells.get_range(ws, "A1:D4", formulas=True)
            assert got["values"][1] == ["Jan", 1000, 600, 400]
            assert got["formulas"][3][3] == "=B4-C4"
            s.save()
        finally:
            s.shutdown()
        book = openpyxl.load_workbook(path, data_only=True)
        assert book["Resumo"]["A1"].value == 1750
        assert book["Dados"]["D3"].value == 800

    def test_text_and_errors(self, xl, tmp_dir):
        path = tmp_dir / "types.xlsx"
        _make_book(xl, path)
        s = _session_for(path)
        try:
            s.begin_mutation("test")
            ws = s.worksheet("Dados")
            cells.write_block(ws, "A1", [["007", "12", 5]])
            cells.set_value(ws, "B2", "0042")
            cells.set_value(ws, "C2", "=1/0")
            got = cells.get_range(ws, "A1:C2")
            assert got["values"][0] == ["007", "12", 5]
            assert got["values"][1][1] == "0042"
            assert got["values"][1][2] == "#DIV/0!"
        finally:
            s.shutdown()

    def test_formula_local_roundtrip(self, xl, tmp_dir):
        path = tmp_dir / "local.xlsx"
        _make_book(xl, path)
        s = _session_for(path)
        try:
            s.begin_mutation("test")
            ws = s.worksheet("Dados")
            cells.write_block(ws, "A1", [[2], [3]])
            cells.set_value(ws, "B1", "=SUM(A1:A2)")
            local = ws.Range("B1").FormulaLocal
            result = cells.set_value(ws, "C1", local, kind="formula-local")
            assert result["values"] == [[5]]
        finally:
            s.shutdown()

    def test_import_is_literal_by_default(self, xl, tmp_dir):
        path = tmp_dir / "lit.xlsx"
        _make_book(xl, path)
        s = _session_for(path)
        try:
            s.begin_mutation("test")
            ws = s.worksheet("Dados")
            cells.write_block(ws, "A1", [["=1+1", "=2+2"]])
            cells.write_block(ws, "A2", [["=1+1"]], formulas=True)
            got = cells.get_range(ws, "A1:B2", formulas=True)
            assert got["values"][0] == ["=1+1", "=2+2"]
            assert got["formulas"][0] == [None, None]
            assert got["values"][1][0] == 2 and got["formulas"][1][0] == "=1+1"
        finally:
            s.shutdown()

    def test_find_literal_and_whole(self, xl, tmp_dir):
        path = tmp_dir / "find2.xlsx"
        _make_book(xl, path)
        s = _session_for(path)
        try:
            s.begin_mutation("test")
            ws = s.worksheet("Dados")
            cells.write_block(ws, "A1", [["a*b"], ["axxb"], ["Fev"], ["Fevereiro"]])
            assert [m["address"] for m in cells.find_values(ws, "a*b")["matches"]] == ["A1"]
            assert cells.find_values(ws, "a*b", literal=False)["count"] == 2
            assert [m["address"] for m in cells.find_values(ws, "Fev", whole=True)["matches"]] == ["A3"]
        finally:
            s.shutdown()

    def test_find_and_append(self, xl, tmp_dir):
        path = tmp_dir / "find.xlsx"
        _make_book(xl, path)
        s = _session_for(path)
        try:
            s.begin_mutation("test")
            ws = s.worksheet("Dados")
            cells.write_block(ws, "A1", SALES)
            appended = cells.append_rows(ws, [["Abr", 900, 500]])
            assert appended["address"] == "A5:C5"
            found = cells.find_values(ws, "Fev")
            assert found["count"] == 1 and found["matches"][0]["address"] == "A3"
        finally:
            s.shutdown()


class TestSheetsFormattingObjects:
    def test_sheet_lifecycle(self, xl, tmp_dir):
        path = tmp_dir / "sheets.xlsx"
        _make_book(xl, path, ("Um",))
        s = _session_for(path)
        try:
            wb = s.begin_mutation("test")
            sheets.add_sheet(wb, "Dois")
            sheets.add_sheet(wb, "Zero", before="Um")
            sheets.rename_sheet(wb, "Dois", "Two")
            assert [x["name"] for x in sheets.list_sheets(wb)] == ["Zero", "Um", "Two"]
            sheets.delete_sheet(wb, "Zero")
            sheets.delete_sheet(wb, "Two")
            with pytest.raises(ValueError):
                sheets.delete_sheet(wb, "Um")
            with pytest.raises(ValueError):
                sheets.add_sheet(wb, "um")
            s.save()
        finally:
            s.shutdown()
        assert openpyxl.load_workbook(path).sheetnames == ["Um"]

    def test_format_table_chart(self, xl, tmp_dir):
        path = tmp_dir / "objs.xlsx"
        _make_book(xl, path)
        s = _session_for(path)
        try:
            s.begin_mutation("test")
            ws = s.worksheet("Dados")
            cells.write_block(ws, "A1", SALES)
            formatting.apply_format(ws, "A1:C1", bold=True, fill="#FFFF00")
            formatting.apply_format(ws, "B2:C4", number_format="#,##0.00")
            formatting.autofit(ws)
            formatting.freeze_panes(ws, "A2")
            t2 = objects.create_table(ws, "F10:G12", name="SemCabecalho", headers=False)
            assert t2["data_rows"] == 3
            t = objects.create_table(ws, "A1:C4", name="Vendas")
            assert t["columns"] == ["Mes", "Receita", "Custo"] and t["data_rows"] == 3
            c = objects.add_chart(ws, "A1:B4", chart_type="line", title="Receita")
            assert c["type"] == "line" and c["title"] == "Receita"
            assert c["top_left"] == "I1"
            s.save()
        finally:
            s.shutdown()
        book = openpyxl.load_workbook(path)
        sh = book["Dados"]
        assert sh["A1"].font.b is True
        assert sh["A1"].fill.fgColor.rgb.endswith("FFFF00")
        assert sh["B2"].number_format == "#,##0.00"
        assert "Vendas" in sh.tables
        assert sh.freeze_panes == "A2"
        with zipfile.ZipFile(path) as z:
            assert any(n.startswith("xl/charts/chart") for n in z.namelist())


class TestExports:
    @pytest.fixture
    def book(self, xl, tmp_dir):
        path = tmp_dir / "exp.xlsx"
        _make_book(xl, path)
        s = _session_for(path)
        s.begin_mutation("test")
        ws = s.worksheet("Dados")
        cells.write_block(ws, "A1", SALES)
        cells.set_value(ws, "D1", "Taxa")
        cells.set_value(ws, "D2", "=B2/C2")
        s.save()
        yield s, path
        s.shutdown()

    def test_pdf_workbook_and_sheet(self, book, tmp_dir):
        s, _ = book
        r1 = export.export_pdf(s.workbook(), str(tmp_dir / "all.pdf"))
        r2 = export.export_pdf(s.workbook(), str(tmp_dir / "one.pdf"), sheet=s.worksheet("Dados"))
        for r in (r1, r2):
            with open(r["output"], "rb") as f:
                assert f.read(5) == b"%PDF-"
            assert r["file_size"] > 1000
            print(f"\n  PDF: {r['output']} ({r['file_size']:,} bytes)")
        with pytest.raises(FileExistsError):
            export.export_pdf(s.workbook(), r1["output"])

    def test_csv_modes(self, book, tmp_dir):
        s, _ = book
        r = export.export_csv(s.workbook(), s.worksheet("Dados"), str(tmp_dir / "v.csv"))
        with open(r["output"], encoding="utf-8-sig") as f:
            rows = list(csv.reader(f))
        assert rows[0] == ["Mes", "Receita", "Custo", "Taxa"]
        assert rows[1][:3] == ["Jan", "1000", "600"]
        assert abs(float(rows[1][3]) - 1000 / 600) < 1e-9
        r2 = export.export_csv(s.workbook(), s.worksheet("Dados"), str(tmp_dir / "x.csv"), mode="excel")
        with open(r2["output"], encoding="utf-8-sig") as f:
            assert "Receita" in f.readline()
        print(f"\n  CSV: {r['output']}  |  {r2['output']}")

    def test_failed_export_keeps_existing_target(self, book, tmp_dir):
        s, path = book
        target = tmp_dir / "keep.csv"
        target.write_text("precious", encoding="utf-8")
        with pytest.raises(ValueError):
            export.export_csv(s.workbook(), s.worksheet("Dados"), str(target), overwrite=True, delimiter=";;")
        assert target.read_text(encoding="utf-8") == "precious"
        with pytest.raises(ValueError):
            export.export_copy(s.workbook(), str(path), overwrite=True)
        assert openpyxl.load_workbook(path).sheetnames == ["Dados", "Resumo"]
        leftovers = [f for f in os.listdir(tmp_dir) if f.startswith(".~")]
        assert leftovers == []

    def test_csv_escape_formulas(self, book, tmp_dir):
        s, _ = book
        s.begin_mutation("t")
        cells.set_value(s.worksheet("Dados"), "A5", "=cmd", kind="text")
        r = export.export_csv(s.workbook(), s.worksheet("Dados"), str(tmp_dir / "safe.csv"), escape_formulas=True)
        with open(r["output"], encoding="utf-8-sig") as f:
            rows = list(csv.reader(f))
        assert rows[4][0] == "'=cmd"
        s.revert()

    def test_copy_conversions(self, book, tmp_dir):
        s, _ = book
        r_xls = export.export_copy(s.workbook(), str(tmp_dir / "legacy.xls"))
        with open(r_xls["output"], "rb") as f:
            assert f.read(4) == b"\xd0\xcf\x11\xe0"
        r_xlsb = export.export_copy(s.workbook(), str(tmp_dir / "bin.xlsb"))
        assert zipfile.is_zipfile(r_xlsb["output"])
        r_same = export.export_copy(s.workbook(), str(tmp_dir / "same.xlsx"))
        assert openpyxl.load_workbook(r_same["output"]).sheetnames == ["Dados", "Resumo"]
        print(f"\n  XLS: {r_xls['output']}  XLSB: {r_xlsb['output']}")


class TestSessionSafety:
    def test_undo_restores_previous_version(self, xl, tmp_dir):
        path = tmp_dir / "undo.xlsx"
        _make_book(xl, path)
        s = _session_for(path)
        try:
            s.begin_mutation("v1")
            cells.set_value(s.worksheet("Dados"), "A1", "v1")
            s.save()
            s.begin_mutation("v2")
            cells.set_value(s.worksheet("Dados"), "A1", "v2")
            s.save()
            assert cells.get_range(s.worksheet("Dados"), "A1")["values"] == [["v2"]]
            s.undo()
            assert cells.get_range(s.worksheet("Dados"), "A1")["values"] == [["v1"]]
            s.begin_mutation("unsaved")
            cells.set_value(s.worksheet("Dados"), "A1", "temp")
            assert s.undo()["undone"] == "unsaved changes discarded"
            assert cells.get_range(s.worksheet("Dados"), "A1")["values"] == [["v1"]]
        finally:
            s.shutdown()

    def test_locked_file_detected(self, tmp_dir):
        path = tmp_dir / "locked.xlsx"
        holder = ExcelApp()
        try:
            _make_book(holder, path)
            held = holder.open(str(path))
            s = _session_for(path)
            try:
                assert cells.get_range(s.worksheet("Dados"), "A1")["values"] == [[None]]
                with pytest.raises(RuntimeError, match="locked"):
                    s.begin_mutation("x")
            finally:
                s.shutdown()
            held.Close(SaveChanges=False)
            del held
        finally:
            holder.quit()

    def test_quit_leaves_no_process(self):
        app = ExcelApp()
        app.start()
        pid = app.pid
        assert pid and _pid_alive(pid)
        assert app.quit() == "clean"
        assert not _pid_alive(pid)

    def test_users_excel_is_untouched(self, tmp_dir):
        """A separate Excel (standing in for the user's) keeps running with its unsaved edit."""
        user = ExcelApp()
        try:
            user.start()
            book = user.add_workbook()
            book.Worksheets(1).Range("A1").Value = "user edit"
            env = dict(os.environ, CLI_ANYTHING_EXCEL_HOME=str(tmp_dir / "home"))
            other = str(tmp_dir / "other.xlsx")
            TestCLISubprocess()._json(["workbook", "new", other], env)
            TestCLISubprocess()._json(["-w", other, "range", "set", "A1", "cli"], env)
            assert _pid_alive(user.pid)
            assert book.Worksheets(1).Range("A1").Value == "user edit"
            book.Close(False)
            book = None
        finally:
            user.quit()

    def test_dry_run_mutation_never_opens_for_write(self, tmp_dir):
        path = tmp_dir / "dry.xlsx"
        holder = ExcelApp()
        try:
            _make_book(holder, path)
            held = holder.open(str(path))
            s = _session_for(path)
            s.dry_run = True
            try:
                ws = s.worksheet("Dados")
                s.begin_mutation("dry")
                ws = s.worksheet("Dados")
                cells.set_value(ws, "A1", "simulated")
                assert cells.get_range(ws, "A1")["values"] == [["simulated"]]
                with pytest.raises(RuntimeError):
                    s.save()
                ws = None
            finally:
                s.shutdown()
            held.Close(False)
            held = None
        finally:
            holder.quit()


class TestCLISubprocess:
    CLI_BASE = _resolve_cli("cli-anything-excel")

    def _run(self, args, check=True, env=None):
        result = subprocess.run(self.CLI_BASE + args, capture_output=True, text=True,
                                encoding="utf-8", env=env, timeout=300)
        if check and result.returncode != 0:
            raise AssertionError(f"{args} failed: {result.stdout}\n{result.stderr}")
        return result

    def _json(self, args, env=None):
        return json.loads(self._run(["--json"] + args, env=env).stdout)

    def test_help(self):
        assert "Excel CLI" in self._run(["--help"]).stdout

    def test_backend_status(self):
        data = self._json(["backend", "status"])
        assert data["available"] is True and data["version"]

    def test_sales_report_workflow(self, tmp_dir):
        env = dict(os.environ, CLI_ANYTHING_EXCEL_HOME=str(tmp_dir / "home"))
        book = str(tmp_dir / "report.xlsx")
        data = tmp_dir / "sales.csv"
        data.write_text("Mes,Receita,Custo\nJan,1000,600\nFev,1500,700\nMar,1200,650\n", encoding="utf-8")
        pdf = str(tmp_dir / "report.pdf")

        self._json(["workbook", "new", book, "--sheet", "Dados", "--sheet", "Resumo"], env)
        self._json(["-w", book, "range", "write", "Dados!A1", "--file", str(data)], env)
        self._json(["-w", book, "range", "set", "Dados!D1", "Lucro"], env)
        self._json(["-w", book, "range", "set", "Dados!D2:D4", "=B2-C2"], env)
        self._json(["-w", book, "range", "set", "Resumo!A1", "=SUM(Dados!D2:D4)"], env)
        self._json(["-w", book, "table", "create", "Dados!A1:D4", "--name", "Vendas"], env)
        self._json(["-w", book, "chart", "add", "Dados!A1:B4", "--title", "Receita"], env)
        got = self._json(["-w", book, "range", "get", "Resumo!A1"], env)
        assert got["values"] == [[1750]]
        out = self._json(["-w", book, "export", "pdf", pdf], env)
        with open(out["output"], "rb") as f:
            assert f.read(5) == b"%PDF-"
        print(f"\n  PDF: {out['output']} ({out['file_size']:,} bytes)")
        info = self._json(["-w", book, "workbook", "info"], env)
        dados = next(x for x in info["sheets"] if x["name"] == "Dados")
        assert dados["tables"] == 1 and dados["charts"] == 1

    def test_dry_run_and_undo(self, tmp_dir):
        env = dict(os.environ, CLI_ANYTHING_EXCEL_HOME=str(tmp_dir / "home"))
        book = str(tmp_dir / "safe.xlsx")
        self._json(["workbook", "new", book], env)
        self._json(["-w", book, "range", "set", "A1", "original"], env)
        before = open(book, "rb").read()
        snaps = len(self._json(["-w", book, "history", "list"], env))
        dry = self._json(["--dry-run", "-w", book, "range", "set", "A1", "changed"], env)
        assert dry["values"] == [["changed"]]
        assert open(book, "rb").read() == before
        assert len(self._json(["-w", book, "history", "list"], env)) == snaps
        self._json(["-w", book, "range", "set", "A1", "changed"], env)
        assert self._json(["-w", book, "range", "get", "A1"], env)["values"] == [["changed"]]
        self._json(["-w", book, "history", "undo"], env)
        assert self._json(["-w", book, "range", "get", "A1"], env)["values"] == [["original"]]

    def test_failed_command_saves_nothing(self, tmp_dir):
        env = dict(os.environ, CLI_ANYTHING_EXCEL_HOME=str(tmp_dir / "home"))
        book = str(tmp_dir / "fail.xlsx")
        self._json(["workbook", "new", book], env)
        before = open(book, "rb").read()
        r = self._run(["--json", "-w", book, "format", "apply", "A1", "--bold", "--border", "weird"],
                      check=False, env=env)
        assert r.returncode == 1 and len(r.stdout.strip().splitlines()) == 1
        r2 = self._run(["--json", "-w", book, "range", "set", "Nope!A1", "x"], check=False, env=env)
        assert r2.returncode == 1
        assert open(book, "rb").read() == before
        assert self._json(["-w", book, "history", "list"], env) == []

    def test_undo_guards(self, tmp_dir):
        env = dict(os.environ, CLI_ANYTHING_EXCEL_HOME=str(tmp_dir / "home"))
        book = str(tmp_dir / "guard.xlsx")
        self._json(["workbook", "new", book], env)
        self._json(["-w", book, "range", "set", "A1", "v1"], env)
        self._json(["-w", book, "range", "set", "A1", "v2"], env)
        holder = ExcelApp()
        try:
            held = holder.open(book)
            r = self._run(["--json", "-w", book, "history", "undo"], check=False, env=env)
            assert json.loads(r.stdout)["type"] == "workbook_locked"
            held.Close(False)
            held = None
        finally:
            holder.quit()
        wb = openpyxl.load_workbook(book)
        wb.active["B1"] = "edited outside"
        wb.save(book)
        r = self._run(["--json", "-w", book, "history", "undo"], check=False, env=env)
        assert json.loads(r.stdout)["type"] == "history_error"
        self._json(["-w", book, "history", "undo", "--force"], env)
        assert self._json(["-w", book, "range", "get", "A1"], env)["values"] == [["v1"]]

    def test_usage_error_is_json(self):
        r = self._run(["--json", "nonsense"], check=False)
        assert r.returncode == 2
        assert json.loads(r.stdout)["type"] == "usage_error"

    def test_dry_run_rejects_exports(self, tmp_dir):
        book = str(tmp_dir / "d.xlsx")
        self._json(["workbook", "new", book])
        r = self._run(["--json", "--dry-run", "-w", book, "export", "pdf", str(tmp_dir / "d.pdf")], check=False)
        assert json.loads(r.stdout)["type"] == "dry_run_unsupported"
        assert not os.path.exists(tmp_dir / "d.pdf")

    def test_errors_are_json(self, tmp_dir):
        book = str(tmp_dir / "err.xlsx")
        self._json(["workbook", "new", book])
        r = self._run(["--json", "-w", book, "range", "get", "Nope!A1"], check=False)
        assert r.returncode == 1
        assert "not found" in json.loads(r.stdout)["error"]
        r2 = self._run(["--json", "workbook", "new", book], check=False)
        assert json.loads(r2.stdout)["type"] == "file_exists"
