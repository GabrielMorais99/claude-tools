"""Unit tests: synthetic data only, Excel is never started."""

import datetime as dt
import json
import os

import pytest
from click.testing import CliRunner

from cli_anything.excel.core import history
from cli_anything.excel.core.cells import _prepare_cell
from cli_anything.excel.core.session import Session
from cli_anything.excel.core.sheets import validate_sheet_name
from cli_anything.excel.core.values import (
    bgr_to_hex,
    coerce_value,
    column_letter,
    convert_cell,
    is_valid_address,
    load_data_file,
    normalize_2d,
    parse_color,
    parse_csv_data,
    parse_json_data,
    rectangularize,
    records_to_rows,
    split_ref,
)
from cli_anything.excel.utils.excel_backend import com_error_message, file_format_for


@pytest.fixture
def home(tmp_path, monkeypatch):
    monkeypatch.setenv("CLI_ANYTHING_EXCEL_HOME", str(tmp_path / "home"))
    return tmp_path


class TestSplitRef:
    def test_plain(self):
        assert split_ref("A1") == (None, "A1")

    def test_sheet(self):
        assert split_ref("Dados!B2:C9") == ("Dados", "B2:C9")

    def test_quoted_sheet_with_space_and_apostrophe(self):
        assert split_ref("'My ''Q1'' Sheet'!A1") == ("My 'Q1' Sheet", "A1")

    def test_whole_column_and_row(self):
        assert split_ref("A:C") == (None, "A:C")
        assert split_ref("2:5") == (None, "2:5")

    def test_absolute(self):
        assert split_ref("$A$1:$B$2") == (None, "$A$1:$B$2")

    @pytest.mark.parametrize("bad", ["", "   ", "A1:", "!A1", "A1 B2"])
    def test_invalid(self, bad):
        with pytest.raises(ValueError):
            split_ref(bad)


class TestAddress:
    def test_defined_name(self):
        assert is_valid_address("Total_Vendas")

    def test_cell_like_name_rejected(self):
        assert is_valid_address("AB12")
        assert not is_valid_address("AB12x y")

    def test_column_letter(self):
        assert [column_letter(i) for i in (1, 26, 27, 52, 703)] == ["A", "Z", "AA", "AZ", "AAA"]
        with pytest.raises(ValueError):
            column_letter(0)


class TestCoerce:
    def test_auto_int_float(self):
        assert coerce_value("42") == (42, "value")
        assert coerce_value("-3.5") == (-3.5, "value")
        assert coerce_value("1e3") == (1000.0, "value")

    def test_auto_leading_zero_is_text(self):
        assert coerce_value("007") == ("007", "text")
        assert coerce_value("0") == (0, "value")
        assert coerce_value("0.5") == (0.5, "value")

    def test_auto_bool_formula_text(self):
        assert coerce_value("TRUE") == (True, "value")
        assert coerce_value("=SUM(A1:A2)") == ("=SUM(A1:A2)", "formula")
        assert coerce_value("hello") == ("hello", "value")
        assert coerce_value("1,5") == ("1,5", "value")

    def test_explicit_kinds(self):
        assert coerce_value("123", "text") == ("123", "text")
        assert coerce_value("SUM(A1)", "formula") == ("=SUM(A1)", "formula")
        assert coerce_value("SOMA(A1;A2)", "formula-local") == ("=SOMA(A1;A2)", "formula-local")
        assert coerce_value("sim", "bool") == (True, "value")
        assert coerce_value("2.25", "number") == (2.25, "value")

    def test_invalid(self):
        with pytest.raises(ValueError):
            coerce_value("abc", "number")
        with pytest.raises(ValueError):
            coerce_value("maybe", "bool")
        with pytest.raises(ValueError):
            coerce_value("x", "nope")


class TestConvert:
    def test_error_codes(self):
        assert convert_cell(-2146826281) == "#DIV/0!"
        assert convert_cell(-2146826246) == "#N/A"
        assert convert_cell(-2146826243) == "#SPILL!"
        assert convert_cell(-2146826238) == "#CALC!"

    def test_decimal_currency(self):
        import decimal

        assert convert_cell(decimal.Decimal("12.5")) == 12.5
        assert convert_cell(decimal.Decimal("3")) == 3

    def test_numbers(self):
        assert convert_cell(3.0) == 3 and isinstance(convert_cell(3.0), int)
        assert convert_cell(2.5) == 2.5
        assert convert_cell(True) is True

    def test_dates(self):
        assert convert_cell(dt.datetime(2026, 12, 5)) == "2026-12-05"
        aware = dt.datetime(2026, 12, 5, 13, 30, tzinfo=dt.timezone.utc)
        assert convert_cell(aware) == "2026-12-05T13:30:00"

    def test_normalize(self):
        assert normalize_2d(5.0) == [[5]]
        assert normalize_2d(((1.0, None), ("a", 2.5))) == [[1, None], ["a", 2.5]]


class TestData:
    def test_rectangularize(self):
        assert rectangularize([[1], [1, 2, 3]]) == [[1, None, None], [1, 2, 3]]
        with pytest.raises(ValueError):
            rectangularize([])

    def test_records(self):
        rows = records_to_rows([{"a": 1, "b": 2}, {"b": 3, "c": 4}])
        assert rows == [["a", "b", "c"], [1, 2, None], [None, 3, 4]]

    def test_json_variants(self):
        assert parse_json_data("[[1,2],[3]]") == [[1, 2], [3, None]]
        assert parse_json_data('[1,2,3]') == [[1, 2, 3]]
        assert parse_json_data('[{"x":1}]') == [["x"], [1]]
        with pytest.raises(ValueError):
            parse_json_data("{bad")

    def test_csv_comma_and_semicolon(self):
        assert parse_csv_data("a,b\n1,2.5\n") == [["a", "b"], [1, 2.5]]
        assert parse_csv_data("﻿nome;cep\nAna;01310\n") == [["nome", "cep"], ["Ana", "01310"]]

    def test_csv_keeps_formula_text_and_empty(self):
        assert parse_csv_data("a,b\n=1+1,\n") == [["a", "b"], ["=1+1", None]]

    def test_load_files(self, tmp_path):
        j = tmp_path / "d.json"
        j.write_text(json.dumps([[1, "x"]]), encoding="utf-8")
        c = tmp_path / "d.csv"
        c.write_text("h1,h2\n1,2\n", encoding="utf-8")
        assert load_data_file(str(j)) == [[1, "x"]]
        assert load_data_file(str(c)) == [["h1", "h2"], [1, 2]]
        with pytest.raises(FileNotFoundError):
            load_data_file(str(tmp_path / "missing.csv"))
        bad = tmp_path / "d.xml"
        bad.write_text("<x/>", encoding="utf-8")
        with pytest.raises(ValueError):
            load_data_file(str(bad))


class TestColors:
    def test_roundtrip(self):
        for color in ("#FF0000", "#00B050", "#123456"):
            assert bgr_to_hex(parse_color(color)) == color

    def test_names_and_invalid(self):
        assert bgr_to_hex(parse_color("lightgray")) == "#D9D9D9"
        with pytest.raises(ValueError):
            parse_color("#12345")


class TestHistory:
    def test_snapshot_list_restore(self, home):
        wb = home / "book.xlsx"
        wb.write_bytes(b"version-1")
        history.snapshot(str(wb), reason="first")
        wb.write_bytes(b"version-2")
        history.commit(str(wb))
        snaps = history.list_snapshots(str(wb))
        assert len(snaps) == 1 and snaps[0]["reason"] == "first"
        result = history.restore_latest(str(wb))
        assert wb.read_bytes() == b"version-1"
        assert result["remaining"] == 0
        assert not os.path.exists(snaps[0]["path"])

    def test_prune(self, home):
        wb = home / "book.xlsx"
        for i in range(5):
            wb.write_bytes(f"v{i}".encode())
            history.snapshot(str(wb), keep=3)
        snaps = history.list_snapshots(str(wb))
        assert len(snaps) == 3
        assert len([f for f in os.listdir(history.history_dir(str(wb))) if f.endswith(".xlsx")]) == 3

    def test_nothing_to_undo(self, home):
        wb = home / "book.xlsx"
        wb.write_bytes(b"x")
        with pytest.raises(ValueError):
            history.restore_latest(str(wb))

    def test_case_insensitive_key(self, home):
        assert history.history_dir(str(home / "A.xlsx")) == history.history_dir(str(home / "a.XLSX"))

    def test_atomic_write_overwrites_shorter(self, home):
        p = home / "idx.json"
        history._atomic_write_json(str(p), {"a": "x" * 100})
        history._atomic_write_json(str(p), {"a": 1})
        assert json.loads(p.read_text(encoding="utf-8")) == {"a": 1}

    def test_corrupt_index_is_an_error(self, home):
        wb = home / "book.xlsx"
        wb.write_bytes(b"x")
        history.snapshot(str(wb))
        idx = os.path.join(history.history_dir(str(wb)), "index.json")
        with open(idx, "w", encoding="utf-8") as f:
            f.write("{truncated")
        with pytest.raises(history.HistoryError):
            history.list_snapshots(str(wb))
        with pytest.raises(history.HistoryError):
            history.restore_latest(str(wb))
        assert wb.read_bytes() == b"x"

    def test_invalid_snapshot_name_rejected(self, home):
        wb = home / "book.xlsx"
        wb.write_bytes(b"x")
        idx = os.path.join(history.history_dir(str(wb)), "index.json")
        history._atomic_write_json(idx, {"snapshots": [{"file": "../../evil.xlsx"}]})
        with pytest.raises(history.HistoryError):
            history.restore_latest(str(wb))

    def test_head_mismatch_needs_force(self, home):
        wb = home / "book.xlsx"
        wb.write_bytes(b"v1")
        history.snapshot(str(wb))
        wb.write_bytes(b"v2")
        history.mark_head(str(wb))
        wb.write_bytes(b"edited outside")
        with pytest.raises(history.HistoryError):
            history.restore_latest(str(wb))
        assert wb.read_bytes() == b"edited outside"
        history.restore_latest(str(wb), force=True)
        assert wb.read_bytes() == b"v1"

    def test_missing_head_needs_force(self, home):
        wb = home / "book.xlsx"
        wb.write_bytes(b"v1")
        history.snapshot(str(wb))
        wb.write_bytes(b"v2")
        with pytest.raises(history.HistoryError, match="force"):
            history.restore_latest(str(wb))
        history.restore_latest(str(wb), force=True)
        assert wb.read_bytes() == b"v1"

    def test_retention_only_on_commit(self, home):
        wb = home / "book.xlsx"
        for i in range(3):
            wb.write_bytes(f"v{i}".encode())
            history.snapshot(str(wb))
        history.commit(str(wb), keep=3)
        e = history.snapshot(str(wb))
        assert len(history.list_snapshots(str(wb))) == 4
        history.drop_latest(str(wb), e["file"])
        assert len(history.list_snapshots(str(wb))) == 3
        history.commit(str(wb), keep=2)
        assert len(history.list_snapshots(str(wb))) == 2

    def test_invalid_utf8_index(self, home):
        wb = home / "book.xlsx"
        wb.write_bytes(b"x")
        idx = os.path.join(history.history_dir(str(wb)), "index.json")
        os.makedirs(os.path.dirname(idx), exist_ok=True)
        with open(idx, "wb") as f:
            f.write(bytes([0xFF, 0xFE, 0x7B]))
        with pytest.raises(history.HistoryError):
            history.list_snapshots(str(wb))

    def test_publish_without_overwrite_never_replaces(self, home):
        from cli_anything.excel.core.export import publish_file

        tmp, dest = home / "t.bin", home / "d.bin"
        tmp.write_bytes(b"new")
        dest.write_bytes(b"old")
        with pytest.raises(FileExistsError):
            publish_file(str(tmp), str(dest), overwrite=False)
        assert dest.read_bytes() == b"old" and not tmp.exists()
        tmp.write_bytes(b"new")
        publish_file(str(tmp), str(dest), overwrite=True)
        assert dest.read_bytes() == b"new"

    def test_drop_latest(self, home):
        wb = home / "book.xlsx"
        wb.write_bytes(b"x")
        e = history.snapshot(str(wb))
        history.drop_latest(str(wb), "20000101-000000-000000.xlsx")
        assert len(history.list_snapshots(str(wb))) == 1
        history.drop_latest(str(wb), e["file"])
        assert history.list_snapshots(str(wb)) == []


class TestSheetNames:
    def test_valid(self):
        assert validate_sheet_name("  Vendas 2026 ") == "Vendas 2026"

    @pytest.mark.parametrize("bad", ["", "a" * 32, "x/y", "a[1]", "'quoted'", "History", "a:b"])
    def test_invalid(self, bad):
        with pytest.raises(ValueError):
            validate_sheet_name(bad)


class TestBackendHelpers:
    def test_file_format(self):
        assert file_format_for("a.xlsx") == 51
        assert file_format_for("a.XLS") == 56
        with pytest.raises(ValueError):
            file_format_for("a.ods")

    def test_com_error_message(self):
        class FakeComError(Exception):
            pass

        err = FakeComError(-2147352567, "Exception occurred.", (0, "Microsoft Excel", "Bad range", None, 0, -2146827284), None)
        assert com_error_message(err) == "Bad range"
        assert com_error_message(FakeComError(1, "plain", None, None)) == "plain"


class TestFormatValidation:
    @pytest.mark.parametrize("kwargs", [
        {"bold": True, "border": "weird"},
        {"bold": True, "fill": "#12"},
        {"italic": True, "align": "middle"},
        {"bold": True, "font_size": 0},
        {},
    ])
    def test_rejects_before_touching_excel(self, kwargs):
        from cli_anything.excel.core.formatting import apply_format

        with pytest.raises(ValueError):
            apply_format(None, "A1", **kwargs)


class TestPrepareCell:
    def test_protects_numeric_strings(self):
        assert _prepare_cell("007", True) == "'007"
        assert _prepare_cell("12", True) == "'12"
        assert _prepare_cell(12, True) == 12
        assert _prepare_cell("abc", True) == "abc"

    def test_formula_toggle(self):
        assert _prepare_cell("=A1", True) == "=A1"
        assert _prepare_cell("=A1", False) == "'=A1"


class TestSessionWithoutExcel:
    def test_missing_and_bad_extension(self, home):
        s = Session()
        with pytest.raises(FileNotFoundError):
            s.set_workbook(str(home / "none.xlsx"))
        txt = home / "x.txt"
        txt.write_text("x")
        with pytest.raises(ValueError):
            s.set_workbook(str(txt))

    def test_require_path(self):
        with pytest.raises(ValueError):
            Session().require_path()

    def test_guards_unsaved_changes(self, home):
        a, b = home / "a.xlsx", home / "b.xlsx"
        a.write_bytes(b"x")
        b.write_bytes(b"y")
        s = Session()
        s.set_workbook(str(a))
        s._modified = True
        with pytest.raises(RuntimeError):
            s.set_workbook(str(b))
        with pytest.raises(RuntimeError):
            s.close()
        assert s.close(discard=True)["closed"] == str(a)
        assert s.status()["workbook"] is None


class TestCliWithoutExcel:
    def _cli(self):
        from cli_anything.excel import excel_cli

        excel_cli._session = None
        return excel_cli.cli

    @pytest.mark.parametrize("group", ["", "workbook", "sheet", "range", "format", "table",
                                       "chart", "calc", "export", "history", "backend"])
    def test_help(self, group):
        args = ([group] if group else []) + ["--help"]
        result = CliRunner().invoke(self._cli(), args)
        assert result.exit_code == 0, result.output
        assert "Usage" in result.output

    def test_missing_workbook_json_error(self, home):
        result = CliRunner().invoke(self._cli(), ["--json", "-w", str(home / "nope.xlsx"), "workbook", "info"])
        assert result.exit_code == 1
        data = json.loads(result.output.strip().splitlines()[0])
        assert data["type"] == "file_not_found"

    def test_dry_run_rejects_undo_and_save_as(self, home):
        wb = home / "a.xlsx"
        wb.write_bytes(b"x")
        for args in (["history", "undo"], ["workbook", "save", "--as", str(home / "b.xlsx")]):
            result = CliRunner().invoke(self._cli(), ["--json", "--dry-run", "-w", str(wb)] + args)
            assert result.exit_code == 1
            assert json.loads(result.output)["type"] == "dry_run_unsupported"

    def test_format_validated_before_opening(self, home):
        wb = home / "a.xlsx"
        wb.write_bytes(b"not really a workbook")
        result = CliRunner().invoke(self._cli(), ["--json", "-w", str(wb), "format", "apply", "A1",
                                                  "--bold", "--border", "weird"])
        assert result.exit_code == 1
        assert json.loads(result.output)["type"] == "invalid_argument"

    def test_dry_run_rejects_file_writers(self, home):
        target = home / "new.xlsx"
        result = CliRunner().invoke(self._cli(), ["--json", "--dry-run", "workbook", "new", str(target)])
        assert result.exit_code == 1
        assert json.loads(result.output)["type"] == "dry_run_unsupported"
        assert not target.exists()

    def test_write_needs_exactly_one_source(self, home):
        wb = home / "a.xlsx"
        wb.write_bytes(b"x")
        result = CliRunner().invoke(self._cli(), ["--json", "-w", str(wb), "range", "write", "A1"])
        assert result.exit_code == 1
        assert "exactly one" in json.loads(result.output)["error"]
