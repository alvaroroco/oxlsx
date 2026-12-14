"""Tests for oxlsx's pandas ExcelWriter engine and Styler translation adapter (#89 / #47)."""

import datetime
import io
import subprocess
import sys

import openpyxl
import pandas as pd
import pytest

import oxlsx


def _ensure_registered():
    oxlsx.register_pandas_writer()


def test_import_oxlsx_does_not_require_or_import_pandas():
    """Importing oxlsx works when pandas is absent and does not monkeypatch pandas."""
    code = """
import sys

class BlockPandas:
    def find_spec(self, fullname, path, target=None):
        if fullname == "pandas" or fullname.startswith("pandas."):
            raise ModuleNotFoundError("No module named 'pandas'")
        return None

sys.meta_path.insert(0, BlockPandas())
import oxlsx
assert "pandas" not in sys.modules
wb = oxlsx.Workbook()
wb.active["A1"] = "ok"
assert wb.active["A1"].value == "ok"
"""
    proc = subprocess.run(
        [sys.executable, "-c", code],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, f"stderr:\n{proc.stderr}\nstdout:\n{proc.stdout}"


def test_dataframe_to_excel_matches_openpyxl(tmp_path):
    _ensure_registered()
    df = pd.DataFrame(
        {
            "name": ["Alice", "Bob", None],
            "count": [10, 20, 30],
            "score": [1.5, float("nan"), 3.25],
            "active": [True, False, True],
            "day": [
                datetime.date(2025, 1, 21),
                datetime.date(2025, 2, 1),
                datetime.date(2025, 3, 15),
            ],
            "ts": [
                datetime.datetime(2025, 1, 21, 9, 30, 0),
                datetime.datetime(2025, 2, 1, 14, 15, 0),
                datetime.datetime(2025, 3, 15, 18, 0, 0),
            ],
        }
    )

    op_path = tmp_path / "openpyxl.xlsx"
    ox_path = tmp_path / "oxlsx.xlsx"

    df.to_excel(
        op_path,
        engine="openpyxl",
        sheet_name="Data",
        startrow=2,
        startcol=1,
        freeze_panes=(3, 2),
    )
    df.to_excel(
        ox_path,
        engine="oxlsx",
        sheet_name="Data",
        startrow=2,
        startcol=1,
        freeze_panes=(3, 2),
    )

    op_wb = openpyxl.load_workbook(op_path)
    ox_wb = openpyxl.load_workbook(ox_path)
    try:
        assert ox_wb.sheetnames == op_wb.sheetnames == ["Data"]
        op_ws = op_wb["Data"]
        ox_ws = ox_wb["Data"]
        assert ox_ws.freeze_panes == op_ws.freeze_panes == "C4"

        for row in range(1, op_ws.max_row + 1):
            for col in range(1, op_ws.max_column + 1):
                exp = op_ws.cell(row=row, column=col).value
                act = ox_ws.cell(row=row, column=col).value
                if isinstance(exp, datetime.datetime) and isinstance(act, datetime.datetime):
                    assert act == exp
                elif isinstance(exp, datetime.datetime) and isinstance(act, datetime.date):
                    assert act == exp.date()
                else:
                    assert act == exp, f"Mismatch at ({row}, {col}): expected {exp!r}, got {act!r}"
    finally:
        op_wb.close()
        ox_wb.close()


def test_dataframe_to_excel_multiindex_merges_and_bytesio():
    _ensure_registered()
    cols = pd.MultiIndex.from_tuples([("GroupA", "X"), ("GroupA", "Y"), ("GroupB", "Z")])
    df = pd.DataFrame([[1, 2, 3], [4, 5, 6]], columns=cols)

    op_buf = io.BytesIO()
    ox_buf = io.BytesIO()
    df.to_excel(op_buf, engine="openpyxl")
    df.to_excel(ox_buf, engine="oxlsx")
    op_buf.seek(0)
    ox_buf.seek(0)

    op_wb = openpyxl.load_workbook(op_buf)
    ox_wb = openpyxl.load_workbook(ox_buf)
    try:
        op_ws = op_wb.active
        ox_ws = ox_wb.active
        op_merges = {str(r) for r in op_ws.merged_cells.ranges}
        ox_merges = {str(r) for r in ox_ws.merged_cells.ranges}
        assert ox_merges == op_merges
        assert ox_ws["B1"].value == op_ws["B1"].value == "GroupA"
        assert ox_ws["D1"].value == op_ws["D1"].value == "GroupB"
        assert ox_ws["B4"].value == op_ws["B4"].value == 1
        assert ox_ws["D5"].value == op_ws["D5"].value == 6
    finally:
        op_wb.close()
        ox_wb.close()


def test_excel_writer_multi_sheet_and_append_modes(tmp_path):
    _ensure_registered()
    path = tmp_path / "multi.xlsx"
    df1 = pd.DataFrame({"a": [1, 2]})
    df2 = pd.DataFrame({"b": [3, 4]})
    df3 = pd.DataFrame({"a": [99]})

    with pd.ExcelWriter(path, engine="oxlsx") as writer:
        df1.to_excel(writer, sheet_name="First", index=False)
        df2.to_excel(writer, sheet_name="Second", index=False)

    wb = openpyxl.load_workbook(path)
    try:
        assert wb.sheetnames == ["First", "Second"]
        assert wb["First"]["A2"].value == 1
        assert wb["Second"]["A2"].value == 3
    finally:
        wb.close()

    # Append mode: if_sheet_exists="error" rejects duplicate sheet name.
    with pytest.raises(ValueError, match="already exists"):
        with pd.ExcelWriter(path, engine="oxlsx", mode="a", if_sheet_exists="error") as writer:
            df3.to_excel(writer, sheet_name="First", index=False)

    # Append mode: if_sheet_exists="replace" replaces sheet contents in place.
    with pd.ExcelWriter(path, engine="oxlsx", mode="a", if_sheet_exists="replace") as writer:
        df3.to_excel(writer, sheet_name="First", index=False)

    wb = openpyxl.load_workbook(path)
    try:
        assert wb.sheetnames == ["First", "Second"]
        assert wb["First"]["A2"].value == 99
        assert wb["First"]["A3"].value is None
        assert wb["Second"]["A2"].value == 3
    finally:
        wb.close()

    # Append mode: if_sheet_exists="overlay" keeps existing cells and writes at startrow.
    with pd.ExcelWriter(path, engine="oxlsx", mode="a", if_sheet_exists="overlay") as writer:
        df3.to_excel(writer, sheet_name="Second", startrow=4, index=False)

    wb = openpyxl.load_workbook(path)
    try:
        assert wb["Second"]["A2"].value == 3
        assert wb["Second"]["A6"].value == 99
    finally:
        wb.close()

    # Append mode: if_sheet_exists="new" allocates a unique sheet name.
    with pd.ExcelWriter(path, engine="oxlsx", mode="a", if_sheet_exists="new") as writer:
        df3.to_excel(writer, sheet_name="First", index=False)

    wb = openpyxl.load_workbook(path)
    try:
        assert len(wb.sheetnames) == 3
        assert wb.sheetnames[2] == "First1"
        assert wb["First1"]["A2"].value == 99
    finally:
        wb.close()


def test_styler_supported_css_matches_openpyxl_parity(tmp_path):
    _ensure_registered()
    df = pd.DataFrame({"price": [12.5, 99.95], "label": ["low", "high"]})

    def style_cells(val):
        if isinstance(val, (int, float)) and val > 50:
            return (
                "font-family: Arial; font-size: 14pt; font-weight: bold; "
                "font-style: italic; text-decoration: line-through; "
                "color: #FF0000; background-color: #FFFF00; number-format: 0.00"
            )
        if isinstance(val, str) and val == "high":
            return "font-weight: bold; color: #008000; background-color: #E0FFE0"
        return ""

    styler = df.style.map(style_cells)
    op_path = tmp_path / "styled_openpyxl.xlsx"
    ox_path = tmp_path / "styled_oxlsx.xlsx"

    styler.to_excel(op_path, engine="openpyxl", index=False)
    styler.to_excel(ox_path, engine="oxlsx", index=False)

    op_wb = openpyxl.load_workbook(op_path)
    ox_wb = openpyxl.load_workbook(ox_path)
    try:
        op_ws = op_wb.active
        ox_ws = ox_wb.active
        for coord in ("A1", "B1", "A2", "B2", "A3", "B3"):
            exp = op_ws[coord]
            act = ox_ws[coord]
            assert act.value == exp.value, f"{coord} value mismatch"
            assert act.number_format == exp.number_format, f"{coord} number_format mismatch"
            assert bool(act.font.bold) == bool(exp.font.bold), f"{coord} bold mismatch"
            assert bool(act.font.italic) == bool(exp.font.italic), f"{coord} italic mismatch"
            assert bool(act.font.strike) == bool(exp.font.strike), f"{coord} strike mismatch"
            if exp.font.size and exp.font.bold:
                assert act.font.size == exp.font.size, f"{coord} font size mismatch"
            if exp.font.name and exp.font.name != "Calibri":
                assert act.font.name == exp.font.name, f"{coord} font name mismatch"
            exp_fc = exp.font.color.rgb if exp.font.color and exp.font.color.type == "rgb" else None
            act_fc = act.font.color.rgb if act.font.color and act.font.color.type == "rgb" else None
            if exp_fc in (None, "00000000"):
                assert act_fc in (None, "00000000")
            else:
                assert act_fc == exp_fc, f"{coord} font color mismatch: {act_fc} != {exp_fc}"

            assert (act.fill.fill_type or None) == (exp.fill.fill_type or None), (
                f"{coord} fill_type mismatch"
            )
            if exp.fill.fill_type:
                assert act.fill.fgColor.rgb == exp.fill.fgColor.rgb, (
                    f"{coord} fill fgColor mismatch"
                )
    finally:
        op_wb.close()
        ox_wb.close()


@pytest.mark.parametrize(
    ("css", "expected_token"),
    [
        ("border: 1px solid black", "border"),
        ("text-align: center", "alignment"),
        ("text-decoration: underline", "underline"),
    ],
)
def test_styler_unsupported_css_fails_clearly_and_allows_opt_out(tmp_path, css, expected_token):
    _ensure_registered()
    df = pd.DataFrame({"a": [1, 2]})
    styler = df.style.map(lambda _: f"font-weight: bold; {css}")

    out_strict = tmp_path / "strict.xlsx"
    with pytest.raises(NotImplementedError, match=expected_token):
        styler.to_excel(out_strict, engine="oxlsx", index=False)

    out_lenient = tmp_path / "lenient.xlsx"
    with pd.ExcelWriter(
        out_lenient,
        engine="oxlsx",
        engine_kwargs={"strict_styles": False},
    ) as writer:
        styler.to_excel(writer, index=False)

    wb = openpyxl.load_workbook(out_lenient)
    try:
        assert wb.active["A2"].value == 1
        assert wb.active["A2"].font.bold is True
    finally:
        wb.close()


def test_unknown_engine_kwargs_rejected(tmp_path):
    _ensure_registered()
    df = pd.DataFrame({"a": [1]})
    with pytest.raises(TypeError, match="unknown_flag"):
        with pd.ExcelWriter(
            tmp_path / "bad.xlsx",
            engine="oxlsx",
            engine_kwargs={"unknown_flag": True},
        ) as writer:
            df.to_excel(writer, index=False)
