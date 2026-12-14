"""
Independent round-trip parity suite against openpyxl.

A reader and writer in the same crate can share a bug. This suite loads
openpyxl-authored workbooks, edits a single unrelated cell with oxlsx, saves to
a temporary output path (never modifying source fixtures), reopens the output
with openpyxl, and compares supported workbook, worksheet, and cell properties.

Every mismatch is reported with its sheet name, cell coordinate (or
``<workbook>`` / ``<sheet>``), and property name.

Intentional differences normalized by this comparator:
1. String encoding: openpyxl writes inline strings by default, whereas oxlsx
   writes a shared string table (``xl/sharedStrings.xml``) with
   ``xml:space="preserve"`` when required. Both decode to identical text.
2. Formula cached values: oxlsx preserves formula text (``data_only=False``)
   and does not evaluate or emit cached ``<v>`` values (``data_only=True``).
3. Unset color sentinels: openpyxl represents unset colors with
   ``rgb="00000000"`` or ``indexed=64``; oxlsx omits unset colors. Both
   normalize to ``None``.
4. Unmodeled cell style sub-elements: ``borders``, ``alignment``, and
   ``protection`` are not yet preserved on read-modify-write, so parity covers
   the modeled style surface (``font``, ``fill``, ``number_format``).
5. Unstyled blank cells: oxlsx omits unstyled blank cells on save while
   retaining styled blank cells (value ``None`` with non-default formatting).
"""

from __future__ import annotations

from dataclasses import dataclass
import datetime
import hashlib
import math
import pathlib
from typing import Any
import zipfile

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Color, Font, PatternFill
import pytest

import oxlsx


@dataclass(frozen=True)
class ParityMismatch:
    sheet: str
    coord: str
    prop: str
    expected: Any
    actual: Any

    def format(self) -> str:
        return (
            f"[{self.sheet}!{self.coord}] {self.prop}: "
            f"expected {self.expected!r}, got {self.actual!r}"
        )


def _sha256(path: pathlib.Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _normalize_color(color: Color | None) -> tuple[Any, ...] | None:
    if color is None:
        return None
    if color.type == "rgb":
        rgb = color.rgb
        if not rgb or rgb == "00000000":
            return None
        return ("rgb", rgb.upper())
    if color.type == "indexed":
        if color.indexed == 64:
            return None
        return ("indexed", color.indexed)
    if color.type == "theme":
        return ("theme", color.theme, round(color.tint or 0.0, 6))
    return (color.type, getattr(color, color.type, None))


def _normalize_value(value: Any) -> Any:
    if isinstance(value, bool):
        return value
    if isinstance(value, int):
        return float(value)
    return value


def _values_equal(expected: Any, actual: Any) -> bool:
    if isinstance(expected, bool) or isinstance(actual, bool):
        return type(expected) is type(actual) and expected == actual
    if isinstance(expected, (int, float)) and isinstance(actual, (int, float)):
        return math.isclose(float(expected), float(actual), rel_tol=1e-12, abs_tol=1e-12)
    return type(expected) is type(actual) and expected == actual


def _has_non_default_style(cell: openpyxl.cell.Cell) -> bool:
    font = cell.font
    if any((font.bold, font.italic, font.strike, _normalize_color(font.color) is not None)):
        return True
    fill = cell.fill
    if fill.fill_type not in (None, "none"):
        return True
    if cell.number_format not in (None, "", "General"):
        return True
    return False


def _is_significant_cell(cell: openpyxl.cell.Cell) -> bool:
    return (
        cell.value is not None
        or cell.comment is not None
        or cell.hyperlink is not None
        or _has_non_default_style(cell)
    )


def _table_signature(ws: openpyxl.worksheet.worksheet.Worksheet) -> dict[str, tuple[Any, ...]]:
    result: dict[str, tuple[Any, ...]] = {}
    for table in ws.tables.values():
        style = table.tableStyleInfo
        style_sig = (
            (
                style.name,
                style.showFirstColumn,
                style.showLastColumn,
                style.showRowStripes,
                style.showColumnStripes,
            )
            if style is not None
            else None
        )
        columns = tuple(col.name for col in table.tableColumns)
        result[table.displayName] = (table.ref, columns, style_sig)
    return result


def diff_workbooks(
    expected_wb: openpyxl.Workbook,
    actual_wb: openpyxl.Workbook,
    *,
    edited_cells: dict[tuple[str, str], Any] | None = None,
) -> list[ParityMismatch]:
    """Compare supported workbook, worksheet, and cell properties."""
    edited = edited_cells or {}
    mismatches: list[ParityMismatch] = []

    if expected_wb.sheetnames != actual_wb.sheetnames:
        mismatches.append(
            ParityMismatch(
                "<workbook>",
                "<workbook>",
                "sheetnames",
                expected_wb.sheetnames,
                actual_wb.sheetnames,
            )
        )

    expected_active = expected_wb.active.title if expected_wb.active is not None else None
    actual_active = actual_wb.active.title if actual_wb.active is not None else None
    if expected_active != actual_active:
        mismatches.append(
            ParityMismatch(
                "<workbook>",
                "<workbook>",
                "active_sheet",
                expected_active,
                actual_active,
            )
        )

    for sheet_name in expected_wb.sheetnames:
        if sheet_name not in actual_wb.sheetnames:
            continue
        exp_ws = expected_wb[sheet_name]
        act_ws = actual_wb[sheet_name]

        if exp_ws.sheet_state != act_ws.sheet_state:
            mismatches.append(
                ParityMismatch(
                    sheet_name,
                    "<sheet>",
                    "sheet_state",
                    exp_ws.sheet_state,
                    act_ws.sheet_state,
                )
            )
        if exp_ws.freeze_panes != act_ws.freeze_panes:
            mismatches.append(
                ParityMismatch(
                    sheet_name,
                    "<sheet>",
                    "freeze_panes",
                    exp_ws.freeze_panes,
                    act_ws.freeze_panes,
                )
            )
        exp_filter = exp_ws.auto_filter.ref or None
        act_filter = act_ws.auto_filter.ref or None
        if exp_filter != act_filter:
            mismatches.append(
                ParityMismatch(sheet_name, "<sheet>", "auto_filter.ref", exp_filter, act_filter)
            )
        if exp_ws.print_area != act_ws.print_area:
            mismatches.append(
                ParityMismatch(
                    sheet_name,
                    "<sheet>",
                    "print_area",
                    exp_ws.print_area,
                    act_ws.print_area,
                )
            )
        exp_merges = sorted(str(rng) for rng in exp_ws.merged_cells.ranges)
        act_merges = sorted(str(rng) for rng in act_ws.merged_cells.ranges)
        if exp_merges != act_merges:
            mismatches.append(
                ParityMismatch(sheet_name, "<sheet>", "merged_cells", exp_merges, act_merges)
            )
        exp_tables = _table_signature(exp_ws)
        act_tables = _table_signature(act_ws)
        if exp_tables != act_tables:
            mismatches.append(
                ParityMismatch(sheet_name, "<sheet>", "tables", exp_tables, act_tables)
            )

        coords: set[str] = set()
        for ws in (exp_ws, act_ws):
            for cell in ws._cells.values():
                if _is_significant_cell(cell):
                    coords.add(cell.coordinate)
        for edit_sheet, edit_coord in edited:
            if edit_sheet == sheet_name:
                coords.add(edit_coord)

        for coord in sorted(coords):
            exp_cell = exp_ws[coord]
            act_cell = act_ws[coord]

            if (sheet_name, coord) in edited:
                expected_val = edited[(sheet_name, coord)]
                if not _values_equal(expected_val, act_cell.value):
                    mismatches.append(
                        ParityMismatch(sheet_name, coord, "value", expected_val, act_cell.value)
                    )
                continue

            if not _values_equal(exp_cell.value, act_cell.value):
                mismatches.append(
                    ParityMismatch(sheet_name, coord, "value", exp_cell.value, act_cell.value)
                )

            for attr in ("bold", "italic", "strike", "size", "name"):
                exp_attr = getattr(exp_cell.font, attr)
                act_attr = getattr(act_cell.font, attr)
                if exp_attr != act_attr:
                    mismatches.append(
                        ParityMismatch(sheet_name, coord, f"font.{attr}", exp_attr, act_attr)
                    )
            exp_font_color = _normalize_color(exp_cell.font.color)
            act_font_color = _normalize_color(act_cell.font.color)
            if exp_font_color != act_font_color:
                mismatches.append(
                    ParityMismatch(
                        sheet_name,
                        coord,
                        "font.color",
                        exp_font_color,
                        act_font_color,
                    )
                )

            exp_fill_type = exp_cell.fill.fill_type
            act_fill_type = act_cell.fill.fill_type
            if exp_fill_type != act_fill_type:
                mismatches.append(
                    ParityMismatch(
                        sheet_name,
                        coord,
                        "fill.fill_type",
                        exp_fill_type,
                        act_fill_type,
                    )
                )
            if exp_fill_type or act_fill_type:
                exp_fg = _normalize_color(exp_cell.fill.fgColor)
                act_fg = _normalize_color(act_cell.fill.fgColor)
                if exp_fg != act_fg:
                    mismatches.append(
                        ParityMismatch(sheet_name, coord, "fill.fgColor", exp_fg, act_fg)
                    )

            if exp_cell.number_format != act_cell.number_format:
                mismatches.append(
                    ParityMismatch(
                        sheet_name,
                        coord,
                        "number_format",
                        exp_cell.number_format,
                        act_cell.number_format,
                    )
                )

            exp_comment = (
                (exp_cell.comment.text, exp_cell.comment.author)
                if exp_cell.comment is not None
                else None
            )
            act_comment = (
                (act_cell.comment.text, act_cell.comment.author)
                if act_cell.comment is not None
                else None
            )
            if exp_comment != act_comment:
                mismatches.append(
                    ParityMismatch(sheet_name, coord, "comment", exp_comment, act_comment)
                )

            exp_link = (
                (
                    exp_cell.hyperlink.target,
                    exp_cell.hyperlink.location,
                    exp_cell.hyperlink.tooltip,
                    exp_cell.hyperlink.display,
                )
                if exp_cell.hyperlink is not None
                else None
            )
            act_link = (
                (
                    act_cell.hyperlink.target,
                    act_cell.hyperlink.location,
                    act_cell.hyperlink.tooltip,
                    act_cell.hyperlink.display,
                )
                if act_cell.hyperlink is not None
                else None
            )
            if exp_link != act_link:
                mismatches.append(
                    ParityMismatch(sheet_name, coord, "hyperlink", exp_link, act_link)
                )

    return mismatches


def assert_workbooks_match(
    expected_wb: openpyxl.Workbook,
    actual_wb: openpyxl.Workbook,
    *,
    edited_cells: dict[tuple[str, str], Any] | None = None,
) -> None:
    mismatches = diff_workbooks(expected_wb, actual_wb, edited_cells=edited_cells)
    if mismatches:
        details = "\n".join(f"  - {mismatch.format()}" for mismatch in mismatches)
        raise AssertionError(
            f"Found {len(mismatches)} openpyxl round-trip parity mismatch(es):\n{details}"
        )


def _author_comprehensive_workbook(path: pathlib.Path) -> None:
    """Create a multi-sheet openpyxl workbook covering #63, #64, #65, and #66."""
    wb = openpyxl.Workbook()

    hidden = wb.active
    hidden.title = "HiddenNotes"
    hidden.sheet_state = "hidden"
    hidden["A1"] = "internal note"
    hidden["B1"] = "=Report!B2*10"

    archive = wb.create_sheet("Archive")
    archive.sheet_state = "veryHidden"
    archive["A1"] = " 001 "

    report = wb.create_sheet("Report")
    # Significant whitespace (#66)
    report["A1"] = " 001"
    report["A2"] = "001 "
    report["A3"] = " 001 "
    report["A4"] = "   "
    report["A5"] = "hello world"
    report["A6"] = "plain"

    # Typed values
    report["B1"] = 10
    report["B2"] = 25.5
    report["B3"] = True
    report["B4"] = False
    report["B5"] = datetime.date(2025, 1, 21)
    report["B6"] = datetime.datetime(2025, 1, 21, 14, 30, 0)

    # Formula text (#64)
    report["C1"] = "=SUM(B1:B2)"
    report["C2"] = '=IF(B1>5,"A&B","C")'
    report["C3"] = "=Reference!A1*2"

    # Styled blanks (#65) + unstyled blank left omitted
    report["D1"].fill = PatternFill(fill_type="solid", fgColor="FFFF0000")
    report["D2"].font = Font(bold=True, italic=True, strike=True, color="FF0000FF")
    report["D3"].fill = PatternFill(fill_type="solid", fgColor=Color(theme=4, tint=-0.25))
    _ = report["D4"]

    # Formatted value, comment, hyperlink, sheet metadata
    report["E1"] = 1234.5
    report["E1"].number_format = "#,##0.00"
    report["E2"] = "see note"
    report["E2"].comment = Comment("Check value", "QA")
    report["E3"] = "Rust"
    report["E3"].hyperlink = "https://www.rust-lang.org"
    report.merge_cells("F1:G1")
    report.freeze_panes = "B2"
    report.auto_filter.ref = "A1:C6"
    report.print_area = "A1:G6"

    ref = wb.create_sheet("Reference")
    ref["A1"] = 7
    ref["B1"] = "   "

    # Active tab is not the first sheet (#63)
    wb.active = wb.sheetnames.index("Report")
    wb.save(path)


def test_openpyxl_authored_round_trip_parity(tmp_path):
    """Edit one cell with oxlsx and verify openpyxl sees every supported property unchanged."""
    source = tmp_path / "authored.xlsx"
    output = tmp_path / "edited.xlsx"
    _author_comprehensive_workbook(source)
    source_digest = _sha256(source)

    wb = oxlsx.load_workbook(str(source))
    wb.active["Z99"] = "parity-edit"
    wb.save(str(output))

    assert _sha256(source) == source_digest, "source workbook must never be overwritten"

    expected = openpyxl.load_workbook(source, data_only=False)
    actual = openpyxl.load_workbook(output, data_only=False)
    assert_workbooks_match(
        expected,
        actual,
        edited_cells={("Report", "Z99"): "parity-edit"},
    )

    # Also confirm openpyxl read_only streaming opens the output cleanly with exact text.
    actual_ro = openpyxl.load_workbook(output, read_only=True, data_only=False)
    try:
        report_rows = list(actual_ro["Report"].iter_rows(min_row=1, max_row=6, max_col=3, values_only=True))
    finally:
        actual_ro.close()

    assert [row[0] for row in report_rows] == [
        " 001",
        "001 ",
        " 001 ",
        "   ",
        "hello world",
        "plain",
    ]
    assert [row[2] for row in report_rows[:3]] == [
        "=SUM(B1:B2)",
        '=IF(B1>5,"A&B","C")',
        "=Reference!A1*2",
    ]


def test_formula_cached_value_is_intentionally_not_emitted_while_formula_matches(tmp_path):
    """Documented intentional difference: formula text matches, cached <v> is not re-emitted."""
    source = tmp_path / "cached_formula.xlsx"
    output = tmp_path / "edited.xlsx"

    seed = openpyxl.Workbook()
    ws = seed.active
    ws.title = "Calc"
    ws["A1"] = 20
    ws["B1"] = "=A1*2"
    seed.save(source)

    # Inject a cached <v>40</v> onto B1 as Excel does on save.
    cached_sheet = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<sheetData><row r="1">'
        b'<c r="A1"><v>20</v></c>'
        b'<c r="B1"><f>A1*2</f><v>40</v></c>'
        b"</row></sheetData></worksheet>"
    )
    patched = tmp_path / "cached_formula_with_v.xlsx"
    with zipfile.ZipFile(source) as src, zipfile.ZipFile(patched, "w") as dst:
        for name in src.namelist():
            dst.writestr(name, cached_sheet if name == "xl/worksheets/sheet1.xml" else src.read(name))

    wb = oxlsx.load_workbook(str(patched))
    wb.active["C1"] = "edited"
    wb.save(str(output))

    expected = openpyxl.load_workbook(patched, data_only=False)
    actual = openpyxl.load_workbook(output, data_only=False)
    assert_workbooks_match(expected, actual, edited_cells={("Calc", "C1"): "edited"})

    # Documented difference: cached result was present in input, absent after oxlsx save.
    assert openpyxl.load_workbook(patched, data_only=True)["Calc"]["B1"].value == 40
    assert openpyxl.load_workbook(output, data_only=True)["Calc"]["B1"].value is None


OPENPYXL_SAMPLE_FIXTURES = [
    "samples/sheet_visibility.xlsx",
    "samples/styles.xlsx",
    "samples/comments.xlsx",
    "samples/hyperlinks.xlsx",
    "samples/autofilter.xlsx",
    "samples/tables.xlsx",
    "samples/tables_totals.xlsx",
    "samples/conditional_format.xlsx",
    "samples/inline_strings_no_sst.xlsx",
]


@pytest.mark.parametrize("fixture_path", OPENPYXL_SAMPLE_FIXTURES)
def test_sample_fixture_round_trip_parity(tmp_path, fixture_path):
    """Editing one unrelated cell in an openpyxl sample preserves all supported content."""
    source = pathlib.Path(fixture_path)
    source_digest = _sha256(source)
    output = tmp_path / f"edited_{source.name}"

    expected = openpyxl.load_workbook(source, data_only=False)
    active_title = expected.active.title

    wb = oxlsx.load_workbook(str(source))
    wb.active["Z99"] = "parity-edit"
    wb.save(str(output))

    assert _sha256(source) == source_digest, f"{source} must never be modified in place"

    actual = openpyxl.load_workbook(output, data_only=False)
    assert_workbooks_match(
        expected,
        actual,
        edited_cells={(active_title, "Z99"): "parity-edit"},
    )


def test_diff_workbooks_reports_sheet_coord_and_property(tmp_path):
    """Ensure the comparator pinpoints mismatches by sheet, coordinate, and property."""
    expected_path = tmp_path / "expected.xlsx"
    _author_comprehensive_workbook(expected_path)
    expected = openpyxl.load_workbook(expected_path, data_only=False)
    diverged = openpyxl.load_workbook(expected_path, data_only=False)

    # Introduce one divergence in each tracked category (#63, #64, #65, #66, and edit).
    diverged.active = 0
    diverged["HiddenNotes"].sheet_state = "visible"
    diverged["Report"]["C1"] = "=SUM(B1:B3)"
    diverged["Report"]["D1"].fill = PatternFill(fill_type=None)
    diverged["Report"]["A3"] = "001"
    diverged["Report"]["Z99"] = "wrong-edit"

    mismatches = diff_workbooks(
        expected,
        diverged,
        edited_cells={("Report", "Z99"): "parity-edit"},
    )
    keys = {(m.sheet, m.coord, m.prop) for m in mismatches}

    assert ("<workbook>", "<workbook>", "active_sheet") in keys
    assert ("HiddenNotes", "<sheet>", "sheet_state") in keys
    assert ("Report", "C1", "value") in keys
    assert ("Report", "D1", "fill.fill_type") in keys
    assert ("Report", "A3", "value") in keys
    assert ("Report", "Z99", "value") in keys

    with pytest.raises(AssertionError) as exc_info:
        assert_workbooks_match(
            expected,
            diverged,
            edited_cells={("Report", "Z99"): "parity-edit"},
        )
    message = str(exc_info.value)
    assert "[HiddenNotes!<sheet>] sheet_state:" in message
    assert "[Report!C1] value:" in message
    assert "[Report!D1] fill.fill_type:" in message
    assert "[Report!A3] value:" in message
    assert "[Report!Z99] value:" in message
