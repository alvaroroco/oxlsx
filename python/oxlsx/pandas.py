"""Explicit pandas ExcelWriter engine and Styler CSS translation adapter for oxlsx.

Importing ``oxlsx`` does not import this module or pandas. Call
``oxlsx.register_pandas_writer()`` (or ``oxlsx.pandas.register_pandas_writer()``)
to opt in to ``engine="oxlsx"`` for ``DataFrame.to_excel`` and ``Styler.to_excel``.

Supported pandas Styler CSS/style subset
----------------------------------------
- **Font:** ``font-family`` (``name``), ``font-size`` (``size``), ``font-weight`` (``bold``),
  ``font-style`` (``italic``), ``text-decoration: line-through`` (``strike``), ``color``.
- **Fill:** ``background-color`` (``patternType`` / ``fill_type``, ``fgColor``, ``bgColor``).
- **Number format:** ``number-format`` (``format_code``).

Unsupported style categories (such as ``border``/``borders``, ``alignment``,
``protection``, or unmodeled font sub-properties like ``underline``) raise
``NotImplementedError`` by default on Styler cells so formatting is never
silently dropped. Pass ``engine_kwargs={"strict_styles": False}`` to ignore
unsupported style categories while applying all supported properties.
"""

from __future__ import annotations

import datetime
import mmap
import os
import tempfile
from typing import Any

import pandas as pd
from pandas.io.excel import ExcelWriter, register_writer
from pandas.io.formats.excel import CssExcelCell

import oxlsx

SUPPORTED_STYLE_KEYS = frozenset({"font", "fill", "number_format"})
SUPPORTED_FONT_KEYS = frozenset({"name", "size", "bold", "italic", "strike", "color"})
SUPPORTED_FILL_KEYS = frozenset(
    {"patternType", "fill_type", "fgColor", "start_color", "bgColor", "end_color"}
)
SUPPORTED_NUMBER_FORMAT_KEYS = frozenset({"format_code"})
SUPPORTED_ENGINE_KWARGS = frozenset({"keep_vba", "strict_styles"})


def _normalize_color_hex(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, dict):
        value = value.get("rgb")
    if value is None:
        return None
    text = str(value).strip()
    if text.startswith("#"):
        text = text[1:]
    if not text:
        return None
    text = text.upper()
    if len(text) == 6:
        # Match openpyxl.styles.Color(rgb="RRGGBB") -> "00RRGGBB"
        return f"00{text}"
    return text


def _is_missing(val: Any) -> bool:
    if val is None:
        return True
    try:
        res = pd.isna(val)
    except (TypeError, ValueError):
        return False
    return bool(res) if isinstance(res, bool) or getattr(res, "ndim", 0) == 0 else False


def _coerce_value(val: Any) -> Any:
    if _is_missing(val):
        return None
    if isinstance(val, pd.Timestamp):
        return val.to_pydatetime()
    if isinstance(val, pd.Timedelta):
        return val.to_pytimedelta()
    # Convert numpy scalar types cleanly to Python primitives.
    if hasattr(val, "item") and callable(val.item):
        try:
            val = val.item()
        except (TypeError, ValueError):
            pass
    # Match openpyxl's ExcelWriter behavior: pandas encodes missing values as
    # `na_rep=""` and openpyxl reads empty string cells back as `None`.
    if val == "":
        return None
    return val


def _apply_style(
    ws: oxlsx.Worksheet,
    coord: str,
    style: dict[str, Any],
    *,
    strict: bool,
) -> bool:
    """Translate a normalized pandas style dict onto ``ws[coord]``.

    Returns True if an explicit number format was applied.
    """
    if not style:
        return False

    unknown_top = sorted(k for k in style if k not in SUPPORTED_STYLE_KEYS and style[k])
    if unknown_top and strict:
        raise NotImplementedError(
            "oxlsx pandas Styler does not support CSS/style categories "
            f"{unknown_top!r}; supported categories are {sorted(SUPPORTED_STYLE_KEYS)!r}. "
            'Pass engine_kwargs={"strict_styles": False} to ignore unsupported styles.'
        )

    font_dict = style.get("font")
    if font_dict:
        unsupported_font = sorted(
            k
            for k, v in font_dict.items()
            if k not in SUPPORTED_FONT_KEYS and v not in (None, False, "")
        )
        if unsupported_font and strict:
            raise NotImplementedError(
                "oxlsx pandas Styler does not support font properties "
                f"{unsupported_font!r}; supported font properties are "
                f"{sorted(SUPPORTED_FONT_KEYS)!r}. "
                'Pass engine_kwargs={"strict_styles": False} to ignore unsupported styles.'
            )
        color = _normalize_color_hex(font_dict.get("color"))
        size_raw = font_dict.get("size")
        size = float(size_raw) if size_raw is not None else None
        name_raw = font_dict.get("name")
        name = str(name_raw) if name_raw else None
        font = oxlsx.Font(
            name=name,
            size=size,
            bold=bool(font_dict.get("bold", False)),
            italic=bool(font_dict.get("italic", False)),
            strike=bool(font_dict.get("strike", False)),
            color=color,
        )
        ws.set_cell_font(coord, font)

    fill_dict = style.get("fill")
    if fill_dict:
        unsupported_fill = sorted(
            k
            for k, v in fill_dict.items()
            if k not in SUPPORTED_FILL_KEYS and v not in (None, False, "")
        )
        if unsupported_fill and strict:
            raise NotImplementedError(
                "oxlsx pandas Styler does not support fill properties "
                f"{unsupported_fill!r}; supported fill properties are "
                f"{sorted(SUPPORTED_FILL_KEYS)!r}. "
                'Pass engine_kwargs={"strict_styles": False} to ignore unsupported styles.'
            )
        fill_type = fill_dict.get("fill_type") or fill_dict.get("patternType") or "solid"
        fg_color = _normalize_color_hex(fill_dict.get("start_color") or fill_dict.get("fgColor"))
        bg_color = _normalize_color_hex(fill_dict.get("end_color") or fill_dict.get("bgColor"))
        if fg_color is not None or bg_color is not None or fill_type != "none":
            ws.set_cell_fill(
                coord,
                oxlsx.PatternFill(
                    fill_type=str(fill_type),
                    fgColor=fg_color,
                    bgColor=bg_color,
                ),
            )

    num_fmt_applied = False
    num_fmt_dict = style.get("number_format")
    if num_fmt_dict:
        if isinstance(num_fmt_dict, str):
            ws.set_cell_number_format(coord, num_fmt_dict)
            num_fmt_applied = True
        elif isinstance(num_fmt_dict, dict):
            unsupported_nf = sorted(
                k for k, v in num_fmt_dict.items() if k not in SUPPORTED_NUMBER_FORMAT_KEYS and v
            )
            if unsupported_nf and strict:
                raise NotImplementedError(
                    "oxlsx pandas Styler does not support number_format properties "
                    f"{unsupported_nf!r}."
                )
            code = num_fmt_dict.get("format_code")
            if code:
                ws.set_cell_number_format(coord, str(code))
                num_fmt_applied = True

    return num_fmt_applied


class OxlsxExcelWriter(ExcelWriter):
    """pandas ``ExcelWriter`` backend powered by ``oxlsx``."""

    _engine = "oxlsx"
    _supported_extensions = (".xlsx", ".xlsm")

    def __init__(
        self,
        path: Any,
        engine: str | None = None,
        date_format: str | None = None,
        datetime_format: str | None = None,
        mode: str = "w",
        storage_options: dict[str, Any] | None = None,
        if_sheet_exists: str | None = None,
        engine_kwargs: dict[str, Any] | None = None,
        **kwargs: Any,
    ) -> None:
        opts = dict(engine_kwargs or {})
        opts.update(kwargs)
        unknown_kwargs = sorted(k for k in opts if k not in SUPPORTED_ENGINE_KWARGS)
        if unknown_kwargs:
            raise TypeError(
                f"OxlsxExcelWriter got unexpected engine_kwargs: {unknown_kwargs!r}"
            )

        self._keep_vba = bool(opts.get("keep_vba", False))
        self._strict_styles = bool(opts.get("strict_styles", True))
        self._explicit_date_format = date_format
        self._explicit_datetime_format = datetime_format
        self._append_tmpdir: tempfile.TemporaryDirectory[str] | None = None

        super().__init__(
            path,
            engine=engine or self._engine,
            date_format=date_format,
            datetime_format=datetime_format,
            mode=mode,
            storage_options=storage_options,
            if_sheet_exists=if_sheet_exists,
            engine_kwargs=engine_kwargs,
        )

        if "r+" in self._mode:
            if isinstance(path, (str, os.PathLike)):
                self._book = oxlsx.load_workbook(os.fspath(path), keep_vba=self._keep_vba)
            else:
                self._append_tmpdir = tempfile.TemporaryDirectory(prefix="oxlsx-pandas-append-")
                src_tmp = os.path.join(self._append_tmpdir.name, "source.xlsx")
                handle = self._handles.handle
                handle.seek(0)
                with open(src_tmp, "wb") as f:
                    f.write(handle.read())
                self._book = oxlsx.load_workbook(src_tmp, keep_vba=self._keep_vba)
            self._fresh_placeholder_sheet = False
        else:
            self._book = oxlsx.Workbook()
            self._fresh_placeholder_sheet = True

    @property
    def book(self) -> oxlsx.Workbook:
        return self._book

    @property
    def sheets(self) -> dict[str, oxlsx.Worksheet]:
        if self._fresh_placeholder_sheet:
            return {}
        return {name: self._book[name] for name in self._book.sheetnames}

    def _get_or_create_sheet(self, sheet_name: str) -> oxlsx.Worksheet:
        if self._fresh_placeholder_sheet:
            ws = self._book.active
            assert ws is not None
            ws.title = sheet_name
            self._fresh_placeholder_sheet = False
            return ws

        existing_names = self._book.sheetnames
        if sheet_name in existing_names and self._if_sheet_exists != "new":
            if "r+" in self._mode:
                if self._if_sheet_exists == "replace":
                    target_idx = existing_names.index(sheet_name)
                    del self._book[sheet_name]
                    return self._book.create_sheet(sheet_name, target_idx)
                if self._if_sheet_exists == "error":
                    raise ValueError(
                        f"Sheet '{sheet_name}' already exists and "
                        "if_sheet_exists is set to 'error'."
                    )
                if self._if_sheet_exists == "overlay":
                    return self._book[sheet_name]
                raise ValueError(
                    f"'{self._if_sheet_exists}' is not valid for if_sheet_exists. "
                    "Valid options are 'error', 'new', 'replace' and 'overlay'."
                )
            return self._book[sheet_name]

        return self._book.create_sheet(sheet_name)

    def _write_cells(
        self,
        cells: Any,
        sheet_name: str | None = None,
        startrow: int = 0,
        startcol: int = 0,
        freeze_panes: tuple[int, int] | None = None,
        autofilter_range: str | None = None,
    ) -> None:
        sheet_name = self._get_sheet_name(sheet_name)
        ws = self._get_or_create_sheet(sheet_name)

        if freeze_panes is not None:
            freeze_row, freeze_col = freeze_panes
            ws.freeze_panes = f"{oxlsx.get_column_letter(freeze_col + 1)}{freeze_row + 1}"

        if autofilter_range is not None:
            ws.auto_filter.ref = autofilter_range

        for cell in cells:
            row_idx = startrow + cell.row + 1
            col_idx = startcol + cell.col + 1
            coord = f"{oxlsx.get_column_letter(col_idx)}{row_idx}"

            value = _coerce_value(cell.val)
            if value is not None:
                ws[coord] = value

            explicit_num_fmt = False
            if cell.style:
                is_styler = isinstance(cell, CssExcelCell)
                explicit_num_fmt = _apply_style(
                    ws,
                    coord,
                    cell.style,
                    strict=self._strict_styles and is_styler,
                )

            if not explicit_num_fmt:
                cell_fmt = getattr(cell, "fmt", None)
                if cell_fmt:
                    ws.set_cell_number_format(coord, str(cell_fmt))
                elif isinstance(value, datetime.datetime) and self._explicit_datetime_format:
                    ws.set_cell_number_format(coord, self._explicit_datetime_format)
                elif (
                    isinstance(value, datetime.date)
                    and not isinstance(value, datetime.datetime)
                    and self._explicit_date_format
                ):
                    ws.set_cell_number_format(coord, self._explicit_date_format)

            if cell.mergestart is not None and cell.mergeend is not None:
                end_row = startrow + cell.mergestart + 1
                end_col = startcol + cell.mergeend + 1
                if end_row != row_idx or end_col != col_idx:
                    end_coord = f"{oxlsx.get_column_letter(end_col)}{end_row}"
                    ws.merge_cells(f"{coord}:{end_coord}")

    def _save(self) -> None:
        with tempfile.TemporaryDirectory(prefix="oxlsx-pandas-save-") as tmpdir:
            tmp_out = os.path.join(tmpdir, "out.xlsx")
            self._book.save(tmp_out)
            with open(tmp_out, "rb") as f:
                payload = f.read()

        handle = self._handles.handle
        if "r+" in self._mode and hasattr(handle, "seek"):
            handle.seek(0)
        handle.write(payload)
        if "r+" in self._mode and not isinstance(handle, mmap.mmap) and hasattr(handle, "truncate"):
            handle.truncate()

        if self._append_tmpdir is not None:
            self._append_tmpdir.cleanup()
            self._append_tmpdir = None


def register_pandas_writer() -> None:
    """Register :class:`OxlsxExcelWriter` with pandas under ``engine="oxlsx"``."""
    register_writer(OxlsxExcelWriter)
