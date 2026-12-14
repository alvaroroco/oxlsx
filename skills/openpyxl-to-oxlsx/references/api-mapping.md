# openpyxl to oxlsx Python mapping

Target: oxlsx 0.3.0. Check versions with `importlib.metadata.version` and inspect the target wheel's stubs. This skill is self-contained; the separate general oxlsx skill is optional.

## Adapt supported calls

| Existing openpyxl use | oxlsx Python replacement / constraint |
|---|---|
| `from openpyxl import Workbook, load_workbook` | `from oxlsx import Workbook, load_workbook`, only after auditing calls and options |
| `Workbook()` / `load_workbook("in.xlsx", keep_vba=..., data_only=...)` | Same names; `keep_vba` preserves `.xlsm` macros and `data_only` reads cached formula values |
| `wb["Data"]`, `wb.active`, `wb.sheetnames`, `wb.worksheets`, `wb.create_sheet(...)`, `del wb["Data"]` | Same access and sheet-management shapes; handle a missing active sheet |
| `ws["B2"] = value` | Same assignment shape |
| `ws.cell(2, 2, value=42)` / `cell.value = 42` | `ws["B2"] = 42`; coordinate access is `ws.cell(row=2, column=2)` with no `value` argument |
| `ws.append(row)` | Supported; check iterable or dictionary column keys in the actual workload |
| `ws.iter_rows(..., values_only=True)` | Similar arguments, but returns a list, not a generator; `next(...)` and streaming assumptions need adaptation |
| `ws["A1"].fill = PatternFill(...)` | `ws.set_cell_fill("A1", oxlsx.PatternFill(...))`; import the oxlsx constructor |
| `ws["A1"].font = Font(...)` / `ws["A1"].number_format = "0.00"` | `ws.set_cell_font("A1", oxlsx.Font(...))` / `ws.set_cell_number_format("A1", "0.00")` |
| `pd.ExcelWriter(..., engine="openpyxl")` / `df.to_excel` / `Styler.to_excel` | Call `oxlsx.register_pandas_writer()` explicitly, then use `engine="oxlsx"`; unsupported `Styler` CSS raises `NotImplementedError` unless `engine_kwargs={"strict_styles": False}` |
| `ws.freeze_panes = "A2"`, `ws.auto_filter.ref = "A1:C10"` | Same basic property shapes; validate saved metadata |
| `ws.column_dimensions["B"].width = 20` | `ws.column_width(2, 20)`; one-based column index |
| `ws.row_dimensions[1].height = 24` | `ws.row_height(1, 24)` |
| `ws.merge_cells("A1:C1")` | Same range-string call; do not assume the numeric overload exists |
| `cell.comment = Comment(text, author)` | `ws.set_cell_comment("A1", text, author)` for plain-text comments |
| `cell.hyperlink = url` | `ws.set_cell_hyperlink("A1", url)` |
| `from openpyxl.utils import get_column_letter, column_index_from_string` | Import these functions directly from `oxlsx` |
| `from openpyxl.utils.dataframe import dataframe_to_rows` | `oxlsx.dataframe_to_rows(df, index=False, header=True)`; materialized values only, no MultiIndex |
| `wb.save(path)` | Supported with a path string; normalize `Path` objects explicitly with `str(path)` |

## Stop rather than erase requirements

- `load_workbook(read_only=True, keep_links=..., rich_text=...)`: these keyword options are not exposed in oxlsx Python (`keep_vba` and `data_only` are supported). File-like input is not part of `load_workbook`'s path-string signature (though `pd.ExcelWriter(..., engine="oxlsx")` accepts binary buffers).
- `Workbook(write_only=True)`: not exposed in this Python API.
- Unmodeled style categories (`border`, `alignment`, `protection`, named styles, and `cell.font = ...` direct mutation): do not assume openpyxl direct setters or border/alignment round-tripping exist.
- `ws.move_range(..., translate=True)` and array/data-table formulas in formula mode (`data_only=False`): unsupported and raise `NotImplementedError` rather than silently corrupting formulas.
- Charts, images, pivots, or specialized OOXML: treat preservation as unverified unless demonstrated with representative inputs. Do not rebuild an existing workbook from values to bypass a missing feature.

## Semantic differences to test

- Python leading-`=` strings represent formulas. Neither storing a formula nor comparing its text proves calculation. Preserve the existing handling of untrusted text.
- Python iteration is materialized; retain bounded ranges and measure memory for large files. Do not advertise streaming or a speedup without measurements of this workload.
- Date, datetime, time, and duration values are typed; temporal serialization may round to milliseconds. Timezone-aware datetime/time inputs are rejected. Test the application's precision policy rather than coercing silently.
- Save failures remain failures. oxlsx 0.3.0 rejects symbolic-link destinations; do not remove that guard or redirect outputs without agreement.

## Sources for refreshing the mapping

- [oxlsx 0.3.0 Python signatures](https://github.com/alvaroroco/oxlsx/blob/v0.3.0/python/oxlsx/__init__.pyi)
- [openpyxl workbook loading](https://openpyxl.readthedocs.io/en/stable/api/openpyxl.reader.excel.html)
- [openpyxl worksheet API](https://openpyxl.readthedocs.io/en/stable/api/openpyxl.worksheet.worksheet.html)
- [openpyxl styles](https://openpyxl.readthedocs.io/en/stable/styles.html)
