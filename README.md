# oxlsx

A high-performance Rust library for reading and writing `.xlsx` files with full formatting support — designed as an **openpyxl equivalent in Rust**, with Python bindings (PyO3).

> **~7.3–14.1x faster than openpyxl** on 10k-row streaming reads and metadata (`open_readonly()`), and **~3.3–3.5x faster** on multi-thousand-row writes with atomic `fsync` saves.

## Status

**v0.3.0** — phases 1–15 complete: eager and streaming `.xlsx`/`.xlsm` reads, atomic RMW saves, formula `data_only` and shared-formula expansion, macro preservation (`keep_vba`), and explicit pandas `ExcelWriter` + `Styler` support. See [PyPI](https://pypi.org/project/oxlsx/) and [crates.io](https://crates.io/crates/oxlsx) for published packages.

| Phase | Scope | Status |
|-------|-------|--------|
| 1 | ZIP parsing, styles, `cell.font()` / `cell.fill()` | ✅ Done |
| 2 | Shared strings, `Value::String/Bool`, `cell.text()` | ✅ Done |
| 3 | Multi-sheet, `Value::Date`, openpyxl API parity | ✅ Done |
| 4 | Write support — `Workbook::new()` + `wb.save()` | ✅ Done |
| 5 | Lazy / streaming reader (`open_readonly()`) | ✅ Done |
| 6 | PyO3 Python bindings | ✅ Done |
| 7 | Read-modify-write (open + edit + save) | ✅ Done |
| 8 | Extended write features | ✅ Done |
| 9 | Worksheet iteration API | ✅ Done |
| 10 | Bulk write (`append`, insert/delete rows/cols, `move_range`) | ✅ Done |
| 11 | Rich formatting | ✅ Done |
| 12 | Hyperlinks + plain-text comments | ✅ Done |
| 13 | Freeze panes, print settings, named ranges, tables (lossless RMW) | ✅ Done |
| 14 | Distribution — abi3 wheels, PyPI + crates.io, release CI | ✅ Done |
| 15 | Pandas `ExcelWriter` & `Styler` adapter (`oxlsx.register_pandas_writer()`) | ✅ Done |

**openpyxl-migration additions (v0.1.1):** conditional formatting (`FormulaRule` / `CellIsRule`), sheet `auto_filter`, `PatternFill`, `get_column_letter` / `column_index_from_string`, and `dataframe_to_rows`.

### New in v0.3.0

- **Streaming read-only hardening:** stream worksheets beyond 64 MiB directly from ZIP with bounded peak memory, explicit error propagation (`try_rows()` and `RowIter::error()`), and preserved formulas in streaming mode.
- **Round-trip fidelity:** preserve sheet visibility (`visible`/`hidden`/`veryHidden`), active tab, styled blank cells, and significant whitespace in shared and inline strings (`xml:space="preserve"`).
- **Macro-enabled `.xlsm` support:** `OpenOptions::keep_vba` / `load_workbook(..., keep_vba=True)` preserves `xl/vbaProject.bin`, `<workbookPr codeName="..."/>`, `vbaProject` relationships, and macro-enabled content types; `keep_vba=False` strips VBA cleanly.
- **Advanced formula behavior:** `OpenOptions::data_only` / `load_workbook(..., data_only=True)` (eager and `open_readonly_with_options`), `t="str"` and `t="e"` decoding, shared formula expansion (`t="shared"`), explicit `OxlsxError::UnsupportedFormula` (`NotImplementedError` in Python) for `array`/`dataTable` formulas in formula mode, and stale `xl/calcChain.xml` stripping with `<calcPr fullCalcOnLoad="1"/>`.
- **Pandas `ExcelWriter` & `Styler` adapter:** opt-in `oxlsx.register_pandas_writer()` enables `df.to_excel(..., engine="oxlsx")` and `df.style....to_excel(..., engine="oxlsx")` (with `pandas` kept optional), plus `Workbook.create_sheet`, sheet deletion/renaming, `Font(...)`, `set_cell_font`, and `set_cell_number_format` / `cell.number_format`.

**Rust migration from v0.2.0:** this release adds a new `OxlsxError::UnsupportedFormula { cell, kind }` variant — handle it in exhaustive `match` expressions over `OxlsxError`.

## Install

### Rust
```toml
# Cargo.toml
[dependencies]
oxlsx = "0.3.0"
```
> Or pin to a tag from git: `oxlsx = { git = "https://github.com/alvaroroco/oxlsx", tag = "v0.3.0" }`

### Python (build from source via maturin)

Prebuilt **abi3 wheels** (a single `cp38-abi3` wheel per platform, runs on CPython 3.8+) are published to PyPI on each release:

```bash
pip install oxlsx
```

To build from source, use [maturin](https://www.maturin.rs/). The wheel build (abi3 `extension-module`) is configured in `pyproject.toml`, so no extra flags are needed:

```bash
pip install maturin
maturin develop --release   # install into the active venv
# or: maturin build --release  -> target/wheels/oxlsx-0.3.0-cp38-abi3-*.whl
```

> Contributors running the in-crate PyO3 tests use the interpreter-linked path instead: `cargo test --locked --features python`.

## Testing

Pull requests run three separate CI checks in [`.github/workflows/ci.yml`](.github/workflows/ci.yml):

1. **Default Rust checks** (no Python feature):

```bash
cargo fmt --check
cargo clippy --all-targets -- -D warnings
cargo test
```

2. **Interpreter-linked PyO3 Rust tests** (`python` feature, kept separate from `extension-module` so `libpython` stays linked; uses Python 3.12 with PyO3 0.22):

```bash
PY_LIBDIR="$(python3.12 -c 'import sysconfig; print(sysconfig.get_config_var("LIBDIR"))')"
LD_LIBRARY_PATH="${PY_LIBDIR}${LD_LIBRARY_PATH:+:$LD_LIBRARY_PATH}" \
  PYO3_PYTHON="$(which python3.12)" \
  cargo clippy --locked --features python --all-targets -- -D warnings
LD_LIBRARY_PATH="${PY_LIBDIR}${LD_LIBRARY_PATH:+:$LD_LIBRARY_PATH}" \
  PYO3_PYTHON="$(which python3.12)" \
  cargo test --locked --features python
```

3. **Candidate wheel build and Python integration tests** (`extension-module` feature via `pyproject.toml`, installed into a clean virtual environment):

```bash
python3.12 -m venv .venv-build
.venv-build/bin/python -m pip install "maturin>=1.4,<2.0"
.venv-build/bin/maturin build --locked -i "$(which python3.12)" --out dist

python3.12 -m venv .venv-test
.venv-test/bin/python -m pip install --no-deps dist/oxlsx-*.whl
.venv-test/bin/python -m pip install pytest openpyxl pandas jinja2
.venv-test/bin/python -c 'import pathlib, sys, oxlsx; assert pathlib.Path(sys.prefix).resolve() in pathlib.Path(oxlsx.__file__).resolve().parents'
.venv-test/bin/python -m pytest -v -rs tests/test_python.py tests/test_openpyxl_parity.py tests/test_pandas_styler.py
```

`tests/test_openpyxl_parity.py` edits one unrelated cell in openpyxl-authored
workbooks (without modifying original fixtures), reopens the temporary output
with `openpyxl`, and reports any mismatch by sheet, coordinate, and property.
Intentional differences normalized by that suite:

- **String storage:** `openpyxl` writes inline strings by default, while `oxlsx`
  writes `xl/sharedStrings.xml` with `xml:space="preserve"` when needed; both
  decode to identical text.
- **Formula caches:** `oxlsx` preserves formula text (`data_only=False`) and
  does not evaluate or re-emit cached `<v>` results (`data_only=True`).
- **Default color sentinels:** unset colors (`rgb="00000000"` or `indexed=64` in
  `openpyxl`, omitted in `oxlsx`) normalize to `None`.
- **Unmodeled style sub-elements:** `borders`, `alignment`, and `protection` are
  not yet preserved on read-modify-write; parity checks modeled `font`, `fill`,
  and `number_format`.
- **Unstyled blanks:** unstyled blank cells are omitted on save, while styled
  blank cells keep their formatting with value `None`.

### Large-sheet read-only completeness and memory scaling

`cargo test` runs `tests/readonly_large_sheet.rs` and `tests/readonly_memory.rs`,
which generate deterministic, compressible workbooks below (`~8.1 MiB`) and above
(`~68.6 MiB`) 64 MiB uncompressed with identical 4-column shape and bounded
shared-string cardinality (65 entries), verifying full row counts, final sentinel
rows, and explicit errors on damaged copies without collecting all rows.

To print the repeatable peak-memory breakdown at both input sizes:

```bash
cargo test --test readonly_memory -- --nocapture
```

Expected memory scaling for `Workbook::open_readonly`:

- **Shared strings & workbook metadata (`open_readonly`):** `xl/sharedStrings.xml`,
  styles, and sheet metadata are loaded upfront, so retained heap scales with
  unique shared-string cardinality (`O(unique shared strings)`), not total row
  count. With a bounded 65-entry shared-string table, retained heap stays ~3 KiB
  at both 8.1 MiB and 68.6 MiB.
- **Worksheet streaming (`try_rows`):** rows are decoded directly from the ZIP
  deflate stream with reusable buffers, so streaming peak heap stays `O(1)` in
  total sheet size (~149 KiB at both 8.1 MiB and 68.6 MiB uncompressed, bounded
  by a single row plus stream/inflate buffers rather than the full worksheet XML).

## AI agent skill

The [oxlsx skill](skills/oxlsx/SKILL.md) provides Python and Rust usage guidance,
tested examples, compatibility boundaries, and workbook-handling best practices.
It uses the portable `SKILL.md` format supported by the [skills CLI](https://skills.sh/docs/cli).

From this checkout:

```bash
npx skills add ./skills/oxlsx --skill oxlsx
```

Install from GitHub with:

```bash
npx skills add alvaroroco/oxlsx --skill oxlsx
```

Add `--agent codex` to target Codex, or `--global` for a user-wide installation.
Check discovery without installing with `npx skills add ./skills/oxlsx --list`.

For existing Python code, the standalone [openpyxl migration skill](skills/openpyxl-to-oxlsx/SKILL.md)
adds a compatibility audit, explicit API adaptations, and baseline/output parity checks:

```bash
npx skills add ./skills/openpyxl-to-oxlsx --skill openpyxl-to-oxlsx
```

From GitHub, use `npx skills add alvaroroco/oxlsx --skill openpyxl-to-oxlsx`.

## Usage

### Reading

```rust
use oxlsx::{Workbook, Value};

fn main() -> Result<(), oxlsx::OxlsxError> {
    let wb = Workbook::open("file.xlsx")?;

    // Access by index or name
    let ws = wb.sheet(0).unwrap();
    let ws = wb.sheet_by_name("Employees").unwrap();

    println!("Sheets: {:?}", wb.sheetnames());
    println!("Active: {}", wb.active().unwrap().title());

    if let Some(cell) = ws.cell("A1") {
        match cell.value() {
            Value::String(s)  => println!("text: {s}"),
            Value::Number(n)  => println!("number: {n}"),
            Value::Bool(b)    => println!("bool: {b}"),
            Value::Date(d)    => println!("date: {d}"),
            Value::DateTime(d) => println!("datetime: {d}"),
            Value::Time(t)    => println!("time: {t}"),
            Value::Duration(d) => println!("duration: {d}"),
            Value::Formula(f) => println!("formula: {f}"),
            Value::Empty      => println!("empty"),
        }

        if let Some(font) = cell.font() {
            println!("bold: {}", font.bold);
        }
        if let Some(fill) = cell.fill() {
            println!("fill: {}", fill.pattern_type);
        }
    }

    Ok(())
}
```

### Streaming reads (Rust)

Like `Workbook::open()`, both `rows()` and `try_rows()` return formula text as
`Value::Formula` without a leading `=`. To read cached formula results instead
of formula expressions, open with `OpenOptions::new().data_only(true)` via
`Workbook::open_with_options()` or `Workbook::open_readonly_with_options()` (or
`oxlsx.load_workbook(path, data_only=True)` in Python). Shared formulas
(`t="shared"`) expand to per-cell formulas in formula mode; unsupported array and
data-table formulas fail explicitly with `OxlsxError::UnsupportedFormula`
(`NotImplementedError` in Python) in formula mode while still exposing cached
values in `data_only` mode.

Use `try_rows()` when a partial import is not acceptable. Missing worksheet
parts and errors reading initial metadata fail at `open_readonly()`. A sheet
with no rows produces no items. A read or XML error during iteration produces
one `Err` identifying the sheet, then the iterator stops.

```rust
use oxlsx::{OxlsxError, Workbook};

fn read_report() -> Result<(), OxlsxError> {
    let wb = Workbook::open_readonly("report.xlsx")?;
    if let Some(sheet) = wb.active() {
        for row in sheet.try_rows() {
            let cells = row?;
            println!("{} cells", cells.len());
        }
    }
    Ok(())
}
```

Consume the stream to the end before committing an import: a ZIP checksum
error can surface after the last row. For compatibility, `rows()` still yields
`Vec<Cell>`, not `Result`. If you use it, keep the iterator and check
`rows.error()` after exhaustion to distinguish failure from normal EOF.

### Writing

Editing cells and saving an existing workbook preserves sheet order, the active
tab, and each sheet's visibility (`visible`, `hidden`, or `veryHidden`). New
workbooks start with the first sheet active and new sheets are visible.

Blank cells with a non-default style keep their formatting when saved. They
remain blank (`Value::Empty` in Rust, `None` in Python), not empty strings.

Significant leading, trailing, and whitespace-only text in shared and inline
strings is preserved across eager reads, streaming reads, and saves, emitting
`xml:space="preserve"` on shared-string entries when required.

Macro-enabled workbooks (`.xlsm`) can preserve their VBA project (`xl/vbaProject.bin`,
workbook `codeName`, relationship, and macro-enabled content type) by opening with
`Workbook::open_with_options(path, OpenOptions::new().keep_vba(true))` in Rust or
`oxlsx.load_workbook(path, keep_vba=True)` in Python. The default (`keep_vba=false`)
strips VBA parts and downgrades the workbook content type to standard `.xlsx`,
matching `openpyxl.load_workbook`.

Like `openpyxl`, `oxlsx` does not evaluate formulas or re-emit cached `<v>` results
on save: it strips stale `xl/calcChain.xml` parts and content-type overrides and
emits `<calcPr fullCalcOnLoad="1"/>` so Excel recalculates cleanly on open.

```rust
use oxlsx::{Color, Fill, Font, Workbook};

fn main() -> Result<(), oxlsx::OxlsxError> {
    let mut wb = Workbook::new();

    let ws = wb.active_mut().unwrap();
    ws.set_cell("A1", "Hello");
    ws.set_cell("B1", 42.0_f64);
    ws.set_cell("C1", true);
    ws.set_cell_font("A1", Font { bold: true, ..Default::default() });
    ws.set_cell_fill("A1", Fill {
        pattern_type: "solid".to_string(),
        fg_color: Some(Color::Argb("FFFF00".to_string())),
        bg_color: None,
    });

    wb.create_sheet("Data").set_cell("A1", "Sheet 2");

    wb.save("output.xlsx")?;
    Ok(())
}
```

### Pandas `ExcelWriter` & `Styler` (Python)

`pandas` is optional: `import oxlsx` never imports or monkeypatches `pandas`.
Opt in explicitly once before writing DataFrames or Stylers:

```python
import pandas as pd
import oxlsx

oxlsx.register_pandas_writer()

df = pd.DataFrame({"price": [12.5, 99.95], "label": ["low", "high"]})
df.to_excel("report.xlsx", engine="oxlsx", index=False)

styled = df.style.map(
    lambda v: "font-weight: bold; color: #FF0000; background-color: #FFFF00; number-format: 0.00"
    if isinstance(v, (int, float)) and v > 50
    else ""
)
styled.to_excel("styled.xlsx", engine="oxlsx", index=False)
```

Supported `Styler` CSS/style subset:
- **Font:** `font-family`, `font-size`, `font-weight`, `font-style`, `text-decoration: line-through`, `color`.
- **Fill:** `background-color` (solid pattern fill).
- **Number format:** `number-format`.

Unsupported CSS/style categories (`border`, `alignment`, `protection`, or unmodeled font sub-properties like `underline`) raise `NotImplementedError` by default so styles are never silently dropped. Pass `engine_kwargs={"strict_styles": False}` to ignore unsupported categories while applying supported properties.

## API (openpyxl parity)

| openpyxl (Python) | oxlsx (Rust) |
|-------------------|--------------|
| `load_workbook("f.xlsx")` | `Workbook::open("f.xlsx")` |
| `load_workbook("f.xlsm", keep_vba=True)` | `Workbook::open_with_options("f.xlsm", OpenOptions::new().keep_vba(true))` |
| `load_workbook("f.xlsx", data_only=True)` | `Workbook::open_with_options("f.xlsx", OpenOptions::new().data_only(true))` |
| `Workbook()` | `Workbook::new()` |
| `wb.worksheets` | `wb.worksheets()` |
| `wb.sheetnames` | `wb.sheetnames()` |
| `wb.active` | `wb.active()` / `wb.active_mut()` |
| `wb["Sheet1"]` | `wb.sheet_by_name("Sheet1")` |
| `ws.title` | `ws.title()` |
| `ws["A1"]` | `ws.cell("A1")` |
| `ws["A1"] = value` | `ws.set_cell("A1", value)` |
| `cell.value` → `str/int/float/date` | `cell.value()` → `&Value` |
| `cell.font.bold` | `cell.font()?.bold` |
| `cell.fill.fgColor` | `cell.fill()?.fg_color` |
| `cell.comment` | `cell.comment()` / `ws.set_cell_comment(...)` |
| `cell.hyperlink` | `cell.hyperlink()` / `ws.set_cell_hyperlink(...)` |
| `ws.freeze_panes` | `ws.freeze_panes()` / `ws.set_freeze_panes(...)` |
| `ws.print_area` | `ws.print_area()` / `ws.set_print_area(...)` |
| `ws.print_title_rows` / `print_title_cols` | `ws.print_title_rows()` / `ws.print_title_cols()` (+ setters) |
| `wb.defined_names` | `wb.defined_names()` (global) / `ws.defined_names()` (sheet-local) |
| `ws.add_table(Table(...))` | `ws.add_table(Table::new(...))` |
| `ws.tables` / `del ws.tables["T"]` | `ws.tables()` / `ws.remove_table("T")` |
| `ws.append([...])` / `ws.append({...})` | `ws.append([...])` (Python also accepts a dict: column letters or 1-based ints) |
| `ws.insert_rows/delete_rows/insert_cols/delete_cols(idx, amount)` | same names + signatures (1-based `idx`, `amount=1`) |
| `ws.move_range(range, rows, cols, translate)` | `ws.move_range(range, rows, cols, translate)` (`translate=True` → `NotImplementedError`) |
| `ws.auto_filter.ref = "A1:D10"` | `ws.auto_filter().ref` / Python `ws.auto_filter.ref = ...` |
| `cell.fill = PatternFill(...)` | `PatternFill(...)` + `ws.set_cell_fill(coord, fill)` |
| `ws.conditional_formatting.add(range, FormulaRule(...))` | same (Python); `FormulaRule`, `CellIsRule` |
| `get_column_letter(i)` / `column_index_from_string(s)` | `oxlsx.get_column_letter(i)` / `oxlsx.column_index_from_string(s)` |
| `dataframe_to_rows(df, index, header)` | `oxlsx.dataframe_to_rows(df, index, header)` |
| `wb.save("out.xlsx")` | `wb.save("out.xlsx")` |

## Benchmarks

Paired comparisons run on the same Linux x86_64 machine using **identical inputs**
and equivalent operations verified before timing. Absolute timings are
machine-dependent; focus on the paired ratios and scaling behavior.

### Environment & Methodology

- **Tools:** `rustc 1.93.1` / `cargo 1.93.1` (`criterion 0.5`), `Python 3.12.16` (CPython), `openpyxl 3.1.5`
- **Read fixture:** `samples/bench_10k.xlsx` — 1 sheet, `10,001` rows × `5` columns = `50,005` cells (`xl/worksheets/sheet1.xml`: `2.43 MiB` uncompressed, `296.6 KiB` compressed, inline strings + numbers). Both harnesses assert sheet count, row count, column count, and cell count before timing.
- **Timing:** Rust uses Criterion release-mode median estimates (`cargo bench -- --output-format bencher`); Python uses 1 warmup run + 7 timed `time.perf_counter()` runs (median reported).

### Read (`samples/bench_10k.xlsx` — 10,001 rows × 5 cols = 50,005 cells)

| Operation | openpyxl (Python) | oxlsx (Rust) | Speedup |
|-----------|:-----------------:|:------------:|:-------:|
| Read-only metadata only (`read_only=True` / `open_readonly()`) | 2.60 ms | 0.185 ms | **~14.1x** |
| Eager load (`load_workbook()` / `Workbook::open()`) | 495.89 ms | 67.02 ms | **~7.4x** |
| Read-only open + iterate all 50,005 cells (`iter_rows` / `try_rows`) | 364.76 ms | 50.24 ms | **~7.3x** |
| Eager open + iterate all 50,005 cells (`iter_rows` / `ws.rows()`) | 529.18 ms | 164.16 ms | **~3.2x** |

> For metadata inspection or full sequential scans, use `open_readonly()` (~14.1x faster for metadata and ~7.3x faster for full iteration on `samples/bench_10k.xlsx`). Eager `Workbook::open()` parses the whole sheet upfront for random `ws.cell("A1")` access (~7.4x faster than `openpyxl.load_workbook()`).

### Peak Memory on Large Reads

- **`samples/bench_10k.xlsx` (2.43 MiB XML, 50,005 cells) — Python `openpyxl` (`tracemalloc`):**
  - `read_only=True` full iteration: `1,201.3 KiB` peak
  - Eager `load_workbook()` full iteration: `20,122.5 KiB` peak
- **Generated large sheets (4 columns, bounded 65-string SST) — Rust `oxlsx::Workbook::open_readonly()` (counting global allocator):**
  - `8.1 MiB` uncompressed XML (`71.9 KiB` ZIP, 513 rows): `open_retained = 3.1 KiB`, `stream_peak = 149.0 KiB`
  - `68.6 MiB` uncompressed XML (`541.9 KiB` ZIP, 4,353 rows): `open_retained = 3.1 KiB`, `stream_peak = 149.0 KiB`

### Write

`oxlsx` saves atomically via a sibling temporary file plus `sync_all()` on the
file and parent directory; `openpyxl` writes directly without `fsync`.

| Operation | openpyxl (Python) | oxlsx (Rust) | Speedup |
|-----------|:-----------------:|:------------:|:-------:|
| Single cell (1 cell) | 3.36 ms | 6.09 ms | ~0.55x (atomic `fsync` dominates) |
| 1k rows × 5 cols (5k cells) | 43.29 ms | 12.72 ms | **~3.4x** |
| 10k rows × 5 cols (50k cells) | 447.48 ms | 137.58 ms | **~3.3x** |
| 3 sheets × 1k rows × 2 cols (6k cells) | 69.90 ms | 19.97 ms | **~3.5x** |

### Reproduce Benchmarks

```bash
cargo bench --bench read_benchmarks -- --output-format bencher
cargo bench --bench write_benchmarks -- --output-format bencher
python3 benches/openpyxl_comparison.py
cargo test --test readonly_memory -- --nocapture
```

## Data Model

| Type | Description |
|------|-------------|
| `Workbook` | Entry point — open or create, access sheets |
| `Worksheet` | Access / set cells by Excel reference (`"A1"`, `"B3"`) |
| `Cell` | Holds `Value` + `StyleId` + shared `Arc<StyleSheet>` |
| `Value` | `Empty \| String(String) \| Number(f64) \| Bool(bool) \| Date(NaiveDate) \| DateTime(NaiveDateTime) \| Time(NaiveTime) \| Duration(chrono::Duration) \| Formula(String)` |
| `StyleSheet` | Registry mapping `StyleId` → `Font` + `Fill` |
| `StyleId` | Newtype `(usize)` — prevents index confusion at compile time |
| `Font` | Bold, italic, strikethrough, size, family, color |
| `Fill` | Pattern type, foreground/background color |
| `Color` | `Argb(String) \| Indexed(u32) \| Theme(u32, Option<f64>)` (theme index and optional tint) |
| `DefinedName` | Named range — `name`, `value` (+ `comment`, `hidden`); global or sheet-local |
| `Table` | Worksheet table — `display_name`, `ref`, `columns`, optional `TableStyleInfo`; lossless RMW for unmodeled features |
| `Dxf` | Differential format (fill / font) referenced by conditional-formatting rules |
| `ConditionalFormatting` | Per-`sqref` rules — `FormulaRule` (expression) / `CellIsRule` (operator); unmodeled rules (color scales, etc.) preserved verbatim on RMW |

## Architecture

- **SAX only** — `quick-xml` event loop, no DOM, no full-file loading
- **ZIP direct** — reads from the container, no temp disk extraction
- **`Arc<StyleSheet>`** — shared across `Workbook → Worksheet → Cell`, no lifetime params
- **PyO3-ready** — all public structs are `'static` compatible
- **Newtype pattern** — `StyleId(usize)` prevents index confusion at compile time

## Dependencies

| Crate | Role |
|-------|------|
| `quick-xml` | SAX XML parser + writer |
| `zip` | OOXML container (deflate only, minimal wheel size) |
| `thiserror` | Typed error enum |
| `chrono` | Date resolution (`NaiveDate`) |

## Roadmap

### ✅ Done
- [x] ZIP container reading + SAX parsing
- [x] Styles: fonts, fills, colors, `StyleId` newtype
- [x] Shared strings → `Value::String`
- [x] `Value::Bool`, `Value::Date` (resolved at parse time)
- [x] Multi-sheet: `wb.sheetnames()`, `wb.sheet_by_name()`, `ws.title()`
- [x] Write support: `Workbook::new()`, `ws.set_cell()`, `wb.save()`
- [x] Style round-trip: bold font + solid fill survive write → open cycle
- [x] Criterion benchmarks + openpyxl comparison script
- [x] Streaming reader (`open_readonly()`), PyO3 bindings, read-modify-write
- [x] Extended write: formulas, merged cells, column widths, date numFmt
- [x] Iteration API (`iter_rows`/`iter_cols`/`rows`/`columns`/`values`, bounds)
- [x] Bulk write (`append`, insert/delete rows/cols, `move_range`) — Rust + Python; merges/dims shift, table-intersection guard, formulas verbatim
- [x] Rich formatting (`number_format`, `alignment`, `border`, `protection`)
- [x] Hyperlinks + plain-text comments
- [x] Freeze panes; print area / print titles
- [x] Named ranges — `wb.defined_names()` (global) + `ws.defined_names()` (sheet-local), conservative lossless passthrough
- [x] Tables — `ws.add_table()`, `ws.tables`, `TableStyleInfo`; **lossless RMW** (unmodeled table features preserved verbatim when untouched)
- [x] Conditional formatting — `FormulaRule` / `CellIsRule` + `Dxf`; RMW-preserving (unmodeled rules kept verbatim)
- [x] Sheet `auto_filter`; `PatternFill` + `ws.set_cell_fill`
- [x] Utils — `get_column_letter`, `column_index_from_string`, `dataframe_to_rows`
- [x] Distribution — abi3 wheels (CPython 3.8+), PyPI + crates.io, OIDC trusted publishing, release CI
- [x] Macro preservation (`keep_vba` for `.xlsm`) and advanced formulas (`data_only`, shared formulas, `t="str"`/`t="e"`, `calcChain.xml` stripping)
- [x] **Phase 15 — Pandas `ExcelWriter` & `Styler` adapter** (`oxlsx.register_pandas_writer()`, explicit `engine="oxlsx"`, `Styler` CSS translation with documented boundary)

## License

Licensed under either of:

- [MIT License](LICENSE-MIT)
- [Apache License, Version 2.0](LICENSE-APACHE)

at your option.
