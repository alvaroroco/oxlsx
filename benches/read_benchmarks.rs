use criterion::{Criterion, black_box, criterion_group, criterion_main};
use oxlsx::Workbook;

const BENCH_10K: &str = "samples/bench_10k.xlsx";
const EXPECTED_10K_ROWS: usize = 10_001;
const EXPECTED_10K_COLS: usize = 5;
const EXPECTED_10K_CELLS: usize = EXPECTED_10K_ROWS * EXPECTED_10K_COLS;

/// Verify the 10k-row benchmark fixture dimensions and work performed before timing.
fn verify_bench_10k_fixture() {
    let ro = Workbook::open_readonly(BENCH_10K).expect("open bench_10k.xlsx readonly");
    assert_eq!(ro.sheetnames().len(), 1, "bench_10k.xlsx must have 1 sheet");
    let ws = ro.active().expect("bench_10k.xlsx active sheet");

    let mut rows = 0usize;
    let mut cells = 0usize;
    for row in ws.try_rows() {
        let row = row.expect("valid bench_10k row");
        assert_eq!(row.len(), EXPECTED_10K_COLS);
        rows += 1;
        cells += row.len();
    }
    assert_eq!(rows, EXPECTED_10K_ROWS);
    assert_eq!(cells, EXPECTED_10K_CELLS);
}

/// Small fixture microbenchmark: open + read all cells from `samples/test.xlsx` (3 cells).
fn bench_open_test_xlsx(c: &mut Criterion) {
    c.bench_function("open_test_xlsx", |b| {
        b.iter(|| {
            let wb = Workbook::open(black_box("samples/test.xlsx")).unwrap();
            let ws = wb.sheet(0).unwrap();
            for cell in ["A1", "B1", "C1"] {
                if let Some(c) = ws.cell(cell) {
                    black_box(c.value());
                }
            }
        });
    });
}

/// Small fixture microbenchmark: open + read sample cells from `samples/multi_sheet.xlsx`.
fn bench_open_multi_sheet_xlsx(c: &mut Criterion) {
    c.bench_function("open_multi_sheet_xlsx", |b| {
        b.iter(|| {
            let wb = Workbook::open(black_box("samples/multi_sheet.xlsx")).unwrap();
            for sheet in wb.worksheets() {
                for cell in ["A1", "B1"] {
                    if let Some(c) = sheet.cell(cell) {
                        black_box(c.value());
                    }
                }
            }
        });
    });
}

/// Paired 10k benchmark: read-only metadata open on `samples/bench_10k.xlsx`
/// (sheet discovery + active sheet title, without iterating rows).
fn bench_readonly_10k_metadata(c: &mut Criterion) {
    verify_bench_10k_fixture();
    c.bench_function("readonly_10k_metadata", |b| {
        b.iter(|| {
            let wb = Workbook::open_readonly(black_box(BENCH_10K)).unwrap();
            black_box(wb.sheetnames());
            black_box(wb.active().map(|ws| ws.title().to_string()));
        });
    });
}

/// Paired 10k benchmark: eager open on `samples/bench_10k.xlsx`
/// (full worksheet parse into memory + sheet metadata, without iterating cells afterwards).
fn bench_eager_10k_open(c: &mut Criterion) {
    verify_bench_10k_fixture();
    c.bench_function("eager_10k_open", |b| {
        b.iter(|| {
            let wb = Workbook::open(black_box(BENCH_10K)).unwrap();
            black_box(wb.sheetnames());
            black_box(wb.worksheets().len());
        });
    });
}

/// Paired 10k benchmark: read-only open + stream and inspect all 50,005 cells
/// from `samples/bench_10k.xlsx`.
fn bench_readonly_10k_iterate_all_cells(c: &mut Criterion) {
    verify_bench_10k_fixture();
    c.bench_function("readonly_10k_iterate_all_cells", |b| {
        b.iter(|| {
            let wb = Workbook::open_readonly(black_box(BENCH_10K)).unwrap();
            let ws = wb.active().unwrap();
            let mut count = 0usize;
            for row in ws.try_rows() {
                let row = row.unwrap();
                for cell in row {
                    black_box(cell.value());
                    count += 1;
                }
            }
            debug_assert_eq!(count, EXPECTED_10K_CELLS);
            black_box(count);
        });
    });
}

/// Paired 10k benchmark: eager open + iterate all 50,005 cells from `samples/bench_10k.xlsx`.
fn bench_eager_10k_iterate_all_cells(c: &mut Criterion) {
    verify_bench_10k_fixture();
    c.bench_function("eager_10k_iterate_all_cells", |b| {
        b.iter(|| {
            let wb = Workbook::open(black_box(BENCH_10K)).unwrap();
            let ws = wb.active().unwrap();
            let mut count = 0usize;
            for row in ws.rows() {
                for cell in row {
                    black_box(cell.value());
                    count += 1;
                }
            }
            debug_assert_eq!(count, EXPECTED_10K_CELLS);
            black_box(count);
        });
    });
}

/// Microbenchmark: style resolution — font + fill lookup on a styled cell.
fn bench_style_resolution(c: &mut Criterion) {
    let wb = Workbook::open("samples/test.xlsx").unwrap();
    let ws = wb.sheet(0).unwrap();
    let cell = ws.cell("A1").unwrap();

    c.bench_function("style_resolution_font_fill", |b| {
        b.iter(|| {
            black_box(cell.font());
            black_box(cell.fill());
        });
    });
}

criterion_group!(
    read_benches,
    bench_open_test_xlsx,
    bench_open_multi_sheet_xlsx,
    bench_readonly_10k_metadata,
    bench_eager_10k_open,
    bench_readonly_10k_iterate_all_cells,
    bench_eager_10k_iterate_all_cells,
    bench_style_resolution,
);
criterion_main!(read_benches);
