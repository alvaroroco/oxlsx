#!/usr/bin/env python3
"""
Benchmark comparison baseline: openpyxl (paired with Rust Criterion benches).

Measures equivalent operations on the exact same workbook (`samples/bench_10k.xlsx`)
and write shapes as `benches/read_benchmarks.rs` and `benches/write_benchmarks.rs`.

Usage:
    python3 benches/openpyxl_comparison.py

Requirements:
    pip install openpyxl
"""

import os
import platform
import statistics
import sys
import tempfile
import time
import tracemalloc
import zipfile

import openpyxl


SAMPLES_DIR = os.path.join(os.path.dirname(__file__), "..", "samples")
BENCH_10K = os.path.join(SAMPLES_DIR, "bench_10k.xlsx")
EXPECTED_10K_ROWS = 10_001
EXPECTED_10K_COLS = 5
EXPECTED_10K_CELLS = EXPECTED_10K_ROWS * EXPECTED_10K_COLS
WARMUP = 1
ITERATIONS = 7


def verify_bench_10k_fixture() -> tuple[int, int]:
    """Verify fixture dimensions and work performed before timing."""
    with zipfile.ZipFile(BENCH_10K) as zf:
        info = zf.getinfo("xl/worksheets/sheet1.xml")
        compressed_bytes = info.compress_size
        uncompressed_bytes = info.file_size

    wb = openpyxl.load_workbook(BENCH_10K, read_only=True, data_only=False)
    try:
        assert len(wb.sheetnames) == 1, f"expected 1 sheet, got {wb.sheetnames}"
        ws = wb.active
        rows = 0
        cells = 0
        for row in ws.iter_rows(values_only=True):
            assert len(row) == EXPECTED_10K_COLS, f"expected {EXPECTED_10K_COLS} cols, got {len(row)}"
            rows += 1
            cells += len(row)
        assert rows == EXPECTED_10K_ROWS, f"expected {EXPECTED_10K_ROWS} rows, got {rows}"
        assert cells == EXPECTED_10K_CELLS, f"expected {EXPECTED_10K_CELLS} cells, got {cells}"
    finally:
        wb.close()

    return compressed_bytes, uncompressed_bytes


def measure(label: str, fn, iterations: int = ITERATIONS):
    for _ in range(WARMUP):
        fn()
    times = []
    for _ in range(iterations):
        t0 = time.perf_counter()
        fn()
        times.append(time.perf_counter() - t0)
    med = statistics.median(times) * 1000
    mn = min(times) * 1000
    print(f"  {label:<50} median={med:>8.2f}ms  min={mn:>8.2f}ms")
    return med


def measure_peak_kib(fn) -> float:
    tracemalloc.start()
    try:
        fn()
        _, peak = tracemalloc.get_traced_memory()
    finally:
        tracemalloc.stop()
    return peak / 1024.0


def main() -> None:
    compressed_bytes, uncompressed_bytes = verify_bench_10k_fixture()

    print("=" * 78)
    print("openpyxl benchmark (Python baseline — paired with cargo bench)")
    print(f"Python:   {platform.python_version()} ({sys.implementation.name})")
    print(f"openpyxl: {openpyxl.__version__}")
    print(
        f"Fixture:  samples/bench_10k.xlsx "
        f"({EXPECTED_10K_ROWS} rows x {EXPECTED_10K_COLS} cols = {EXPECTED_10K_CELLS} cells, "
        f"sheet1.xml {uncompressed_bytes / (1024 * 1024):.2f} MiB uncompressed / "
        f"{compressed_bytes / 1024:.1f} KiB compressed)"
    )
    print(f"Timing:   {WARMUP} warmup + {ITERATIONS} timed runs (median / min)")
    print("=" * 78)

    # ── READ benchmarks (paired 1:1 with benches/read_benchmarks.rs) ─────────
    print("\n[READ — samples/bench_10k.xlsx]")

    def read_10k_readonly_metadata():
        wb = openpyxl.load_workbook(BENCH_10K, read_only=True, data_only=False)
        _ = wb.sheetnames
        _ = wb.active.title
        wb.close()

    def read_10k_eager_open():
        wb = openpyxl.load_workbook(BENCH_10K, data_only=False)
        _ = wb.sheetnames
        _ = len(wb.worksheets)

    def read_10k_readonly_iterate_all_cells():
        wb = openpyxl.load_workbook(BENCH_10K, read_only=True, data_only=False)
        ws = wb.active
        count = 0
        for row in ws.iter_rows(values_only=True):
            for cell in row:
                _ = cell
                count += 1
        wb.close()
        assert count == EXPECTED_10K_CELLS
        return count

    def read_10k_eager_iterate_all_cells():
        wb = openpyxl.load_workbook(BENCH_10K, data_only=False)
        ws = wb.active
        count = 0
        for row in ws.iter_rows(values_only=True):
            for cell in row:
                _ = cell
                count += 1
        assert count == EXPECTED_10K_CELLS
        return count

    measure("readonly_10k_metadata (read_only=True)", read_10k_readonly_metadata)
    measure("eager_10k_open (load_workbook)", read_10k_eager_open)
    measure("readonly_10k_iterate_all_cells (50,005 cells)", read_10k_readonly_iterate_all_cells)
    measure("eager_10k_iterate_all_cells (50,005 cells)", read_10k_eager_iterate_all_cells)

    print("\n[READ PEAK PYTHON HEAP — samples/bench_10k.xlsx (tracemalloc)]")
    ro_peak = measure_peak_kib(read_10k_readonly_iterate_all_cells)
    eager_peak = measure_peak_kib(read_10k_eager_iterate_all_cells)
    print(f"  {'readonly_10k_iterate_all_cells':<50} peak={ro_peak:>8.1f} KiB")
    print(f"  {'eager_10k_iterate_all_cells':<50} peak={eager_peak:>8.1f} KiB")

    # ── WRITE benchmarks (paired 1:1 with benches/write_benchmarks.rs) ───────
    print("\n[WRITE]")
    with tempfile.TemporaryDirectory() as tmpdir:
        p_single = os.path.join(tmpdir, "single.xlsx")
        p_1k = os.path.join(tmpdir, "1k.xlsx")
        p_10k = os.path.join(tmpdir, "10k.xlsx")
        p_multi = os.path.join(tmpdir, "multi.xlsx")

        def write_single_cell():
            wb = openpyxl.Workbook()
            ws = wb.active
            ws["A1"] = "Hello"
            wb.save(p_single)

        def write_1k_rows():
            wb = openpyxl.Workbook()
            ws = wb.active
            for row in range(1, 1001):
                for col in range(1, 6):
                    ws.cell(row=row, column=col, value=float(row))
            wb.save(p_1k)

        def write_10k_rows():
            wb = openpyxl.Workbook()
            ws = wb.active
            for row in range(1, 10001):
                for col in range(1, 6):
                    ws.cell(row=row, column=col, value=float(row))
            wb.save(p_10k)

        def write_multi_sheet_3x1k():
            wb = openpyxl.Workbook()
            for i in range(3):
                ws = wb.active if i == 0 else wb.create_sheet(f"Sheet{i+1}")
                for row in range(1, 1001):
                    ws.cell(row=row, column=1, value=f"row {row}")
                    ws.cell(row=row, column=2, value=float(row))
            wb.save(p_multi)

        measure("write_single_cell (1 cell)", write_single_cell)
        measure("write_1k_rows (1k rows x 5 cols = 5k cells)", write_1k_rows)
        measure("write_10k_rows (10k rows x 5 cols = 50k cells)", write_10k_rows)
        measure("write_multi_sheet_3x1k (3 sheets x 1k x 2 cols)", write_multi_sheet_3x1k)

    print()
    print("=" * 78)
    print("Run paired Rust benchmarks with:")
    print("  cargo bench --bench read_benchmarks")
    print("  cargo bench --bench write_benchmarks")
    print("Run repeatable Rust large-sheet (>64 MiB) peak-memory measurement with:")
    print("  cargo test --test readonly_memory -- --nocapture")
    print("=" * 78)


if __name__ == "__main__":
    main()
