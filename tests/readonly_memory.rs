//! Repeatable peak-memory scaling check for `Workbook::open_readonly` (#69).
//!
//! This file compiles as a standalone integration-test binary with a single
//! `#[test]` so the global counting allocator observes deterministic heap
//! allocations with no concurrent test threads.
//!
//! Run with `--nocapture` to print the scaling table:
//! `cargo test --test readonly_memory -- --nocapture`

mod common;

use common::{
    GeneratedLargeSheet, LargeSheetSpec, MIB, SENTINEL_INLINE_TEXT, SENTINEL_ROW_ID,
    SENTINEL_SHARED_TEXT, generate_large_sheet,
};
use oxlsx::{Value, Workbook};
use std::alloc::{GlobalAlloc, Layout, System};
use std::sync::atomic::{AtomicUsize, Ordering};

struct TrackingAllocator;

static LIVE_BYTES: AtomicUsize = AtomicUsize::new(0);
static PEAK_BYTES: AtomicUsize = AtomicUsize::new(0);

#[global_allocator]
static ALLOCATOR: TrackingAllocator = TrackingAllocator;

fn record_alloc(bytes: usize) {
    let live = LIVE_BYTES.fetch_add(bytes, Ordering::Relaxed) + bytes;
    PEAK_BYTES.fetch_max(live, Ordering::Relaxed);
}

fn record_dealloc(bytes: usize) {
    LIVE_BYTES.fetch_sub(bytes, Ordering::Relaxed);
}

// SAFETY: Every method delegates directly to `std::alloc::System` with the same
// pointer/layout contract and only updates lock-free atomic counters.
unsafe impl GlobalAlloc for TrackingAllocator {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        // SAFETY: Delegates directly to the system allocator.
        let ptr = unsafe { System.alloc(layout) };
        if !ptr.is_null() {
            record_alloc(layout.size());
        }
        ptr
    }

    unsafe fn alloc_zeroed(&self, layout: Layout) -> *mut u8 {
        // SAFETY: Delegates directly to the system allocator.
        let ptr = unsafe { System.alloc_zeroed(layout) };
        if !ptr.is_null() {
            record_alloc(layout.size());
        }
        ptr
    }

    unsafe fn dealloc(&self, ptr: *mut u8, layout: Layout) {
        // SAFETY: Caller upholds GlobalAlloc::dealloc preconditions; delegated to System.
        unsafe { System.dealloc(ptr, layout) };
        record_dealloc(layout.size());
    }

    unsafe fn realloc(&self, ptr: *mut u8, layout: Layout, new_size: usize) -> *mut u8 {
        let old_size = layout.size();
        // SAFETY: Caller upholds GlobalAlloc::realloc preconditions; delegated to System.
        let new_ptr = unsafe { System.realloc(ptr, layout, new_size) };
        if !new_ptr.is_null() {
            if new_size >= old_size {
                record_alloc(new_size - old_size);
            } else {
                record_dealloc(old_size - new_size);
            }
        }
        new_ptr
    }
}

struct HeapDelta {
    retained_bytes: usize,
    peak_bytes: usize,
}

fn measure_heap<T>(f: impl FnOnce() -> T) -> (T, HeapDelta) {
    let before = LIVE_BYTES.load(Ordering::SeqCst);
    PEAK_BYTES.store(before, Ordering::SeqCst);
    let output = f();
    let after = LIVE_BYTES.load(Ordering::SeqCst);
    let peak = PEAK_BYTES.load(Ordering::SeqCst);
    (
        output,
        HeapDelta {
            retained_bytes: after.saturating_sub(before),
            peak_bytes: peak.saturating_sub(before),
        },
    )
}

struct MemoryReport {
    uncompressed_sheet_bytes: u64,
    compressed_file_bytes: u64,
    rows: usize,
    shared_strings: usize,
    open_retained_bytes: usize,
    open_peak_bytes: usize,
    stream_peak_bytes: usize,
}

fn measure_readonly_workload(sheet: &GeneratedLargeSheet) -> MemoryReport {
    // Phase 1: open_readonly loads styles, workbook/sheet metadata, and the
    // shared-string table (`xl/sharedStrings.xml`) upfront.
    let (wb, open_delta) = measure_heap(|| {
        Workbook::open_readonly(&sheet.path).expect("open_readonly generated workbook")
    });

    // Phase 2: stream all rows without collecting them. Memory here reflects
    // per-row decoding + XML/deflate stream buffering, independent of total sheet size.
    let ((row_count, sentinel), stream_delta) = measure_heap(|| {
        let ws = wb.active().expect("active worksheet");
        let mut count = 0usize;
        let mut last_sentinel: Option<(Value, Value, Value)> = None;
        for row in ws.try_rows() {
            let row = row.expect("stream row");
            count += 1;
            if count == sheet.expected_rows {
                last_sentinel = Some((
                    row[0].value().clone(),
                    row[1].value().clone(),
                    row[2].value().clone(),
                ));
            }
        }
        (count, last_sentinel)
    });

    assert_eq!(row_count, sheet.expected_rows);
    assert_eq!(
        sentinel,
        Some((
            Value::Number(SENTINEL_ROW_ID),
            Value::String(SENTINEL_SHARED_TEXT.to_string()),
            Value::String(SENTINEL_INLINE_TEXT.to_string()),
        ))
    );
    drop(wb);

    MemoryReport {
        uncompressed_sheet_bytes: sheet.uncompressed_sheet_bytes,
        compressed_file_bytes: sheet.compressed_file_bytes,
        rows: row_count,
        shared_strings: sheet.shared_string_count,
        open_retained_bytes: open_delta.retained_bytes,
        open_peak_bytes: open_delta.peak_bytes,
        stream_peak_bytes: stream_delta.peak_bytes,
    }
}

#[test]
fn readonly_peak_memory_scales_independently_of_sheet_size() {
    let small_sheet = generate_large_sheet(LargeSheetSpec::BELOW_64_MIB, "mem_small.xlsx");
    let large_sheet = generate_large_sheet(LargeSheetSpec::ABOVE_64_MIB, "mem_large.xlsx");

    let small = measure_readonly_workload(&small_sheet);
    let large = measure_readonly_workload(&large_sheet);

    eprintln!(
        "\nRead-only streaming peak-memory report (bounded SST = {} strings):",
        small.shared_strings
    );
    for (label, report) in [("below_64_mib", &small), ("above_64_mib", &large)] {
        eprintln!(
            "  {label:<12} | sheet={:>5.1} MiB (zip={:>5.1} KiB) | rows={:>5} | open_retained={:>6.1} KiB (peak={:>6.1} KiB) | stream_peak={:>6.1} KiB",
            report.uncompressed_sheet_bytes as f64 / MIB as f64,
            report.compressed_file_bytes as f64 / 1024.0,
            report.rows,
            report.open_retained_bytes as f64 / 1024.0,
            report.open_peak_bytes as f64 / 1024.0,
            report.stream_peak_bytes as f64 / 1024.0,
        );
    }

    assert!(small.uncompressed_sheet_bytes < 64 * MIB);
    assert!(large.uncompressed_sheet_bytes > 64 * MIB);

    // Sheet buffering must stay O(1) with respect to uncompressed sheet size:
    // even for a > 64 MiB worksheet XML, streaming peak heap stays far below the
    // uncompressed XML size (and well below 8 MiB).
    let max_stream_peak = (8 * MIB) as usize;
    assert!(
        large.stream_peak_bytes < max_stream_peak,
        "large-sheet streaming buffered too much memory: {} bytes (sheet was {} bytes)",
        large.stream_peak_bytes,
        large.uncompressed_sheet_bytes
    );

    // Comparing the two sizes (>8x uncompressed XML growth) must not cause
    // linear growth in either bounded-SST open memory or streaming sheet buffers.
    let stream_growth = large.stream_peak_bytes.abs_diff(small.stream_peak_bytes);
    assert!(
        stream_growth < (2 * MIB) as usize,
        "streaming peak heap grew unexpectedly with sheet size: small={} B, large={} B",
        small.stream_peak_bytes,
        large.stream_peak_bytes
    );
    let open_growth = large
        .open_retained_bytes
        .abs_diff(small.open_retained_bytes);
    assert!(
        open_growth < (256 * 1024),
        "bounded-SST open memory grew unexpectedly with sheet size: small={} B, large={} B",
        small.open_retained_bytes,
        large.open_retained_bytes
    );
}
