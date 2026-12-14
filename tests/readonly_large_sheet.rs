//! Large-sheet read-only completeness and corruption regression tests (#69).
//!
//! Guards the streaming fixes from #61 and #62 using deterministic, compressible
//! generated workbooks both below and above 64 MiB uncompressed, without
//! collecting all rows in memory.

mod common;

use common::{
    GeneratedLargeSheet, LargeSheetSpec, MIB, SENTINEL_INLINE_TEXT, SENTINEL_ROW_ID,
    SENTINEL_SHARED_TEXT, bucket_label, generate_large_sheet, write_damaged_copy,
};
use oxlsx::{Value, Workbook};

fn verify_stream_completeness(sheet: &GeneratedLargeSheet) {
    let wb = Workbook::open_readonly(&sheet.path).expect("open_readonly generated workbook");
    let ws = wb.active().expect("active worksheet");

    let mut row_count = 0usize;
    let mut last_row_values: Option<[Value; 4]> = None;

    for row_result in ws.try_rows() {
        let row = row_result.expect("streaming row must succeed");
        assert_eq!(row.len(), 4, "consistent 4-column shape on every row");
        row_count += 1;

        if row_count < sheet.expected_rows {
            // Spot-check data rows deterministically without retaining prior rows.
            if row_count == 1 || row_count.is_multiple_of(512) {
                assert_eq!(row[0].value(), &Value::Number(row_count as f64));
                let expected_label = bucket_label((row_count - 1) % sheet.buckets);
                assert_eq!(row[1].text(), Some(expected_label.as_str()));
                assert!(
                    row[2]
                        .text()
                        .is_some_and(|text| text.starts_with("payload-")),
                    "row {row_count} missing inline payload prefix"
                );
                assert_eq!(row[3].value(), &Value::Bool(row_count % 2 == 1));
            }
        } else {
            last_row_values = Some([
                row[0].value().clone(),
                row[1].value().clone(),
                row[2].value().clone(),
                row[3].value().clone(),
            ]);
        }
    }

    assert_eq!(
        row_count, sheet.expected_rows,
        "stream must yield every row without truncation"
    );
    assert_eq!(
        last_row_values,
        Some([
            Value::Number(SENTINEL_ROW_ID),
            Value::String(SENTINEL_SHARED_TEXT.to_string()),
            Value::String(SENTINEL_INLINE_TEXT.to_string()),
            Value::Bool(true),
        ]),
        "final sentinel row must match verbatim"
    );
}

#[test]
fn readonly_large_sheet_completeness_below_and_above_64_mib() {
    let small = generate_large_sheet(LargeSheetSpec::BELOW_64_MIB, "below_64_mib.xlsx");
    let large = generate_large_sheet(LargeSheetSpec::ABOVE_64_MIB, "above_64_mib.xlsx");

    assert!(
        small.uncompressed_sheet_bytes < 64 * MIB,
        "small sheet must be below 64 MiB uncompressed, got {} bytes",
        small.uncompressed_sheet_bytes
    );
    assert!(
        large.uncompressed_sheet_bytes > 64 * MIB,
        "large sheet must exceed 64 MiB uncompressed, got {} bytes",
        large.uncompressed_sheet_bytes
    );
    assert_eq!(
        small.shared_string_count, large.shared_string_count,
        "bounded shared-string cardinality must match across input sizes"
    );

    verify_stream_completeness(&small);
    verify_stream_completeness(&large);
}

#[test]
fn readonly_large_sheet_damaged_copy_fails_explicitly() {
    for (spec, name) in [
        (LargeSheetSpec::BELOW_64_MIB, "small"),
        (LargeSheetSpec::ABOVE_64_MIB, "large"),
    ] {
        let generated = generate_large_sheet(spec, &format!("{name}.xlsx"));
        let damaged_dir = tempfile::tempdir().expect("temp dir for damaged copy");
        let damaged_path = damaged_dir.path().join(format!("{name}_damaged.xlsx"));
        write_damaged_copy(&generated.path, &damaged_path);

        let wb = Workbook::open_readonly(&damaged_path).expect("open damaged zip header");
        let ws = wb.active().expect("active worksheet");

        let mut rows = ws.try_rows();
        let mut saw_error = None;
        let mut ok_rows = 0usize;

        for item in rows.by_ref() {
            match item {
                Ok(row) => {
                    assert_eq!(row.len(), 4);
                    ok_rows += 1;
                }
                Err(err) => {
                    saw_error = Some(err);
                    break;
                }
            }
        }

        let err = saw_error.unwrap_or_else(|| {
            panic!("damaged {name} sheet unexpectedly completed after {ok_rows} rows")
        });
        assert!(
            err.to_string().contains("Hoja1"),
            "error must identify the failing worksheet: {err}"
        );
        assert!(
            rows.next().is_none(),
            "iterator must terminate cleanly after reporting an error"
        );
    }
}
