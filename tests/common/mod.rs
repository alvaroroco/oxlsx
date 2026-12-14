//! Deterministic, compressible large-sheet generators for read-only streaming
//! regression tests (completeness, corruption handling, and peak-memory
//! scaling). Reuses `samples/test.xlsx` as the ZIP container so no large
//! binaries are checked into Git.

#![allow(dead_code)]

use std::fs;
use std::io::Write;
use std::path::{Path, PathBuf};
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

pub const MIB: u64 = 1024 * 1024;
pub const SENTINEL_ROW_ID: f64 = 999_999.0;
pub const SENTINEL_SHARED_TEXT: &str = "sentinel-end";
pub const SENTINEL_INLINE_TEXT: &str = "END-SENTINEL";
pub const BOUNDED_SST_BUCKETS: usize = 64;

const SHEET_ENTRY: &str = "xl/worksheets/sheet1.xml";
const SST_ENTRY: &str = "xl/sharedStrings.xml";

#[derive(Debug, Clone, Copy)]
pub struct LargeSheetSpec {
    pub data_rows: usize,
    pub payload_bytes: usize,
    pub shared_string_buckets: usize,
}

impl LargeSheetSpec {
    /// ~8.4 MiB uncompressed worksheet XML (< 64 MiB), 4 columns, 65 unique shared strings.
    pub const BELOW_64_MIB: Self = Self {
        data_rows: 512,
        payload_bytes: 16 * 1024,
        shared_string_buckets: BOUNDED_SST_BUCKETS,
    };

    /// ~71.4 MiB uncompressed worksheet XML (> 64 MiB), identical column shape and SST cardinality.
    pub const ABOVE_64_MIB: Self = Self {
        data_rows: 4_352,
        payload_bytes: 16 * 1024,
        shared_string_buckets: BOUNDED_SST_BUCKETS,
    };
}

pub struct GeneratedLargeSheet {
    _dir: tempfile::TempDir,
    pub path: PathBuf,
    pub expected_rows: usize,
    pub uncompressed_sheet_bytes: u64,
    pub compressed_file_bytes: u64,
    pub shared_string_count: usize,
    pub buckets: usize,
}

pub fn bucket_label(bucket: usize) -> String {
    format!("bucket-{bucket:02}")
}

/// Generate a deterministic, highly compressible `.xlsx` workbook with 4 columns:
/// - `A`: numeric row number (`1..=data_rows`, final sentinel `999_999`)
/// - `B`: shared string cycling over `shared_string_buckets` values (final `"sentinel-end"`)
/// - `C`: compressible inline string of `payload_bytes` (final `"END-SENTINEL"`)
/// - `D`: boolean (`row % 2 == 1`, final `true`)
pub fn generate_large_sheet(spec: LargeSheetSpec, filename: &str) -> GeneratedLargeSheet {
    assert!(
        spec.payload_bytes >= 16,
        "payload_bytes must fit deterministic prefix"
    );
    assert!(
        spec.shared_string_buckets >= 1,
        "shared_string_buckets must be non-zero"
    );

    let dir = tempfile::tempdir().expect("create temp dir for large sheet");
    let path = dir.path().join(filename);
    let mut source =
        ZipArchive::new(fs::File::open("samples/test.xlsx").expect("open samples/test.xlsx"))
            .expect("read samples/test.xlsx zip");
    let mut writer = ZipWriter::new(fs::File::create(&path).expect("create output xlsx"));

    for index in 0..source.len() {
        let entry = source.by_index(index).expect("read source zip entry");
        if entry.name() != SHEET_ENTRY && entry.name() != SST_ENTRY {
            writer.raw_copy_file(entry).expect("copy base entry");
        }
    }

    let options = SimpleFileOptions::default()
        .compression_method(CompressionMethod::Deflated)
        .compression_level(Some(1));

    // Bounded shared-string table: `shared_string_buckets` data labels + 1 sentinel label.
    let shared_string_count = spec.shared_string_buckets + 1;
    writer
        .start_file(SST_ENTRY, options)
        .expect("start sharedStrings.xml");
    write!(
        writer,
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{shared_string_count}" uniqueCount="{shared_string_count}">"#
    )
    .expect("write sst header");
    for bucket in 0..spec.shared_string_buckets {
        let label = bucket_label(bucket);
        write!(writer, "<si><t>{label}</t></si>").expect("write sst bucket");
    }
    write!(writer, "<si><t>{SENTINEL_SHARED_TEXT}</t></si></sst>").expect("write sst sentinel");

    // Compressible worksheet XML streamed directly into deflate.
    writer
        .start_file(SHEET_ENTRY, options)
        .expect("start sheet1.xml");
    let mut payload = String::with_capacity(spec.payload_bytes);
    payload.push_str("payload-");
    payload.extend(std::iter::repeat_n('x', spec.payload_bytes - payload.len()));

    let sentinel_row = spec.data_rows + 1;
    let header = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:D{sentinel_row}"/><sheetData>"#
    );
    writer.write_all(header.as_bytes()).expect("write header");
    let mut uncompressed_sheet_bytes = header.len() as u64;

    let mut row_buf = String::with_capacity(spec.payload_bytes + 256);
    for row in 1..=spec.data_rows {
        row_buf.clear();
        let sst_idx = (row - 1) % spec.shared_string_buckets;
        let flag = usize::from(row % 2 == 1);
        use std::fmt::Write as _;
        write!(
            row_buf,
            r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c><c r="B{row}" t="s"><v>{sst_idx}</v></c><c r="C{row}" t="inlineStr"><is><t>{payload}</t></is></c><c r="D{row}" t="b"><v>{flag}</v></c></row>"#
        )
        .expect("format row xml");
        writer
            .write_all(row_buf.as_bytes())
            .expect("write data row");
        uncompressed_sheet_bytes += row_buf.len() as u64;
    }

    let sentinel_sst_idx = spec.shared_string_buckets;
    let footer = format!(
        r#"<row r="{sentinel_row}"><c r="A{sentinel_row}"><v>{sentinel_id}</v></c><c r="B{sentinel_row}" t="s"><v>{sentinel_sst_idx}</v></c><c r="C{sentinel_row}" t="inlineStr"><is><t>{SENTINEL_INLINE_TEXT}</t></is></c><c r="D{sentinel_row}" t="b"><v>1</v></c></row></sheetData></worksheet>"#,
        sentinel_id = SENTINEL_ROW_ID as u64,
    );
    writer.write_all(footer.as_bytes()).expect("write footer");
    uncompressed_sheet_bytes += footer.len() as u64;

    drop(writer.finish().expect("finish large xlsx"));
    let compressed_file_bytes = fs::metadata(&path).expect("stat output xlsx").len();

    GeneratedLargeSheet {
        _dir: dir,
        path,
        expected_rows: sentinel_row,
        uncompressed_sheet_bytes,
        compressed_file_bytes,
        shared_string_count,
        buckets: spec.shared_string_buckets,
    }
}

/// Produce a damaged copy of a generated workbook by flipping a bit in the
/// compressed payload of `xl/worksheets/sheet1.xml` without updating its ZIP
/// CRC32. Streaming readers must surface an explicit error identifying the sheet.
pub fn write_damaged_copy(src: &Path, dst: &Path) {
    let mut bytes = fs::read(src).expect("read source workbook");
    let (data_start, compressed_size) = {
        let mut archive =
            ZipArchive::new(fs::File::open(src).expect("open source zip")).expect("parse zip");
        let entry = archive.by_name(SHEET_ENTRY).expect("locate sheet1.xml");
        (entry.data_start(), entry.compressed_size())
    };
    assert!(compressed_size > 16, "sheet entry unexpectedly small");
    let offset = usize::try_from(data_start + compressed_size / 2).expect("offset fits usize");
    bytes[offset] ^= 0xFF;
    fs::write(dst, bytes).expect("write damaged workbook");
}
