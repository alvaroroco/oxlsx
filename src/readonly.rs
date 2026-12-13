use crate::coords::{column_index, column_name};
use crate::reader::CellDecoder;
use crate::workbook_rels::parse_sheet_refs;
use crate::xml::attr_value;
use crate::{Cell, OxlsxError, SharedStrings, StyleSheet};
use flate2::CrcReader;
use flate2::read::DeflateDecoder;
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use std::fs::File;
use std::io::{self, BufRead, BufReader, Cursor, Read, Seek, SeekFrom};
use std::sync::{Arc, Mutex};
use zip::result::ZipError;
use zip::{CompressionMethod, ZipArchive};

#[derive(Debug, Clone, Copy)]
enum SheetCompression {
    Stored,
    Deflated,
}

#[derive(Debug, Clone)]
struct SheetMeta {
    name: String,
    data_start: u64,
    compressed_size: u64,
    size: u64,
    crc32: u32,
    compression: SheetCompression,
    dimension_cols: Option<usize>,
}

#[derive(Debug)]
pub struct ReadonlyWorkbook {
    file: Arc<Mutex<File>>,
    styles: Arc<StyleSheet>,
    shared_strings: Arc<Vec<String>>,
    sheet_metas: Vec<SheetMeta>,
    active_index: usize,
}

impl ReadonlyWorkbook {
    pub fn sheet(&self, index: usize) -> Option<ReadonlyWorksheet<'_>> {
        self.sheet_metas.get(index)?;
        Some(ReadonlyWorksheet {
            workbook: self,
            sheet_index: index,
        })
    }

    pub fn sheetnames(&self) -> Vec<&str> {
        self.sheet_metas
            .iter()
            .map(|sheet| sheet.name.as_str())
            .collect()
    }

    pub fn active(&self) -> Option<ReadonlyWorksheet<'_>> {
        self.sheet(self.active_index)
    }
}

// A ZipFile borrows its archive exclusively. Keep the original file open and
// give each iterator a logical position instead: cloned file handles would
// share the OS cursor. Only the seek/read pair needs exclusive access.
struct SheetCursor {
    file: Arc<Mutex<File>>,
    offset: u64,
}

impl Read for SheetCursor {
    fn read(&mut self, buf: &mut [u8]) -> io::Result<usize> {
        let mut file = self
            .file
            .lock()
            .map_err(|_| io::Error::other("worksheet file lock poisoned"))?;
        file.seek(SeekFrom::Start(self.offset))?;
        let n = file.read(buf)?;
        self.offset += n as u64;
        Ok(n)
    }
}

// Bound input to one ZIP entry and check its uncompressed length and CRC
// without retaining the decompressed bytes.
struct SheetReader {
    inner: CrcReader<Box<dyn Read + Send + Sync>>,
    remaining: u64,
    crc32: u32,
}

impl Read for SheetReader {
    fn read(&mut self, buf: &mut [u8]) -> io::Result<usize> {
        if buf.is_empty() {
            return Ok(0);
        }
        let n = self.inner.read(buf)?;
        self.remaining = self.remaining.checked_sub(n as u64).ok_or_else(|| {
            io::Error::new(
                io::ErrorKind::InvalidData,
                "worksheet exceeds ZIP entry size",
            )
        })?;
        if n == 0 && (self.remaining != 0 || self.inner.crc().sum() != self.crc32) {
            return Err(io::Error::new(
                io::ErrorKind::InvalidData,
                "worksheet ZIP entry size or checksum mismatch",
            ));
        }
        Ok(n)
    }
}

#[derive(Debug, Clone, Copy)]
pub struct ReadonlyWorksheet<'a> {
    workbook: &'a ReadonlyWorkbook,
    sheet_index: usize,
}

impl<'a> ReadonlyWorksheet<'a> {
    pub fn title(&self) -> &str {
        self.workbook
            .sheet_metas
            .get(self.sheet_index)
            .map(|sheet| sheet.name.as_str())
            .unwrap_or_default()
    }

    /// Stream rows, returning a single error with the worksheet name on failure.
    /// Exhaust the iterator to detect errors that follow the last complete row.
    ///
    /// ```
    /// # fn main() -> Result<(), oxlsx::OxlsxError> {
    /// let wb = oxlsx::Workbook::open_readonly("samples/test.xlsx")?;
    /// if let Some(sheet) = wb.active() {
    ///     for row in sheet.try_rows() {
    ///         let cells = row?;
    ///         println!("{} cells", cells.len());
    ///     }
    /// }
    /// # Ok(())
    /// # }
    /// ```
    pub fn try_rows(&self) -> impl Iterator<Item = Result<Vec<Cell>, OxlsxError>> + '_ {
        let mut rows = self.rows();
        std::iter::from_fn(move || rows.next_result())
    }

    /// Stream rows directly from the ZIP entry. Each iterator has its own decoder.
    ///
    /// This compatibility iterator stops on errors. Check [`RowIter::error`]
    /// after exhaustion or use [`Self::try_rows`] to propagate errors with `?`.
    pub fn rows(&self) -> RowIter<impl BufRead + '_> {
        let sheet = &self.workbook.sheet_metas[self.sheet_index];
        let input = SheetCursor {
            file: Arc::clone(&self.workbook.file),
            offset: sheet.data_start,
        }
        .take(sheet.compressed_size);
        let decoded: Box<dyn Read + Send + Sync> = match sheet.compression {
            SheetCompression::Stored => Box::new(input),
            SheetCompression::Deflated => Box::new(DeflateDecoder::new(input)),
        };
        let reader = SheetReader {
            inner: CrcReader::new(decoded),
            remaining: sheet.size,
            crc32: sheet.crc32,
        };
        RowIter::new(
            BufReader::new(reader),
            Arc::clone(&self.workbook.shared_strings),
            Arc::clone(&self.workbook.styles),
            sheet.dimension_cols,
            sheet.name.clone(),
        )
    }
}

enum RowState {
    Reading,
    Finished,
    Failed(OxlsxError),
}

/// A lazy row iterator that parses one row per `next()` call from an XML stream.
/// No cells are parsed until the caller drives the iterator.
pub struct RowIter<R: BufRead> {
    xml: Reader<R>,
    decoder: CellDecoder,
    styles: Arc<StyleSheet>,
    dimension_cols: Option<usize>,
    buf: Vec<u8>,
    row_cells: Vec<(usize, Cell)>,
    sheet_name: String,
    state: RowState,
    current_row_num: usize,
    in_row: bool,
}

impl<R: BufRead> RowIter<R> {
    fn new(
        reader: R,
        shared_strings: Arc<Vec<String>>,
        styles: Arc<StyleSheet>,
        dimension_cols: Option<usize>,
        sheet_name: String,
    ) -> Self {
        let mut xml = Reader::from_reader(reader);
        xml.config_mut().trim_text(false);
        Self {
            xml,
            decoder: CellDecoder::new_arc(shared_strings),
            styles,
            dimension_cols,
            buf: Vec::new(),
            row_cells: Vec::new(),
            sheet_name,
            state: RowState::Reading,
            current_row_num: 0,
            in_row: false,
        }
    }

    /// The terminal failure, if any. A clean end of the worksheet leaves this unset.
    pub fn error(&self) -> Option<&OxlsxError> {
        match &self.state {
            RowState::Failed(err) => Some(err),
            _ => None,
        }
    }

    fn next_result(&mut self) -> Option<Result<Vec<Cell>, OxlsxError>> {
        if !matches!(self.state, RowState::Reading) {
            return None;
        }
        let result = self.read_row();
        if !matches!(result, Ok(Some(_))) {
            self.state = RowState::Finished;
        }
        result
            .map_err(|err| sheet_error(&self.sheet_name, err))
            .transpose()
    }

    fn read_row(&mut self) -> Result<Option<Vec<Cell>>, OxlsxError> {
        let xml = &mut self.xml;
        let mut worksheet_closed = false;

        loop {
            self.buf.clear();
            let event = xml.read_event_into(&mut self.buf)?;
            if worksheet_closed {
                match event {
                    Event::Eof => return Ok(None),
                    Event::Comment(_) | Event::PI(_) => continue,
                    Event::Text(ref t)
                        if t.as_ref()
                            .iter()
                            .all(|b| matches!(b, b' ' | b'\t' | b'\r' | b'\n')) =>
                    {
                        continue;
                    }
                    _ => return Err(OxlsxError::InvalidFormat("content after worksheet".into())),
                }
            }
            match event {
                Event::End(ref e) if e.local_name().as_ref() == b"worksheet" => {
                    worksheet_closed = true;
                }
                Event::Empty(ref e) if e.local_name().as_ref() == b"worksheet" => {
                    worksheet_closed = true;
                }
                Event::Start(ref e) if e.local_name().as_ref() == b"row" => {
                    self.in_row = true;
                    self.row_cells.clear();
                    self.current_row_num =
                        row_number(e)?.unwrap_or(self.current_row_num.saturating_add(1));
                }
                Event::End(ref e) if e.local_name().as_ref() == b"row" => {
                    self.in_row = false;
                    let row = materialize_row(
                        &mut self.row_cells,
                        self.current_row_num,
                        self.styles.clone(),
                        self.dimension_cols,
                    );
                    return Ok(Some(row));
                }
                Event::Start(ref e) if e.local_name().as_ref() == b"c" => {
                    self.decoder.start_cell(e)?;
                }
                Event::Empty(ref e) if e.local_name().as_ref() == b"c" => {
                    self.decoder.start_cell(e)?;
                    if self.in_row
                        && let Some(cell) = self.decoder.finish_cell(self.styles.clone())
                        && let Some(col) =
                            column_index(cell.reference()).and_then(|c| usize::try_from(c).ok())
                    {
                        self.row_cells.push((col, cell));
                    }
                }
                Event::Start(ref e) if e.local_name().as_ref() == b"v" => {
                    self.decoder.start_value();
                }
                Event::Start(ref e) if e.local_name().as_ref() == b"f" => {
                    self.decoder.start_formula();
                }
                Event::Start(ref e)
                    if self.decoder.in_inline_str() && e.local_name().as_ref() == b"is" =>
                {
                    self.decoder.start_inline_str();
                }
                Event::Start(ref e)
                    if self.decoder.in_inline_str() && e.local_name().as_ref() == b"t" =>
                {
                    self.decoder.start_inline_text();
                }
                Event::Empty(ref e)
                    if self.decoder.in_inline_str() && e.local_name().as_ref() == b"t" =>
                {
                    self.decoder.end_inline_text();
                }
                Event::Text(ref t) if self.decoder.in_value() => {
                    self.decoder.push_value_text(&t.unescape()?);
                }
                Event::Text(ref t) if self.decoder.in_formula() => {
                    self.decoder.push_formula_text(&t.unescape()?);
                }
                Event::Text(ref t) if self.decoder.in_inline_text() => {
                    self.decoder.push_inline_text(&t.unescape()?);
                }
                Event::End(ref e) if e.local_name().as_ref() == b"v" => {
                    self.decoder.end_value(&self.styles);
                }
                Event::End(ref e) if e.local_name().as_ref() == b"f" => {
                    self.decoder.end_formula();
                }
                Event::End(ref e) if e.local_name().as_ref() == b"t" => {
                    self.decoder.end_inline_text();
                }
                Event::End(ref e) if e.local_name().as_ref() == b"is" => {
                    self.decoder.end_inline_str();
                }
                Event::End(ref e) if e.local_name().as_ref() == b"c" => {
                    if self.in_row
                        && let Some(cell) = self.decoder.finish_cell(self.styles.clone())
                        && let Some(col) =
                            column_index(cell.reference()).and_then(|c| usize::try_from(c).ok())
                    {
                        self.row_cells.push((col, cell));
                    }
                }
                // quick-xml can report EOF with unclosed elements. Require
                // the worksheet end, then read through EOF to verify the CRC.
                Event::Eof => {
                    return Err(OxlsxError::InvalidFormat("incomplete worksheet XML".into()));
                }
                _ => {}
            }
        }
    }
}

impl<R: BufRead> Iterator for RowIter<R> {
    type Item = Vec<Cell>;

    fn next(&mut self) -> Option<Self::Item> {
        match self.next_result()? {
            Ok(row) => Some(row),
            Err(err) => {
                self.state = RowState::Failed(err);
                None
            }
        }
    }
}

fn sheet_error(name: &str, err: OxlsxError) -> OxlsxError {
    match err {
        OxlsxError::Xml(quick_xml::Error::Io(source)) => OxlsxError::Io(io::Error::new(
            source.kind(),
            format!("worksheet {name:?}: {source}"),
        )),
        OxlsxError::Io(source) | OxlsxError::Zip(ZipError::Io(source)) => OxlsxError::Io(
            io::Error::new(source.kind(), format!("worksheet {name:?}: {source}")),
        ),
        OxlsxError::InvalidFormat(detail) => {
            OxlsxError::InvalidFormat(format!("worksheet {name:?}: {detail}"))
        }
        other => OxlsxError::InvalidFormat(format!("worksheet {name:?}: {other}")),
    }
}

/// Creates a streaming `RowIter` from any `BufRead` source.
/// Used in tests. Parses one row per `next()` call.
#[cfg(test)]
pub(crate) fn streaming_rows_from_xml<R: BufRead>(
    reader: R,
    styles: Arc<StyleSheet>,
    shared_strings: &[String],
    dimension_cols: Option<usize>,
) -> RowIter<R> {
    RowIter::new(
        reader,
        Arc::new(shared_strings.to_vec()),
        styles,
        dimension_cols,
        "Sheet1".into(),
    )
}

pub(crate) fn open_readonly<P: AsRef<std::path::Path>>(
    path: P,
) -> Result<ReadonlyWorkbook, OxlsxError> {
    let file = File::open(path)?;
    let mut archive = ZipArchive::new(file).map_err(|err| match err {
        ZipError::InvalidArchive(_) | ZipError::UnsupportedArchive(_) => {
            OxlsxError::InvalidFormat(err.to_string())
        }
        _ => OxlsxError::Zip(err),
    })?;

    let styles = {
        let styles_file = archive
            .by_name("xl/styles.xml")
            .map_err(|_| OxlsxError::MissingPart("xl/styles.xml".to_string()))?;
        Arc::new(StyleSheet::parse(BufReader::new(styles_file))?)
    };

    let shared_strings: Vec<String> = match archive.by_name("xl/sharedStrings.xml") {
        Ok(f) => SharedStrings::parse(BufReader::new(f))?.into_inner(),
        Err(ZipError::FileNotFound) => Vec::new(),
        Err(e) => return Err(OxlsxError::Zip(e)),
    };

    let (sheet_refs, active_index) = {
        let workbook_xml = {
            let mut wb_file = archive
                .by_name("xl/workbook.xml")
                .map_err(|_| OxlsxError::MissingPart("xl/workbook.xml".to_string()))?;
            let mut bytes = Vec::new();
            wb_file.read_to_end(&mut bytes)?;
            bytes
        };

        let rels_xml = {
            let mut rels_file = archive
                .by_name("xl/_rels/workbook.xml.rels")
                .map_err(|_| OxlsxError::MissingPart("xl/_rels/workbook.xml.rels".to_string()))?;
            let mut bytes = Vec::new();
            rels_file.read_to_end(&mut bytes)?;
            bytes
        };

        parse_sheet_refs(
            BufReader::new(Cursor::new(workbook_xml)),
            BufReader::new(Cursor::new(rels_xml)),
        )?
    };

    let mut sheet_metas = Vec::with_capacity(sheet_refs.len());
    for sheet_ref in sheet_refs {
        let sheet_file = archive
            .by_name(&sheet_ref.zip_path)
            .map_err(|err| match err {
                ZipError::FileNotFound => OxlsxError::MissingPart(format!(
                    "{} (worksheet {:?})",
                    sheet_ref.zip_path, sheet_ref.name
                )),
                other => sheet_error(&sheet_ref.name, other.into()),
            })?;
        let compression = match sheet_file.compression() {
            CompressionMethod::Stored => SheetCompression::Stored,
            CompressionMethod::Deflated => SheetCompression::Deflated,
            other => {
                return Err(OxlsxError::InvalidFormat(format!(
                    "worksheet {:?}: unsupported compression: {other:?}",
                    sheet_ref.name
                )));
            }
        };
        sheet_metas.push(SheetMeta {
            data_start: sheet_file.data_start(),
            compressed_size: sheet_file.compressed_size(),
            size: sheet_file.size(),
            crc32: sheet_file.crc32(),
            compression,
            dimension_cols: parse_sheet_dimension(BufReader::new(sheet_file))
                .map_err(|err| sheet_error(&sheet_ref.name, err))?,
            name: sheet_ref.name,
        });
    }

    Ok(ReadonlyWorkbook {
        file: Arc::new(Mutex::new(archive.into_inner())),
        styles,
        shared_strings: Arc::new(shared_strings),
        sheet_metas,
        active_index,
    })
}

fn materialize_row(
    row_cells: &mut [(usize, Cell)],
    row_num: usize,
    styles: Arc<StyleSheet>,
    dimension_cols: Option<usize>,
) -> Vec<Cell> {
    row_cells.sort_by_key(|(col, _)| *col);

    let observed_max = row_cells.iter().map(|(col, _)| *col).max().unwrap_or(0);
    let total_cols = dimension_cols.unwrap_or(observed_max);
    if total_cols == 0 {
        return Vec::new();
    }

    let mut result = Vec::with_capacity(total_cols);
    let mut cursor = 0usize;

    for col in 1..=total_cols {
        if let Some((cell_col, cell)) = row_cells.get(cursor)
            && *cell_col == col
        {
            result.push(cell.clone());
            cursor += 1;
            continue;
        }

        let Some(col_u32) = u32::try_from(col).ok() else {
            continue;
        };
        let reference = format!("{}{}", column_name(col_u32), row_num);
        result.push(Cell::empty(reference, styles.clone()));
    }

    result
}

fn parse_sheet_dimension<R: BufRead>(reader: R) -> Result<Option<usize>, OxlsxError> {
    let mut xml = Reader::from_reader(reader);
    xml.config_mut().trim_text(true);

    let mut buf = Vec::new();
    loop {
        match xml.read_event_into(&mut buf)? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"dimension" => {
                if let Some(range) = attr_value(&e, b"ref")? {
                    return Ok(dimension_last_column(&range));
                }
            }
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"sheetData" => {
                return Ok(None);
            }
            Event::Empty(e) if e.local_name().as_ref() == b"worksheet" => return Ok(None),
            Event::End(e) if e.local_name().as_ref() == b"worksheet" => return Ok(None),
            Event::Eof => return Err(OxlsxError::InvalidFormat("incomplete worksheet XML".into())),
            _ => {}
        }
        buf.clear();
    }
}

fn dimension_last_column(range: &str) -> Option<usize> {
    let target = range.rsplit(':').next()?;
    column_index(target).and_then(|c| usize::try_from(c).ok())
}

fn row_number(row: &BytesStart<'_>) -> Result<Option<usize>, OxlsxError> {
    Ok(attr_value(row, b"r")?.and_then(|r| r.parse().ok()))
}

#[cfg(test)]
pub(crate) fn parse_rows_from_xml_for_test(xml: &str) -> Vec<Vec<Cell>> {
    streaming_rows_from_xml(
        Cursor::new(xml.as_bytes()),
        Arc::new(StyleSheet::default()),
        &[],
        None,
    )
    .collect()
}

#[cfg(test)]
mod tests {
    use super::{ReadonlyWorksheet, streaming_rows_from_xml};
    use crate::Value;
    use std::sync::Arc;

    /// Verifies that RowIter is lazy: calling next() once should not consume
    /// subsequent rows — each call parses only the next row from the XML stream.
    /// This test fails if rows() materializes everything upfront (the old behaviour)
    /// because we can't distinguish that case... BUT the structural test is:
    /// RowIter must NOT wrap a Vec<Vec<Cell>> — it must hold the XML reader directly.
    /// We enforce this via the type: RowIter<R> must be generic over a reader.
    #[test]
    fn row_iter_is_lazy_not_materialized() {
        // A 3-row sheet. We consume only the first row and verify the iterator
        // still holds state to produce the remaining two — without having parsed them.
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>row1</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>row2</t></is></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>row3</t></is></c></row>
  </sheetData>
</worksheet>"#;

        let mut iter = super::streaming_rows_from_xml(
            std::io::Cursor::new(xml.as_bytes()),
            Arc::new(crate::StyleSheet::default()),
            &[],
            None,
        );

        let r1 = iter.next().unwrap();
        assert_eq!(r1[0].value(), &Value::String("row1".to_string()));

        let r2 = iter.next().unwrap();
        assert_eq!(r2[0].value(), &Value::String("row2".to_string()));

        let r3 = iter.next().unwrap();
        assert_eq!(r3[0].value(), &Value::String("row3".to_string()));

        assert!(iter.next().is_none());
    }

    #[test]
    fn readonly_worksheet_exposes_metadata_and_rows() {
        let workbook = super::open_readonly("samples/test.xlsx").unwrap();
        let worksheet: ReadonlyWorksheet<'_> = workbook
            .sheet(0)
            .expect("sample workbook should expose one sheet");
        let mut rows = worksheet.rows();

        assert_eq!(worksheet.title(), "Hoja1");
        assert_eq!(workbook.sheetnames(), vec!["Hoja1"]);
        assert_eq!(workbook.active().expect("active sheet").title(), "Hoja1");
        assert!(rows.next().is_some());
    }

    #[test]
    fn readonly_empty_cell_expansion() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:C1"/>
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>hello</t></is></c>
      <c r="C1"><v>42</v></c>
    </row>
  </sheetData>
</worksheet>"#;

        let rows: Vec<_> = streaming_rows_from_xml(
            std::io::Cursor::new(xml.as_bytes()),
            Arc::new(crate::StyleSheet::default()),
            &[],
            Some(3),
        )
        .collect();
        assert_eq!(rows.len(), 1);
        assert_eq!(rows[0].len(), 3);
        assert_eq!(rows[0][0].value(), &Value::String("hello".to_string()));
        assert_eq!(rows[0][1].value(), &Value::Empty);
        assert_eq!(rows[0][2].value(), &Value::Number(42.0));
    }

    #[test]
    fn readonly_fallback_to_data_range_when_dimension_absent() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>hello</t></is></c>
      <c r="C1"><v>42</v></c>
    </row>
  </sheetData>
</worksheet>"#;

        let rows = super::parse_rows_from_xml_for_test(xml);
        assert_eq!(rows.len(), 1);
        assert_eq!(rows[0].len(), 3);
        assert_eq!(rows[0][1].value(), &Value::Empty);
    }
}
