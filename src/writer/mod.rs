mod package;
mod styles;
mod workbook;
mod worksheet;
mod xml;

use crate::{OxlsxError, Workbook, Worksheet, sheet_rels};
use std::collections::HashSet;
use std::fs::File;
use std::path::Path;
use zip::ZipWriter;
use zip::write::SimpleFileOptions;

use self::package::{
    ContentTypesManifest, commit_atomic, copy_unknown_entries, write_content_types,
    write_content_types_from_source, write_root_rels,
};
pub(crate) use self::package::{is_calc_chain_part, is_vba_part};
use self::styles::{collect_styles, write_styles_xml};
use self::workbook::{
    assign_table_ids, collect_shared_strings, ensure_unique_table_display_names,
    write_shared_strings_xml, write_workbook_rels, write_workbook_xml,
};
use self::worksheet::{
    HyperlinkRef, SheetRelRefs, cell_sort_key, has_comments, write_comments_xml, write_sheet_xml,
    write_vml_drawing,
};
use self::xml::write_zip_entry;

#[cfg_attr(
    not(test),
    expect(
        dead_code,
        reason = "internal pandas-writer seam is production code exercised before adapter wiring"
    )
)]
pub(crate) mod native_writer {
    use super::*;

    #[derive(Debug, Clone, PartialEq, Eq)]
    enum NativeWriterState {
        Open,
        Failed,
        Saved(std::path::PathBuf),
    }

    /// Failure-isolating workbook owner used by the forthcoming Python batch adapter.
    /// Mutations that return an error poison the writer, and a poisoned writer can
    /// never persist earlier partial mutations.
    pub struct NativeWorkbookWriter {
        workbook: Workbook,
        state: NativeWriterState,
    }

    impl NativeWorkbookWriter {
        pub fn new() -> Self {
            Self {
                workbook: Workbook::new(),
                state: NativeWriterState::Open,
            }
        }

        pub fn workbook(&self) -> &Workbook {
            &self.workbook
        }

        pub fn try_edit<T>(
            &mut self,
            edit: impl FnOnce(&mut Workbook) -> Result<T, OxlsxError>,
        ) -> Result<T, OxlsxError> {
            match &self.state {
                NativeWriterState::Failed => return Err(OxlsxError::WriterFailed),
                NativeWriterState::Saved(destination) => {
                    return Err(OxlsxError::WriterAlreadySaved {
                        destination: destination.clone(),
                    });
                }
                NativeWriterState::Open => {}
            }
            self.state = NativeWriterState::Failed;
            match edit(&mut self.workbook) {
                Ok(value) => {
                    self.state = NativeWriterState::Open;
                    Ok(value)
                }
                Err(error) => Err(error),
            }
        }

        pub fn edit_sheet<T>(
            &mut self,
            name: &str,
            edit: impl FnOnce(&mut Worksheet) -> Result<T, OxlsxError>,
        ) -> Result<T, OxlsxError> {
            self.try_edit(|workbook| edit(workbook.ensure_sheet(name)))
        }

        pub fn save(&mut self, path: &Path) -> Result<(), OxlsxError> {
            let destination = absolute_destination(path)?;
            match &self.state {
                NativeWriterState::Saved(saved) if saved == &destination => {
                    return Ok(());
                }
                NativeWriterState::Saved(saved) => {
                    return Err(OxlsxError::WriterAlreadySaved {
                        destination: saved.clone(),
                    });
                }
                NativeWriterState::Failed => return Err(OxlsxError::WriterFailed),
                NativeWriterState::Open => {}
            }
            match write_xlsx(&self.workbook, path, self.workbook.source_path.as_deref()) {
                Ok(()) => {
                    self.state = NativeWriterState::Saved(destination);
                    Ok(())
                }
                Err(error) => {
                    self.state = NativeWriterState::Failed;
                    Err(error)
                }
            }
        }
    }

    fn absolute_destination(path: &Path) -> Result<std::path::PathBuf, OxlsxError> {
        if path.is_absolute() {
            Ok(path.to_path_buf())
        } else {
            Ok(std::env::current_dir()?.join(path))
        }
    }
}

pub fn write_xlsx(
    wb: &Workbook,
    path: &Path,
    source_path: Option<&Path>,
) -> Result<(), OxlsxError> {
    // Reject duplicate table displayNames anywhere in the workbook BEFORE creating
    // any file (or temp file): Excel requires workbook-wide uniqueness, and a
    // malformed table set corrupts the whole file. Doing this first guarantees no
    // partial/0-byte artifact is left behind when the guard trips. The Python layer
    // also checks early, at add_table time.
    ensure_unique_table_display_names(wb.worksheets())?;

    commit_atomic(path, |temp_path| {
        write_xlsx_to_path(wb, temp_path, source_path)
    })
}

fn write_xlsx_to_path(
    wb: &Workbook,
    path: &Path,
    source_path: Option<&Path>,
) -> Result<File, OxlsxError> {
    let file = File::create(path)?;
    let mut zip = ZipWriter::new(file);
    let options = SimpleFileOptions::default();
    let sheets = wb.worksheets();
    let preserve_original = source_path.is_some();
    let shared_strings = collect_shared_strings(sheets);
    let has_shared_strings = !shared_strings.is_empty();
    let commented_sheets = sheets
        .iter()
        .enumerate()
        .filter_map(|(idx, sheet)| has_comments(sheet).then_some(idx + 1))
        .collect::<Vec<_>>();
    let collected = collect_styles(sheets, wb.original_styles.as_deref(), preserve_original)?;
    let mut written_entries = HashSet::new();

    // Allocate the internal `<table id>` for every table (verbatim tables keep
    // their original id; model tables get collision-free ids). Part numbers —
    // used for the part filename (`xl/tables/tableN.xml`), the sheet-rel target,
    // the `<tableParts>` rId, and the content-type override — are a SEPARATE,
    // strictly sequential workbook-wide sequence, decoupled from the id.
    let table_ids = assign_table_ids(sheets);
    let total_tables = table_ids.iter().map(Vec::len).sum::<usize>();

    let mut next_part = 1u32;
    let part_numbers: Vec<Vec<u32>> = table_ids
        .iter()
        .map(|sheet| {
            sheet
                .iter()
                .map(|_| {
                    let number = next_part;
                    next_part += 1;
                    number
                })
                .collect()
        })
        .collect();

    if !preserve_original {
        write_content_types(
            &mut zip,
            options,
            sheets.len(),
            has_shared_strings,
            &commented_sheets,
            total_tables,
        )?;
        written_entries.insert("[Content_Types].xml".to_string());
        write_root_rels(&mut zip, options)?;
        written_entries.insert("_rels/.rels".to_string());
    } else if has_shared_strings
        || !commented_sheets.is_empty()
        || total_tables > 0
        || (wb.source_has_vba && !wb.keep_vba)
        || wb.source_has_calc_chain
        || sheets.len() != wb.original_sheet_count
    {
        write_content_types_from_source(
            &mut zip,
            options,
            source_path.expect("source path exists when preserve_original is true"),
            &ContentTypesManifest {
                sheet_count: sheets.len(),
                commented_sheets: &commented_sheets,
                total_tables,
                has_shared_strings,
                keep_vba: wb.keep_vba,
            },
        )?;
        written_entries.insert("[Content_Types].xml".to_string());
    }

    write_workbook_xml(&mut zip, options, wb)?;
    written_entries.insert("xl/workbook.xml".to_string());

    let vba_target = if wb.keep_vba {
        wb.vba_project_target.as_deref()
    } else {
        None
    };
    write_workbook_rels(
        &mut zip,
        options,
        sheets.len(),
        has_shared_strings,
        vba_target,
    )?;
    written_entries.insert("xl/_rels/workbook.xml.rels".to_string());

    write_styles_xml(&mut zip, options, &collected)?;
    written_entries.insert("xl/styles.xml".to_string());

    if has_shared_strings {
        write_shared_strings_xml(&mut zip, options, &shared_strings)?;
        written_entries.insert("xl/sharedStrings.xml".to_string());
    }

    for (idx, ws) in sheets.iter().enumerate() {
        let mut sheet_rels_entries = wb.original_sheet_rels.get(idx).cloned().unwrap_or_default();
        let mut legacy_drawing_rid = None;
        let sheet_part_numbers = &part_numbers[idx];

        if has_comments(ws) {
            let comment_target = format!("../comments{}.xml", idx + 1);
            let vml_target = format!("../drawings/vmlDrawing{}.vml", idx + 1);
            sheet_rels_entries = sheet_rels::upsert_comment_rels(
                &sheet_rels_entries,
                comment_target.as_str(),
                vml_target.as_str(),
            );
            legacy_drawing_rid = sheet_rels::relation_id_for_type(
                &sheet_rels_entries,
                sheet_rels::VML_DRAWING_REL_TYPE,
            )
            .map(ToString::to_string);
        }

        // Allocate table relationships AFTER comments so rIds never collide.
        let mut table_rids: Vec<String> = Vec::new();
        if !sheet_part_numbers.is_empty() {
            let targets = sheet_part_numbers
                .iter()
                .map(|n| format!("../tables/table{n}.xml"))
                .collect::<Vec<_>>();
            let target_refs = targets.iter().map(String::as_str).collect::<Vec<_>>();
            sheet_rels_entries = sheet_rels::upsert_table_rels(&sheet_rels_entries, &target_refs);
            for target in &targets {
                if let Some(rid) = sheet_rels::relation_id_for_target(&sheet_rels_entries, target) {
                    table_rids.push(rid.to_string());
                }
            }
        }

        // Collect emittable hyperlinks in deterministic (row, col) order.
        // External links (non-empty target) allocate a rel + `r:id` AFTER
        // comments/tables (via `upsert_hyperlink_rels` → `next_rel_id`), so
        // rIds never collide; internal `location`-only links carry `location`
        // and fabricate no rId.
        let mut hyperlink_cells = ws
            .cells()
            .iter()
            .filter_map(|(reference, cell)| {
                cell.hyperlink().and_then(|hyperlink| {
                    (!hyperlink.target.is_empty() || hyperlink.location.is_some())
                        .then_some((reference.as_str(), hyperlink))
                })
            })
            .collect::<Vec<_>>();
        hyperlink_cells.sort_by_key(|(reference, _)| cell_sort_key(reference));

        let external_targets = hyperlink_cells
            .iter()
            .filter(|(_, hyperlink)| !hyperlink.target.is_empty())
            .map(|(_, hyperlink)| hyperlink.target.as_str())
            .collect::<Vec<_>>();
        let has_external_hyperlinks = !external_targets.is_empty();
        if has_external_hyperlinks {
            sheet_rels_entries =
                sheet_rels::upsert_hyperlink_rels(&sheet_rels_entries, &external_targets);
        }
        // After the upsert, the only HYPERLINK_REL_TYPE entries are the freshly
        // allocated ones, in `external_targets` order.
        let hyperlink_rids = sheet_rels_entries
            .iter()
            .filter(|entry| entry.rel_type == sheet_rels::HYPERLINK_REL_TYPE)
            .map(|entry| entry.id.clone())
            .collect::<Vec<_>>();
        let mut next_hyperlink_rid = hyperlink_rids.iter();
        let hyperlink_refs = hyperlink_cells
            .iter()
            .map(|(reference, hyperlink)| {
                let rel_id = if hyperlink.target.is_empty() {
                    None
                } else {
                    next_hyperlink_rid.next().map(String::as_str)
                };
                HyperlinkRef {
                    reference,
                    hyperlink,
                    rel_id,
                }
            })
            .collect::<Vec<_>>();

        write_sheet_xml(
            &mut zip,
            options,
            ws,
            idx,
            &collected,
            &shared_strings,
            &SheetRelRefs {
                legacy_drawing_rid: legacy_drawing_rid.as_deref(),
                table_rids: &table_rids,
                hyperlinks: &hyperlink_refs,
            },
        )?;
        written_entries.insert(format!("xl/worksheets/sheet{}.xml", idx + 1));

        if has_comments(ws) {
            write_comments_xml(&mut zip, options, ws, idx + 1)?;
            write_vml_drawing(&mut zip, options, ws, idx + 1)?;
            written_entries.insert(format!("xl/comments{}.xml", idx + 1));
            written_entries.insert(format!("xl/drawings/vmlDrawing{}.vml", idx + 1));
        }

        // Re-emit every table part this sheet owns. Table parts are
        // writer-owned (see `is_writer_owned_entry`), so the originals are NOT
        // copied by `copy_unknown_entries` — this loop is the single source of
        // truth. A clean retained table is re-emitted byte-for-byte verbatim
        // (preserving unmodeled features); a dirty/new table is serialized from
        // the model. Either way the part filename is the sequential part number,
        // keeping the `<tableParts>`/rel/content-type wiring consistent.
        let sheet_table_ids = &table_ids[idx];
        for (table_idx, (table, &part_number)) in ws
            .tables()
            .iter()
            .zip(sheet_part_numbers.iter())
            .enumerate()
        {
            let (assigned_id, is_verbatim) = sheet_table_ids[table_idx];
            let part = format!("xl/tables/table{part_number}.xml");
            if is_verbatim {
                let raw = ws.table_retention[table_idx]
                    .as_ref()
                    .expect("a verbatim table always has retained bytes");
                write_zip_entry(&mut zip, options, part.as_str(), raw.bytes.clone())?;
            } else {
                let mut table_to_write = table.clone();
                table_to_write.id = assigned_id;
                if table_to_write.name.is_empty() {
                    table_to_write.name = table_to_write.display_name.clone();
                }
                let bytes = crate::table::serialize_table_xml(&table_to_write)?;
                write_zip_entry(&mut zip, options, part.as_str(), bytes)?;
            }
            written_entries.insert(part);
        }

        if has_comments(ws) || !sheet_part_numbers.is_empty() || has_external_hyperlinks {
            let sheet_rels_xml = sheet_rels::write_sheet_rels(&sheet_rels_entries)?;
            let rels_part = format!("xl/worksheets/_rels/sheet{}.xml.rels", idx + 1);
            write_zip_entry(&mut zip, options, rels_part.as_str(), sheet_rels_xml)?;
            written_entries.insert(rels_part);
        }
    }

    if let Some(source) = source_path {
        copy_unknown_entries(
            &mut zip,
            source,
            &written_entries,
            sheets.len(),
            preserve_original,
            wb.keep_vba,
        )?;
    }

    Ok(zip.finish()?)
}

#[cfg(test)]
mod tests {
    use crate::{Fill, Font, StyleSheet, Workbook, Worksheet};
    use std::env;
    use std::fs;
    use std::io::Read;
    use std::io::{BufReader, Cursor};
    use std::time::{SystemTime, UNIX_EPOCH};
    use zip::ZipArchive;

    // T-03 RED: write_color must serialize tint when Some; round-trip recovers it.
    #[test]
    fn write_color_theme_tint_round_trips() {
        use crate::styles::{Color, StyleId};
        use quick_xml::Writer;

        let font = Font {
            color: Some(Color::Theme(2, Some(-0.25_f64))),
            ..Font::default()
        };

        let mut xml = Writer::new(Vec::new());
        super::styles::write_font(&mut xml, &font).unwrap();
        let font_xml = String::from_utf8(xml.into_inner()).unwrap();

        // Wrap in minimal stylesheet and parse back.
        let stylesheet_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1">{font_xml}</fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <cellXfs count="1"><xf fontId="0" fillId="0" numFmtId="0"/></cellXfs>
</styleSheet>"#
        );
        let sheet = StyleSheet::parse(Cursor::new(stylesheet_xml.as_bytes())).unwrap();
        let recovered = sheet.font(StyleId(0)).unwrap().color.clone();
        assert_eq!(recovered, Some(Color::Theme(2, Some(-0.25_f64))));
    }

    // T-03 TRIANGULATE: Theme(1, None) round-trip has no tint attribute.
    #[test]
    fn write_color_theme_no_tint_round_trips() {
        use crate::styles::{Color, StyleId};
        use quick_xml::Writer;

        let font = Font {
            color: Some(Color::Theme(1, None)),
            ..Font::default()
        };

        let mut xml = Writer::new(Vec::new());
        super::styles::write_font(&mut xml, &font).unwrap();
        let font_xml = String::from_utf8(xml.into_inner()).unwrap();

        assert!(!font_xml.contains("tint"), "tint must not appear when None");

        let stylesheet_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1">{font_xml}</fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <cellXfs count="1"><xf fontId="0" fillId="0" numFmtId="0"/></cellXfs>
</styleSheet>"#
        );
        let sheet = StyleSheet::parse(Cursor::new(stylesheet_xml.as_bytes())).unwrap();
        let recovered = sheet.font(StyleId(0)).unwrap().color.clone();
        assert_eq!(recovered, Some(Color::Theme(1, None)));
    }

    #[test]
    fn native_writer_renames_pristine_default_and_reuses_named_sheets() {
        let mut writer = super::native_writer::NativeWorkbookWriter::new();
        writer
            .edit_sheet("First", |sheet| {
                sheet.set_cell("A1", "one");
                Ok(())
            })
            .unwrap();
        writer
            .edit_sheet("Second", |sheet| {
                sheet.set_cell("A1", "two");
                Ok(())
            })
            .unwrap();
        writer
            .edit_sheet("First", |sheet| {
                sheet.set_cell("B1", "again");
                Ok(())
            })
            .unwrap();

        assert_eq!(writer.workbook().sheetnames(), vec!["First", "Second"]);
        assert_eq!(
            writer
                .workbook()
                .sheet_by_name("First")
                .unwrap()
                .cell("B1")
                .unwrap()
                .text(),
            Some("again")
        );
    }

    #[test]
    fn native_writer_poisoning_prevents_save_and_saved_state_is_idempotent() {
        let path = temp_path("oxlsx_native_writer_state.xlsx");
        fs::write(&path, b"previous").unwrap();
        let mut poisoned = super::native_writer::NativeWorkbookWriter::new();
        let result: Result<(), crate::OxlsxError> = poisoned.try_edit(|_| {
            Err(crate::OxlsxError::InvalidFormat(
                "injected conversion failure".to_string(),
            ))
        });
        assert!(result.is_err());
        assert!(matches!(
            poisoned.save(&path),
            Err(crate::OxlsxError::WriterFailed)
        ));
        assert_eq!(fs::read(&path).unwrap(), b"previous");

        let mut writer = super::native_writer::NativeWorkbookWriter::new();
        writer
            .edit_sheet("Data", |sheet| {
                sheet.set_cell("A1", "ok");
                Ok(())
            })
            .unwrap();
        writer.save(&path).unwrap();
        let first = fs::read(&path).unwrap();
        writer.save(&path).unwrap();
        assert_eq!(fs::read(&path).unwrap(), first);
        let other = temp_path("oxlsx_native_writer_other.xlsx");
        assert!(matches!(
            writer.save(&other),
            Err(crate::OxlsxError::WriterAlreadySaved { .. })
        ));
        assert!(!other.exists());
        let _ = fs::remove_file(path);
    }

    #[test]
    fn native_writer_panic_poisons_later_save() {
        let path = temp_path("oxlsx_native_writer_panic_poison.xlsx");
        let _ = fs::remove_file(&path);
        let mut writer = super::native_writer::NativeWorkbookWriter::new();
        let panic = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            let _: Result<(), crate::OxlsxError> = writer.try_edit(|workbook| {
                workbook.active_mut().unwrap().set_cell("A1", "partial");
                panic!("injected edit panic");
            });
        }));

        assert!(panic.is_err());
        assert!(matches!(
            writer.save(&path),
            Err(crate::OxlsxError::WriterFailed)
        ));
        assert!(!path.exists());
    }

    #[test]
    fn native_writer_saved_destination_has_stable_absolute_identity() {
        let filename = format!(
            "oxlsx_writer_identity_{}.xlsx",
            SystemTime::now()
                .duration_since(UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        );
        let relative = std::path::Path::new(&filename);
        let absolute = std::env::current_dir().unwrap().join(relative);
        let mut writer = super::native_writer::NativeWorkbookWriter::new();

        writer.save(relative).unwrap();
        writer.save(&absolute).unwrap();

        let _ = fs::remove_file(absolute);
    }

    #[test]
    fn maximum_custom_num_fmt_id_returns_error() {
        let mut num_fmts = vec![(u32::MAX, "0.00".to_string())];
        assert!(super::styles::find_or_push_num_fmt(&mut num_fmts, "yyyy-mm-dd").is_err());
    }

    #[cfg(unix)]
    #[test]
    fn save_rejects_symlink_destination_without_replacing_it() {
        use std::os::unix::fs::symlink;

        let parent = tempfile::tempdir().unwrap();
        let target = parent.path().join("target.xlsx");
        let link = parent.path().join("destination.xlsx");
        fs::write(&target, b"original").unwrap();
        symlink("target.xlsx", &link).unwrap();

        assert!(Workbook::new().save(&link).is_err());
        assert!(
            fs::symlink_metadata(&link)
                .unwrap()
                .file_type()
                .is_symlink()
        );
        assert_eq!(fs::read(&target).unwrap(), b"original");
    }

    #[test]
    fn native_writer_sheet_error_poisons_later_save() {
        let path = temp_path("oxlsx_native_writer_sheet_poison.xlsx");
        let _ = fs::remove_file(&path);
        let mut writer = super::native_writer::NativeWorkbookWriter::new();
        let result = writer.edit_sheet("Data", |sheet| {
            sheet.set_cell("A1", "partial");
            Err::<(), _>(crate::OxlsxError::InvalidFormat("injected".to_string()))
        });
        assert!(result.is_err());
        assert!(matches!(
            writer.save(&path),
            Err(crate::OxlsxError::WriterFailed)
        ));
        assert!(!path.exists());
    }

    #[test]
    fn rename_failure_cleans_sibling_temp_file() {
        let parent = tempfile::tempdir().unwrap();
        let destination = parent.path().join("destination.xlsx");
        fs::create_dir(&destination).unwrap();
        let before = fs::read_dir(parent.path()).unwrap().count();

        let mut writer = super::native_writer::NativeWorkbookWriter::new();
        assert!(writer.save(&destination).is_err());
        assert_eq!(fs::read_dir(parent.path()).unwrap().count(), before);
        assert!(destination.is_dir());
        let recovery = parent.path().join("recovery.xlsx");
        assert!(matches!(
            writer.save(&recovery),
            Err(crate::OxlsxError::WriterFailed)
        ));
        assert!(!recovery.exists());
    }

    #[test]
    fn native_writer_relative_save_commits_and_stays_saved() {
        let filename = format!(
            "oxlsx_relative_{}.xlsx",
            SystemTime::now()
                .duration_since(UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        );
        let path = std::path::Path::new(&filename);
        let mut writer = super::native_writer::NativeWorkbookWriter::new();
        writer.save(path).unwrap();
        writer.save(path).unwrap();
        assert!(path.exists());
        let _ = fs::remove_file(path);
    }

    #[test]
    fn post_commit_directory_sync_failure_does_not_poison_saved_state() {
        let path = temp_path("oxlsx_post_commit_sync_failure.xlsx");
        let _ = fs::remove_file(&path);
        let mut writer = super::native_writer::NativeWorkbookWriter::new();
        super::package::inject_directory_sync_failure_once();
        writer.save(&path).unwrap();
        writer.save(&path).unwrap();
        assert!(path.exists());
        let _ = fs::remove_file(path);
    }

    #[test]
    fn assign_table_ids_avoids_verbatim_collision() {
        use crate::Table;
        use crate::table::RawTable;

        let mut ws = Worksheet::new("Sheet");
        // One verbatim (clean retained) table whose internal id is 5.
        ws.add_table(Table::new("Verbatim", "A1:B2")).unwrap();
        ws.tables[0].id = 5;
        ws.table_retention[0] = Some(RawTable {
            bytes: b"<table id=\"5\"/>".to_vec(),
            dirty: false,
        });
        // One model table (no retained bytes) that must avoid id 5.
        ws.add_table(Table::new("Fresh", "D1:E2")).unwrap();

        let ids = super::workbook::assign_table_ids(&[ws]);
        let sheet = &ids[0];
        assert_eq!(sheet.len(), 2);

        // Verbatim keeps its original id and is flagged verbatim.
        assert_eq!(sheet[0], (5, true));

        // Model table is allocated, distinct, and never collides with 5.
        let (model_id, is_verbatim) = sheet[1];
        assert!(!is_verbatim);
        assert_ne!(model_id, 5);
        assert_ne!(model_id, sheet[0].0, "ids must be unique workbook-wide");
    }

    fn temp_path(name: &str) -> std::path::PathBuf {
        let nanos = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .unwrap()
            .as_nanos();
        env::temp_dir().join(format!("{name}_{nanos}.xlsx"))
    }

    #[test]
    fn cell_sort_key_orders_column_and_row_coordinates() {
        assert_eq!(super::worksheet::cell_sort_key("A1"), (1, 1));
        assert_eq!(super::worksheet::cell_sort_key("Z1"), (1, 26));
        assert_eq!(super::worksheet::cell_sort_key("AA1"), (1, 27));
        assert_eq!(super::worksheet::cell_sort_key("B10"), (10, 2));
    }

    #[test]
    fn collect_styles_defaults_without_styled_cells() {
        let mut ws = Worksheet::new("Sheet");
        ws.set_cell("A1", "Hello");

        let collected = super::styles::collect_styles(&[ws], None, false).unwrap();

        assert_eq!(collected.fonts.len(), 1);
        assert_eq!(collected.fills.len(), 2);
        assert_eq!(collected.cell_xfs.len(), 1);
        assert!(collected.cell_style_ids.is_empty());
    }

    #[test]
    fn collect_styles_dedupes_repeated_font_styles() {
        let mut ws = Worksheet::new("Sheet");

        ws.set_cell_font(
            "A1",
            Font {
                bold: true,
                ..Default::default()
            },
        );
        ws.set_cell_font(
            "A2",
            Font {
                bold: true,
                ..Default::default()
            },
        );
        ws.set_cell_font(
            "A3",
            Font {
                bold: true,
                ..Default::default()
            },
        );

        let collected = super::styles::collect_styles(&[ws], None, false).unwrap();

        assert_eq!(collected.fonts.len(), 2);
        assert_eq!(collected.fills.len(), 2);
        assert_eq!(collected.cell_xfs.len(), 2);
        assert_eq!(collected.cell_style_ids.len(), 3);
    }

    #[test]
    fn collect_styles_adds_custom_fill_after_defaults() {
        let mut ws = Worksheet::new("Sheet");

        ws.set_cell_fill(
            "A1",
            Fill {
                pattern_type: "solid".to_string(),
                ..Default::default()
            },
        );

        let collected = super::styles::collect_styles(&[ws], None, false).unwrap();

        assert_eq!(collected.fills.len(), 3);
    }

    #[test]
    fn write_xlsx_writes_required_ooxml_parts_and_escapes_shared_strings() {
        let path = temp_path("oxlsx_writer_parts");
        let mut wb = Workbook::new();
        wb.active_mut().unwrap().set_cell("A1", "A&B<Z>");
        wb.create_sheet("Data").set_cell("B1", 42.0_f64);

        super::write_xlsx(&wb, &path, None).unwrap();

        let file = fs::File::open(&path).unwrap();
        let mut zip = ZipArchive::new(file).unwrap();

        let required_parts = [
            "[Content_Types].xml",
            "_rels/.rels",
            "xl/workbook.xml",
            "xl/_rels/workbook.xml.rels",
            "xl/styles.xml",
            "xl/sharedStrings.xml",
            "xl/worksheets/sheet1.xml",
            "xl/worksheets/sheet2.xml",
        ];
        for part in required_parts {
            assert!(zip.by_name(part).is_ok(), "missing part: {part}");
        }

        let mut shared_strings_xml = String::new();
        zip.by_name("xl/sharedStrings.xml")
            .unwrap()
            .read_to_string(&mut shared_strings_xml)
            .unwrap();
        assert!(shared_strings_xml.contains("A&amp;B&lt;Z&gt;"));

        fs::remove_file(path).ok();
    }

    #[test]
    fn write_xlsx_sorts_cells_and_skips_only_unstyled_blanks() {
        let path = temp_path("oxlsx_writer_sheet_order");
        let mut wb = Workbook::new();
        let ws = wb.active_mut().unwrap();
        ws.set_cell_font(
            "C3",
            Font {
                bold: true,
                ..Default::default()
            },
        );
        ws.set_cell("D3", crate::Value::Empty);
        ws.set_cell("B2", 2.0_f64);
        ws.set_cell("A1", 1.0_f64);

        super::write_xlsx(&wb, &path, None).unwrap();

        let file = fs::File::open(&path).unwrap();
        let mut zip = ZipArchive::new(file).unwrap();
        let mut sheet_xml = String::new();
        zip.by_name("xl/worksheets/sheet1.xml")
            .unwrap()
            .read_to_string(&mut sheet_xml)
            .unwrap();

        let a1 = sheet_xml.find("r=\"A1\"").unwrap();
        let b2 = sheet_xml.find("r=\"B2\"").unwrap();
        let c3 = sheet_xml.find(r#"<c r="C3" s="1"/>"#).unwrap();
        assert!(a1 < b2 && b2 < c3);
        assert!(!sheet_xml.contains("r=\"D3\""));

        fs::remove_file(path).ok();
    }

    #[test]
    fn write_xlsx_accepts_missing_source_path() {
        let path = temp_path("oxlsx_writer_no_source");
        let mut wb = Workbook::new();
        wb.active_mut().unwrap().set_cell("A1", "ok");

        super::write_xlsx(&wb, &path, None).unwrap();

        assert!(path.exists());
        fs::remove_file(path).ok();
    }

    #[test]
    fn write_xlsx_copies_unknown_entries_from_source_archive() {
        let path = temp_path("oxlsx_writer_copy_unknown");
        let wb = Workbook::open("samples/test.xlsx").unwrap();

        super::write_xlsx(&wb, &path, Some(std::path::Path::new("samples/test.xlsx"))).unwrap();

        let file = fs::File::open(&path).unwrap();
        let mut zip = ZipArchive::new(file).unwrap();

        assert!(zip.by_name("xl/theme/theme1.xml").is_ok());
        assert!(zip.by_name("docProps/app.xml").is_ok());

        fs::remove_file(path).ok();
    }

    #[test]
    fn write_xlsx_preserves_original_content_types_and_root_rels_when_source_present() {
        let path = temp_path("oxlsx_writer_preserve_root_parts");
        let wb = Workbook::open("samples/test.xlsx").unwrap();

        super::write_xlsx(&wb, &path, Some(std::path::Path::new("samples/test.xlsx"))).unwrap();

        let source_file = fs::File::open("samples/test.xlsx").unwrap();
        let mut source_zip = ZipArchive::new(source_file).unwrap();
        let mut source_content_types = Vec::new();
        source_zip
            .by_name("[Content_Types].xml")
            .unwrap()
            .read_to_end(&mut source_content_types)
            .unwrap();
        let mut source_root_rels = Vec::new();
        source_zip
            .by_name("_rels/.rels")
            .unwrap()
            .read_to_end(&mut source_root_rels)
            .unwrap();

        let output_file = fs::File::open(&path).unwrap();
        let mut output_zip = ZipArchive::new(output_file).unwrap();
        let mut output_content_types = Vec::new();
        output_zip
            .by_name("[Content_Types].xml")
            .unwrap()
            .read_to_end(&mut output_content_types)
            .unwrap();
        let mut output_root_rels = Vec::new();
        output_zip
            .by_name("_rels/.rels")
            .unwrap()
            .read_to_end(&mut output_root_rels)
            .unwrap();

        assert_eq!(output_content_types, source_content_types);
        assert_eq!(output_root_rels, source_root_rels);

        fs::remove_file(path).ok();
    }

    #[test]
    fn write_xlsx_preserves_source_styles_and_appends_new_xf() {
        let path = temp_path("oxlsx_writer_preserve_styles");
        let mut wb = Workbook::open("samples/test.xlsx").unwrap();
        let ws = wb.active_mut().unwrap();
        ws.set_cell("C1", 99.0_f64);
        ws.set_cell_font(
            "C1",
            Font {
                italic: true,
                ..Default::default()
            },
        );

        super::write_xlsx(&wb, &path, Some(std::path::Path::new("samples/test.xlsx"))).unwrap();

        let source_file = fs::File::open("samples/test.xlsx").unwrap();
        let mut source_zip = ZipArchive::new(source_file).unwrap();
        let mut source_styles_bytes = Vec::new();
        source_zip
            .by_name("xl/styles.xml")
            .unwrap()
            .read_to_end(&mut source_styles_bytes)
            .unwrap();
        let source_styles =
            StyleSheet::parse(BufReader::new(Cursor::new(source_styles_bytes))).unwrap();

        let output_file = fs::File::open(&path).unwrap();
        let mut output_zip = ZipArchive::new(output_file).unwrap();
        let mut output_styles_bytes = Vec::new();
        output_zip
            .by_name("xl/styles.xml")
            .unwrap()
            .read_to_end(&mut output_styles_bytes)
            .unwrap();
        let output_styles =
            StyleSheet::parse(BufReader::new(Cursor::new(output_styles_bytes))).unwrap();

        assert!(output_styles.cell_xfs.len() > source_styles.cell_xfs.len());
        assert_eq!(
            &output_styles.cell_xfs[..source_styles.cell_xfs.len()],
            &source_styles.cell_xfs[..]
        );

        fs::remove_file(path).ok();
    }

    #[test]
    fn rmw_preserves_xml_parts_source_entries_rids_and_style_indices() {
        let dir = tempfile::tempdir().unwrap();
        let output = dir.path().join("rmw_tables_totals.xlsx");
        let source = std::path::Path::new("samples/tables_totals.xlsx");

        let mut wb = Workbook::open(source).unwrap();
        wb.active_mut().unwrap().set_cell("Z99", " 001 ");
        super::write_xlsx(&wb, &output, Some(source)).unwrap();

        let read_entries = |p: &std::path::Path| -> std::collections::BTreeMap<String, Vec<u8>> {
            let mut archive = ZipArchive::new(fs::File::open(p).unwrap()).unwrap();
            let mut map = std::collections::BTreeMap::new();
            for i in 0..archive.len() {
                let mut entry = archive.by_index(i).unwrap();
                let mut bytes = Vec::new();
                entry.read_to_end(&mut bytes).unwrap();
                map.insert(entry.name().to_string(), bytes);
            }
            map
        };

        let src_entries = read_entries(source);
        let out_entries = read_entries(&output);

        // Byte-preserved source parts (theme, docProps, root rels, verbatim table XMLs).
        for preserved in [
            "_rels/.rels",
            "docProps/app.xml",
            "docProps/core.xml",
            "xl/theme/theme1.xml",
            "xl/tables/table1.xml",
            "xl/tables/table2.xml",
        ] {
            assert_eq!(
                out_entries.get(preserved),
                src_entries.get(preserved),
                "source entry {preserved} must be preserved byte-for-byte"
            );
        }

        // Writer-owned XML parts carry valid relationships, whitespace preservation, and style prefix.
        let sst = String::from_utf8(out_entries["xl/sharedStrings.xml"].clone()).unwrap();
        assert!(
            sst.contains(r#"<t xml:space="preserve"> 001 </t>"#),
            "{sst}"
        );

        let sheet_rels =
            String::from_utf8(out_entries["xl/worksheets/_rels/sheet1.xml.rels"].clone()).unwrap();
        assert!(sheet_rels.contains("table1.xml"), "{sheet_rels}");
        assert!(sheet_rels.contains("table2.xml"), "{sheet_rels}");

        let src_styles = StyleSheet::parse(Cursor::new(&src_entries["xl/styles.xml"])).unwrap();
        let out_styles = StyleSheet::parse(Cursor::new(&out_entries["xl/styles.xml"])).unwrap();
        assert_eq!(
            &out_styles.cell_xfs[..src_styles.cell_xfs.len()],
            &src_styles.cell_xfs[..]
        );
    }
}
