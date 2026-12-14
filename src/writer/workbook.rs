use super::xml::{write_empty, write_end, write_start, write_zip_entry, xml_writer_with_decl};
use crate::workbook_rels::{SheetState, VBA_PROJECT_REL_TYPE};
use crate::{OxlsxError, Value, Workbook, Worksheet, defined_names};
use indexmap::IndexMap;
use quick_xml::events::{BytesStart, BytesText, Event};
use std::collections::HashSet;
use std::fs::File;
use zip::ZipWriter;
use zip::write::SimpleFileOptions;

pub(super) fn collect_shared_strings(sheets: &[Worksheet]) -> IndexMap<String, usize> {
    let mut shared_strings = IndexMap::new();

    for sheet in sheets {
        for cell in sheet.cells().values() {
            if let Value::String(text) = cell.value() {
                let next_index = shared_strings.len();
                shared_strings.entry(text.clone()).or_insert(next_index);
            }
        }
    }

    shared_strings
}

/// Return `Err` if two tables anywhere in the workbook share a `display_name` (case-insensitive).
pub(super) fn ensure_unique_table_display_names(sheets: &[Worksheet]) -> Result<(), OxlsxError> {
    let mut seen = HashSet::new();
    for ws in sheets {
        for table in ws.tables() {
            // FIX 6: Case-insensitive comparison (Excel requirement).
            let lower = table.display_name.to_ascii_lowercase();
            if !seen.insert(lower) {
                return Err(OxlsxError::DuplicateTableName(table.display_name.clone()));
            }
        }
    }
    Ok(())
}

/// Allocate the internal `<table id>` for every table, workbook-wide.
///
/// Clean retained (verbatim) tables keep their original parsed id — the writer
/// re-emits their bytes untouched, so the id baked into those bytes must be
/// honored. Model-path tables (dirty or freshly added) receive newly allocated
/// ids that avoid every verbatim id, preserving workbook-wide uniqueness.
///
/// `result[sheet_idx][table_idx]` is `(assigned_id, is_verbatim)` in declared
/// table order. The id is independent of the part-filename sequence.
pub(super) fn assign_table_ids(sheets: &[Worksheet]) -> Vec<Vec<(u32, bool)>> {
    // Verbatim ids are fixed (baked into retained bytes); reserve them all
    // before allocating ids for model-path tables.
    let mut used: HashSet<u32> = HashSet::new();
    for ws in sheets {
        for (idx, table) in ws.tables().iter().enumerate() {
            if is_clean_retained(ws, idx) {
                used.insert(table.id);
            }
        }
    }

    let mut next_free = 1u32;
    sheets
        .iter()
        .map(|ws| {
            ws.tables()
                .iter()
                .enumerate()
                .map(|(idx, table)| {
                    if is_clean_retained(ws, idx) {
                        // Verbatim: keep the original id from the retained bytes
                        // (already parsed into `table.id` at read time).
                        (table.id, true)
                    } else {
                        while used.contains(&next_free) {
                            next_free += 1;
                        }
                        let id = next_free;
                        used.insert(id);
                        next_free += 1;
                        (id, false)
                    }
                })
                .collect()
        })
        .collect()
}

/// Whether the table at `idx` has retained source bytes AND is not dirty, i.e.
/// it should be re-emitted verbatim rather than serialized from the model.
fn is_clean_retained(ws: &Worksheet, idx: usize) -> bool {
    matches!(ws.table_retention.get(idx), Some(Some(raw)) if !raw.dirty)
}

pub(super) fn write_workbook_xml(
    zip: &mut ZipWriter<File>,
    options: SimpleFileOptions,
    wb: &Workbook,
) -> Result<(), OxlsxError> {
    let mut xml = xml_writer_with_decl()?;
    write_start(
        &mut xml,
        "workbook",
        &[
            (
                "xmlns",
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
            ),
            (
                "xmlns:r",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            ),
        ],
    )?;

    if wb.keep_vba
        && let Some(code_name) = wb.workbook_code_name.as_deref()
    {
        write_empty(&mut xml, "workbookPr", &[("codeName", code_name)])?;
    }

    write_start(&mut xml, "bookViews", &[])?;
    write_empty(
        &mut xml,
        "workbookView",
        &[("activeTab", &wb.active_index.to_string())],
    )?;
    write_end(&mut xml, "bookViews")?;

    write_start(&mut xml, "sheets", &[])?;
    for (idx, ws) in wb.worksheets().iter().enumerate() {
        let sheet_id = (idx + 1).to_string();
        let rid = format!("rId{}", idx + 2);
        let mut sheet = BytesStart::new("sheet");
        sheet.push_attribute(("name", ws.title()));
        sheet.push_attribute(("sheetId", sheet_id.as_str()));
        sheet.push_attribute(("r:id", rid.as_str()));
        match ws.state {
            SheetState::Visible => {}
            SheetState::Hidden => sheet.push_attribute(("state", "hidden")),
            SheetState::VeryHidden => sheet.push_attribute(("state", "veryHidden")),
        }
        xml.write_event(Event::Empty(sheet))?;
    }
    write_end(&mut xml, "sheets")?;
    defined_names::write_defined_names_block(
        &mut xml,
        wb.worksheets(),
        wb.defined_names(),
        &wb.extra_defined_names,
    )?;
    write_empty(&mut xml, "calcPr", &[("fullCalcOnLoad", "1")])?;
    write_end(&mut xml, "workbook")?;
    write_zip_entry(zip, options, "xl/workbook.xml", xml.into_inner())
}

pub(super) fn write_workbook_rels(
    zip: &mut ZipWriter<File>,
    options: SimpleFileOptions,
    sheet_count: usize,
    has_shared_strings: bool,
    vba_project_target: Option<&str>,
) -> Result<(), OxlsxError> {
    let mut xml = xml_writer_with_decl()?;
    write_start(
        &mut xml,
        "Relationships",
        &[(
            "xmlns",
            "http://schemas.openxmlformats.org/package/2006/relationships",
        )],
    )?;
    write_empty(
        &mut xml,
        "Relationship",
        &[
            ("Id", "rId1"),
            (
                "Type",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
            ),
            ("Target", "styles.xml"),
        ],
    )?;
    for i in 1..=sheet_count {
        let rid = format!("rId{}", i + 1);
        let target = format!("worksheets/sheet{i}.xml");
        write_empty(
            &mut xml,
            "Relationship",
            &[
                ("Id", rid.as_str()),
                (
                    "Type",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                ),
                ("Target", target.as_str()),
            ],
        )?;
    }
    let mut next_rid = sheet_count + 2;
    if has_shared_strings {
        let rid = format!("rId{next_rid}");
        next_rid += 1;
        write_empty(
            &mut xml,
            "Relationship",
            &[
                ("Id", rid.as_str()),
                (
                    "Type",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
                ),
                ("Target", "sharedStrings.xml"),
            ],
        )?;
    }
    if let Some(target) = vba_project_target {
        let rid = format!("rId{next_rid}");
        write_empty(
            &mut xml,
            "Relationship",
            &[
                ("Id", rid.as_str()),
                ("Type", VBA_PROJECT_REL_TYPE),
                ("Target", target),
            ],
        )?;
    }
    write_end(&mut xml, "Relationships")?;
    write_zip_entry(zip, options, "xl/_rels/workbook.xml.rels", xml.into_inner())
}

fn needs_xml_space_preserve(value: &str) -> bool {
    value.starts_with(char::is_whitespace) || value.ends_with(char::is_whitespace)
}

pub(super) fn write_shared_strings_xml(
    zip: &mut ZipWriter<File>,
    options: SimpleFileOptions,
    shared_strings: &IndexMap<String, usize>,
) -> Result<(), OxlsxError> {
    let mut xml = xml_writer_with_decl()?;
    let count = shared_strings.len().to_string();
    write_start(
        &mut xml,
        "sst",
        &[
            (
                "xmlns",
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
            ),
            ("count", count.as_str()),
            ("uniqueCount", count.as_str()),
        ],
    )?;

    for value in shared_strings.keys() {
        write_start(&mut xml, "si", &[])?;
        let attrs: &[(&str, &str)] = if needs_xml_space_preserve(value) {
            &[("xml:space", "preserve")]
        } else {
            &[]
        };
        write_start(&mut xml, "t", attrs)?;
        xml.write_event(Event::Text(BytesText::new(value)))?;
        write_end(&mut xml, "t")?;
        write_end(&mut xml, "si")?;
    }

    write_end(&mut xml, "sst")?;
    write_zip_entry(zip, options, "xl/sharedStrings.xml", xml.into_inner())
}
