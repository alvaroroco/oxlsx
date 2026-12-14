use crate::OxlsxError;
use crate::xml::attr_value;
use quick_xml::Reader;
use quick_xml::events::Event;
use std::collections::HashMap;
use std::io::BufRead;

pub(crate) const VBA_PROJECT_REL_TYPE: &str =
    "http://schemas.microsoft.com/office/2006/relationships/vbaProject";

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SheetRef {
    pub name: String,
    pub zip_path: String,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(crate) enum SheetState {
    #[default]
    Visible,
    Hidden,
    VeryHidden,
}

struct SheetEntry {
    name: String,
    rel_id: String,
    state: SheetState,
}

pub(crate) struct SheetMetadata {
    pub reference: SheetRef,
    pub state: SheetState,
}

pub(crate) struct WorkbookMetadata {
    pub sheets: Vec<SheetMetadata>,
    pub active_index: usize,
    pub code_name: Option<String>,
    /// Relative target inside `xl/` (e.g. `"vbaProject.bin"`), if a `vbaProject`
    /// relationship is present in `xl/_rels/workbook.xml.rels`.
    pub vba_project_target: Option<String>,
}

pub fn parse_sheet_refs<R1: BufRead, R2: BufRead>(
    workbook_xml: R1,
    rels_xml: R2,
) -> Result<(Vec<SheetRef>, usize), OxlsxError> {
    let meta = parse_workbook_metadata(workbook_xml, rels_xml)?;
    Ok((
        meta.sheets.into_iter().map(|s| s.reference).collect(),
        meta.active_index,
    ))
}

pub(crate) fn parse_workbook_metadata<R1: BufRead, R2: BufRead>(
    workbook_xml: R1,
    rels_xml: R2,
) -> Result<WorkbookMetadata, OxlsxError> {
    let (sheet_entries, active_index, code_name) = parse_workbook(workbook_xml)?;
    let (rels, vba_project_target) = parse_rels(rels_xml)?;

    let mut sheets = Vec::with_capacity(sheet_entries.len());
    for SheetEntry {
        name,
        rel_id,
        state,
    } in sheet_entries
    {
        let zip_path = rels
            .get(&rel_id)
            .cloned()
            .ok_or_else(|| OxlsxError::MissingPart(format!("workbook relationship {rel_id}")))?;
        sheets.push(SheetMetadata {
            reference: SheetRef { name, zip_path },
            state,
        });
    }

    Ok(WorkbookMetadata {
        sheets,
        active_index,
        code_name,
        vba_project_target,
    })
}

fn parse_workbook<R: BufRead>(
    reader: R,
) -> Result<(Vec<SheetEntry>, usize, Option<String>), OxlsxError> {
    let mut xml = Reader::from_reader(reader);
    xml.config_mut().trim_text(true);

    let mut buf = Vec::new();
    let mut sheet_entries = Vec::new();
    let mut active_index = 0usize;
    let mut code_name = None;

    loop {
        match xml.read_event_into(&mut buf)? {
            Event::Start(e) | Event::Empty(e) => match e.local_name().as_ref() {
                b"workbookPr" => {
                    if let Some(value) = attr_value(&e, b"codeName")?
                        && !value.is_empty()
                    {
                        code_name = Some(value);
                    }
                }
                b"sheet" => {
                    let rel_id = attr_value(&e, b"r:id")?.or(attr_value(&e, b"id")?);
                    if let (Some(name), Some(rel_id)) = (attr_value(&e, b"name")?, rel_id) {
                        let state = match attr_value(&e, b"state")?.as_deref() {
                            Some("hidden") => SheetState::Hidden,
                            Some("veryHidden") => SheetState::VeryHidden,
                            _ => SheetState::Visible,
                        };
                        sheet_entries.push(SheetEntry {
                            name,
                            rel_id,
                            state,
                        });
                    }
                }
                b"workbookView" => {
                    if let Some(idx) =
                        attr_value(&e, b"activeTab")?.and_then(|s| s.parse::<usize>().ok())
                    {
                        active_index = idx;
                    }
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    Ok((sheet_entries, active_index, code_name))
}

fn parse_rels<R: BufRead>(
    reader: R,
) -> Result<(HashMap<String, String>, Option<String>), OxlsxError> {
    let mut xml = Reader::from_reader(reader);
    xml.config_mut().trim_text(true);

    let mut buf = Vec::new();
    let mut rels = HashMap::new();
    let mut vba_project_target = None;

    loop {
        match xml.read_event_into(&mut buf)? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"Relationship" => {
                let rel_type = attr_value(&e, b"Type")?;
                if rel_type.as_deref().is_some_and(|t| t.contains("worksheet"))
                    && let (Some(id), Some(target)) =
                        (attr_value(&e, b"Id")?, attr_value(&e, b"Target")?)
                {
                    rels.insert(id, normalize_target(&target));
                } else if rel_type.as_deref() == Some(VBA_PROJECT_REL_TYPE)
                    && let Some(target) = attr_value(&e, b"Target")?
                {
                    let relative = target
                        .strip_prefix("/xl/")
                        .or_else(|| target.strip_prefix("xl/"))
                        .unwrap_or(target.as_str())
                        .to_string();
                    vba_project_target = Some(relative);
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    Ok((rels, vba_project_target))
}

pub(crate) fn normalize_target(target: &str) -> String {
    if let Some(stripped) = target.strip_prefix('/') {
        return stripped.to_string();
    }

    if target.starts_with("xl/") {
        return target.to_string();
    }

    format!("xl/{target}")
}

#[cfg(test)]
mod tests {
    use super::{normalize_target, parse_sheet_refs};
    use std::io::Cursor;

    const WORKBOOK_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <bookViews>
    <workbookView activeTab="1"/>
  </bookViews>
  <sheets>
    <sheet name="Empleados" sheetId="1" r:id="rId1"/>
    <sheet name="Productos" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"#;

    const RELS_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet2.xml"/>
</Relationships>"#;

    #[test]
    fn parse_sheet_refs_resolves_order_names_paths_and_active_tab() {
        let (sheets, active_index) = parse_sheet_refs(
            Cursor::new(WORKBOOK_XML.as_bytes()),
            Cursor::new(RELS_XML.as_bytes()),
        )
        .unwrap();

        assert_eq!(active_index, 1);
        assert_eq!(sheets.len(), 2);
        assert_eq!(sheets[0].name, "Empleados");
        assert_eq!(sheets[1].name, "Productos");
        assert_eq!(sheets[0].zip_path, "xl/worksheets/sheet1.xml");
        assert_eq!(sheets[1].zip_path, "xl/worksheets/sheet2.xml");
    }

    #[test]
    fn normalize_target_prepends_xl_for_relative_paths() {
        assert_eq!(
            normalize_target("worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
    }

    #[test]
    fn normalize_target_strips_leading_slash_for_absolute_paths() {
        assert_eq!(
            normalize_target("/xl/worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
    }
}
