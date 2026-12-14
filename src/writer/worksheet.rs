use super::styles::CollectedStyles;
use super::xml::{write_empty, write_end, write_start, write_zip_entry, xml_writer_with_decl};
use crate::{Comment, ConditionalRule, Hyperlink, OxlsxError, Value, Worksheet};
use indexmap::IndexMap;
use quick_xml::Writer;
use quick_xml::events::{BytesText, Event};
use std::collections::HashMap;
use std::fs::File;
use zip::ZipWriter;
use zip::write::SimpleFileOptions;

/// Relationship references that influence the sheet XML body: the legacy VML
/// drawing rId (for comments), the table part rIds (for `<tableParts>`), and
/// resolved hyperlinks (for `<hyperlinks>`).
pub(super) struct SheetRelRefs<'a> {
    pub legacy_drawing_rid: Option<&'a str>,
    pub table_rids: &'a [String],
    pub hyperlinks: &'a [HyperlinkRef<'a>],
}

/// A single `<hyperlink>` to emit, in document order. External links carry a
/// resolved `rel_id` (`r:id`); internal `location`-only links carry `None`.
pub(super) struct HyperlinkRef<'a> {
    pub reference: &'a str,
    pub hyperlink: &'a Hyperlink,
    pub rel_id: Option<&'a str>,
}

// Returns (row, col) for sorting cells in sheet XML.
pub(crate) fn cell_sort_key(reference: &str) -> (u32, u32) {
    let mut col = 0_u32;
    let mut row_text = String::new();

    for ch in reference.chars() {
        if ch.is_ascii_alphabetic() {
            let upper = ch.to_ascii_uppercase() as u32;
            col = col * 26 + (upper - 'A' as u32 + 1);
        } else if ch.is_ascii_digit() {
            row_text.push(ch);
        }
    }

    let row = row_text.parse::<u32>().unwrap_or(0);
    (row, col)
}

pub(super) fn has_comments(ws: &Worksheet) -> bool {
    ws.cells().values().any(|cell| cell.comment().is_some())
}

pub(super) fn write_sheet_xml(
    zip: &mut ZipWriter<File>,
    options: SimpleFileOptions,
    ws: &Worksheet,
    sheet_idx: usize,
    collected: &CollectedStyles,
    shared_strings: &IndexMap<String, usize>,
    rel_refs: &SheetRelRefs<'_>,
) -> Result<(), OxlsxError> {
    let style_ids = &collected.cell_style_ids;
    let cf_dxf_ids = &collected.rule_dxf_ids;
    let SheetRelRefs {
        legacy_drawing_rid,
        table_rids,
        hyperlinks,
    } = *rel_refs;
    let mut xml = xml_writer_with_decl()?;
    let mut worksheet_attrs = vec![(
        "xmlns",
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    )];
    let needs_rel_namespace = legacy_drawing_rid.is_some()
        || !table_rids.is_empty()
        || hyperlinks.iter().any(|link| link.rel_id.is_some());
    if needs_rel_namespace {
        worksheet_attrs.push((
            "xmlns:r",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        ));
    }
    write_start(&mut xml, "worksheet", worksheet_attrs.as_slice())?;

    if let Some(coord) = ws.freeze_panes() {
        write_freeze_panes_view(&mut xml, coord)?;
    }

    if !ws.column_widths.is_empty() {
        write_start(&mut xml, "cols", &[])?;

        let mut ordered_cols = ws
            .column_widths
            .iter()
            .map(|(col, width)| (*col, *width))
            .collect::<Vec<_>>();
        ordered_cols.sort_by_key(|(col, _)| *col);

        for (col, width) in ordered_cols {
            let col_str = col.to_string();
            let width_str = width.to_string();
            write_empty(
                &mut xml,
                "col",
                &[
                    ("min", col_str.as_str()),
                    ("max", col_str.as_str()),
                    ("width", width_str.as_str()),
                    ("customWidth", "1"),
                ],
            )?;
        }

        write_end(&mut xml, "cols")?;
    }

    write_start(&mut xml, "sheetData", &[])?;

    let mut row_cells = HashMap::new();
    for (reference, cell) in ws.cells() {
        // A newly applied fill or font can style a blank whose original style was 0.
        let mut style_id = cell.style_id().as_usize() as u32;
        if !style_ids.is_empty()
            && let Some(&id) = style_ids.get(&(sheet_idx, reference.clone()))
        {
            style_id = id;
        }
        if style_id == 0 && matches!(cell.value(), Value::Empty) {
            continue;
        }

        let (row, col) = cell_sort_key(reference);
        row_cells.entry(row).or_insert_with(Vec::new).push((
            col,
            reference.as_str(),
            style_id,
            cell.value(),
        ));
    }

    let mut rows_to_write = row_cells.keys().copied().collect::<Vec<_>>();
    for row in ws.row_heights.keys() {
        if !rows_to_write.contains(row) {
            rows_to_write.push(*row);
        }
    }
    rows_to_write.sort_unstable();

    for row in rows_to_write {
        let row_attr = row.to_string();
        let height_value = ws.row_heights.get(&row).map(|height| height.to_string());

        if let Some(height_value) = height_value.as_deref() {
            write_start(
                &mut xml,
                "row",
                &[
                    ("r", row_attr.as_str()),
                    ("ht", height_value),
                    ("customHeight", "1"),
                ],
            )?;
        } else {
            write_start(&mut xml, "row", &[("r", row_attr.as_str())])?;
        }

        if let Some(cells) = row_cells.get_mut(&row) {
            cells.sort_by_key(|(col, ..)| *col);
            for &(_, reference, style_id, value) in cells.iter() {
                write_cell(&mut xml, reference, style_id, value, shared_strings)?;
            }
        }

        write_end(&mut xml, "row")?;
    }

    write_end(&mut xml, "sheetData")?;

    // Sheet-level `<autoFilter>` MUST follow `</sheetData>` and precede
    // `<mergeCells>` per CT_Worksheet child ordering, or Excel flags the file
    // for repair. This is the worksheet-scoped filter, independent of any
    // table's own `<autoFilter>` (which lives in `tableN.xml`).
    if let Some(range_ref) = ws.auto_filter() {
        write_empty(&mut xml, "autoFilter", &[("ref", range_ref)])?;
    }

    if !ws.merged_cells.is_empty() {
        let count = ws.merged_cells.len().to_string();
        write_start(&mut xml, "mergeCells", &[("count", count.as_str())])?;
        for range_ref in &ws.merged_cells {
            write_empty(&mut xml, "mergeCell", &[("ref", range_ref.as_str())])?;
        }
        write_end(&mut xml, "mergeCells")?;
    }

    // `<conditionalFormatting>` MUST follow `<mergeCells>` (and precede
    // `<hyperlinks>`) per CT_Worksheet ordering. Each block emits its `sqref`
    // and its `<cfRule>` children; modeled rules resolve their `dxfId` from the
    // collected registry, unmodeled rules re-emit their captured XML verbatim.
    for (cf_idx, block) in ws.conditional_formatting().iter().enumerate() {
        write_start(
            &mut xml,
            "conditionalFormatting",
            &[("sqref", block.sqref.as_str())],
        )?;
        for (rule_idx, rule) in block.rules.iter().enumerate() {
            let dxf_id = cf_dxf_ids.get(&(sheet_idx, cf_idx, rule_idx)).copied();
            write_cf_rule(&mut xml, rule, dxf_id)?;
        }
        write_end(&mut xml, "conditionalFormatting")?;
    }

    // `<hyperlinks>` MUST follow `<mergeCells>` and precede `<pageMargins>` /
    // `<legacyDrawing>` per CT_Worksheet ordering, or Excel flags the file for
    // repair.
    if !hyperlinks.is_empty() {
        write_start(&mut xml, "hyperlinks", &[])?;
        for link in hyperlinks {
            let mut attrs: Vec<(&str, &str)> = vec![("ref", link.reference)];
            if let Some(rel_id) = link.rel_id {
                attrs.push(("r:id", rel_id));
            }
            if let Some(location) = link.hyperlink.location.as_deref() {
                attrs.push(("location", location));
            }
            if let Some(tooltip) = link.hyperlink.tooltip.as_deref() {
                attrs.push(("tooltip", tooltip));
            }
            if let Some(display) = link.hyperlink.display.as_deref() {
                attrs.push(("display", display));
            }
            write_empty(&mut xml, "hyperlink", &attrs)?;
        }
        write_end(&mut xml, "hyperlinks")?;
    }

    if let Some(rel_id) = legacy_drawing_rid {
        write_empty(&mut xml, "legacyDrawing", &[("r:id", rel_id)])?;
    }

    // `<tableParts>` MUST be the last child of `<worksheet>` (after legacyDrawing
    // per the OOXML schema), or Excel flags the file for repair.
    if !table_rids.is_empty() {
        let count = table_rids.len().to_string();
        write_start(&mut xml, "tableParts", &[("count", count.as_str())])?;
        for rid in table_rids {
            write_empty(&mut xml, "tablePart", &[("r:id", rid.as_str())])?;
        }
        write_end(&mut xml, "tableParts")?;
    }

    write_end(&mut xml, "worksheet")?;
    let part = format!("xl/worksheets/sheet{}.xml", sheet_idx + 1);
    write_zip_entry(zip, options, part.as_str(), xml.into_inner())
}

/// Serialize one conditional-formatting `<cfRule>`.
///
/// Attribute order matches openpyxl exactly: `type, priority, [operator],
/// [dxfId], [stopIfTrue="1"]`, followed by any preserved unmodeled attributes.
/// `<formula>` children are XML-escaped; captured unmodeled child XML (e.g. a
/// `<colorScale>`) is written back verbatim.
fn write_cf_rule(
    xml: &mut Writer<Vec<u8>>,
    rule: &ConditionalRule,
    dxf_id: Option<u32>,
) -> Result<(), OxlsxError> {
    let priority = rule.priority.unwrap_or(1).to_string();
    let mut attrs: Vec<(&str, String)> =
        vec![("type", rule.type_ext.clone()), ("priority", priority)];
    if let Some(operator) = &rule.operator {
        attrs.push(("operator", operator.clone()));
    }
    if let Some(dxf_id) = dxf_id {
        attrs.push(("dxfId", dxf_id.to_string()));
    }
    if rule.stop_if_true {
        attrs.push(("stopIfTrue", "1".to_string()));
    }
    for (key, value) in &rule.unmodeled_attrs {
        attrs.push((key.as_str(), value.clone()));
    }

    let attr_refs = attrs
        .iter()
        .map(|(key, value)| (*key, value.as_str()))
        .collect::<Vec<_>>();
    write_start(xml, "cfRule", attr_refs.as_slice())?;

    for formula in &rule.formulas {
        write_start(xml, "formula", &[])?;
        xml.write_event(Event::Text(BytesText::new(formula)))?;
        write_end(xml, "formula")?;
    }

    // Re-emit any captured unmodeled child subtree (e.g. `<colorScale>`)
    // verbatim. `BytesText` would escape it, so write the raw bytes directly.
    if !rule.unmodeled_children.is_empty() {
        xml.get_mut()
            .extend_from_slice(rule.unmodeled_children.as_bytes());
    }

    write_end(xml, "cfRule")
}

fn write_freeze_panes_view(xml: &mut Writer<Vec<u8>>, coord: &str) -> Result<(), OxlsxError> {
    let Some((row, col)) = parse_a1_coord(coord) else {
        return Ok(());
    };

    let x_split = col.saturating_sub(1);
    let y_split = row.saturating_sub(1);
    if x_split == 0 && y_split == 0 {
        return Ok(());
    }

    write_start(xml, "sheetViews", &[])?;
    write_start(xml, "sheetView", &[("workbookViewId", "0")])?;

    let active_pane = if x_split > 0 && y_split > 0 {
        "bottomRight"
    } else if y_split > 0 {
        "bottomLeft"
    } else {
        "topRight"
    };

    let mut pane_attrs = vec![
        ("topLeftCell", coord.to_string()),
        ("activePane", active_pane.to_string()),
        ("state", "frozen".to_string()),
    ];
    if x_split > 0 {
        pane_attrs.push(("xSplit", x_split.to_string()));
    }
    if y_split > 0 {
        pane_attrs.push(("ySplit", y_split.to_string()));
    }

    let pane_ref = pane_attrs
        .iter()
        .map(|(k, v)| (*k, v.as_str()))
        .collect::<Vec<_>>();
    write_empty(xml, "pane", pane_ref.as_slice())?;

    if x_split > 0 && y_split > 0 {
        write_empty(xml, "selection", &[("pane", "topRight")])?;
        write_empty(xml, "selection", &[("pane", "bottomLeft")])?;
        write_empty(
            xml,
            "selection",
            &[
                ("pane", "bottomRight"),
                ("activeCell", coord),
                ("sqref", coord),
            ],
        )?;
    } else {
        write_empty(
            xml,
            "selection",
            &[
                ("pane", active_pane),
                ("activeCell", coord),
                ("sqref", coord),
            ],
        )?;
    }

    write_end(xml, "sheetView")?;
    write_end(xml, "sheetViews")
}

fn parse_a1_coord(reference: &str) -> Option<(u32, u32)> {
    let mut col = 0_u32;
    let mut row_text = String::new();

    for ch in reference.chars() {
        if ch.is_ascii_alphabetic() {
            let upper = ch.to_ascii_uppercase() as u32;
            col = col * 26 + (upper - 'A' as u32 + 1);
        } else if ch.is_ascii_digit() {
            row_text.push(ch);
        }
    }

    let row = row_text.parse::<u32>().ok()?;
    if row == 0 || col == 0 {
        return None;
    }

    Some((row, col))
}

fn sorted_comments(ws: &Worksheet) -> Vec<(&str, &Comment)> {
    let mut comments = ws
        .cells()
        .iter()
        .filter_map(|(reference, cell)| cell.comment().map(|comment| (reference.as_str(), comment)))
        .collect::<Vec<_>>();
    comments.sort_by_key(|(reference, _)| cell_sort_key(reference));
    comments
}

pub(super) fn write_comments_xml(
    zip: &mut ZipWriter<File>,
    options: SimpleFileOptions,
    ws: &Worksheet,
    sheet_idx: usize,
) -> Result<(), OxlsxError> {
    let comments = sorted_comments(ws);
    if comments.is_empty() {
        return Ok(());
    }

    let mut authors = Vec::<String>::new();
    let mut author_ids = HashMap::<String, usize>::new();
    for (_, comment) in &comments {
        if !author_ids.contains_key(comment.author.as_str()) {
            let id = authors.len();
            authors.push(comment.author.clone());
            author_ids.insert(comment.author.clone(), id);
        }
    }

    let mut xml = xml_writer_with_decl()?;
    write_start(
        &mut xml,
        "comments",
        &[(
            "xmlns",
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        )],
    )?;

    write_start(&mut xml, "authors", &[])?;
    for author in &authors {
        write_start(&mut xml, "author", &[])?;
        xml.write_event(Event::Text(BytesText::new(author)))?;
        write_end(&mut xml, "author")?;
    }
    write_end(&mut xml, "authors")?;

    write_start(&mut xml, "commentList", &[])?;
    for (reference, comment) in comments {
        let author_id = author_ids
            .get(comment.author.as_str())
            .copied()
            .unwrap_or(0)
            .to_string();
        write_start(
            &mut xml,
            "comment",
            &[("ref", reference), ("authorId", author_id.as_str())],
        )?;
        write_start(&mut xml, "text", &[])?;
        write_start(&mut xml, "t", &[])?;
        xml.write_event(Event::Text(BytesText::new(comment.text.as_str())))?;
        write_end(&mut xml, "t")?;
        write_end(&mut xml, "text")?;
        write_end(&mut xml, "comment")?;
    }
    write_end(&mut xml, "commentList")?;
    write_end(&mut xml, "comments")?;

    let part = format!("xl/comments{sheet_idx}.xml");
    write_zip_entry(zip, options, part.as_str(), xml.into_inner())
}

pub(super) fn write_vml_drawing(
    zip: &mut ZipWriter<File>,
    options: SimpleFileOptions,
    ws: &Worksheet,
    sheet_idx: usize,
) -> Result<(), OxlsxError> {
    let comments = sorted_comments(ws);
    if comments.is_empty() {
        return Ok(());
    }

    let mut shapes = String::new();
    for (idx, (reference, _)) in comments.iter().enumerate() {
        let (row, col) = cell_sort_key(reference);
        shapes.push_str(
            format!(
                r##"<v:shape id="_x0000_s{}" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:5pt;width:104pt;height:64pt;z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>1, 15, 0, 2, 3, 15, 4, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{}</x:Row><x:Column>{}</x:Column></x:ClientData></v:shape>"##,
                1024 + idx,
                row.saturating_sub(1),
                col.saturating_sub(1)
            )
            .as_str(),
        );
    }

    let xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xml xmlns:v="urn:schemas-microsoft-com:vml"
     xmlns:o="urn:schemas-microsoft-com:office:office"
     xmlns:x="urn:schemas-microsoft-com:office:excel">
  <o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>
  <v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">
    <v:stroke joinstyle="miter"/>
    <v:path gradientshapeok="t" o:connecttype="rect"/>
  </v:shapetype>
  {shapes}
</xml>"#
    );

    let part = format!("xl/drawings/vmlDrawing{sheet_idx}.vml");
    write_zip_entry(zip, options, part.as_str(), xml.into_bytes())
}

fn write_cell(
    xml: &mut Writer<Vec<u8>>,
    reference: &str,
    style_id: u32,
    value: &Value,
    shared_strings: &IndexMap<String, usize>,
) -> Result<(), OxlsxError> {
    let style_str = style_id.to_string();
    let mut base = vec![("r", reference), ("s", style_str.as_str())];

    match value {
        Value::String(text) => {
            let Some(index) = shared_strings.get(text) else {
                return Ok(());
            };
            let index = index.to_string();

            base.push(("t", "s"));
            write_start(xml, "c", &base)?;
            write_start(xml, "v", &[])?;
            xml.write_event(Event::Text(BytesText::new(index.as_str())))?;
            write_end(xml, "v")?;
            write_end(xml, "c")?;
        }
        Value::Number(n) => {
            write_start(xml, "c", &base)?;
            write_start(xml, "v", &[])?;
            let value = n.to_string();
            xml.write_event(Event::Text(BytesText::new(&value)))?;
            write_end(xml, "v")?;
            write_end(xml, "c")?;
        }
        Value::Bool(b) => {
            base.push(("t", "b"));
            write_start(xml, "c", &base)?;
            write_start(xml, "v", &[])?;
            let value = if *b { "1" } else { "0" };
            xml.write_event(Event::Text(BytesText::new(value)))?;
            write_end(xml, "v")?;
            write_end(xml, "c")?;
        }
        Value::Date(_) | Value::DateTime(_) | Value::Time(_) | Value::Duration(_) => {
            write_start(xml, "c", &base)?;
            write_start(xml, "v", &[])?;
            let value = crate::temporal::to_excel_serial(value)?.to_string();
            xml.write_event(Event::Text(BytesText::new(&value)))?;
            write_end(xml, "v")?;
            write_end(xml, "c")?;
        }
        Value::Formula(formula) => {
            write_start(xml, "c", &base)?;
            write_start(xml, "f", &[])?;
            xml.write_event(Event::Text(BytesText::new(formula)))?;
            write_end(xml, "f")?;
            write_end(xml, "c")?;
        }
        Value::Empty => write_empty(xml, "c", &base)?,
    }

    Ok(())
}
