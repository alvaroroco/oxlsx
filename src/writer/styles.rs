use super::xml::{write_empty, write_end, write_start, write_zip_entry, xml_writer_with_decl};
use crate::styles::CellXf;
use crate::{Color, Dxf, Fill, Font, OxlsxError, StyleSheet, Worksheet};
use quick_xml::Writer;
use std::collections::HashMap;
use std::fs::File;
use zip::ZipWriter;
use zip::write::SimpleFileOptions;

pub(crate) struct CollectedStyles {
    pub fonts: Vec<Font>,
    pub fills: Vec<Fill>,
    pub cell_xfs: Vec<CellXf>,
    pub num_fmts: Vec<(u32, String)>,
    pub dxfs: Vec<Dxf>,
    pub cell_style_ids: HashMap<(usize, String), u32>,
    /// `(sheet_idx, cf_block_idx, rule_idx)` → resolved `dxfId` for every
    /// conditional-formatting rule that carries a differential format.
    pub rule_dxf_ids: HashMap<(usize, usize, usize), u32>,
}

pub(crate) fn collect_styles(
    sheets: &[Worksheet],
    original: Option<&StyleSheet>,
    preserve_original: bool,
) -> Result<CollectedStyles, OxlsxError> {
    let styled_cells = sheets
        .iter()
        .map(|sheet| sheet.cells().len())
        .sum::<usize>();

    let (mut fonts, mut fills, mut cell_xfs, mut num_fmts) =
        if preserve_original && let Some(source) = original {
            (
                source.fonts.clone(),
                source.fills.clone(),
                source.cell_xfs.clone(),
                source.num_fmts_vec(),
            )
        } else {
            (
                vec![Font::default()],
                vec![Fill::none(), Fill::gray125()],
                vec![CellXf {
                    font_id: 0,
                    fill_id: 0,
                    num_fmt_id: 0,
                }],
                Vec::new(),
            )
        };

    if fonts.capacity() < fonts.len() + styled_cells {
        fonts.reserve(styled_cells);
    }
    if fills.capacity() < fills.len() + styled_cells {
        fills.reserve(styled_cells);
    }
    if cell_xfs.capacity() < cell_xfs.len() + styled_cells {
        cell_xfs.reserve(styled_cells);
    }

    let mut cell_style_ids = HashMap::with_capacity(styled_cells);

    for (sheet_idx, sheet) in sheets.iter().enumerate() {
        for (reference, cell) in sheet.cells() {
            if cell.write_font.is_none()
                && cell.write_fill.is_none()
                && cell.write_number_format.is_none()
            {
                continue;
            }

            let base_xf = cell_xfs
                .get(cell.style_id().as_usize())
                .cloned()
                .unwrap_or(CellXf {
                    font_id: 0,
                    fill_id: 0,
                    num_fmt_id: 0,
                });

            let font = match &cell.write_font {
                Some(font) => font.clone(),
                None => fonts
                    .get(base_xf.font_id as usize)
                    .cloned()
                    .unwrap_or_default(),
            };
            let fill = match &cell.write_fill {
                Some(fill) => fill.clone(),
                None => fills
                    .get(base_xf.fill_id as usize)
                    .cloned()
                    .unwrap_or_else(Fill::none),
            };
            let num_fmt_id = match &cell.write_number_format {
                Some(fmt) if fmt.eq_ignore_ascii_case("General") => 0,
                Some(fmt) => find_or_push_num_fmt(&mut num_fmts, fmt)?,
                None => base_xf.num_fmt_id,
            };

            let font_idx = find_or_push(&mut fonts, font) as u32;
            let fill_idx = find_or_push(&mut fills, fill) as u32;
            let style_id = find_or_push(
                &mut cell_xfs,
                CellXf {
                    font_id: font_idx,
                    fill_id: fill_idx,
                    num_fmt_id,
                },
            ) as u32;

            cell_style_ids.insert((sheet_idx, reference.clone()), style_id);
        }
    }

    for (sheet_idx, sheet) in sheets.iter().enumerate() {
        for (reference, cell) in sheet.cells() {
            if cell.write_number_format.is_some() {
                continue;
            }
            let Some(kind) = crate::temporal::value_kind(cell.value()) else {
                continue;
            };

            let style_key = (sheet_idx, reference.clone());
            let existing_style_id = cell_style_ids
                .get(&style_key)
                .copied()
                .unwrap_or(cell.style_id().as_usize() as u32);

            let existing_xf = cell_xfs
                .get(existing_style_id as usize)
                .cloned()
                .unwrap_or(CellXf {
                    font_id: 0,
                    fill_id: 0,
                    num_fmt_id: 0,
                });

            if preserve_original && existing_xf.num_fmt_id != 0 {
                continue;
            }

            let num_fmt_id = find_or_push_num_fmt(&mut num_fmts, kind.default_format())?;

            let style_id = find_or_push(
                &mut cell_xfs,
                CellXf {
                    font_id: existing_xf.font_id,
                    fill_id: existing_xf.fill_id,
                    num_fmt_id,
                },
            ) as u32;
            cell_style_ids.insert(style_key, style_id);
        }
    }

    // Seed the dxf registry from the source on RMW so conditional-formatting
    // differential formats survive a re-save. Fresh workbooks start empty; the
    // empty registry gates `<dxfs>` emission off entirely (byte-identical
    // styles.xml for all no-CF files).
    let mut dxfs = if preserve_original {
        original
            .map(|source| source.dxfs.clone())
            .unwrap_or_default()
    } else {
        Vec::new()
    };

    // Register each conditional-formatting rule's differential format. Modeled
    // rules find-or-push their `Dxf` (deduping, and on RMW mapping back to the
    // already-seeded source index). Rules parsed without a `Dxf` but with a
    // source `dxfId` keep that id. Unmodeled rules (e.g. colorScale) get none.
    let mut rule_dxf_ids = HashMap::new();
    for (sheet_idx, sheet) in sheets.iter().enumerate() {
        for (cf_idx, block) in sheet.conditional_formatting().iter().enumerate() {
            for (rule_idx, rule) in block.rules.iter().enumerate() {
                let dxf_id = if let Some(dxf) = &rule.dxf {
                    Some(find_or_push(&mut dxfs, dxf.clone()) as u32)
                } else {
                    rule.dxf_id
                };
                if let Some(dxf_id) = dxf_id {
                    rule_dxf_ids.insert((sheet_idx, cf_idx, rule_idx), dxf_id);
                }
            }
        }
    }

    num_fmts.sort_by_key(|(id, _)| *id);

    Ok(CollectedStyles {
        fonts,
        fills,
        cell_xfs,
        num_fmts,
        dxfs,
        cell_style_ids,
        rule_dxf_ids,
    })
}

fn find_or_push<T: PartialEq>(items: &mut Vec<T>, value: T) -> usize {
    if let Some(idx) = items.iter().position(|item| item == &value) {
        idx
    } else {
        items.push(value);
        items.len() - 1
    }
}

pub(super) fn find_or_push_num_fmt(
    num_fmts: &mut Vec<(u32, String)>,
    format: &str,
) -> Result<u32, OxlsxError> {
    if let Some((id, _)) = num_fmts.iter().find(|(_, existing)| existing == format) {
        return Ok(*id);
    }
    let next = num_fmts
        .iter()
        .map(|(id, _)| *id)
        .max()
        .unwrap_or(163)
        .max(163)
        .checked_add(1)
        .ok_or_else(|| OxlsxError::InvalidFormat("number format ID space exhausted".to_string()))?;
    num_fmts.push((next, format.to_string()));
    Ok(next)
}

pub(super) fn write_styles_xml(
    zip: &mut ZipWriter<File>,
    options: SimpleFileOptions,
    collected: &CollectedStyles,
) -> Result<(), OxlsxError> {
    let mut xml = xml_writer_with_decl()?;
    write_start(
        &mut xml,
        "styleSheet",
        &[(
            "xmlns",
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        )],
    )?;

    if !collected.num_fmts.is_empty() {
        let count = collected.num_fmts.len().to_string();
        write_start(&mut xml, "numFmts", &[("count", count.as_str())])?;
        for (num_fmt_id, code) in &collected.num_fmts {
            let num_fmt_id = num_fmt_id.to_string();
            write_empty(
                &mut xml,
                "numFmt",
                &[
                    ("numFmtId", num_fmt_id.as_str()),
                    ("formatCode", code.as_str()),
                ],
            )?;
        }
        write_end(&mut xml, "numFmts")?;
    }

    let font_count = collected.fonts.len().to_string();
    write_start(&mut xml, "fonts", &[("count", font_count.as_str())])?;
    for font in &collected.fonts {
        write_font(&mut xml, font)?;
    }
    write_end(&mut xml, "fonts")?;

    let fill_count = collected.fills.len().to_string();
    write_start(&mut xml, "fills", &[("count", fill_count.as_str())])?;
    for fill in &collected.fills {
        write_fill(&mut xml, fill)?;
    }
    write_end(&mut xml, "fills")?;

    write_start(&mut xml, "borders", &[("count", "1")])?;
    write_start(&mut xml, "border", &[])?;
    write_empty(&mut xml, "left", &[])?;
    write_empty(&mut xml, "right", &[])?;
    write_empty(&mut xml, "top", &[])?;
    write_empty(&mut xml, "bottom", &[])?;
    write_empty(&mut xml, "diagonal", &[])?;
    write_end(&mut xml, "border")?;
    write_end(&mut xml, "borders")?;

    write_start(&mut xml, "cellStyleXfs", &[("count", "1")])?;
    write_empty(
        &mut xml,
        "xf",
        &[
            ("numFmtId", "0"),
            ("fontId", "0"),
            ("fillId", "0"),
            ("borderId", "0"),
        ],
    )?;
    write_end(&mut xml, "cellStyleXfs")?;

    let xf_count = collected.cell_xfs.len().to_string();
    write_start(&mut xml, "cellXfs", &[("count", xf_count.as_str())])?;
    for xf in &collected.cell_xfs {
        let font_id_str = xf.font_id.to_string();
        let fill_id_str = xf.fill_id.to_string();
        let num_fmt_id_str = xf.num_fmt_id.to_string();
        write_empty(
            &mut xml,
            "xf",
            &[
                ("numFmtId", num_fmt_id_str.as_str()),
                ("fontId", font_id_str.as_str()),
                ("fillId", fill_id_str.as_str()),
                ("borderId", "0"),
                ("xfId", "0"),
            ],
        )?;
    }
    write_end(&mut xml, "cellXfs")?;

    write_start(&mut xml, "cellStyles", &[("count", "1")])?;
    write_empty(
        &mut xml,
        "cellStyle",
        &[("name", "Normal"), ("xfId", "0"), ("builtinId", "0")],
    )?;
    write_end(&mut xml, "cellStyles")?;

    // `<dxfs>` follows `<cellStyles>` in CT_Stylesheet child order. Emit it ONLY
    // when the registry is non-empty so no-CF files stay byte-identical.
    if !collected.dxfs.is_empty() {
        let count = collected.dxfs.len().to_string();
        write_start(&mut xml, "dxfs", &[("count", count.as_str())])?;
        for dxf in &collected.dxfs {
            write_dxf(&mut xml, dxf)?;
        }
        write_end(&mut xml, "dxfs")?;
    }

    write_end(&mut xml, "styleSheet")?;
    write_zip_entry(zip, options, "xl/styles.xml", xml.into_inner())
}

pub(crate) fn write_font(xml: &mut Writer<Vec<u8>>, font: &Font) -> Result<(), OxlsxError> {
    write_start(xml, "font", &[])?;
    if font.bold {
        write_empty(xml, "b", &[])?;
    }
    if font.italic {
        write_empty(xml, "i", &[])?;
    }
    if font.strike {
        write_empty(xml, "strike", &[])?;
    }

    if font.size > 0.0 {
        let size = font.size.to_string();
        write_empty(xml, "sz", &[("val", size.as_str())])?;
    } else if font.name.is_empty() && font.color.is_none() {
        write_empty(xml, "sz", &[("val", "11")])?;
    }

    if !font.name.is_empty() {
        write_empty(xml, "name", &[("val", font.name.as_str())])?;
    } else if font.size <= 0.0 && font.color.is_none() {
        write_empty(xml, "name", &[("val", "Calibri")])?;
    }

    if let Some(color) = &font.color {
        write_color(xml, "color", color)?;
    }

    write_end(xml, "font")
}

pub(crate) fn write_fill(xml: &mut Writer<Vec<u8>>, fill: &Fill) -> Result<(), OxlsxError> {
    write_start(xml, "fill", &[])?;
    write_start(
        xml,
        "patternFill",
        &[("patternType", fill.pattern_type.as_str())],
    )?;

    if let Some(color) = &fill.fg_color {
        write_color(xml, "fgColor", color)?;
    }

    write_end(xml, "patternFill")?;
    write_end(xml, "fill")
}

/// Serialize one `<dxf>` (conditional-formatting differential format) matching
/// openpyxl's shape: optional `<font>` then optional `<fill>`. Unlike cell
/// fonts/fills, a dxf only emits the properties it actually overrides — no
/// default `sz`/`name` injection — and its fill emits BOTH `fgColor` and
/// `bgColor`.
fn write_dxf(xml: &mut Writer<Vec<u8>>, dxf: &Dxf) -> Result<(), OxlsxError> {
    write_start(xml, "dxf", &[])?;
    if let Some(font) = &dxf.font {
        write_dxf_font(xml, font)?;
    }
    if let Some(fill) = &dxf.fill {
        write_dxf_fill(xml, fill)?;
    }
    write_end(xml, "dxf")
}

fn write_dxf_font(xml: &mut Writer<Vec<u8>>, font: &Font) -> Result<(), OxlsxError> {
    write_start(xml, "font", &[])?;
    if font.bold {
        write_empty(xml, "b", &[("val", "1")])?;
    }
    if font.italic {
        write_empty(xml, "i", &[("val", "1")])?;
    }
    if font.strike {
        write_empty(xml, "strike", &[])?;
    }
    if font.size > 0.0 {
        let size = font.size.to_string();
        write_empty(xml, "sz", &[("val", size.as_str())])?;
    }
    if !font.name.is_empty() {
        write_empty(xml, "name", &[("val", font.name.as_str())])?;
    }
    if let Some(color) = &font.color {
        write_color(xml, "color", color)?;
    }
    write_end(xml, "font")
}

fn write_dxf_fill(xml: &mut Writer<Vec<u8>>, fill: &Fill) -> Result<(), OxlsxError> {
    write_start(xml, "fill", &[])?;
    write_start(
        xml,
        "patternFill",
        &[("patternType", fill.pattern_type.as_str())],
    )?;
    if let Some(color) = &fill.fg_color {
        write_color(xml, "fgColor", color)?;
    }
    if let Some(color) = &fill.bg_color {
        write_color(xml, "bgColor", color)?;
    }
    write_end(xml, "patternFill")?;
    write_end(xml, "fill")
}

fn write_color(xml: &mut Writer<Vec<u8>>, tag: &str, color: &Color) -> Result<(), OxlsxError> {
    match color {
        Color::Argb(argb) => write_empty(xml, tag, &[("rgb", argb.as_str())]),
        Color::Indexed(indexed) => {
            let indexed = indexed.to_string();
            write_empty(xml, tag, &[("indexed", indexed.as_str())])
        }
        Color::Theme(theme, tint) => {
            let theme_str = theme.to_string();
            if let Some(t) = tint {
                let tint_str = t.to_string();
                write_empty(
                    xml,
                    tag,
                    &[("theme", theme_str.as_str()), ("tint", tint_str.as_str())],
                )
            } else {
                write_empty(xml, tag, &[("theme", theme_str.as_str())])
            }
        }
    }
}
