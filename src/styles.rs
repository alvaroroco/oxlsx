use crate::OxlsxError;
use crate::xml::attr_value;
use quick_xml::Reader;
use quick_xml::events::BytesStart;
use quick_xml::events::Event;
use std::collections::HashMap;

/// Newtype for a cell's `s` attribute — the index into `cellXfs`.
/// Prevents confusing a `StyleId` with a raw `font_id` or `fill_id`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct StyleId(pub usize);

impl StyleId {
    pub fn as_usize(self) -> usize {
        self.0
    }
}

impl From<u32> for StyleId {
    fn from(v: u32) -> Self {
        StyleId(v as usize)
    }
}

#[derive(Debug, Clone, PartialEq)]
pub enum Color {
    Argb(String),
    Indexed(u32),
    Theme(u32, Option<f64>),
}

#[derive(Debug, Clone, PartialEq)]
pub struct Fill {
    pub pattern_type: String,
    pub fg_color: Option<Color>,
    pub bg_color: Option<Color>,
}

impl Default for Fill {
    fn default() -> Self {
        Self {
            pattern_type: "none".to_string(),
            fg_color: None,
            bg_color: None,
        }
    }
}

impl Fill {
    #[allow(dead_code)]
    pub(crate) fn none() -> Self {
        Self {
            pattern_type: "none".to_string(),
            fg_color: None,
            bg_color: None,
        }
    }

    #[allow(dead_code)]
    pub(crate) fn gray125() -> Self {
        Self {
            pattern_type: "gray125".to_string(),
            fg_color: None,
            bg_color: None,
        }
    }

    /// openpyxl parity: `fill.start_color` — the foreground colour of the fill.
    pub fn start_color(&self) -> Option<&Color> {
        self.fg_color.as_ref()
    }

    /// openpyxl parity: `fill.end_color` — the background colour of the fill.
    pub fn end_color(&self) -> Option<&Color> {
        self.bg_color.as_ref()
    }
}

#[derive(Debug, Clone, PartialEq)]
pub struct Font {
    pub name: String,
    pub size: f64,
    pub bold: bool,
    pub italic: bool,
    pub strike: bool,
    pub color: Option<Color>,
}

impl Default for Font {
    fn default() -> Self {
        Self {
            name: String::new(),
            size: 0.0,
            bold: false,
            italic: false,
            strike: false,
            color: None,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CellXf {
    pub font_id: u32,
    pub fill_id: u32,
    pub num_fmt_id: u32,
}

/// A differential format (`<dxf>`) used by conditional formatting rules.
///
/// Only the differential properties that oxlsx models are captured: an optional
/// font override and an optional fill override. Both reuse the existing
/// [`Font`] / [`Fill`] types so the writer can share serialization helpers.
/// `PartialEq` (not `Eq`, because [`Font`] carries an `f64` size) backs the
/// `find-or-push` deduplication that mirrors openpyxl's `dxfId` assignment.
#[derive(Debug, Clone, PartialEq)]
pub struct Dxf {
    pub font: Option<Font>,
    pub fill: Option<Fill>,
}

#[derive(Debug, Clone, Default)]
pub struct StyleSheet {
    pub fonts: Vec<Font>,
    pub fills: Vec<Fill>,
    pub cell_xfs: Vec<CellXf>,
    pub dxfs: Vec<Dxf>,
    num_fmts: HashMap<u32, String>,
}

impl StyleSheet {
    pub fn parse<R: std::io::BufRead>(reader: R) -> Result<Self, OxlsxError> {
        let mut xml = Reader::from_reader(reader);
        xml.config_mut().trim_text(true);

        let mut buf = Vec::new();

        let mut in_fonts = false;
        let mut in_fills = false;
        let mut in_cell_xfs = false;
        let mut in_font = false;
        let mut in_fill = false;
        let mut in_pattern_fill = false;
        let mut in_num_fmts = false;

        // `<dxfs>` parsing state. `<dxfs>` follows `<cellStyles>` in CT_Stylesheet,
        // so the main `in_fonts` / `in_fills` flags are already closed here and the
        // dxf-scoped flags below never overlap with them.
        let mut in_dxfs = false;
        let mut in_dxf = false;
        let mut in_dxf_font = false;
        let mut in_dxf_fill = false;
        let mut in_dxf_pattern_fill = false;

        let mut cur_font = Font::default();
        let mut cur_fill = Fill::default();
        let mut cur_dxf = Dxf {
            font: None,
            fill: None,
        };
        let mut cur_dxf_font = Font::default();
        let mut cur_dxf_fill = Fill::default();

        let mut sheet = StyleSheet::default();

        loop {
            match xml.read_event_into(&mut buf)? {
                Event::Start(e) => match e.local_name().as_ref() {
                    b"strike" if in_font => cur_font.strike = true,
                    b"strike" if in_dxf_font => cur_dxf_font.strike = true,
                    b"fonts" => in_fonts = true,
                    b"fills" => in_fills = true,
                    b"cellXfs" => in_cell_xfs = true,
                    b"numFmts" => {
                        in_num_fmts = true;
                        if let Some(count) =
                            attr_value(&e, b"count")?.and_then(|v| v.parse::<usize>().ok())
                        {
                            sheet.num_fmts = HashMap::with_capacity(count);
                        }
                    }
                    b"font" if in_fonts => {
                        in_font = true;
                        cur_font = Font::default();
                    }
                    b"fill" if in_fills => {
                        in_fill = true;
                        cur_fill = Fill::default();
                    }
                    b"patternFill" if in_fill => {
                        in_pattern_fill = true;
                        cur_fill.pattern_type =
                            attr_value(&e, b"patternType")?.unwrap_or_else(|| "none".to_string());
                    }
                    b"sz" if in_font => {
                        if let Some(val) = attr_value(&e, b"val")? {
                            cur_font.size = val.parse().unwrap_or(0.0);
                        }
                    }
                    b"name" if in_font => {
                        if let Some(val) = attr_value(&e, b"val")? {
                            cur_font.name = val;
                        }
                    }
                    b"color" if in_font => {
                        cur_font.color = parse_color(&e)?;
                    }
                    b"fgColor" if in_pattern_fill => {
                        cur_fill.fg_color = parse_color(&e)?;
                    }
                    b"bgColor" if in_pattern_fill => {
                        cur_fill.bg_color = parse_color(&e)?;
                    }
                    b"xf" if in_cell_xfs => {
                        sheet.cell_xfs.push(CellXf {
                            font_id: attr_value(&e, b"fontId")?
                                .and_then(|v| v.parse::<u32>().ok())
                                .unwrap_or(0),
                            fill_id: attr_value(&e, b"fillId")?
                                .and_then(|v| v.parse::<u32>().ok())
                                .unwrap_or(0),
                            num_fmt_id: attr_value(&e, b"numFmtId")?
                                .and_then(|v| v.parse::<u32>().ok())
                                .unwrap_or(0),
                        });
                    }
                    b"numFmt" if in_num_fmts => {
                        if let (Some(num_fmt_id), Some(format_code)) = (
                            attr_value(&e, b"numFmtId")?.and_then(|v| v.parse::<u32>().ok()),
                            attr_value(&e, b"formatCode")?,
                        ) {
                            sheet.num_fmts.insert(num_fmt_id, format_code);
                        }
                    }
                    b"dxfs" => in_dxfs = true,
                    b"dxf" if in_dxfs => {
                        in_dxf = true;
                        cur_dxf = Dxf {
                            font: None,
                            fill: None,
                        };
                    }
                    b"font" if in_dxf => {
                        in_dxf_font = true;
                        cur_dxf_font = Font::default();
                    }
                    b"fill" if in_dxf => {
                        in_dxf_fill = true;
                        cur_dxf_fill = Fill::default();
                    }
                    b"patternFill" if in_dxf_fill => {
                        in_dxf_pattern_fill = true;
                        cur_dxf_fill.pattern_type =
                            attr_value(&e, b"patternType")?.unwrap_or_else(|| "none".to_string());
                    }
                    b"sz" if in_dxf_font => {
                        if let Some(val) = attr_value(&e, b"val")? {
                            cur_dxf_font.size = val.parse().unwrap_or(0.0);
                        }
                    }
                    b"name" if in_dxf_font => {
                        if let Some(val) = attr_value(&e, b"val")? {
                            cur_dxf_font.name = val;
                        }
                    }
                    b"color" if in_dxf_font => {
                        cur_dxf_font.color = parse_color(&e)?;
                    }
                    b"fgColor" if in_dxf_pattern_fill => {
                        cur_dxf_fill.fg_color = parse_color(&e)?;
                    }
                    b"bgColor" if in_dxf_pattern_fill => {
                        cur_dxf_fill.bg_color = parse_color(&e)?;
                    }
                    _ => {}
                },
                Event::Empty(e) => match e.local_name().as_ref() {
                    b"b" if in_font => cur_font.bold = true,
                    b"i" if in_font => cur_font.italic = true,
                    b"strike" if in_font => cur_font.strike = true,
                    b"sz" if in_font => {
                        if let Some(val) = attr_value(&e, b"val")? {
                            cur_font.size = val.parse().unwrap_or(0.0);
                        }
                    }
                    b"name" if in_font => {
                        if let Some(val) = attr_value(&e, b"val")? {
                            cur_font.name = val;
                        }
                    }
                    b"color" if in_font => {
                        cur_font.color = parse_color(&e)?;
                    }
                    b"patternFill" if in_fill => {
                        cur_fill.pattern_type =
                            attr_value(&e, b"patternType")?.unwrap_or_else(|| "none".to_string());
                    }
                    b"fgColor" if in_fill => cur_fill.fg_color = parse_color(&e)?,
                    b"bgColor" if in_fill => cur_fill.bg_color = parse_color(&e)?,
                    b"xf" if in_cell_xfs => {
                        sheet.cell_xfs.push(CellXf {
                            font_id: attr_value(&e, b"fontId")?
                                .and_then(|v| v.parse::<u32>().ok())
                                .unwrap_or(0),
                            fill_id: attr_value(&e, b"fillId")?
                                .and_then(|v| v.parse::<u32>().ok())
                                .unwrap_or(0),
                            num_fmt_id: attr_value(&e, b"numFmtId")?
                                .and_then(|v| v.parse::<u32>().ok())
                                .unwrap_or(0),
                        });
                    }
                    b"numFmt" if in_num_fmts => {
                        if let (Some(num_fmt_id), Some(format_code)) = (
                            attr_value(&e, b"numFmtId")?.and_then(|v| v.parse::<u32>().ok()),
                            attr_value(&e, b"formatCode")?,
                        ) {
                            sheet.num_fmts.insert(num_fmt_id, format_code);
                        }
                    }
                    b"b" if in_dxf_font => cur_dxf_font.bold = true,
                    b"i" if in_dxf_font => cur_dxf_font.italic = true,
                    b"strike" if in_dxf_font => cur_dxf_font.strike = true,
                    b"sz" if in_dxf_font => {
                        if let Some(val) = attr_value(&e, b"val")? {
                            cur_dxf_font.size = val.parse().unwrap_or(0.0);
                        }
                    }
                    b"name" if in_dxf_font => {
                        if let Some(val) = attr_value(&e, b"val")? {
                            cur_dxf_font.name = val;
                        }
                    }
                    b"color" if in_dxf_font => {
                        cur_dxf_font.color = parse_color(&e)?;
                    }
                    b"patternFill" if in_dxf_fill => {
                        cur_dxf_fill.pattern_type =
                            attr_value(&e, b"patternType")?.unwrap_or_else(|| "none".to_string());
                    }
                    b"fgColor" if in_dxf_pattern_fill => cur_dxf_fill.fg_color = parse_color(&e)?,
                    b"bgColor" if in_dxf_pattern_fill => cur_dxf_fill.bg_color = parse_color(&e)?,
                    _ => {}
                },
                Event::End(e) => match e.local_name().as_ref() {
                    b"font" if in_fonts => {
                        in_font = false;
                        sheet.fonts.push(std::mem::take(&mut cur_font));
                    }
                    b"fill" if in_fills => {
                        in_fill = false;
                        in_pattern_fill = false;
                        sheet.fills.push(std::mem::take(&mut cur_fill));
                    }
                    b"font" if in_dxf_font => {
                        in_dxf_font = false;
                        cur_dxf.font = Some(std::mem::take(&mut cur_dxf_font));
                    }
                    b"fill" if in_dxf_fill => {
                        in_dxf_fill = false;
                        in_dxf_pattern_fill = false;
                        cur_dxf.fill = Some(std::mem::take(&mut cur_dxf_fill));
                    }
                    b"dxf" if in_dxf => {
                        in_dxf = false;
                        sheet.dxfs.push(std::mem::replace(
                            &mut cur_dxf,
                            Dxf {
                                font: None,
                                fill: None,
                            },
                        ));
                    }
                    b"patternFill" => {
                        in_pattern_fill = false;
                        in_dxf_pattern_fill = false;
                    }
                    b"fonts" => in_fonts = false,
                    b"fills" => in_fills = false,
                    b"cellXfs" => in_cell_xfs = false,
                    b"numFmts" => in_num_fmts = false,
                    b"dxfs" => in_dxfs = false,
                    _ => {}
                },
                Event::Eof => break,
                _ => {}
            }

            buf.clear();
        }

        Ok(sheet)
    }

    pub fn font(&self, style_id: StyleId) -> Option<&Font> {
        let xf = self.cell_xfs.get(style_id.as_usize())?;
        self.fonts.get(xf.font_id as usize)
    }

    pub fn fill(&self, style_id: StyleId) -> Option<&Fill> {
        let xf = self.cell_xfs.get(style_id.as_usize())?;
        self.fills.get(xf.fill_id as usize)
    }

    pub fn num_fmt_id(&self, style_id: StyleId) -> Option<u32> {
        self.cell_xfs
            .get(style_id.as_usize())
            .map(|xf| xf.num_fmt_id)
    }

    /// Resolve the Excel number format string for `style_id`, checking custom
    /// `<numFmts>` first and falling back to standard OOXML built-in format codes.
    pub fn number_format(&self, style_id: StyleId) -> Option<&str> {
        let id = self.num_fmt_id(style_id)?;
        if let Some(custom) = self.num_fmts.get(&id) {
            return Some(custom.as_str());
        }
        builtin_num_fmt_code(id)
    }

    pub fn is_date_format(&self, style_id: StyleId) -> bool {
        matches!(
            self.temporal_kind(style_id),
            Some(crate::temporal::TemporalKind::Date | crate::temporal::TemporalKind::DateTime)
        )
    }

    pub(crate) fn temporal_kind(&self, style_id: StyleId) -> Option<crate::temporal::TemporalKind> {
        match self.num_fmt_id(style_id)? {
            14..=17 => Some(crate::temporal::TemporalKind::Date),
            18..=21 => Some(crate::temporal::TemporalKind::Time),
            22 => Some(crate::temporal::TemporalKind::DateTime),
            45 | 47 => Some(crate::temporal::TemporalKind::Time),
            46 => Some(crate::temporal::TemporalKind::Duration),
            id => self
                .num_fmts
                .get(&id)
                .and_then(|format| crate::temporal::format_kind(format)),
        }
    }

    pub(crate) fn num_fmts_vec(&self) -> Vec<(u32, String)> {
        self.num_fmts
            .iter()
            .map(|(num_fmt_id, format_code)| (*num_fmt_id, format_code.clone()))
            .collect()
    }

    /// Return the `dxfId` for `dxf`, reusing an existing entry when an equal
    /// [`Dxf`] is already registered (deduplication), otherwise appending it.
    ///
    /// Mirrors openpyxl, which shares one `dxfId` across rules with identical
    /// differential formats.
    pub fn find_or_push_dxf(&mut self, dxf: Dxf) -> usize {
        if let Some(idx) = self.dxfs.iter().position(|existing| existing == &dxf) {
            idx
        } else {
            self.dxfs.push(dxf);
            self.dxfs.len() - 1
        }
    }
}

fn builtin_num_fmt_code(id: u32) -> Option<&'static str> {
    match id {
        0 => Some("General"),
        1 => Some("0"),
        2 => Some("0.00"),
        3 => Some("#,##0"),
        4 => Some("#,##0.00"),
        9 => Some("0%"),
        10 => Some("0.00%"),
        11 => Some("0.00E+00"),
        12 => Some("# ?/?"),
        13 => Some("# ??/??"),
        14 => Some("mm-dd-yy"),
        15 => Some("d-mmm-yy"),
        16 => Some("d-mmm"),
        17 => Some("mmm-yy"),
        18 => Some("h:mm AM/PM"),
        19 => Some("h:mm:ss AM/PM"),
        20 => Some("h:mm"),
        21 => Some("h:mm:ss"),
        22 => Some("m/d/yy h:mm"),
        37 => Some("#,##0 ;(#,##0)"),
        38 => Some("#,##0 ;[Red](#,##0)"),
        39 => Some("#,##0.00;(#,##0.00)"),
        40 => Some("#,##0.00;[Red](#,##0.00)"),
        45 => Some("mm:ss"),
        46 => Some("[h]:mm:ss"),
        47 => Some("mmss.0"),
        48 => Some("##0.0E+0"),
        49 => Some("@"),
        _ => None,
    }
}

fn parse_color(e: &BytesStart<'_>) -> Result<Option<Color>, OxlsxError> {
    if let Some(rgb) = attr_value(e, b"rgb")? {
        return Ok(Some(Color::Argb(rgb)));
    }
    if let Some(indexed) = attr_value(e, b"indexed")?
        && let Ok(value) = indexed.parse::<u32>()
    {
        return Ok(Some(Color::Indexed(value)));
    }
    if let Some(theme) = attr_value(e, b"theme")?
        && let Ok(value) = theme.parse::<u32>()
    {
        let tint = attr_value(e, b"tint")?.and_then(|s| s.parse::<f64>().ok());
        return Ok(Some(Color::Theme(value, tint)));
    }

    Ok(None)
}

#[cfg(test)]
mod tests {
    use super::{CellXf, Color, Dxf, Fill, Font, StyleId, StyleSheet};
    use std::io::Cursor;

    const SAMPLE_STYLES_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="11.000000"/><color theme="1"/><name val="Calibri"/></font>
    <font><b/><sz val="11.000000"/><color theme="1"/><name val="Calibri"/></font>
    <font><sz val="11.000000"/><color indexed="4"/><name val="Calibri"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor indexed="2"/><bgColor indexed="2"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor indexed="5"/><bgColor indexed="5"/></patternFill></fill>
  </fills>
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="dd/mm/yyyy"/>
  </numFmts>
  <cellXfs count="4">
    <xf fontId="0" fillId="0" numFmtId="0"/>
    <xf fontId="1" fillId="2" numFmtId="14"/>
    <xf fontId="2" fillId="3" numFmtId="164"/>
    <xf fontId="0" fillId="0" numFmtId="2"/>
  </cellXfs>
</styleSheet>"#;

    #[test]
    fn parses_styles_collections_and_attributes() {
        let sheet = StyleSheet::parse(Cursor::new(SAMPLE_STYLES_XML.as_bytes())).unwrap();

        assert_eq!(sheet.fonts.len(), 3);
        assert_eq!(sheet.fills.len(), 4);
        assert_eq!(sheet.cell_xfs.len(), 4);
        assert!(sheet.fonts[1].bold);
        assert_eq!(sheet.fonts[2].color, Some(Color::Indexed(4)));
        assert_eq!(sheet.fills[2].pattern_type, "solid");
        assert_eq!(sheet.fills[2].fg_color, Some(Color::Indexed(2)));
        assert_eq!(sheet.fills[3].fg_color, Some(Color::Indexed(5)));
    }

    // T-05 RED: Font::strike must be set to true when <strike/> appears inside <font>.
    // Fails until Font gets a `strike` field and the SAX handler is added.
    #[test]
    fn font_strike_parsed_from_xml() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><strike/><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <cellXfs count="1"><xf fontId="0" fillId="0" numFmtId="0"/></cellXfs>
</styleSheet>"#;
        let sheet = StyleSheet::parse(Cursor::new(xml.as_bytes())).unwrap();
        assert!(
            sheet.fonts[0].strike,
            "strike should be true when <strike/> is present"
        );
    }

    // T-05 TRIANGULATE / T-06: absence of <strike> yields false (default).
    #[test]
    fn font_strike_default_is_false() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <cellXfs count="1"><xf fontId="0" fillId="0" numFmtId="0"/></cellXfs>
</styleSheet>"#;
        let sheet = StyleSheet::parse(Cursor::new(xml.as_bytes())).unwrap();
        assert!(!sheet.fonts[0].strike, "strike should default to false");
        assert!(
            !Font::default().strike,
            "Font::default().strike must be false"
        );
    }

    // T-02: parse_color extracts the tint attribute when present.
    #[test]
    fn parse_color_theme_with_tint() {
        use quick_xml::events::BytesStart;
        let xml = br#"<color theme="2" tint="-0.249977111117893"/>"#;
        let elem = BytesStart::from_content(
            std::str::from_utf8(&xml[1..xml.len() - 2]).unwrap(),
            "color".len(),
        );
        let color = super::parse_color(&elem).unwrap();
        assert_eq!(
            color,
            Some(Color::Theme(2, Some(-0.249_977_111_117_893_f64)))
        );
    }

    // T-02 TRIANGULATE: no tint attribute → Theme(N, None).
    #[test]
    fn parse_color_theme_without_tint() {
        use quick_xml::events::BytesStart;
        let xml = br#"<color theme="3"/>"#;
        let elem = BytesStart::from_content(
            std::str::from_utf8(&xml[1..xml.len() - 2]).unwrap(),
            "color".len(),
        );
        let color = super::parse_color(&elem).unwrap();
        assert_eq!(color, Some(Color::Theme(3, None)));
    }

    // T-01 RED: Color::Theme must carry an optional tint field.
    // This test fails to compile until Color::Theme is expanded to Theme(u32, Option<f64>).
    #[test]
    fn color_theme_carries_tint() {
        let c = Color::Theme(1, Some(-0.25_f64));
        assert_eq!(c, Color::Theme(1, Some(-0.25_f64)));
    }

    // T-01 TRIANGULATE: tint is optional; Theme(5, None) must also be valid.
    #[test]
    fn color_theme_tint_is_optional() {
        let c = Color::Theme(5, None);
        assert_eq!(c, Color::Theme(5, None));
    }

    #[test]
    fn resolves_fonts_and_fills_by_style_id() {
        let sheet = StyleSheet::parse(Cursor::new(SAMPLE_STYLES_XML.as_bytes())).unwrap();

        assert!(sheet.font(StyleId(1)).unwrap().bold);
        assert_eq!(
            sheet.font(StyleId(2)).unwrap().color,
            Some(Color::Indexed(4))
        );
    }

    const SAMPLE_DXFS_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <cellXfs count="1"><xf fontId="0" fillId="0" numFmtId="0"/></cellXfs>
  <dxfs count="2">
    <dxf><font><b val="1"/><color rgb="009C0006"/></font></dxf>
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="00FFC7CE"/><bgColor rgb="00FFC7CE"/></patternFill></fill></dxf>
  </dxfs>
</styleSheet>"#;

    #[test]
    fn dxf_find_or_push_dedups() {
        let mut sheet = StyleSheet::default();
        let red = Dxf {
            font: None,
            fill: Some(Fill {
                pattern_type: "solid".to_string(),
                fg_color: Some(Color::Argb("00FFC7CE".to_string())),
                bg_color: Some(Color::Argb("00FFC7CE".to_string())),
            }),
        };

        let id1 = sheet.find_or_push_dxf(red.clone());
        let id2 = sheet.find_or_push_dxf(red.clone());
        assert_eq!(id1, 0, "first push gets dxfId 0");
        assert_eq!(id2, 0, "equal dxf dedups to the existing id");
        assert_eq!(sheet.dxfs.len(), 1, "no duplicate stored");

        let bold = Dxf {
            font: Some(Font {
                bold: true,
                ..Font::default()
            }),
            fill: None,
        };
        let id3 = sheet.find_or_push_dxf(bold);
        assert_eq!(id3, 1, "a different dxf gets a new id");
        assert_eq!(sheet.dxfs.len(), 2);
    }

    #[test]
    fn stylesheet_parses_dxfs() {
        let sheet = StyleSheet::parse(Cursor::new(SAMPLE_DXFS_XML.as_bytes())).unwrap();

        assert_eq!(sheet.dxfs.len(), 2);

        let font_dxf = &sheet.dxfs[0];
        assert!(font_dxf.fill.is_none());
        let font = font_dxf.font.as_ref().expect("font dxf has a font");
        assert!(font.bold);
        assert_eq!(font.color, Some(Color::Argb("009C0006".to_string())));

        let fill_dxf = &sheet.dxfs[1];
        assert!(fill_dxf.font.is_none());
        let fill = fill_dxf.fill.as_ref().expect("fill dxf has a fill");
        assert_eq!(fill.pattern_type, "solid");
        assert_eq!(fill.fg_color, Some(Color::Argb("00FFC7CE".to_string())));
        assert_eq!(fill.bg_color, Some(Color::Argb("00FFC7CE".to_string())));
    }

    #[test]
    fn resolves_num_fmt_id_and_date_formats() {
        let sheet = StyleSheet::parse(Cursor::new(SAMPLE_STYLES_XML.as_bytes())).unwrap();

        assert_eq!(sheet.num_fmt_id(StyleId(2)), Some(164));
        assert!(sheet.is_date_format(StyleId(1)));
        assert!(sheet.is_date_format(StyleId(2)));
        assert!(!sheet.is_date_format(StyleId(0)));
        assert!(!sheet.is_date_format(StyleId(3)));
    }

    #[test]
    fn classifies_builtin_time_and_duration_formats() {
        let sheet = StyleSheet {
            cell_xfs: vec![
                CellXf {
                    font_id: 0,
                    fill_id: 0,
                    num_fmt_id: 45,
                },
                CellXf {
                    font_id: 0,
                    fill_id: 0,
                    num_fmt_id: 46,
                },
                CellXf {
                    font_id: 0,
                    fill_id: 0,
                    num_fmt_id: 47,
                },
            ],
            ..Default::default()
        };
        assert_eq!(
            sheet.temporal_kind(StyleId(0)),
            Some(crate::temporal::TemporalKind::Time)
        );
        assert_eq!(
            sheet.temporal_kind(StyleId(1)),
            Some(crate::temporal::TemporalKind::Duration)
        );
        assert_eq!(
            sheet.temporal_kind(StyleId(2)),
            Some(crate::temporal::TemporalKind::Time)
        );
    }

    // T-11 RED: Fill::start_color() must alias fg_color.
    #[test]
    fn fill_start_color_returns_fg_color() {
        let fill = Fill {
            pattern_type: "solid".to_string(),
            fg_color: Some(Color::Argb("FFFF0000".to_string())),
            bg_color: None,
        };
        assert_eq!(
            fill.start_color(),
            Some(&Color::Argb("FFFF0000".to_string()))
        );
    }

    // T-11 TRIANGULATE: start_color() is None when fg_color is None.
    #[test]
    fn fill_start_color_none_when_fg_none() {
        let fill = Fill::none();
        assert_eq!(fill.start_color(), None);
    }

    // T-12 RED: Fill::end_color() must alias bg_color.
    #[test]
    fn fill_end_color_returns_bg_color() {
        let fill = Fill {
            pattern_type: "solid".to_string(),
            fg_color: None,
            bg_color: Some(Color::Argb("FF0000FF".to_string())),
        };
        assert_eq!(fill.end_color(), Some(&Color::Argb("FF0000FF".to_string())));
    }

    // T-12 TRIANGULATE: end_color() is None when bg_color is None.
    #[test]
    fn fill_end_color_none_when_bg_none() {
        let fill = Fill::none();
        assert_eq!(fill.end_color(), None);
    }
}
