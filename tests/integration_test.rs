use chrono::{Duration, NaiveDate, NaiveDateTime, NaiveTime};
use oxlsx::{
    Color, Comment, ConditionalRule, Dxf, Fill, Font, OpenOptions, OxlsxError, StyleId, Table,
    TableStyleInfo, Value, Workbook,
};
use std::env;
use std::fs;
use std::io::Read;
use std::io::Write;
use zip::ZipArchive;
use zip::ZipWriter;
use zip::write::SimpleFileOptions;

fn temp_path(name: &str) -> std::path::PathBuf {
    env::temp_dir().join(name)
}

fn read_zip_entry(path: &std::path::Path, entry: &str) -> String {
    let file = fs::File::open(path).unwrap();
    let mut zip = ZipArchive::new(file).unwrap();
    let mut xml = String::new();
    zip.by_name(entry)
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    xml
}

#[test]
fn temporal_values_round_trip_with_openpyxl_default_formats() {
    let path = temp_path("oxlsx_temporal_round_trip.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();

    let date = NaiveDate::from_ymd_opt(2025, 1, 21).unwrap();
    let datetime = NaiveDateTime::new(
        date,
        NaiveTime::from_hms_milli_opt(12, 34, 56, 789).unwrap(),
    );
    let time = NaiveTime::from_hms_milli_opt(12, 34, 56, 123).unwrap();
    let duration = Duration::milliseconds(-2);

    ws.set_cell("A1", Value::Date(date));
    ws.set_cell("B1", Value::DateTime(datetime));
    ws.set_cell("C1", Value::Time(time));
    ws.set_cell("D1", Value::Duration(duration));
    wb.save(&path).unwrap();

    let reopened = Workbook::open(&path).unwrap();
    let ws = reopened.active().unwrap();
    assert_eq!(ws.cell("A1").unwrap().value(), &Value::Date(date));
    assert_eq!(ws.cell("B1").unwrap().value(), &Value::DateTime(datetime));
    assert_eq!(ws.cell("C1").unwrap().value(), &Value::Time(time));
    assert_eq!(
        ws.cell("D1").unwrap().value(),
        &Value::Duration(Duration::milliseconds(-2))
    );

    let styles = read_zip_entry(&path, "xl/styles.xml");
    assert!(styles.contains(r#"formatCode="yyyy-mm-dd""#));
    assert!(styles.contains(r#"formatCode="yyyy-mm-dd h:mm:ss""#));
    assert!(styles.contains(r#"formatCode="h:mm:ss""#));
    assert!(styles.contains(r#"formatCode="[hh]:mm:ss""#));

    let _ = fs::remove_file(path);
}

#[test]
fn temporal_millisecond_rounding_rolls_datetime_and_time_to_next_day_boundary() {
    let path = temp_path("oxlsx_temporal_rollover.xlsx");
    let date = NaiveDate::from_ymd_opt(2025, 1, 21).unwrap();
    let near_midnight = NaiveTime::from_hms_micro_opt(23, 59, 59, 999_500).unwrap();
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_cell(
        "A1",
        Value::DateTime(NaiveDateTime::new(date, near_midnight)),
    );
    wb.active_mut()
        .unwrap()
        .set_cell("B1", Value::Time(near_midnight));
    wb.save(&path).unwrap();

    let reopened = Workbook::open(&path).unwrap();
    let ws = reopened.active().unwrap();
    assert_eq!(
        ws.cell("A1").unwrap().value(),
        &Value::DateTime(NaiveDateTime::new(
            date.succ_opt().unwrap(),
            NaiveTime::from_hms_opt(0, 0, 0).unwrap(),
        ))
    );
    assert_eq!(
        ws.cell("B1").unwrap().value(),
        &Value::Time(NaiveTime::from_hms_opt(0, 0, 0).unwrap())
    );
    let _ = fs::remove_file(path);
}

#[test]
fn temporal_ties_round_to_even_for_positive_and_negative_durations() {
    let path = temp_path("oxlsx_temporal_ties_even.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.set_cell("A1", Value::Duration(Duration::microseconds(500)));
    ws.set_cell("B1", Value::Duration(Duration::microseconds(1_500)));
    ws.set_cell("C1", Value::Duration(Duration::microseconds(-500)));
    ws.set_cell("D1", Value::Duration(Duration::microseconds(-1_500)));
    wb.save(&path).unwrap();

    let reopened = Workbook::open(&path).unwrap();
    let ws = reopened.active().unwrap();
    assert_eq!(
        ws.cell("A1").unwrap().value(),
        &Value::Duration(Duration::zero())
    );
    assert_eq!(
        ws.cell("B1").unwrap().value(),
        &Value::Duration(Duration::milliseconds(2))
    );
    assert_eq!(
        ws.cell("C1").unwrap().value(),
        &Value::Duration(Duration::zero())
    );
    assert_eq!(
        ws.cell("D1").unwrap().value(),
        &Value::Duration(Duration::milliseconds(-2))
    );

    let _ = fs::remove_file(path);
}

#[test]
fn temporal_values_outside_python_excel_year_range_are_rejected() {
    let path = temp_path("oxlsx_temporal_out_of_range.xlsx");
    let _ = fs::remove_file(&path);
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_cell(
        "A1",
        Value::Date(NaiveDate::from_ymd_opt(10_000, 1, 1).unwrap()),
    );
    assert!(matches!(wb.save(&path), Err(OxlsxError::InvalidFormat(_))));
    assert!(!path.exists());
}

#[test]
fn temporal_rmw_preserves_existing_explicit_number_format() {
    let path = temp_path("oxlsx_temporal_preserve_custom_format.xlsx");
    let wb = Workbook::open("samples/multi_sheet.xlsx").unwrap();
    wb.save(&path).unwrap();
    let styles = read_zip_entry(&path, "xl/styles.xml");
    assert!(styles.contains(r#"numFmtId="164" formatCode="dd/mm/yyyy""#));
    assert!(!styles.contains(r#"formatCode="yyyy-mm-dd""#));
    let _ = fs::remove_file(path);
}

#[test]
fn failed_save_preserves_an_existing_destination() {
    let source = temp_path("oxlsx_atomic_corrupt_source.xlsx");
    let destination = temp_path("oxlsx_atomic_destination.xlsx");

    let mut seed = Workbook::new();
    seed.active_mut().unwrap().set_cell("A1", "seed");
    seed.save(&source).unwrap();
    let wb = Workbook::open(&source).unwrap();

    let sentinel = b"previous destination bytes";
    fs::write(&destination, sentinel).unwrap();
    fs::write(&source, b"not a zip anymore").unwrap();

    assert!(wb.save(&destination).is_err());
    assert_eq!(fs::read(&destination).unwrap(), sentinel);

    let _ = fs::remove_file(source);
    let _ = fs::remove_file(destination);
}

#[cfg(unix)]
#[test]
fn atomic_replacement_preserves_existing_destination_permissions() {
    use std::os::unix::fs::PermissionsExt;

    let path = temp_path("oxlsx_atomic_permissions.xlsx");
    let mut seed = Workbook::new();
    seed.active_mut().unwrap().set_cell("A1", "old");
    seed.save(&path).unwrap();
    fs::set_permissions(&path, fs::Permissions::from_mode(0o640)).unwrap();

    let mut replacement = Workbook::new();
    replacement.active_mut().unwrap().set_cell("A1", "new");
    replacement.save(&path).unwrap();

    assert_eq!(
        fs::metadata(&path).unwrap().permissions().mode() & 0o777,
        0o640
    );
    let _ = fs::remove_file(path);
}

#[cfg(unix)]
#[test]
fn atomic_new_file_uses_secure_owner_read_write_permissions() {
    use std::os::unix::fs::PermissionsExt;

    let path = temp_path("oxlsx_atomic_new_permissions.xlsx");
    let _ = fs::remove_file(&path);
    let reference = temp_path("oxlsx_file_create_permissions.reference");
    let _ = fs::remove_file(&reference);
    fs::File::create(&reference).unwrap();
    let expected = fs::metadata(&reference).unwrap().permissions().mode() & 0o777;
    Workbook::new().save(&path).unwrap();
    let mode = fs::metadata(&path).unwrap().permissions().mode() & 0o777;
    assert_eq!(mode, expected);
    let _ = fs::remove_file(reference);
    let _ = fs::remove_file(path);
}

#[cfg(windows)]
#[test]
fn atomic_replacement_preserves_windows_readonly_attribute() {
    let path = temp_path("oxlsx_atomic_windows_readonly.xlsx");
    Workbook::new().save(&path).unwrap();
    let mut permissions = fs::metadata(&path).unwrap().permissions();
    permissions.set_readonly(true);
    fs::set_permissions(&path, permissions).unwrap();

    let mut replacement = Workbook::new();
    replacement.active_mut().unwrap().set_cell("A1", "new");
    replacement.save(&path).unwrap();
    assert!(fs::metadata(&path).unwrap().permissions().readonly());
    assert_eq!(
        Workbook::open(&path)
            .unwrap()
            .active()
            .unwrap()
            .cell("A1")
            .unwrap()
            .text(),
        Some("new")
    );
    let mut permissions = fs::metadata(&path).unwrap().permissions();
    permissions.set_readonly(false);
    fs::set_permissions(&path, permissions).unwrap();
    let _ = fs::remove_file(path);
}

fn attr_in(fragment: &str, attr: &str) -> Option<String> {
    let needle = format!("{attr}=\"");
    let start = fragment.find(&needle)? + needle.len();
    let rest = &fragment[start..];
    let end = rest.find('"')?;
    Some(rest[..end].to_string())
}

#[test]
fn save_preserves_sheet_visibility_and_active_tab() {
    // Authored with openpyxl, not the writer under test.
    let mut wb = Workbook::open("samples/sheet_visibility.xlsx").unwrap();
    assert_eq!(wb.active().unwrap().title(), "Dashboard");
    wb.active_mut().unwrap().set_cell("B2", 99.0);
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("edited.xlsx");
    wb.save(&path).unwrap();

    let xml = read_zip_entry(&path, "xl/workbook.xml");
    let sheets: Vec<_> = xml
        .split("<sheet ")
        .skip(1)
        .map(|part| {
            let tag = part.split_once('>').unwrap().0;
            (
                attr_in(tag, "name").unwrap(),
                attr_in(tag, "state").unwrap_or_else(|| "visible".into()),
            )
        })
        .collect();
    assert_eq!(
        sheets,
        [
            ("Internal".into(), "hidden".into()),
            ("Summary".into(), "visible".into()),
            ("Archive".into(), "veryHidden".into()),
            ("Dashboard".into(), "visible".into()),
        ]
    );
    assert_eq!(attr_in(&xml, "activeTab").as_deref(), Some("3"));
    let data = read_zip_entry(&path, "xl/worksheets/sheet4.xml");
    let cell = data
        .split_once("r=\"B2\"")
        .unwrap()
        .1
        .split_once("</c>")
        .unwrap()
        .0;
    assert!(cell.contains("<v>99</v>"), "{cell}");

    let reopened = Workbook::open(&path).unwrap();
    let active = reopened.active().unwrap();
    assert_eq!(active.title(), "Dashboard");
    assert_eq!(active.cell("B2").unwrap().value(), &Value::Number(99.0));
    let lazy = Workbook::open_readonly(&path).unwrap();
    assert_eq!(lazy.active().unwrap().title(), "Dashboard");
}

#[test]
fn new_workbook_defaults_to_visible_sheets_and_first_tab() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("new.xlsx");
    let mut wb = Workbook::new();
    wb.create_sheet("Second");
    wb.save(&path).unwrap();
    let xml = read_zip_entry(&path, "xl/workbook.xml");
    assert_eq!(attr_in(&xml, "activeTab").as_deref(), Some("0"));
    assert!(!xml.contains("state=\"hidden\""));
    assert!(!xml.contains("state=\"veryHidden\""));
    let reopened = Workbook::open(&path).unwrap();
    assert_eq!(reopened.sheetnames(), ["Sheet", "Second"]);
    assert_eq!(reopened.active().unwrap().title(), "Sheet");
}

/// Every `Id` attribute across all `<Relationship>` elements, in document order.
fn relationship_ids(rels_xml: &str) -> Vec<String> {
    rels_xml
        .split("<Relationship")
        .skip(1)
        .filter_map(|fragment| attr_in(fragment, "Id"))
        .collect()
}

/// The `Id` of the first `<Relationship>` whose `Type` contains `type_suffix`.
fn rel_id_for_type(rels_xml: &str, type_suffix: &str) -> String {
    rels_xml
        .split("<Relationship")
        .skip(1)
        .find(|fragment| {
            attr_in(fragment, "Type")
                .map(|t| t.contains(type_suffix))
                .unwrap_or(false)
        })
        .and_then(|fragment| attr_in(fragment, "Id"))
        .unwrap_or_else(|| panic!("no relationship of type {type_suffix} in {rels_xml}"))
}

fn inject_unrelated_sheet_rel(path: &std::path::Path) {
    let source_file = fs::File::open(path).unwrap();
    let mut source_zip = ZipArchive::new(source_file).unwrap();
    let temp_path = path.with_extension("tmp.xlsx");
    let temp_file = fs::File::create(&temp_path).unwrap();
    let mut writer = ZipWriter::new(temp_file);
    let options = SimpleFileOptions::default();

    for idx in 0..source_zip.len() {
        let mut entry = source_zip.by_index(idx).unwrap();
        let name = entry.name().to_string();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();

        if name == "xl/worksheets/_rels/sheet1.xml.rels" {
            let xml = String::from_utf8(bytes).unwrap();
            let injected = xml.replace(
                "</Relationships>",
                "<Relationship Id=\"rId99\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings\" Target=\"../printerSettings/printerSettings1.bin\"/></Relationships>",
            );
            bytes = injected.into_bytes();
        }

        writer.start_file(name, options).unwrap();
        writer.write_all(&bytes).unwrap();
    }

    writer.finish().unwrap();
    fs::rename(temp_path, path).unwrap();
}

fn inject_sheet_freeze_pane(path: &std::path::Path, coord: &str) {
    let source_file = fs::File::open(path).unwrap();
    let mut source_zip = ZipArchive::new(source_file).unwrap();
    let temp_path = path.with_extension("tmp.xlsx");
    let temp_file = fs::File::create(&temp_path).unwrap();
    let mut writer = ZipWriter::new(temp_file);
    let options = SimpleFileOptions::default();

    for idx in 0..source_zip.len() {
        let mut entry = source_zip.by_index(idx).unwrap();
        let name = entry.name().to_string();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();

        if name == "xl/worksheets/sheet1.xml" {
            let xml = String::from_utf8(bytes).unwrap();
            let frozen_xml = xml.replace(
                "<sheetData>",
                format!(
                    "<sheetViews><sheetView workbookViewId=\"0\"><pane xSplit=\"1\" ySplit=\"1\" topLeftCell=\"{coord}\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"topRight\"/><selection pane=\"bottomLeft\"/><selection pane=\"bottomRight\" activeCell=\"{coord}\" sqref=\"{coord}\"/></sheetView></sheetViews><sheetData>"
                )
                .as_str(),
            );
            bytes = frozen_xml.into_bytes();
        }

        writer.start_file(name, options).unwrap();
        writer.write_all(&bytes).unwrap();
    }

    writer.finish().unwrap();
    fs::rename(temp_path, path).unwrap();
}

fn inject_workbook_defined_names(path: &std::path::Path, defined_names_xml: &str) {
    let source_file = fs::File::open(path).unwrap();
    let mut source_zip = ZipArchive::new(source_file).unwrap();
    let temp_path = path.with_extension("tmp.xlsx");
    let temp_file = fs::File::create(&temp_path).unwrap();
    let mut writer = ZipWriter::new(temp_file);
    let options = SimpleFileOptions::default();

    for idx in 0..source_zip.len() {
        let mut entry = source_zip.by_index(idx).unwrap();
        let name = entry.name().to_string();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();

        if name == "xl/workbook.xml" {
            let xml = String::from_utf8(bytes).unwrap();
            let injected = xml.replace(
                "</workbook>",
                format!("{defined_names_xml}</workbook>").as_str(),
            );
            bytes = injected.into_bytes();
        }

        writer.start_file(name, options).unwrap();
        writer.write_all(&bytes).unwrap();
    }

    writer.finish().unwrap();
    fs::rename(temp_path, path).unwrap();
}

#[test]
fn phase3_multi_sheet_workbook() {
    let wb = Workbook::open("samples/multi_sheet.xlsx").unwrap();

    assert_eq!(wb.worksheets().len(), 2);
    assert_eq!(wb.sheetnames(), vec!["Empleados", "Productos"]);
    assert_eq!(wb.sheet(0).unwrap().title(), "Empleados");
    assert_eq!(wb.sheet(1).unwrap().title(), "Productos");
    assert!(wb.sheet_by_name("Empleados").is_some());
    assert!(wb.sheet_by_name("NoExiste").is_none());
    assert_eq!(wb.active().unwrap().title(), "Empleados");

    let ws0 = wb.sheet(0).unwrap();
    assert_eq!(
        ws0.cell("A1").unwrap().value(),
        &Value::String("Juan".to_string())
    );
    assert_eq!(
        ws0.cell("B1").unwrap().value(),
        &Value::Date(NaiveDate::from_ymd_opt(2025, 1, 21).unwrap())
    );
    assert!(ws0.cell("B1").unwrap().text().is_none());

    let ws1 = wb.sheet(1).unwrap();
    assert_eq!(
        ws1.cell("A1").unwrap().value(),
        &Value::String("Laptop".to_string())
    );
}

#[test]
fn phase3_regression_test_xlsx() {
    let wb = Workbook::open("samples/test.xlsx").unwrap();
    assert_eq!(wb.sheet(0).unwrap().title(), "Hoja1");
    assert_eq!(wb.sheetnames(), vec!["Hoja1"]);

    let ws = wb.sheet(0).unwrap();
    let a1 = ws.cell("A1").unwrap();
    assert_eq!(a1.style_id(), StyleId(1));
    assert_eq!(a1.value(), &Value::String("Hola".to_string()));
    assert!(a1.font().unwrap().bold);
    assert_eq!(a1.fill().unwrap().pattern_type, "solid");
    assert_eq!(a1.fill().unwrap().fg_color, Some(Color::Indexed(2)));

    let b1 = ws.cell("B1").unwrap();
    assert_eq!(b1.style_id(), StyleId(2));
    assert_eq!(b1.value(), &Value::String("Hola".to_string()));
    assert_eq!(b1.font().unwrap().color, Some(Color::Indexed(4)));
    assert_eq!(b1.fill().unwrap().fg_color, Some(Color::Indexed(5)));

    let c1 = ws.cell("C1").unwrap();
    assert_eq!(c1.style_id(), StyleId(0));
    assert_eq!(c1.value(), &Value::Number(42.0));

    assert!(ws.cell("D1").is_none());
    assert!(ws.cell("ZZ999").is_none());
}

#[test]
fn phase4_round_trip_string() {
    let path = temp_path("oxlsx_rt_string.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_cell("A1", "Hello");
    wb.save(&path).unwrap();
    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.sheet(0).unwrap().cell("A1").unwrap().value(),
        &Value::String("Hello".to_string())
    );
    std::fs::remove_file(&path).ok();
}

#[test]
fn phase4_round_trip_number() {
    let path = temp_path("oxlsx_rt_number.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_cell("B1", 42.0_f64);
    wb.save(&path).unwrap();
    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.sheet(0).unwrap().cell("B1").unwrap().value(),
        &Value::Number(42.0)
    );
    std::fs::remove_file(&path).ok();
}

#[test]
fn phase4_round_trip_bool() {
    let path = temp_path("oxlsx_rt_bool.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_cell("C1", true);
    wb.save(&path).unwrap();
    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.sheet(0).unwrap().cell("C1").unwrap().value(),
        &Value::Bool(true)
    );
    std::fs::remove_file(&path).ok();
}

#[test]
fn phase4_round_trip_bold_font() {
    let path = temp_path("oxlsx_rt_font.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.set_cell("A1", "Bold");
    ws.set_cell_font(
        "A1",
        Font {
            bold: true,
            ..Default::default()
        },
    );
    wb.save(&path).unwrap();
    let wb2 = Workbook::open(&path).unwrap();
    assert!(
        wb2.sheet(0)
            .unwrap()
            .cell("A1")
            .unwrap()
            .font()
            .unwrap()
            .bold
    );
    std::fs::remove_file(&path).ok();
}

#[test]
fn phase4_round_trip_fill() {
    let path = temp_path("oxlsx_rt_fill.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.set_cell("A1", "Filled");
    ws.set_cell_fill(
        "A1",
        Fill {
            pattern_type: "solid".to_string(),
            fg_color: Some(Color::Argb("FFFF00".to_string())),
            bg_color: None,
        },
    );
    wb.save(&path).unwrap();
    let wb2 = Workbook::open(&path).unwrap();
    let fill = wb2.sheet(0).unwrap().cell("A1").unwrap().fill().unwrap();
    assert_eq!(fill.pattern_type, "solid");
    assert_eq!(fill.fg_color, Some(Color::Argb("FFFF00".to_string())));
    std::fs::remove_file(&path).ok();
}

#[test]
fn styled_blank_survives_an_unrelated_edit() {
    let dir = readonly_fixture(Some(
        r#"<worksheet><sheetData><row r="2"><c r="B2" s="1"/><c r="C2" s="0"/><c r="D2"/></row></sheetData></worksheet>"#,
    ));
    let mut wb = Workbook::open(dir.path().join("input.xlsx")).unwrap();
    let sheet = wb.active_mut().unwrap();
    let blank = sheet.cell("B2").unwrap();
    assert_eq!(blank.value(), &Value::Empty);
    assert!(blank.font().unwrap().bold);
    assert_eq!(blank.fill().unwrap().fg_color, Some(Color::Indexed(2)));
    assert!(sheet.cell("C2").is_none());
    assert!(sheet.cell("D2").is_none());

    sheet.set_cell("A1", "Edited");
    let path = dir.path().join("edited.xlsx");
    wb.save(&path).unwrap();
    let xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(xml.contains(r#"<c r="B2" s="1"/>"#), "{xml}");
    let reopened = Workbook::open(&path).unwrap();
    let sheet = reopened.active().unwrap();
    assert_eq!(sheet.cell("A1").unwrap().text(), Some("Edited"));
    let blank = sheet.cell("B2").unwrap();
    assert_eq!(blank.value(), &Value::Empty);
    assert!(blank.font().unwrap().bold);
    assert_eq!(blank.fill().unwrap().fg_color, Some(Color::Indexed(2)));
}

#[test]
fn styled_blank_writes_only_non_default_styles() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("blank.xlsx");
    let mut wb = Workbook::new();
    let sheet = wb.active_mut().unwrap();
    let fill = Fill {
        pattern_type: "solid".into(),
        fg_color: Some(Color::Argb("FFFF0000".into())),
        bg_color: None,
    };
    sheet.set_cell_fill("B2", fill.clone());
    sheet.set_cell_fill("C2", Fill::default());
    sheet.set_cell("A3", Value::Empty);
    wb.save(&path).unwrap();

    let xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(xml.contains(r#"<c r="B2" s="1"/>"#), "{xml}");
    assert!(!xml.contains(r#"r="C2""#));
    assert!(!xml.contains(r#"<row r="3""#));
    let reopened = Workbook::open(&path).unwrap();
    let blank = reopened.active().unwrap().cell("B2").unwrap();
    assert_eq!(blank.value(), &Value::Empty);
    assert_eq!(blank.fill(), Some(&fill));
}

#[test]
fn phase4_round_trip_multi_sheet() {
    let path = temp_path("oxlsx_rt_multi.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_cell("A1", "Sheet1");
    wb.create_sheet("Data").set_cell("A1", "Sheet2");
    wb.save(&path).unwrap();
    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(wb2.sheetnames(), vec!["Sheet", "Data"]);
    assert_eq!(
        wb2.sheet(0).unwrap().cell("A1").unwrap().value(),
        &Value::String("Sheet1".to_string())
    );
    assert_eq!(
        wb2.sheet(1).unwrap().cell("A1").unwrap().value(),
        &Value::String("Sheet2".to_string())
    );
    std::fs::remove_file(&path).ok();
}

#[test]
fn readonly_open_returns_ok() {
    let wb = Workbook::open_readonly("samples/test.xlsx");
    assert!(wb.is_ok());
}

fn readonly_fixture(xml: Option<&str>) -> tempfile::TempDir {
    let dir = tempfile::tempdir().unwrap();
    let mut source = ZipArchive::new(fs::File::open("samples/test.xlsx").unwrap()).unwrap();
    let mut writer = ZipWriter::new(fs::File::create(dir.path().join("input.xlsx")).unwrap());
    for index in 0..source.len() {
        let entry = source.by_index(index).unwrap();
        if entry.name() != "xl/worksheets/sheet1.xml" {
            writer.raw_copy_file(entry).unwrap();
        } else if let Some(xml) = xml {
            let options =
                SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
            writer.start_file(entry.name(), options).unwrap();
            writer.write_all(xml.as_bytes()).unwrap();
        }
    }
    writer.finish().unwrap();
    dir
}

#[test]
fn readonly_reports_sheet_context_at_open() {
    let missing = readonly_fixture(None);
    let err = Workbook::open_readonly(missing.path().join("input.xlsx")).unwrap_err();
    assert!(matches!(err, OxlsxError::MissingPart(_)));
    assert!(err.to_string().contains("xl/worksheets/sheet1.xml"));
    assert!(err.to_string().contains("Hoja1"), "{err}");

    for xml in ["<worksheet><sheetViews></wrong>", "<worksheet>", ""] {
        let malformed = readonly_fixture(Some(xml));
        let err = Workbook::open_readonly(malformed.path().join("input.xlsx")).unwrap_err();
        assert!(err.to_string().contains("Hoja1"), "{err}");
    }
}

#[test]
fn readonly_empty_sheet_is_clean_eof() {
    let dir = readonly_fixture(Some("<worksheet><sheetData/></worksheet>"));
    let wb = Workbook::open_readonly(dir.path().join("input.xlsx")).unwrap();
    let sheet = wb.active().unwrap();
    assert!(sheet.try_rows().next().is_none());
    let mut rows = sheet.rows();
    assert!(rows.next().is_none());
    assert!(rows.error().is_none());
}

#[test]
fn readonly_formulas_match_eager_with_and_without_cached_values() {
    let dir = readonly_fixture(Some(
        r#"<worksheet><sheetData><row r="1">
            <c r="A1"><f>1+1</f></c>
            <c r="B1"><f>1+1</f><v>2</v></c>
            <c r="C1"><v>42</v></c>
            <c r="D1"><f>6*7</f><v>91</v></c>
        </row></sheetData></worksheet>"#,
    ));
    let path = dir.path().join("input.xlsx");
    let eager = Workbook::open(&path).unwrap();
    let sheet = eager.active().unwrap();
    let expected = ["A1", "B1", "C1", "D1"].map(|coord| sheet.cell(coord).unwrap().value());
    assert_eq!(
        expected,
        [
            &Value::Formula("1+1".into()),
            &Value::Formula("1+1".into()),
            &Value::Number(42.0),
            &Value::Formula("6*7".into()),
        ]
    );

    let wb = Workbook::open_readonly(&path).unwrap();
    let sheet = wb.active().unwrap();
    let mut rows = sheet.try_rows();
    let row = rows.next().unwrap().unwrap();
    assert_eq!(
        row.iter().map(|cell| cell.value()).collect::<Vec<_>>(),
        expected
    );
    assert!(rows.next().is_none());
}

#[test]
fn readonly_formula_round_trip_preserves_exact_text() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("formula.xlsx");
    let formula = Value::Formula(r#"IF(B1<2,"A&B","C")"#.into());
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_cell("A1", formula.clone());
    wb.save(&path).unwrap();

    let wb = Workbook::open_readonly(&path).unwrap();
    let sheet = wb.active().unwrap();
    let mut rows = sheet.rows();
    assert_eq!(rows.next().unwrap()[0].value(), &formula);
    assert!(rows.next().is_none());
    assert!(rows.error().is_none());
}

fn sheet_and_sst_fixture(sheet_xml: &str, shared_strings_xml: Option<&str>) -> tempfile::TempDir {
    let dir = tempfile::tempdir().unwrap();
    let mut source = ZipArchive::new(fs::File::open("samples/test.xlsx").unwrap()).unwrap();
    let mut writer = ZipWriter::new(fs::File::create(dir.path().join("input.xlsx")).unwrap());
    let options = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    for index in 0..source.len() {
        let entry = source.by_index(index).unwrap();
        match entry.name() {
            "xl/worksheets/sheet1.xml" => {
                writer.start_file(entry.name(), options).unwrap();
                writer.write_all(sheet_xml.as_bytes()).unwrap();
            }
            "xl/sharedStrings.xml" => {
                if let Some(sst_xml) = shared_strings_xml {
                    writer.start_file(entry.name(), options).unwrap();
                    writer.write_all(sst_xml.as_bytes()).unwrap();
                }
            }
            _ => writer.raw_copy_file(entry).unwrap(),
        }
    }
    writer.finish().unwrap();
    dir
}

#[test]
fn shared_string_whitespace_preserved_in_eager_and_readonly() {
    let sst_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="7" uniqueCount="7">
  <si>
    <t xml:space="preserve"> 001</t>
  </si>
  <si>
    <t xml:space="preserve">001 </t>
  </si>
  <si>
    <t xml:space="preserve"> 001 </t>
  </si>
  <si>
    <t xml:space="preserve">   </t>
  </si>
  <si>
    <t>hello world</t>
  </si>
  <si>
    <t>plain</t>
  </si>
  <si>
    <r><t xml:space="preserve">foo </t></r>
    <r><t>bar</t></r>
  </si>
</sst>
"#;
    let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s">
        <v> 0 </v>
      </c>
      <c r="B1" t="s">
        <v>1</v>
      </c>
      <c r="C1" t="s">
        <v>2</v>
      </c>
      <c r="D1" t="s">
        <v>3</v>
      </c>
      <c r="E1" t="s">
        <v>4</v>
      </c>
      <c r="F1" t="s">
        <v>5</v>
      </c>
      <c r="G1" t="s">
        <v>6</v>
      </c>
      <c r="H1">
        <v>
          42.5
        </v>
      </c>
      <c r="I1" t="b">
        <v> 1 </v>
      </c>
    </row>
  </sheetData>
</worksheet>
"#;
    let dir = sheet_and_sst_fixture(sheet_xml, Some(sst_xml));
    let path = dir.path().join("input.xlsx");

    let expected = vec![
        Value::String(" 001".into()),
        Value::String("001 ".into()),
        Value::String(" 001 ".into()),
        Value::String("   ".into()),
        Value::String("hello world".into()),
        Value::String("plain".into()),
        Value::String("foo bar".into()),
        Value::Number(42.5),
        Value::Bool(true),
    ];
    let coords = ["A1", "B1", "C1", "D1", "E1", "F1", "G1", "H1", "I1"];

    let eager = Workbook::open(&path).unwrap();
    let sheet = eager.active().unwrap();
    let actual_eager: Vec<Value> = coords
        .iter()
        .map(|coord| sheet.cell(coord).unwrap().value().clone())
        .collect();
    assert_eq!(actual_eager, expected);

    let readonly = Workbook::open_readonly(&path).unwrap();
    let ro_sheet = readonly.active().unwrap();
    let mut rows = ro_sheet.try_rows();
    let row = rows.next().unwrap().unwrap();
    let actual_ro: Vec<Value> = row.iter().map(|cell| cell.value().clone()).collect();
    assert_eq!(actual_ro, expected);
    assert!(rows.next().is_none());
}

#[test]
fn inline_string_whitespace_preserved_in_eager_and_readonly() {
    let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr">
        <is>
          <t xml:space="preserve"> 001</t>
        </is>
      </c>
      <c r="B1" t="inlineStr">
        <is>
          <t xml:space="preserve">001 </t>
        </is>
      </c>
      <c r="C1" t="inlineStr">
        <is>
          <t xml:space="preserve"> 001 </t>
        </is>
      </c>
      <c r="D1" t="inlineStr">
        <is>
          <t xml:space="preserve">   </t>
        </is>
      </c>
      <c r="E1" t="inlineStr">
        <is>
          <t>hello world</t>
        </is>
      </c>
      <c r="F1" t="inlineStr">
        <is>
          <t>plain</t>
        </is>
      </c>
      <c r="G1" t="inlineStr">
        <is>
          <r>
            <t xml:space="preserve">foo </t>
          </r>
          <r>
            <t>bar</t>
          </r>
        </is>
      </c>
      <c r="H1">
        <v>
          42.5
        </v>
      </c>
    </row>
  </sheetData>
</worksheet>
"#;
    let dir = sheet_and_sst_fixture(sheet_xml, None);
    let path = dir.path().join("input.xlsx");

    let expected = vec![
        Value::String(" 001".into()),
        Value::String("001 ".into()),
        Value::String(" 001 ".into()),
        Value::String("   ".into()),
        Value::String("hello world".into()),
        Value::String("plain".into()),
        Value::String("foo bar".into()),
        Value::Number(42.5),
    ];
    let coords = ["A1", "B1", "C1", "D1", "E1", "F1", "G1", "H1"];

    let eager = Workbook::open(&path).unwrap();
    let sheet = eager.active().unwrap();
    let actual_eager: Vec<Value> = coords
        .iter()
        .map(|coord| sheet.cell(coord).unwrap().value().clone())
        .collect();
    assert_eq!(actual_eager, expected);

    let readonly = Workbook::open_readonly(&path).unwrap();
    let ro_sheet = readonly.active().unwrap();
    let mut rows = ro_sheet.try_rows();
    let row = rows.next().unwrap().unwrap();
    let actual_ro: Vec<Value> = row.iter().map(|cell| cell.value().clone()).collect();
    assert_eq!(actual_ro, expected);
    assert!(rows.next().is_none());
}

#[test]
fn writer_emits_xml_space_preserve_only_when_required_and_round_trips() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("whitespace.xlsx");

    let cases = [
        ("A1", " 001", true),
        ("B1", "001 ", true),
        ("C1", " 001 ", true),
        ("D1", "   ", true),
        ("E1", "hello world", false),
        ("F1", "plain", false),
    ];

    let mut wb = Workbook::new();
    {
        let ws = wb.active_mut().unwrap();
        for &(coord, text, _) in &cases {
            ws.set_cell(coord, text);
        }
        ws.set_cell("G1", 42.5_f64);
    }
    wb.save(&path).unwrap();

    let sst_xml = read_zip_entry(&path, "xl/sharedStrings.xml");
    for &(_, text, needs_preserve) in &cases {
        let expected_tag = if needs_preserve {
            format!(r#"<t xml:space="preserve">{text}</t>"#)
        } else {
            format!("<t>{text}</t>")
        };
        assert!(
            sst_xml.contains(&expected_tag),
            "expected {expected_tag:?} in sharedStrings.xml: {sst_xml}"
        );
    }

    let eager = Workbook::open(&path).unwrap();
    let ws = eager.active().unwrap();
    for &(coord, text, _) in &cases {
        assert_eq!(ws.cell(coord).unwrap().text(), Some(text));
    }
    assert_eq!(ws.cell("G1").unwrap().value(), &Value::Number(42.5));

    let readonly = Workbook::open_readonly(&path).unwrap();
    let ro_sheet = readonly.active().unwrap();
    let mut rows = ro_sheet.try_rows();
    let row = rows.next().unwrap().unwrap();
    for (idx, &(_, text, _)) in cases.iter().enumerate() {
        assert_eq!(row[idx].text(), Some(text));
    }
    assert_eq!(row[cases.len()].value(), &Value::Number(42.5));
    assert!(rows.next().is_none());
}

#[test]
fn eager_and_readonly_characterize_formulas_styled_blanks_and_whitespace() {
    let sst_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4">
  <si><t xml:space="preserve"> 001</t></si>
  <si><t xml:space="preserve">001 </t></si>
  <si><t xml:space="preserve"> 001 </t></si>
  <si><t xml:space="preserve">   </t></si>
</sst>
"#;
    // Style 1 in samples/test.xlsx is bold + solid indexed-red fill;
    // Style 2 is indexed-blue font + indexed-yellow fill.
    let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:H3"/>
  <sheetData>
    <row r="1">
      <c r="A1" s="1"><f>1+1</f></c>
      <c r="B1" s="2"><f>SUM(G3:G3)</f><v>99</v></c>
      <c r="C1"><f>IF(A1&lt;2,&quot;A&amp;B&quot;,&quot;C&quot;)</f></c>
    </row>
    <row r="2">
      <c r="A2" s="1"/>
      <c r="B2" s="2"></c>
      <c r="C2"/>
      <c r="D2" s="0"/>
    </row>
    <row r="3">
      <c r="A3" t="s"><v> 0 </v></c>
      <c r="B3" t="s"><v>1</v></c>
      <c r="C3" t="s"><v>2</v></c>
      <c r="D3" t="s"><v>3</v></c>
      <c r="E3" t="inlineStr">
        <is>
          <t xml:space="preserve"> 001 </t>
        </is>
      </c>
      <c r="F3" t="inlineStr">
        <is>
          <r><t xml:space="preserve">foo </t></r>
          <r><t>bar</t></r>
        </is>
      </c>
      <c r="G3" s="1"><v>
        42.5
      </v></c>
      <c r="H3" s="2" t="b"><v> 1 </v></c>
    </row>
  </sheetData>
</worksheet>
"#;
    let dir = sheet_and_sst_fixture(sheet_xml, Some(sst_xml));
    let path = dir.path().join("input.xlsx");

    let eager = Workbook::open(&path).unwrap();
    let eager_ws = eager.active().unwrap();

    // Unstyled self-closing blanks stay absent in eager storage.
    assert!(eager_ws.cell("C2").is_none());
    assert!(eager_ws.cell("D2").is_none());

    let readonly = Workbook::open_readonly(&path).unwrap();
    let ro_rows: Vec<_> = readonly
        .active()
        .unwrap()
        .try_rows()
        .collect::<Result<_, _>>()
        .unwrap();
    assert_eq!(ro_rows.len(), 3);

    // Compare values, coordinates, style_ids, fonts, and fills across both modes.
    for row in &ro_rows {
        assert_eq!(row.len(), 8);
        for ro_cell in row {
            let coord = ro_cell.reference();
            match eager_ws.cell(coord) {
                Some(eager_cell) => {
                    assert_eq!(ro_cell.reference(), eager_cell.reference());
                    assert_eq!(ro_cell.value(), eager_cell.value(), "coord {coord}");
                    assert_eq!(ro_cell.style_id(), eager_cell.style_id(), "coord {coord}");
                    assert_eq!(ro_cell.font(), eager_cell.font(), "coord {coord}");
                    assert_eq!(ro_cell.fill(), eager_cell.fill(), "coord {coord}");
                }
                None => {
                    assert_eq!(ro_cell.value(), &Value::Empty, "coord {coord}");
                    assert_eq!(ro_cell.style_id(), StyleId::default(), "coord {coord}");
                }
            }
        }
    }

    // Explicit spot checks for #64 (formulas), #65 (styled blanks), #66 (whitespace + numbers).
    assert_eq!(ro_rows[0][0].value(), &Value::Formula("1+1".into()));
    assert_eq!(ro_rows[0][0].style_id(), StyleId(1));
    assert_eq!(ro_rows[0][1].value(), &Value::Formula("SUM(G3:G3)".into()));
    assert_eq!(ro_rows[0][1].style_id(), StyleId(2));
    assert_eq!(
        ro_rows[0][2].value(),
        &Value::Formula(r#"IF(A1<2,"A&B","C")"#.into())
    );

    assert_eq!(ro_rows[1][0].value(), &Value::Empty);
    assert_eq!(ro_rows[1][0].style_id(), StyleId(1));
    assert!(ro_rows[1][0].font().unwrap().bold);
    assert_eq!(
        ro_rows[1][0].fill().unwrap().fg_color,
        Some(Color::Indexed(2))
    );
    assert_eq!(ro_rows[1][1].value(), &Value::Empty);
    assert_eq!(ro_rows[1][1].style_id(), StyleId(2));

    assert_eq!(ro_rows[2][0].text(), Some(" 001"));
    assert_eq!(ro_rows[2][1].text(), Some("001 "));
    assert_eq!(ro_rows[2][2].text(), Some(" 001 "));
    assert_eq!(ro_rows[2][3].text(), Some("   "));
    assert_eq!(ro_rows[2][4].text(), Some(" 001 "));
    assert_eq!(ro_rows[2][5].text(), Some("foo bar"));
    assert_eq!(ro_rows[2][6].value(), &Value::Number(42.5));
    assert_eq!(ro_rows[2][6].style_id(), StyleId(1));
    assert_eq!(ro_rows[2][7].value(), &Value::Bool(true));
    assert_eq!(ro_rows[2][7].style_id(), StyleId(2));
}

#[test]
fn eager_and_readonly_both_reject_malformed_cell_events() {
    for bad_cell in [
        r#"<c r="A1"><v>&broken;</v></c>"#,
        r#"<c r="A1"><f>&broken;</f></c>"#,
        r#"<c r="A1" t="inlineStr"><is><t>&broken;</t></is></c>"#,
        r#"<c r="&broken;"/>"#,
    ] {
        let xml = format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">{bad_cell}</row></sheetData></worksheet>"#
        );
        let dir = readonly_fixture(Some(&xml));
        let path = dir.path().join("input.xlsx");

        assert!(
            Workbook::open(&path).is_err(),
            "eager reader must reject malformed cell: {bad_cell}"
        );
        let wb = Workbook::open_readonly(&path).unwrap();
        let err = wb
            .active()
            .unwrap()
            .try_rows()
            .find_map(Result::err)
            .unwrap_or_else(|| panic!("readonly reader must reject malformed cell: {bad_cell}"));
        assert!(err.to_string().contains("Hoja1"), "{err}");
    }
}

#[test]
fn readonly_reports_one_error_after_valid_rows() {
    for suffix in [
        r#"<row r="2"><c r="A2"></row></sheetData></worksheet>"#,
        r#"<row r="2"><c r="A2"><v>5"#,
        "</sheetData></worksheet><x/>",
        "</sheetData></worksheet>junk",
        "",
        r#"<row r="2"><c r="A2"><v>&broken;</v></c></row></sheetData></worksheet>"#,
        r#"<row r="2"><c r="A2"><f>&broken;</f></c></row></sheetData></worksheet>"#,
        r#"<row r="2"><c r="&broken;"/></row></sheetData></worksheet>"#,
        r#"<row r="&broken;"></row></sheetData></worksheet>"#,
    ] {
        let xml =
            format!(r#"<worksheet><sheetData><row r="1"><c r="A1"><v>42</v></c></row>{suffix}"#);
        let dir = readonly_fixture(Some(&xml));
        let wb = Workbook::open_readonly(dir.path().join("input.xlsx")).unwrap();
        let sheet = wb.active().unwrap();
        let mut rows = sheet.try_rows();
        assert_eq!(
            rows.next().unwrap().unwrap()[0].value(),
            &Value::Number(42.0)
        );
        let err = rows
            .next()
            .expect("expected an error, not EOF")
            .unwrap_err();
        assert!(err.to_string().contains("Hoja1"), "{err}");
        assert!(rows.next().is_none());
        assert!(rows.next().is_none());

        let mut legacy = sheet.rows();
        assert_eq!(legacy.next().unwrap()[0].value(), &Value::Number(42.0));
        assert!(legacy.next().is_none());
        assert_eq!(legacy.error().unwrap().to_string(), err.to_string());
        assert!(legacy.next().is_none());
    }
}

#[test]
fn readonly_reports_checksum_failure_after_last_row() {
    let dir = readonly_fixture(Some(
        r#"<worksheet><sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData></worksheet>"#,
    ));
    let path = dir.path().join("input.xlsx");
    // Change the stored XML without updating its ZIP checksum.
    let mut bytes = fs::read(&path).unwrap();
    let value = bytes.windows(5).position(|w| w == b"<v>42").unwrap();
    bytes[value + 4] = b'3';
    fs::write(&path, bytes).unwrap();

    let wb = Workbook::open_readonly(path).unwrap();
    let sheet = wb.active().unwrap();
    let mut rows = sheet.try_rows();
    assert_eq!(
        rows.next().unwrap().unwrap()[0].value(),
        &Value::Number(43.0)
    );
    let err = rows.next().unwrap().unwrap_err();
    assert!(matches!(err, OxlsxError::Io(_)), "{err}");
    assert!(err.to_string().contains("Hoja1"), "{err}");
    assert!(err.to_string().contains("checksum"), "{err}");
    assert!(rows.next().is_none());
}

#[test]
fn readonly_sheetnames() {
    let wb = Workbook::open_readonly("samples/multi_sheet.xlsx").unwrap();
    assert_eq!(wb.sheetnames(), vec!["Empleados", "Productos"]);
}

#[test]
fn readonly_active_title() {
    let wb = Workbook::open_readonly("samples/multi_sheet.xlsx").unwrap();
    assert_eq!(wb.active().unwrap().title(), "Empleados");
}

#[test]
fn readonly_sheet_by_index() {
    let wb = Workbook::open_readonly("samples/multi_sheet.xlsx").unwrap();
    assert_eq!(wb.sheet(1).unwrap().title(), "Productos");
}

#[test]
fn readonly_rows_a1_value() {
    let wb = Workbook::open_readonly("samples/test.xlsx").unwrap();
    let ws = wb.sheet(0).unwrap();
    let first_row = ws.rows().next().unwrap();
    assert_eq!(first_row[0].value(), &Value::String("Hola".to_string()));
}

#[test]
fn readonly_rows_c1_value() {
    let wb = Workbook::open_readonly("samples/test.xlsx").unwrap();
    let ws = wb.sheet(0).unwrap();
    let first_row = ws.rows().next().unwrap();
    assert_eq!(first_row[2].value(), &Value::Number(42.0));
}

#[test]
fn readonly_rows_multi_sheet() {
    let wb = Workbook::open_readonly("samples/multi_sheet.xlsx").unwrap();
    let ws = wb.sheet(1).unwrap();
    let first_row = ws.rows().next().unwrap();
    assert_eq!(first_row[0].value(), &Value::String("Laptop".to_string()));
}

#[test]
fn readonly_rows_beyond_64_mib() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("large.xlsx");
    let mut source = ZipArchive::new(fs::File::open("samples/test.xlsx").unwrap()).unwrap();
    let mut writer = ZipWriter::new(fs::File::create(&path).unwrap());
    const SHEET: &str = "xl/worksheets/sheet1.xml";
    for index in 0..source.len() {
        let entry = source.by_index(index).unwrap();
        if entry.name() != SHEET {
            writer.raw_copy_file(entry).unwrap();
        }
    }

    let options = SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated)
        .compression_level(Some(1));
    writer.start_file(SHEET, options).unwrap();
    writer
        .write_all(br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#)
        .unwrap();
    // Keep individual cells small and the ZIP compressible. The text alone
    // reaches 64 MiB before the final two rows, independent of XML overhead.
    let padding = "x".repeat(16 * 1024);
    for row in 1..=4096 {
        write!(
            writer,
            r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c><c r="B{row}" t="inlineStr"><is><t>{padding}</t></is></c></row>"#
        )
        .unwrap();
    }
    writer
        .write_all(br#"<row r="4097"><c r="A4097"><v>4097</v></c></row><row r="4098"><c r="A4098"><v>99999</v></c></row></sheetData></worksheet>"#)
        .unwrap();
    drop(writer.finish().unwrap());

    let wb = Workbook::open_readonly(&path).unwrap();
    let ws = wb.active().unwrap();
    let mut rows = ws.rows();
    for expected in 1..=4097 {
        let row = rows
            .next()
            .unwrap_or_else(|| panic!("missing row {expected}"));
        assert_eq!(row[0].value(), &Value::Number(f64::from(expected)));
        if expected == 2048 {
            // Restarting the sheet must not move the first iterator's cursor.
            assert_eq!(ws.rows().next().unwrap()[0].value(), &Value::Number(1.0));
        }
    }
    assert_eq!(rows.next().unwrap()[0].value(), &Value::Number(99999.0));
    assert!(rows.next().is_none());
}

#[test]
fn readonly_interleaves_stored_and_deflated_sheets() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("mixed.xlsx");
    let mut source = ZipArchive::new(fs::File::open("samples/multi_sheet.xlsx").unwrap()).unwrap();
    let mut writer = ZipWriter::new(fs::File::create(&path).unwrap());
    for index in 0..source.len() {
        let entry = source.by_index(index).unwrap();
        let (method, sign) = match entry.name() {
            "xl/worksheets/sheet1.xml" => (zip::CompressionMethod::Stored, -1),
            "xl/worksheets/sheet2.xml" => (zip::CompressionMethod::Deflated, 1),
            _ => {
                writer.raw_copy_file(entry).unwrap();
                continue;
            }
        };
        let options = SimpleFileOptions::default().compression_method(method);
        writer.start_file(entry.name(), options).unwrap();
        writer
            .write_all(br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#)
            .unwrap();
        // Force multiple input buffer refills in both iterators.
        for r in 1..=4096 {
            write!(
                writer,
                r#"<row r="{r}"><c r="A{r}"><v>{}</v></c></row>"#,
                sign * r
            )
            .unwrap();
        }
        writer.write_all(b"</sheetData></worksheet>").unwrap();
    }
    drop(writer.finish().unwrap());

    let wb = Workbook::open_readonly(path).unwrap();
    let first = wb.sheet(0).unwrap();
    let second = wb.sheet(1).unwrap();
    let mut stored = first.rows();
    let mut deflated = second.rows();
    for r in 1..=4096 {
        assert_eq!(
            stored.next().unwrap()[0].value(),
            &Value::Number(-f64::from(r))
        );
        assert_eq!(
            deflated.next().unwrap()[0].value(),
            &Value::Number(f64::from(r))
        );
    }
    assert!(stored.next().is_none());
    assert!(deflated.next().is_none());
}

#[test]
fn readonly_independent_iterators() {
    let wb = Workbook::open_readonly("samples/test.xlsx").unwrap();
    let ws = wb.sheet(0).unwrap();

    let mut rows_a = ws.rows();
    let mut rows_b = ws.rows();

    let row_a = rows_a.next().unwrap();
    let row_b = rows_b.next().unwrap();

    assert_eq!(row_a[0].value(), row_b[0].value());
    assert_eq!(row_a[2].value(), row_b[2].value());
}

#[test]
fn readonly_streaming_style_resolution() {
    let wb = Workbook::open_readonly("samples/test.xlsx").unwrap();
    let ws = wb.sheet(0).unwrap();
    let first_row = ws.rows().next().unwrap();

    assert!(first_row[0].font().unwrap().bold);
    assert_eq!(
        first_row[0].fill().unwrap().fg_color,
        Some(Color::Indexed(2))
    );
    assert_eq!(first_row[1].font().unwrap().color, Some(Color::Indexed(4)));
    assert_eq!(
        first_row[1].fill().unwrap().fg_color,
        Some(Color::Indexed(5))
    );
}

#[test]
fn rmw_modify_string_cell() {
    let path = temp_path("oxlsx_rmw_modify_string.xlsx");
    let mut wb = Workbook::open("samples/test.xlsx").unwrap();
    wb.active_mut().unwrap().set_cell("A1", "Modified");
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.sheet(0).unwrap().cell("A1").unwrap().value(),
        &Value::String("Modified".to_string())
    );

    fs::remove_file(path).ok();
}

#[test]
fn rmw_modify_number_cell() {
    let path = temp_path("oxlsx_rmw_modify_number.xlsx");
    let mut wb = Workbook::open("samples/test.xlsx").unwrap();
    wb.active_mut().unwrap().set_cell("C1", 99.0_f64);
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.sheet(0).unwrap().cell("C1").unwrap().value(),
        &Value::Number(99.0)
    );

    fs::remove_file(path).ok();
}

#[test]
fn rmw_add_new_cell() {
    let path = temp_path("oxlsx_rmw_add_new_cell.xlsx");
    let mut wb = Workbook::open("samples/test.xlsx").unwrap();
    wb.active_mut().unwrap().set_cell("D1", "New");
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.sheet(0).unwrap().cell("D1").unwrap().value(),
        &Value::String("New".to_string())
    );

    fs::remove_file(path).ok();
}

#[test]
fn rmw_preserves_other_cells() {
    let path = temp_path("oxlsx_rmw_preserve_other_cells.xlsx");
    let mut wb = Workbook::open("samples/test.xlsx").unwrap();
    wb.active_mut().unwrap().set_cell("A1", "Changed");
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.sheet(0).unwrap().cell("B1").unwrap().value(),
        &Value::String("Hola".to_string())
    );

    fs::remove_file(path).ok();
}

#[test]
fn rmw_preserves_unmodified_styles() {
    let path = temp_path("oxlsx_rmw_preserve_styles.xlsx");
    let mut wb = Workbook::open("samples/test.xlsx").unwrap();
    wb.active_mut().unwrap().set_cell("C1", 99.0_f64);
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert!(
        wb2.sheet(0)
            .unwrap()
            .cell("A1")
            .unwrap()
            .font()
            .unwrap()
            .bold
    );

    fs::remove_file(path).ok();
}

#[test]
fn rmw_multi_sheet_modify() {
    let path = temp_path("oxlsx_rmw_multi_sheet.xlsx");
    let mut wb = Workbook::open("samples/multi_sheet.xlsx").unwrap();
    wb.sheet_mut(0).unwrap().set_cell("A1", "Pedro");
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.sheet(1).unwrap().cell("A1").unwrap().value(),
        &Value::String("Laptop".to_string())
    );

    fs::remove_file(path).ok();
}

#[test]
fn rmw_save_to_same_path() {
    let path = temp_path("oxlsx_rmw_same_path.xlsx");
    fs::copy("samples/test.xlsx", &path).unwrap();

    let mut wb = Workbook::open(&path).unwrap();
    wb.active_mut().unwrap().set_cell("A1", "SamePath");
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.sheet(0).unwrap().cell("A1").unwrap().value(),
        &Value::String("SamePath".to_string())
    );

    fs::remove_file(path).ok();
}

#[test]
fn write_formula_cell() {
    let path = temp_path("oxlsx_write_formula.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut()
        .unwrap()
        .set_cell("A1", Value::Formula("SUM(B1:B3)".to_string()));
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.sheet(0).unwrap().cell("A1").unwrap().value(),
        &Value::Formula("SUM(B1:B3)".to_string())
    );

    fs::remove_file(path).ok();
}

#[test]
fn write_date_with_num_fmt() {
    let path = temp_path("oxlsx_write_date_num_fmt.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_cell(
        "A1",
        Value::Date(NaiveDate::from_ymd_opt(2025, 1, 21).unwrap()),
    );
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.sheet(0).unwrap().cell("A1").unwrap().value(),
        &Value::Date(NaiveDate::from_ymd_opt(2025, 1, 21).unwrap())
    );

    fs::remove_file(path).ok();
}

#[test]
fn write_column_width() {
    let path = temp_path("oxlsx_write_column_width.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().column_width(1, 20.0);
    wb.save(&path).unwrap();

    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(sheet_xml.contains("customWidth=\"1\""));

    fs::remove_file(path).ok();
}

#[test]
fn write_row_height() {
    let path = temp_path("oxlsx_write_row_height.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_cell("A1", "x");
    wb.active_mut().unwrap().row_height(1, 30.0);
    wb.save(&path).unwrap();

    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(sheet_xml.contains("customHeight=\"1\""));

    fs::remove_file(path).ok();
}

#[test]
fn write_merge_cells() {
    let path = temp_path("oxlsx_write_merge_cells.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().merge_cells("A1:C1");
    wb.save(&path).unwrap();

    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(sheet_xml.contains("<mergeCell ref=\"A1:C1\"/>"));

    fs::remove_file(path).ok();
}

#[test]
fn write_unmerge_cells() {
    let path = temp_path("oxlsx_write_unmerge_cells.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.merge_cells("A1:C1");
    ws.unmerge_cells("A1:C1");
    wb.save(&path).unwrap();

    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(!sheet_xml.contains("mergeCell"));

    fs::remove_file(path).ok();
}

#[test]
fn comment_round_trip() {
    let path = temp_path("oxlsx_comment_round_trip.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.set_cell("B2", "Cell with comment");
    ws.set_cell_comment(
        "B2",
        Comment {
            text: "Hello from comment".to_string(),
            author: "Alice".to_string(),
        },
    );

    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let comment = wb2.active().unwrap().cell("B2").unwrap().comment().unwrap();
    assert_eq!(comment.text, "Hello from comment");
    assert_eq!(comment.author, "Alice");

    fs::remove_file(path).ok();
}

#[test]
fn comment_write_new_cell() {
    let path = temp_path("oxlsx_comment_write_new_cell.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_cell_comment(
        "C3",
        Comment {
            text: "Newly added".to_string(),
            author: "Bob".to_string(),
        },
    );

    wb.save(&path).unwrap();

    let sheet_rels = read_zip_entry(&path, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(sheet_rels.contains("/relationships/comments"));
    assert!(sheet_rels.contains("/relationships/vmlDrawing"));

    // Bug #274: on a from-scratch sheet the comment and vmlDrawing rels were
    // both allocated `rId1`, producing duplicate `@Id` (an xsd:ID) — an OPC
    // violation Excel may flag for repair. Every relationship Id must be unique.
    let rel_ids = relationship_ids(&sheet_rels);
    let mut unique = rel_ids.clone();
    unique.sort();
    unique.dedup();
    assert_eq!(
        unique.len(),
        rel_ids.len(),
        "duplicate relationship Id found in {sheet_rels}"
    );

    // `<legacyDrawing r:id=...>` must resolve to the vmlDrawing rel, NOT the
    // comments rel.
    let vml_id = rel_id_for_type(&sheet_rels, "/relationships/vmlDrawing");
    let comments_id = rel_id_for_type(&sheet_rels, "/relationships/comments");
    assert_ne!(vml_id, comments_id);
    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(
        sheet_xml.contains(&format!("<legacyDrawing r:id=\"{vml_id}\"")),
        "legacyDrawing must point to vml rel {vml_id} in {sheet_xml}"
    );

    let wb2 = Workbook::open(&path).unwrap();
    let comment = wb2.active().unwrap().cell("C3").unwrap().comment().unwrap();
    assert_eq!(comment.text, "Newly added");
    assert_eq!(comment.author, "Bob");

    fs::remove_file(path).ok();
}

#[test]
fn sheet_comment_relationships_preserved() {
    let seed_path = temp_path("oxlsx_comment_preserve_seed.xlsx");
    let out_path = temp_path("oxlsx_comment_preserve_out.xlsx");

    let mut seed = Workbook::new();
    seed.active_mut().unwrap().set_cell_comment(
        "A1",
        Comment {
            text: "Seed".to_string(),
            author: "Author".to_string(),
        },
    );
    seed.save(&seed_path).unwrap();
    inject_unrelated_sheet_rel(&seed_path);

    let mut wb = Workbook::open(&seed_path).unwrap();
    wb.active_mut().unwrap().set_cell_comment(
        "A1",
        Comment {
            text: "Updated".to_string(),
            author: "Author".to_string(),
        },
    );
    wb.save(&out_path).unwrap();

    let rels = read_zip_entry(&out_path, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(rels.contains("relationships/printerSettings"));
    assert!(rels.contains("relationships/comments"));
    assert!(rels.contains("relationships/vmlDrawing"));

    fs::remove_file(seed_path).ok();
    fs::remove_file(out_path).ok();
}

#[test]
fn phase9_empty_worksheet_bounds_and_rows_are_defined() {
    let wb = Workbook::new();
    let ws = wb.active().unwrap();

    assert_eq!(ws.min_row(), 1);
    assert_eq!(ws.max_row(), 1);
    assert_eq!(ws.min_column(), 1);
    assert_eq!(ws.max_column(), 1);

    let rows = ws.rows();
    assert_eq!(rows.len(), 1);
    assert_eq!(rows[0].len(), 1);
    assert_eq!(rows[0][0].value(), &Value::Empty);
}

#[test]
fn phase9_rows_columns_and_values_match_rectangular_iteration() {
    let wb = Workbook::open("samples/test.xlsx").unwrap();
    let ws = wb.active().unwrap();

    let rows = ws.rows();
    assert_eq!(rows.len(), 1);
    assert_eq!(rows[0].len(), 3);
    assert_eq!(rows[0][0].value(), &Value::String("Hola".to_string()));
    assert_eq!(rows[0][1].value(), &Value::String("Hola".to_string()));
    assert_eq!(rows[0][2].value(), &Value::Number(42.0));

    let columns = ws.columns();
    assert_eq!(columns.len(), 3);
    assert_eq!(columns[0].len(), 1);
    assert_eq!(columns[0][0].value(), &Value::String("Hola".to_string()));
    assert_eq!(columns[2][0].value(), &Value::Number(42.0));

    let values = ws.values();
    assert_eq!(
        values,
        vec![vec![
            Value::String("Hola".to_string()),
            Value::String("Hola".to_string()),
            Value::Number(42.0)
        ]]
    );
}

#[test]
fn write_shared_strings() {
    let path = temp_path("oxlsx_write_shared_strings.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.set_cell("A1", "hello");
    ws.set_cell("A2", "hello");
    ws.set_cell("A3", "hello");
    wb.save(&path).unwrap();

    let shared_strings_xml = read_zip_entry(&path, "xl/sharedStrings.xml");
    let count = shared_strings_xml
        .match_indices("<si><t>hello</t></si>")
        .count();
    assert_eq!(count, 1);

    fs::remove_file(path).ok();
}

#[test]
fn write_shared_strings_index() {
    let path = temp_path("oxlsx_write_shared_strings_index.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.set_cell("A1", "hello");
    ws.set_cell("B1", "world");
    wb.save(&path).unwrap();

    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(sheet_xml.contains("r=\"A1\""));
    assert!(sheet_xml.contains("r=\"B1\""));
    assert!(sheet_xml.contains("t=\"s\""));
    assert!(sheet_xml.contains("<v>0</v>"));
    assert!(sheet_xml.contains("<v>1</v>"));

    fs::remove_file(path).ok();
}

#[test]
fn freeze_panes_round_trip_existing_workbook() {
    let seeded_path = temp_path("oxlsx_freeze_seed.xlsx");
    let out_path = temp_path("oxlsx_freeze_roundtrip.xlsx");

    let wb_seed = Workbook::new();
    wb_seed.save(&seeded_path).unwrap();
    inject_sheet_freeze_pane(&seeded_path, "B2");

    let wb = Workbook::open(&seeded_path).unwrap();
    assert_eq!(wb.active().unwrap().freeze_panes(), Some("B2"));

    wb.save(&out_path).unwrap();
    let wb_reloaded = Workbook::open(&out_path).unwrap();
    assert_eq!(wb_reloaded.active().unwrap().freeze_panes(), Some("B2"));

    fs::remove_file(seeded_path).ok();
    fs::remove_file(out_path).ok();
}

#[test]
fn freeze_panes_write_new_workbook() {
    let path = temp_path("oxlsx_freeze_write_new.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_freeze_panes(Some("B2"));
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(wb2.active().unwrap().freeze_panes(), Some("B2"));

    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(sheet_xml.contains("<sheetViews>"));
    assert!(sheet_xml.contains("state=\"frozen\""));
    assert!(sheet_xml.contains("topLeftCell=\"B2\""));

    fs::remove_file(path).ok();
}

#[test]
fn freeze_panes_clear_removes_pane() {
    let seeded_path = temp_path("oxlsx_freeze_clear_seed.xlsx");
    let out_path = temp_path("oxlsx_freeze_clear_out.xlsx");

    let wb_seed = Workbook::new();
    wb_seed.save(&seeded_path).unwrap();
    inject_sheet_freeze_pane(&seeded_path, "B2");

    let mut wb = Workbook::open(&seeded_path).unwrap();
    assert_eq!(wb.active().unwrap().freeze_panes(), Some("B2"));
    wb.active_mut().unwrap().set_freeze_panes(None);
    wb.save(&out_path).unwrap();

    let wb2 = Workbook::open(&out_path).unwrap();
    assert_eq!(wb2.active().unwrap().freeze_panes(), None);

    let sheet_xml = read_zip_entry(&out_path, "xl/worksheets/sheet1.xml");
    assert!(!sheet_xml.contains("<pane"));

    fs::remove_file(seeded_path).ok();
    fs::remove_file(out_path).ok();
}

#[test]
fn print_area_round_trip_existing_workbook() {
    let seeded_path = temp_path("oxlsx_print_area_seed.xlsx");
    let out_path = temp_path("oxlsx_print_area_roundtrip.xlsx");

    let wb_seed = Workbook::new();
    wb_seed.save(&seeded_path).unwrap();
    inject_workbook_defined_names(
        &seeded_path,
        "<definedNames><definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">'Sheet'!$A$1:$C$10</definedName><definedName name=\"KeepMe\">Sheet!$D$1</definedName></definedNames>",
    );

    let wb = Workbook::open(&seeded_path).unwrap();
    assert_eq!(
        wb.active().unwrap().print_area(),
        Some("'Sheet'!$A$1:$C$10".to_string())
    );

    wb.save(&out_path).unwrap();
    let wb2 = Workbook::open(&out_path).unwrap();
    assert_eq!(
        wb2.active().unwrap().print_area(),
        Some("'Sheet'!$A$1:$C$10".to_string())
    );

    let workbook_xml = read_zip_entry(&out_path, "xl/workbook.xml");
    assert!(workbook_xml.contains("_xlnm.Print_Area"));
    assert!(
        workbook_xml.contains("&apos;Sheet&apos;!$A$1:$C$10")
            || workbook_xml.contains("'Sheet'!$A$1:$C$10")
    );
    assert!(workbook_xml.contains("KeepMe"));

    fs::remove_file(seeded_path).ok();
    fs::remove_file(out_path).ok();
}

#[test]
fn print_area_write_new_workbook() {
    let path = temp_path("oxlsx_print_area_write_new.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_print_area(Some("$B$2:$D$20"));
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.active().unwrap().print_area(),
        Some("'Sheet'!$B$2:$D$20".to_string())
    );

    let workbook_xml = read_zip_entry(&path, "xl/workbook.xml");
    assert!(workbook_xml.contains("_xlnm.Print_Area"));
    // XML escapes ' to &apos;
    assert!(
        workbook_xml.contains("&apos;Sheet&apos;!$B$2:$D$20")
            || workbook_xml.contains("'Sheet'!$B$2:$D$20")
    );

    fs::remove_file(path).ok();
}

#[test]
fn print_area_clear_removes_defined_name() {
    let seeded_path = temp_path("oxlsx_print_area_clear_seed.xlsx");
    let out_path = temp_path("oxlsx_print_area_clear_out.xlsx");

    let wb_seed = Workbook::new();
    wb_seed.save(&seeded_path).unwrap();
    inject_workbook_defined_names(
        &seeded_path,
        "<definedNames><definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">'Sheet'!$A$1:$A$5</definedName><definedName name=\"KeepMe\">Sheet!$D$1</definedName></definedNames>",
    );

    let mut wb = Workbook::open(&seeded_path).unwrap();
    assert_eq!(
        wb.active().unwrap().print_area(),
        Some("'Sheet'!$A$1:$A$5".to_string())
    );
    wb.active_mut().unwrap().set_print_area(None);
    wb.save(&out_path).unwrap();

    let wb2 = Workbook::open(&out_path).unwrap();
    assert_eq!(wb2.active().unwrap().print_area(), None);

    let workbook_xml = read_zip_entry(&out_path, "xl/workbook.xml");
    assert!(!workbook_xml.contains("_xlnm.Print_Area"));
    assert!(workbook_xml.contains("KeepMe"));

    fs::remove_file(seeded_path).ok();
    fs::remove_file(out_path).ok();
}

#[test]
fn print_title_rows_and_cols_round_trip_existing_workbook() {
    let seeded_path = temp_path("oxlsx_print_titles_seed.xlsx");
    let out_path = temp_path("oxlsx_print_titles_roundtrip.xlsx");

    let wb_seed = Workbook::new();
    wb_seed.save(&seeded_path).unwrap();
    inject_workbook_defined_names(
        &seeded_path,
        "<definedNames><definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">'Sheet'!$A:$C,'Sheet'!$1:$3</definedName><definedName name=\"KeepMe\">Sheet!$D$1</definedName></definedNames>",
    );

    let wb = Workbook::open(&seeded_path).unwrap();
    let ws = wb.active().unwrap();
    assert_eq!(ws.print_title_cols(), Some("$A:$C"));
    assert_eq!(ws.print_title_rows(), Some("$1:$3"));

    wb.save(&out_path).unwrap();
    let wb2 = Workbook::open(&out_path).unwrap();
    let ws2 = wb2.active().unwrap();
    assert_eq!(ws2.print_title_cols(), Some("$A:$C"));
    assert_eq!(ws2.print_title_rows(), Some("$1:$3"));

    let workbook_xml = read_zip_entry(&out_path, "xl/workbook.xml");
    assert!(workbook_xml.contains("_xlnm.Print_Titles"));
    assert!(workbook_xml.contains("KeepMe"));

    fs::remove_file(seeded_path).ok();
    fs::remove_file(out_path).ok();
}

#[test]
fn print_title_rows_and_cols_write_new_workbook() {
    let path = temp_path("oxlsx_print_titles_write_new.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.set_print_title_rows(Some("$1:$2"));
    ws.set_print_title_cols(Some("$A:$B"));
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let ws2 = wb2.active().unwrap();
    assert_eq!(ws2.print_title_rows(), Some("$1:$2"));
    assert_eq!(ws2.print_title_cols(), Some("$A:$B"));

    let workbook_xml = read_zip_entry(&path, "xl/workbook.xml");
    assert!(workbook_xml.contains("_xlnm.Print_Titles"));
    assert!(
        workbook_xml.contains("&apos;Sheet&apos;!$1:$2") || workbook_xml.contains("'Sheet'!$1:$2")
    );
    assert!(
        workbook_xml.contains("&apos;Sheet&apos;!$A:$B") || workbook_xml.contains("'Sheet'!$A:$B")
    );

    fs::remove_file(path).ok();
}

#[test]
fn print_title_rows_and_cols_clear_removes_defined_name() {
    let seeded_path = temp_path("oxlsx_print_titles_clear_seed.xlsx");
    let out_path = temp_path("oxlsx_print_titles_clear_out.xlsx");

    let wb_seed = Workbook::new();
    wb_seed.save(&seeded_path).unwrap();
    inject_workbook_defined_names(
        &seeded_path,
        "<definedNames><definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">'Sheet'!$A:$C,'Sheet'!$1:$3</definedName><definedName name=\"KeepMe\">Sheet!$D$1</definedName></definedNames>",
    );

    let mut wb = Workbook::open(&seeded_path).unwrap();
    let ws = wb.active_mut().unwrap();
    ws.set_print_title_rows(None);
    assert_eq!(ws.print_title_cols(), Some("$A:$C"));
    wb.save(&out_path).unwrap();

    let wb2 = Workbook::open(&out_path).unwrap();
    let ws2 = wb2.active().unwrap();
    assert_eq!(ws2.print_title_rows(), None);
    assert_eq!(ws2.print_title_cols(), Some("$A:$C"));

    let workbook_xml = read_zip_entry(&out_path, "xl/workbook.xml");
    assert!(workbook_xml.contains("_xlnm.Print_Titles"));
    assert!(!workbook_xml.contains("$1:$3"));
    assert!(workbook_xml.contains("$A:$C"));
    assert!(workbook_xml.contains("KeepMe"));

    fs::remove_file(seeded_path).ok();
    fs::remove_file(out_path).ok();
}

#[test]
fn print_settings_accept_bare_ranges_without_dollar_sign() {
    let path = temp_path("oxlsx_print_bare_ranges.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();

    // Test bare ranges without $ anchors (openpyxl documented format)
    ws.set_print_title_rows(Some("1:3"));
    ws.set_print_title_cols(Some("A:C"));
    ws.set_print_area(Some("A1:D4"));

    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let ws2 = wb2.active().unwrap();

    // Getters should return absolute form (qualified for print_area, bare for titles)
    assert_eq!(ws2.print_title_rows(), Some("$1:$3"));
    assert_eq!(ws2.print_title_cols(), Some("$A:$C"));
    assert_eq!(ws2.print_area(), Some("'Sheet'!$A$1:$D$4".to_string()));

    // Verify serialization includes sheet qualifier and absolute anchors
    let workbook_xml = read_zip_entry(&path, "xl/workbook.xml");
    assert!(
        workbook_xml.contains("&apos;Sheet&apos;!$1:$3") || workbook_xml.contains("'Sheet'!$1:$3")
    );
    assert!(
        workbook_xml.contains("&apos;Sheet&apos;!$A:$C") || workbook_xml.contains("'Sheet'!$A:$C")
    );
    assert!(
        workbook_xml.contains("&apos;Sheet&apos;!$A$1:$D$4")
            || workbook_xml.contains("'Sheet'!$A$1:$D$4")
    );

    fs::remove_file(path).ok();
}

#[test]
fn print_settings_strip_sheet_prefix_on_input() {
    let path = temp_path("oxlsx_print_strip_prefix.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();

    // Test with sheet prefix (should be stripped and stored bare)
    ws.set_print_title_rows(Some("'Sheet'!$1:$2"));
    ws.set_print_title_cols(Some("'OtherSheet'!$A:$B"));
    ws.set_print_area(Some("Sheet!$A$1:$D$4"));

    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let ws2 = wb2.active().unwrap();

    // Getters: print_area returns qualified, titles return bare
    assert_eq!(ws2.print_title_rows(), Some("$1:$2"));
    assert_eq!(ws2.print_title_cols(), Some("$A:$B"));
    assert_eq!(ws2.print_area(), Some("'Sheet'!$A$1:$D$4".to_string()));

    // Serialization adds the correct sheet prefix (current sheet, not input prefix)
    let workbook_xml = read_zip_entry(&path, "xl/workbook.xml");
    assert!(
        workbook_xml.contains("&apos;Sheet&apos;!$1:$2") || workbook_xml.contains("'Sheet'!$1:$2")
    );
    assert!(
        workbook_xml.contains("&apos;Sheet&apos;!$A:$B") || workbook_xml.contains("'Sheet'!$A:$B")
    );
    assert!(
        workbook_xml.contains("&apos;Sheet&apos;!$A$1:$D$4")
            || workbook_xml.contains("'Sheet'!$A$1:$D$4")
    );

    fs::remove_file(path).ok();
}

// STEP 1 TDD: Tests that mirror openpyxl behavior EXACTLY (based on probe results)

#[test]
fn openpyxl_mirror_print_area_getter_returns_qualified_absolute() {
    let path = temp_path("test_print_area_qualified.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_print_area(Some("A1:D4"));
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    // MUST return qualified form like openpyxl: 'Sheet'!$A$1:$D$4
    assert_eq!(
        wb2.active().unwrap().print_area(),
        Some("'Sheet'!$A$1:$D$4".to_string())
    );

    fs::remove_file(path).ok();
}

#[test]
fn openpyxl_mirror_print_area_multi_range_qualified() {
    let path = temp_path("test_print_area_multi.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_print_area(Some("A1:B2,D1:E2"));
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    // MUST return qualified form for EACH segment
    assert_eq!(
        wb2.active().unwrap().print_area(),
        Some("'Sheet'!$A$1:$B$2,'Sheet'!$D$1:$E$2".to_string())
    );

    fs::remove_file(path).ok();
}

#[test]
fn openpyxl_mirror_print_area_xml_exact_match() {
    let path = temp_path("test_print_area_xml.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_print_area(Some("A1:D4"));
    wb.save(&path).unwrap();

    let workbook_xml = read_zip_entry(&path, "xl/workbook.xml");
    // EXACT assertion — no loose contains
    assert!(workbook_xml.contains(
        r#"<definedName name="_xlnm.Print_Area" localSheetId="0">&apos;Sheet&apos;!$A$1:$D$4</definedName>"#
    ));

    fs::remove_file(path).ok();
}

#[test]
fn openpyxl_mirror_print_area_multi_range_xml_exact() {
    let path = temp_path("test_print_area_multi_xml.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_print_area(Some("A1:B2,D1:E2"));
    wb.save(&path).unwrap();

    let workbook_xml = read_zip_entry(&path, "xl/workbook.xml");
    // EXACT assertion for multi-range
    assert!(workbook_xml.contains(
        r#"<definedName name="_xlnm.Print_Area" localSheetId="0">&apos;Sheet&apos;!$A$1:$B$2,&apos;Sheet&apos;!$D$1:$E$2</definedName>"#
    ));

    fs::remove_file(path).ok();
}

#[test]
fn openpyxl_mirror_print_title_rows_xml_exact() {
    let path = temp_path("test_print_title_rows_xml.xlsx");
    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_print_title_rows(Some("1:3"));
    wb.save(&path).unwrap();

    let workbook_xml = read_zip_entry(&path, "xl/workbook.xml");
    // EXACT assertion
    assert!(workbook_xml.contains(
        r#"<definedName name="_xlnm.Print_Titles" localSheetId="0">&apos;Sheet&apos;!$1:$3</definedName>"#
    ));

    fs::remove_file(path).ok();
}

#[test]
fn openpyxl_mirror_print_title_both_xml_exact_rows_first() {
    let path = temp_path("test_print_title_both_xml.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.set_print_title_rows(Some("1:2"));
    ws.set_print_title_cols(Some("A:B"));
    wb.save(&path).unwrap();

    let workbook_xml = read_zip_entry(&path, "xl/workbook.xml");
    // EXACT assertion — rows FIRST per openpyxl
    assert!(workbook_xml.contains(
        r#"<definedName name="_xlnm.Print_Titles" localSheetId="0">&apos;Sheet&apos;!$1:$2,&apos;Sheet&apos;!$A:$B</definedName>"#
    ));

    fs::remove_file(path).ok();
}

// --- Phase 13 slice 3a: global-scope named ranges (conservative/lossless) ---

#[test]
fn named_ranges_promoted_from_existing_workbook() {
    let seeded_path = temp_path("oxlsx_named_promote_seed.xlsx");
    let wb_seed = Workbook::new();
    wb_seed.save(&seeded_path).unwrap();
    inject_workbook_defined_names(
        &seeded_path,
        "<definedNames><definedName name=\"Sales\">'Sheet'!$A$1:$A$5</definedName></definedNames>",
    );

    let wb = Workbook::open(&seeded_path).unwrap();
    let dn = wb
        .defined_names()
        .get("Sales")
        .expect("Sales should be promoted to the named-range collection");
    assert_eq!(dn.name, "Sales");
    assert_eq!(dn.value, "'Sheet'!$A$1:$A$5");

    fs::remove_file(seeded_path).ok();
}

#[test]
fn named_ranges_add_and_save_round_trip() {
    use oxlsx::DefinedName;
    let path = temp_path("oxlsx_named_add_roundtrip.xlsx");

    let mut wb = Workbook::new();
    wb.defined_names_mut()
        .add(DefinedName::new("Region", "'Sheet'!$B$1:$B$9"))
        .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.defined_names().get("Region").unwrap().value,
        "'Sheet'!$B$1:$B$9"
    );

    fs::remove_file(path).ok();
}

#[test]
fn named_ranges_remove_drops_from_workbook_xml() {
    let seeded_path = temp_path("oxlsx_named_remove_seed.xlsx");
    let out_path = temp_path("oxlsx_named_remove_out.xlsx");

    let wb_seed = Workbook::new();
    wb_seed.save(&seeded_path).unwrap();
    // "Region" is a promotable global; "Keep" is sheet-local => stays raw passthrough.
    inject_workbook_defined_names(
        &seeded_path,
        "<definedNames><definedName name=\"Region\">'Sheet'!$B$1:$B$9</definedName><definedName name=\"Keep\" localSheetId=\"0\">Sheet!$D$1</definedName></definedNames>",
    );

    let mut wb = Workbook::open(&seeded_path).unwrap();
    assert!(wb.defined_names().contains("Region"));
    assert!(wb.defined_names_mut().remove("Region").is_some());
    wb.save(&out_path).unwrap();

    let workbook_xml = read_zip_entry(&out_path, "xl/workbook.xml");
    assert!(!workbook_xml.contains("name=\"Region\""));
    assert!(workbook_xml.contains("Keep"));

    let wb2 = Workbook::open(&out_path).unwrap();
    assert!(!wb2.defined_names().contains("Region"));

    fs::remove_file(seeded_path).ok();
    fs::remove_file(out_path).ok();
}

#[test]
fn named_ranges_exclude_reserved_xlnm() {
    use oxlsx::DefinedName;
    let seeded_path = temp_path("oxlsx_named_reserved_seed.xlsx");

    let wb_seed = Workbook::new();
    wb_seed.save(&seeded_path).unwrap();
    inject_workbook_defined_names(
        &seeded_path,
        "<definedNames><definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">'Sheet'!$A$1:$C$10</definedName></definedNames>",
    );

    let mut wb = Workbook::open(&seeded_path).unwrap();
    assert!(!wb.defined_names().contains("_xlnm.Print_Area"));
    assert!(wb.defined_names().names().next().is_none());

    let result = wb
        .defined_names_mut()
        .add(DefinedName::new("_xlnm.Print_Area", "'Sheet'!$A$1:$B$2"));
    assert!(result.is_err());

    fs::remove_file(seeded_path).ok();
}

#[test]
fn named_ranges_conservative_passthrough_preserves_attr_names() {
    let seeded_path = temp_path("oxlsx_named_passthrough_seed.xlsx");
    let out_path = temp_path("oxlsx_named_passthrough_out.xlsx");

    let wb_seed = Workbook::new();
    wb_seed.save(&seeded_path).unwrap();
    // `function="1"` is an unmodeled attribute => must NOT be promoted, must round-trip verbatim.
    inject_workbook_defined_names(
        &seeded_path,
        "<definedNames><definedName name=\"Macro\" function=\"1\">SUM(1,2)</definedName></definedNames>",
    );

    let wb = Workbook::open(&seeded_path).unwrap();
    assert!(wb.defined_names().get("Macro").is_none());
    wb.save(&out_path).unwrap();

    let workbook_xml = read_zip_entry(&out_path, "xl/workbook.xml");
    assert!(workbook_xml.contains("function=\"1\""));
    assert!(workbook_xml.contains("Macro"));

    let wb2 = Workbook::open(&out_path).unwrap();
    assert!(wb2.defined_names().get("Macro").is_none());

    fs::remove_file(seeded_path).ok();
    fs::remove_file(out_path).ok();
}

#[test]
fn named_ranges_coexist_with_print_settings() {
    use oxlsx::DefinedName;
    let path = temp_path("oxlsx_named_coexist.xlsx");

    let mut wb = Workbook::new();
    wb.active_mut().unwrap().set_print_area(Some("$A$1:$C$10"));
    wb.defined_names_mut()
        .add(DefinedName::new("Region", "'Sheet'!$B$1:$B$9"))
        .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.active().unwrap().print_area(),
        Some("'Sheet'!$A$1:$C$10".to_string())
    );
    assert_eq!(
        wb2.defined_names().get("Region").unwrap().value,
        "'Sheet'!$B$1:$B$9"
    );

    let workbook_xml = read_zip_entry(&path, "xl/workbook.xml");
    assert!(workbook_xml.contains("_xlnm.Print_Area"));
    assert!(workbook_xml.contains("name=\"Region\""));

    fs::remove_file(path).ok();
}

// --- Phase 13 slice 3b: sheet-local named ranges (ws.defined_names) ---

#[test]
fn sheet_local_names_promoted_from_existing_workbook() {
    let seeded_path = temp_path("oxlsx_sheet_local_promote_seed.xlsx");
    let wb_seed = Workbook::new();
    wb_seed.save(&seeded_path).unwrap();
    inject_workbook_defined_names(
        &seeded_path,
        "<definedNames><definedName name=\"LocalRegion\" localSheetId=\"0\">Sheet!$A$1</definedName></definedNames>",
    );

    let wb = Workbook::open(&seeded_path).unwrap();
    // Promoted onto the owning worksheet...
    let dn = wb
        .sheet(0)
        .unwrap()
        .defined_names()
        .get("LocalRegion")
        .expect("LocalRegion should be promoted onto its worksheet");
    assert_eq!(dn.value, "Sheet!$A$1");
    // ...and NOT visible in the workbook-global collection.
    assert!(!wb.defined_names().contains("LocalRegion"));

    fs::remove_file(seeded_path).ok();
}

#[test]
fn sheet_local_names_add_and_save_round_trip() {
    use oxlsx::DefinedName;
    let path = temp_path("oxlsx_sheet_local_add_roundtrip.xlsx");

    let mut wb = Workbook::new();
    wb.active_mut()
        .unwrap()
        .defined_names_mut()
        .add(DefinedName::new("Region", "Sheet!$B$1"))
        .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.sheet(0)
            .unwrap()
            .defined_names()
            .get("Region")
            .unwrap()
            .value,
        "Sheet!$B$1"
    );
    // Stays scoped to the sheet, never leaks to the global collection.
    assert!(!wb2.defined_names().contains("Region"));

    fs::remove_file(path).ok();
}

#[test]
fn sheet_local_names_localsheetid_matches_sheet_index() {
    use oxlsx::DefinedName;
    let path = temp_path("oxlsx_sheet_local_index.xlsx");

    let mut wb = Workbook::new();
    // Add the name to the SECOND sheet (index 1).
    wb.create_sheet("Data")
        .defined_names_mut()
        .add(DefinedName::new("Region", "Data!$A$1"))
        .unwrap();
    wb.save(&path).unwrap();

    let workbook_xml = read_zip_entry(&path, "xl/workbook.xml");
    // Full element assertion: localSheetId computed from the live worksheet position.
    assert!(
        workbook_xml
            .contains(r#"<definedName name="Region" localSheetId="1">Data!$A$1</definedName>"#)
    );

    fs::remove_file(path).ok();
}

#[test]
fn sheet_local_names_exclude_reserved_xlnm() {
    use oxlsx::DefinedName;
    let seeded_path = temp_path("oxlsx_sheet_local_reserved_seed.xlsx");

    let wb_seed = Workbook::new();
    wb_seed.save(&seeded_path).unwrap();
    inject_workbook_defined_names(
        &seeded_path,
        "<definedNames><definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">'Sheet'!$A$1:$C$10</definedName></definedNames>",
    );

    let mut wb = Workbook::open(&seeded_path).unwrap();
    // Reserved print name is owned by print settings, never surfaced as a sheet-local name.
    assert!(
        !wb.sheet(0)
            .unwrap()
            .defined_names()
            .contains("_xlnm.Print_Area")
    );
    assert!(
        wb.sheet(0)
            .unwrap()
            .defined_names()
            .names()
            .next()
            .is_none()
    );

    // add() of a reserved name on a worksheet collection is rejected.
    let result = wb
        .sheet_mut(0)
        .unwrap()
        .defined_names_mut()
        .add(DefinedName::new("_xlnm.Print_Area", "'Sheet'!$A$1:$B$2"));
    assert!(result.is_err());

    fs::remove_file(seeded_path).ok();
}

#[test]
fn sheet_local_and_global_same_name_coexist() {
    use oxlsx::DefinedName;
    let path = temp_path("oxlsx_sheet_local_global_same_name.xlsx");

    let mut wb = Workbook::new();
    wb.defined_names_mut()
        .add(DefinedName::new("Data", "Sheet!$A$1"))
        .unwrap();
    wb.active_mut()
        .unwrap()
        .defined_names_mut()
        .add(DefinedName::new("Data", "Sheet!$B$2"))
        .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    // Independent scopes: same name, different values.
    assert_eq!(wb2.defined_names().get("Data").unwrap().value, "Sheet!$A$1");
    assert_eq!(
        wb2.sheet(0)
            .unwrap()
            .defined_names()
            .get("Data")
            .unwrap()
            .value,
        "Sheet!$B$2"
    );

    fs::remove_file(path).ok();
}

#[test]
fn sheet_local_conservative_passthrough_preserves_attr_names() {
    let seeded_path = temp_path("oxlsx_sheet_local_passthrough_seed.xlsx");
    let out_path = temp_path("oxlsx_sheet_local_passthrough_out.xlsx");

    let wb_seed = Workbook::new();
    wb_seed.save(&seeded_path).unwrap();
    // `function="1"` is an unmodeled attribute => NOT promoted, must round-trip verbatim.
    inject_workbook_defined_names(
        &seeded_path,
        "<definedNames><definedName name=\"LocalMacro\" localSheetId=\"0\" function=\"1\">SUM(1,2)</definedName></definedNames>",
    );

    let wb = Workbook::open(&seeded_path).unwrap();
    assert!(
        wb.sheet(0)
            .unwrap()
            .defined_names()
            .get("LocalMacro")
            .is_none()
    );
    assert!(!wb.defined_names().contains("LocalMacro"));
    wb.save(&out_path).unwrap();

    let workbook_xml = read_zip_entry(&out_path, "xl/workbook.xml");
    assert!(workbook_xml.contains("function=\"1\""));
    assert!(workbook_xml.contains("LocalMacro"));

    let wb2 = Workbook::open(&out_path).unwrap();
    assert!(
        wb2.sheet(0)
            .unwrap()
            .defined_names()
            .get("LocalMacro")
            .is_none()
    );

    fs::remove_file(seeded_path).ok();
    fs::remove_file(out_path).ok();
}

#[test]
fn sheet_local_names_remove_drops_from_workbook_xml() {
    use oxlsx::DefinedName;
    let path = temp_path("oxlsx_sheet_local_remove.xlsx");

    let mut wb = Workbook::new();
    {
        let ws = wb.active_mut().unwrap();
        ws.defined_names_mut()
            .add(DefinedName::new("Region", "Sheet!$B$1"))
            .unwrap();
        ws.defined_names_mut()
            .add(DefinedName::new("Keep", "Sheet!$D$1"))
            .unwrap();
        assert!(ws.defined_names_mut().remove("Region").is_some());
    }
    wb.save(&path).unwrap();

    let workbook_xml = read_zip_entry(&path, "xl/workbook.xml");
    assert!(!workbook_xml.contains("name=\"Region\""));
    // Tightened (was a loose substring in 3a): assert the FULL element survives.
    assert!(
        workbook_xml
            .contains(r#"<definedName name="Keep" localSheetId="0">Sheet!$D$1</definedName>"#)
    );

    let wb2 = Workbook::open(&path).unwrap();
    assert!(!wb2.sheet(0).unwrap().defined_names().contains("Region"));
    assert!(wb2.sheet(0).unwrap().defined_names().contains("Keep"));

    fs::remove_file(path).ok();
}

#[test]
fn tables_read_from_existing_workbook() {
    let wb = Workbook::open("samples/tables.xlsx").unwrap();
    let ws = wb.sheet(0).unwrap();

    let table = ws
        .tables()
        .iter()
        .find(|t| t.display_name == "Table1")
        .expect("Table1 should be present in ws.tables");

    assert_eq!(table.display_name, "Table1");
    assert_eq!(table.name, "Table1");
    assert_eq!(table.ref_range, "A1:C3");
    assert_eq!(table.header_row_count, 1);

    let column_names: Vec<&str> = table.columns.iter().map(|c| c.name.as_str()).collect();
    assert_eq!(column_names, vec!["h1", "h2", "h3"]);
    assert_eq!(
        table.columns.iter().map(|c| c.id).collect::<Vec<_>>(),
        vec![1, 2, 3]
    );

    let style = table.style.as_ref().expect("table style should be present");
    assert_eq!(style.name, "TableStyleMedium9");
    assert!(style.show_row_stripes);
    assert!(!style.show_first_column);
}

#[test]
fn tables_add_and_save_round_trip() {
    let path = temp_path("oxlsx_tables_round_trip.xlsx");

    let mut wb = Workbook::new();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("A1", "h1");
        ws.set_cell("B1", "h2");
        ws.set_cell("C1", "h3");
        ws.add_table(Table::new("Table1", "A1:C3")).unwrap();
    }
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let table = wb2
        .sheet(0)
        .unwrap()
        .tables()
        .iter()
        .find(|t| t.display_name == "Table1")
        .expect("Table1 round-trips");
    assert_eq!(table.ref_range, "A1:C3");
    assert_eq!(
        table
            .columns
            .iter()
            .map(|c| c.name.as_str())
            .collect::<Vec<_>>(),
        vec!["h1", "h2", "h3"]
    );

    fs::remove_file(path).ok();
}

#[test]
fn tables_add_emits_table_part_and_sheet_rel() {
    let path = temp_path("oxlsx_tables_emit.xlsx");

    let mut wb = Workbook::new();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("A1", "h1");
        ws.set_cell("B1", "h2");
        ws.add_table(Table::new("Table1", "A1:B2")).unwrap();
    }
    wb.save(&path).unwrap();

    // Table part exists with the right shape.
    let table_xml = read_zip_entry(&path, "xl/tables/table1.xml");
    assert!(table_xml.contains(r#"displayName="Table1""#));
    assert!(table_xml.contains(r#"<autoFilter ref="A1:B2""#));

    // Content-type override present.
    let content_types = read_zip_entry(&path, "[Content_Types].xml");
    assert!(content_types.contains("/xl/tables/table1.xml"));
    assert!(
        content_types
            .contains("application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml")
    );

    // <tableParts> in the sheet XML.
    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(sheet_xml.contains("<tableParts"));
    assert!(sheet_xml.contains("<tablePart"));

    // Sheet rel entry of the table relationship type.
    let rels = read_zip_entry(&path, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(rels.contains("/relationships/table"));
    assert!(rels.contains("tables/table1.xml"));

    fs::remove_file(path).ok();
}

#[test]
fn tables_columns_derived_from_header_row() {
    let path = temp_path("oxlsx_tables_derive.xlsx");

    let mut wb = Workbook::new();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("A1", "Name");
        // B1 deliberately left empty to exercise the fallback.
        ws.set_cell("C1", "Age");
        ws.add_table(Table::new("People", "A1:C2")).unwrap();
    }
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let table = &wb2.sheet(0).unwrap().tables()[0];
    assert_eq!(
        table
            .columns
            .iter()
            .map(|c| c.name.as_str())
            .collect::<Vec<_>>(),
        vec!["Name", "Column2", "Age"]
    );
    assert_eq!(
        table.columns.iter().map(|c| c.id).collect::<Vec<_>>(),
        vec![1, 2, 3]
    );

    fs::remove_file(path).ok();
}

#[test]
fn tables_style_info_round_trip() {
    let path = temp_path("oxlsx_tables_style.xlsx");

    let mut wb = Workbook::new();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("A1", "h1");
        ws.set_cell("B1", "h2");
        let mut table = Table::new("Styled", "A1:B2");
        table.style = Some(TableStyleInfo {
            name: "TableStyleMedium9".to_string(),
            show_first_column: false,
            show_last_column: true,
            show_row_stripes: true,
            show_column_stripes: false,
        });
        ws.add_table(table).unwrap();
    }
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let style = wb2.sheet(0).unwrap().tables()[0]
        .style
        .clone()
        .expect("style round-trips");
    assert_eq!(style.name, "TableStyleMedium9");
    assert!(style.show_row_stripes);
    assert!(style.show_last_column);
    assert!(!style.show_first_column);
    assert!(!style.show_column_stripes);

    fs::remove_file(path).ok();
}

#[test]
fn tables_rmw_preserves_existing_tables() {
    // Start from a table-bearing file and inject an UNRELATED sheet rel so we can
    // prove RMW preserves both the table AND unrelated relationships.
    let path = temp_path("oxlsx_tables_rmw.xlsx");
    fs::copy("samples/tables.xlsx", &path).unwrap();
    inject_unrelated_sheet_rel(&path);

    // RMW: open (reads the existing table), modify an unrelated cell, save.
    let mut wb = Workbook::open(&path).unwrap();
    assert_eq!(
        wb.sheet(0).unwrap().tables().len(),
        1,
        "existing table read on open"
    );
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("E5", "touched");
    }
    wb.save(&path).unwrap();

    // Regression for the latent orphan bug: <tableParts> MUST be re-emitted.
    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(
        sheet_xml.contains("<tableParts"),
        "tableParts must be re-emitted on RMW (orphan-fix)"
    );

    // The table part + rel survive, and the unrelated rel is preserved.
    let table_xml = read_zip_entry(&path, "xl/tables/table1.xml");
    assert!(table_xml.contains(r#"displayName="Table1""#));
    let rels = read_zip_entry(&path, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(rels.contains("/relationships/table"));
    assert!(
        rels.contains("printerSettings"),
        "unrelated sheet rel must be preserved across RMW"
    );

    // Reopen: the table model survives intact.
    let wb2 = Workbook::open(&path).unwrap();
    let table = &wb2.sheet(0).unwrap().tables()[0];
    assert_eq!(table.display_name, "Table1");
    assert_eq!(table.ref_range, "A1:C3");

    fs::remove_file(path).ok();
}

#[test]
fn tables_multiple_tables_unique_ids_and_rids() {
    let path = temp_path("oxlsx_tables_multi.xlsx");

    let mut wb = Workbook::new();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("A1", "a");
        ws.set_cell("B1", "b");
        ws.set_cell("D1", "d");
        ws.set_cell("E1", "e");
        // A comment on this sheet forces comment + vml rels to coexist with table rels.
        ws.set_cell_comment(
            "G1",
            Comment {
                text: "note".to_string(),
                author: "me".to_string(),
            },
        );
        ws.add_table(Table::new("TblA", "A1:B3")).unwrap();
        ws.add_table(Table::new("TblB", "D1:E3")).unwrap();
    }
    {
        let ws2 = wb.create_sheet("Second");
        ws2.set_cell("A1", "x");
        ws2.add_table(Table::new("TblC", "A1:A2")).unwrap();
    }
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let mut ids: Vec<u32> = wb2
        .sheet(0)
        .unwrap()
        .tables()
        .iter()
        .map(|t| t.id)
        .collect();
    ids.extend(wb2.sheet(1).unwrap().tables().iter().map(|t| t.id));
    assert_eq!(ids.len(), 3);
    assert!(ids.iter().all(|id| *id != 0), "ids must be assigned");
    let mut unique = ids.clone();
    unique.sort_unstable();
    unique.dedup();
    assert_eq!(unique.len(), ids.len(), "table ids unique workbook-wide");

    // Comment survives alongside the tables.
    assert!(
        wb2.sheet(0)
            .unwrap()
            .cell("G1")
            .and_then(|c| c.comment())
            .is_some(),
        "comment preserved alongside tables"
    );

    // Sheet 1's rels contain comment + vml + two table rels. Unit 2 guarantees
    // the TABLE rIds are distinct from each other AND disjoint from every other
    // (comment/vml) rId — i.e. tables never collide with pre-existing rels.
    let rels = read_zip_entry(&path, "xl/worksheets/_rels/sheet1.xml.rels");
    let mut table_rids = Vec::new();
    let mut other_rids = Vec::new();
    for chunk in rels.split("<Relationship ").skip(1) {
        let Some(id) = chunk
            .split("Id=\"")
            .nth(1)
            .and_then(|c| c.split('"').next())
        else {
            continue;
        };
        if chunk.contains("/relationships/table") {
            table_rids.push(id.to_string());
        } else {
            other_rids.push(id.to_string());
        }
    }
    assert_eq!(table_rids.len(), 2, "two table rels on sheet 1");
    assert_ne!(table_rids[0], table_rids[1], "table rIds distinct");
    for table_rid in &table_rids {
        assert!(
            !other_rids.contains(table_rid),
            "table rId must not collide with comment/vml rels"
        );
    }

    // FIX 4 remainder: ALL relationship IDs in this sheet's .rels must be unique.
    // (Sheet 1 has tables; sheet 2 has no comments, so sheet 2 is a clean sample for
    // uniqueness without entangling pre-existing comment/vml collision #274.)
    let sheet2_rels = read_zip_entry(&path, "xl/worksheets/_rels/sheet2.xml.rels");
    let mut all_rids_sheet2 = Vec::new();
    for chunk in sheet2_rels.split("<Relationship ").skip(1) {
        if let Some(id) = chunk
            .split("Id=\"")
            .nth(1)
            .and_then(|c| c.split('"').next())
        {
            all_rids_sheet2.push(id.to_string());
        }
    }
    let mut unique_rids = all_rids_sheet2.clone();
    unique_rids.sort_unstable();
    unique_rids.dedup();
    assert_eq!(
        unique_rids.len(),
        all_rids_sheet2.len(),
        "all relationship IDs in sheet2.xml.rels must be unique (FIX 4)"
    );

    fs::remove_file(path).ok();
}

#[test]
fn tables_save_rejects_duplicate_display_name() {
    let path = temp_path("oxlsx_tables_dup.xlsx");

    let mut wb = Workbook::new();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("A1", "h1");
        ws.add_table(Table::new("Dup", "A1:A2")).unwrap();
    }
    {
        // Same displayName on a DIFFERENT sheet: add_table's same-sheet check does
        // not catch it, but the workbook-wide save guard must.
        let ws2 = wb.create_sheet("Second");
        ws2.set_cell("A1", "h1");
        ws2.add_table(Table::new("Dup", "A1:A2")).unwrap();
    }

    let result = wb.save(&path);
    assert!(
        matches!(result, Err(oxlsx::OxlsxError::DuplicateTableName(_))),
        "workbook-wide duplicate displayName must be rejected at save"
    );
    assert!(
        !path.exists(),
        "no file (not even a 0-byte one) must be created when the duplicate guard trips"
    );

    fs::remove_file(path).ok();
}

// --- Judgment Day Phase 13 fixes ---

/// FIX 2: Invalid ref → add_table Err (Rust) / Python ValueError
#[test]
fn tables_invalid_ref_rejected_at_add_time() {
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.set_cell("A1", "h1");

    // FIX 2 WEAK TEST: Test ACTUAL width validation (reversed columns).
    // B1:A2 means start_col > end_col → zero/negative width.
    let result = ws.add_table(Table::new("BadTable", "B1:A2"));
    assert!(
        result.is_err(),
        "reversed/zero-width column ref (B1:A2) must be rejected at add_table"
    );

    // Also test unparseable ref (row 0):
    let result2 = ws.add_table(Table::new("BadTable2", "A1:A0"));
    assert!(
        result2.is_err(),
        "unparseable ref A1:A0 (row 0) must be rejected"
    );
}

/// FIX 5: Duplicate column headers → deduped column names
#[test]
fn tables_duplicate_header_columns_deduped() {
    let path = temp_path("oxlsx_tables_dedup_headers.xlsx");

    let mut wb = Workbook::new();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("A1", "Total");
        ws.set_cell("B1", "Total");
        ws.set_cell("C1", "Total");
        // D1 left empty to also test "Column{id}" fallback coexistence.
        ws.add_table(Table::new("DupHeaders", "A1:D2")).unwrap();
    }
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let table = &wb2.sheet(0).unwrap().tables()[0];
    let column_names: Vec<&str> = table.columns.iter().map(|c| c.name.as_str()).collect();
    // Mirror openpyxl: first instance keeps its name, subsequent duplicates get "Total1", "Total2", etc.
    // Empty cell gets "Column4" (because id=4).
    assert_eq!(
        column_names,
        vec!["Total", "Total1", "Total2", "Column4"],
        "column names must be unique case-insensitively"
    );

    fs::remove_file(path).ok();
}

/// FIX 5 CRITICAL 2: Re-collision case where suffix itself is a duplicate
#[test]
fn tables_dedup_re_collision() {
    let path = temp_path("oxlsx_tables_dedup_re_collision.xlsx");

    let mut wb = Workbook::new();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("A1", "Total");
        ws.set_cell("B1", "Total1"); // Already exists
        ws.set_cell("C1", "Total"); // Would collide with "Total1" if not re-checked
        ws.add_table(Table::new("ReCollision", "A1:C2")).unwrap();
    }
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let table = &wb2.sheet(0).unwrap().tables()[0];
    let column_names: Vec<&str> = table.columns.iter().map(|c| c.name.as_str()).collect();
    // Expected: ["Total", "Total1", "Total2"]
    // NOT: ["Total", "Total1", "Total1"] (duplicate!)
    assert_eq!(
        column_names,
        vec!["Total", "Total1", "Total2"],
        "dedup must re-check suffixed names to prevent re-collision"
    );

    fs::remove_file(path).ok();
}

/// FIX 6: Case-insensitive displayName uniqueness (Rust save guard)
#[test]
fn tables_case_insensitive_duplicate_rejected_rust() {
    let path = temp_path("oxlsx_tables_case_insensitive_rust.xlsx");

    let mut wb = Workbook::new();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("A1", "h1");
        ws.add_table(Table::new("MyTable", "A1:A2")).unwrap();
    }
    {
        let ws2 = wb.create_sheet("Second");
        ws2.set_cell("A1", "h1");
        ws2.add_table(Table::new("MYTABLE", "A1:A2")).unwrap(); // Case differs
    }

    let result = wb.save(&path);
    assert!(
        matches!(result, Err(OxlsxError::DuplicateTableName(_))),
        "case-insensitive duplicate displayName must be rejected"
    );

    fs::remove_file(path).ok();
}

/// FIX 1: Stale content-type Overrides on RMW
#[test]
fn tables_rmw_strips_stale_content_type_overrides() {
    // This test requires a fixture whose table part is NOT table1.xml.
    // We'll create it in the venv with openpyxl, ensuring a higher index.
    // For simplicity, we'll craft one manually or use openpyxl via bash if needed.
    // For now, create a seed with table part table5.xml, then RMW to table1.xml.

    let seed_path = temp_path("oxlsx_tables_rmw_stale_seed.xlsx");
    let out_path = temp_path("oxlsx_tables_rmw_stale_out.xlsx");

    // Step 1: Create a workbook with a table, save it.
    let mut wb_seed = Workbook::new();
    {
        let ws = wb_seed.active_mut().unwrap();
        ws.set_cell("A1", "h1");
        ws.add_table(Table::new("Original", "A1:A2")).unwrap();
    }
    wb_seed.save(&seed_path).unwrap();

    // Step 2: Manually inject a FAKE content-type override for table5.xml to simulate
    // a file that originally had a higher table index. In real-world RMW this would
    // happen if the source file had multiple tables and some were removed.
    // For strict TDD, we'll use the inject pattern from other tests.
    inject_fake_table_override(&seed_path, 5);

    // Step 3: RMW — open the seed (which has table1.xml + a stale table5.xml override), save.
    let mut wb = Workbook::open(&seed_path).unwrap();
    wb.active_mut().unwrap().set_cell("B1", "touched");
    wb.save(&out_path).unwrap();

    // Step 4: Assert: [Content_Types].xml MUST have ONLY table1.xml override, NO table5.xml.
    let content_types = read_zip_entry(&out_path, "[Content_Types].xml");
    assert!(
        content_types.contains("/xl/tables/table1.xml"),
        "writer-owned table1.xml must be present"
    );
    assert!(
        !content_types.contains("/xl/tables/table5.xml"),
        "stale table5.xml override must be stripped"
    );

    // FIX 1: Assert EXACTLY one occurrence of table1.xml (no duplicates).
    let table1_count = content_types.matches("/xl/tables/table1.xml").count();
    assert_eq!(
        table1_count, 1,
        "table1.xml override must appear EXACTLY once (was: {table1_count})"
    );

    fs::remove_file(seed_path).ok();
    fs::remove_file(out_path).ok();
}

/// FIX 1: Test RMW of REAL openpyxl-authored samples/tables.xlsx
#[test]
fn tables_rmw_real_sample_no_duplicate_overrides() {
    let out_path = temp_path("oxlsx_tables_real_sample_rmw.xlsx");

    // Open the REAL openpyxl-authored sample (which has space before "/>").
    let mut wb = Workbook::open("samples/tables.xlsx").unwrap();
    wb.active_mut().unwrap().set_cell("B1", "touched");
    wb.save(&out_path).unwrap();

    // Assert: [Content_Types].xml has EXACTLY one table1.xml override (no duplicate).
    let content_types = read_zip_entry(&out_path, "[Content_Types].xml");
    let table1_count = content_types.matches("/xl/tables/table1.xml").count();
    assert_eq!(
        table1_count, 1,
        "RMW of samples/tables.xlsx must produce exactly one table1.xml override (was: {table1_count})"
    );

    // CRITICAL: RMW that creates sharedStrings MUST emit the content-type override,
    // otherwise openpyxl cannot reopen the file (verified by test_tables_rmw_openpyxl_reopen in test_python.py).
    assert!(
        content_types.contains("/xl/sharedStrings.xml"),
        "RMW that creates shared strings must declare the sharedStrings content-type override"
    );

    fs::remove_file(out_path).ok();
}

// Helper for FIX 1 test: inject a fake content-type override for tableN.xml
fn inject_fake_table_override(path: &std::path::Path, table_number: usize) {
    let source_file = fs::File::open(path).unwrap();
    let mut source_zip = ZipArchive::new(source_file).unwrap();
    let temp_path = path.with_extension("tmp.xlsx");
    let temp_file = fs::File::create(&temp_path).unwrap();
    let mut writer = ZipWriter::new(temp_file);
    let options = SimpleFileOptions::default();

    for idx in 0..source_zip.len() {
        let mut entry = source_zip.by_index(idx).unwrap();
        let name = entry.name().to_string();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();

        if name == "[Content_Types].xml" {
            let xml = String::from_utf8(bytes).unwrap();
            // Use REAL openpyxl format: space before "/>" (not self-closing without space).
            let fake_override = format!(
                r#"<Override PartName="/xl/tables/table{table_number}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml" />"#
            );
            let injected = xml.replace("</Types>", &format!("{fake_override}</Types>"));
            bytes = injected.into_bytes();
        }

        writer.start_file(name, options).unwrap();
        writer.write_all(&bytes).unwrap();
    }

    writer.finish().unwrap();
    fs::rename(temp_path, path).unwrap();
}

// --- Lossless RMW of unmodeled table features (Unit 1) ---------------------

fn zip_has_entry(path: &std::path::Path, entry: &str) -> bool {
    let file = fs::File::open(path).unwrap();
    let mut zip = ZipArchive::new(file).unwrap();
    zip.by_name(entry).is_ok()
}

#[test]
fn table_unmodified_rmw_preserves_raw_table_xml() {
    let path = temp_path("oxlsx_tables_totals_rmw.xlsx");
    fs::copy("samples/tables_totals.xlsx", &path).unwrap();

    // Verbatim bytes of the SalesTable part BEFORE the round-trip.
    let original_table1 = read_zip_entry(&path, "xl/tables/table1.xml");

    let mut wb = Workbook::open(&path).unwrap();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("H10", "unrelated"); // a cell outside every table
    }
    wb.save(&path).unwrap();

    let saved_table1 = read_zip_entry(&path, "xl/tables/table1.xml");
    assert_eq!(
        saved_table1, original_table1,
        "clean table must be re-emitted byte-for-byte"
    );
    assert!(saved_table1.contains(r#"totalsRowCount="1""#));
    assert!(saved_table1.contains(r#"totalsRowFunction="sum""#));
    assert!(saved_table1.contains("calculatedColumnFormula"));
    assert!(saved_table1.contains("<sortState"));

    // Wiring intact.
    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(sheet_xml.contains("<tableParts"));
    let content_types = read_zip_entry(&path, "[Content_Types].xml");
    assert!(content_types.contains("/xl/tables/table1.xml"));

    fs::remove_file(path).ok();
}

#[test]
fn table_mutated_rmw_serializes_from_model() {
    let path = temp_path("oxlsx_tables_totals_mut.xlsx");
    fs::copy("samples/tables_totals.xlsx", &path).unwrap();

    let mut wb = Workbook::open(&path).unwrap();
    {
        let ws = wb.active_mut().unwrap();
        let table = ws.table_mut("SalesTable").expect("SalesTable present");
        table.style = Some(TableStyleInfo {
            name: "TableStyleMedium2".to_string(),
            show_first_column: false,
            show_last_column: false,
            show_row_stripes: false,
            show_column_stripes: false,
        });
    }
    wb.save(&path).unwrap();

    let saved_table1 = read_zip_entry(&path, "xl/tables/table1.xml");
    // Documented feature loss on the model path.
    assert!(!saved_table1.contains("totalsRowCount"));
    assert!(!saved_table1.contains("sortState"));
    assert!(!saved_table1.contains("calculatedColumnFormula"));
    // Modeled fields round-trip.
    assert!(saved_table1.contains(r#"displayName="SalesTable""#));
    assert!(saved_table1.contains(r#"ref="A1:C5""#));
    assert!(saved_table1.contains(r#"name="Region""#));
    assert!(saved_table1.contains("TableStyleMedium2"));

    // Inventory (untouched) stays verbatim as table2.
    let saved_table2 = read_zip_entry(&path, "xl/tables/table2.xml");
    assert!(saved_table2.contains(r#"displayName="Inventory""#));

    let wb2 = Workbook::open(&path).unwrap();
    let table = &wb2.active().unwrap().tables()[0];
    assert_eq!(table.display_name, "SalesTable");
    assert_eq!(table.ref_range, "A1:C5");

    fs::remove_file(path).ok();
}

#[test]
fn table_added_then_saved_uses_model_path() {
    let path = temp_path("oxlsx_tables_added_model.xlsx");
    let mut wb = Workbook::new();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("A1", "h1");
        ws.set_cell("B1", "h2");
        ws.set_cell("A2", "v1");
        ws.set_cell("B2", "v2");
        ws.add_table(Table::new("NewTbl", "A1:B2")).unwrap();
    }
    wb.save(&path).unwrap();

    let table1 = read_zip_entry(&path, "xl/tables/table1.xml");
    assert!(table1.contains(r#"displayName="NewTbl""#));
    assert!(table1.contains(r#"<autoFilter ref="A1:B2""#));

    let wb2 = Workbook::open(&path).unwrap();
    let table = &wb2.active().unwrap().tables()[0];
    assert_eq!(table.display_name, "NewTbl");
    assert_eq!(table.id, 1, "model table gets an allocated id");

    fs::remove_file(path).ok();
}

#[test]
fn table_removed_drops_part_rel_and_tablepart() {
    let path = temp_path("oxlsx_tables_removed.xlsx");
    fs::copy("samples/tables_totals.xlsx", &path).unwrap();

    let mut wb = Workbook::open(&path).unwrap();
    {
        let ws = wb.active_mut().unwrap();
        assert_eq!(ws.tables().len(), 2, "fixture has two retained tables");
        let removed = ws.remove_table("Inventory").expect("Inventory present");
        assert_eq!(removed.display_name, "Inventory");
        assert_eq!(ws.tables().len(), 1);
    }
    wb.save(&path).unwrap();

    // The removed table's part is gone; only one table part remains.
    assert!(zip_has_entry(&path, "xl/tables/table1.xml"));
    assert!(!zip_has_entry(&path, "xl/tables/table2.xml"));

    // The surviving table is SalesTable, still verbatim (totals preserved).
    let table1 = read_zip_entry(&path, "xl/tables/table1.xml");
    assert!(table1.contains(r#"displayName="SalesTable""#));
    assert!(table1.contains("totalsRowCount"));

    // <tableParts> reduced to one; content-type override for table2 gone.
    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(sheet_xml.contains(r#"<tableParts count="1""#));
    let content_types = read_zip_entry(&path, "[Content_Types].xml");
    assert!(content_types.contains("/xl/tables/table1.xml"));
    assert!(!content_types.contains("/xl/tables/table2.xml"));

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(wb2.active().unwrap().tables().len(), 1);

    fs::remove_file(path).ok();
}

#[test]
fn mixed_verbatim_and_model_tables_unique_ids() {
    let path = temp_path("oxlsx_tables_mixed.xlsx");
    fs::copy("samples/tables_totals.xlsx", &path).unwrap();

    let mut wb = Workbook::open(&path).unwrap();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("A10", "n1");
        ws.set_cell("B10", "n2");
        ws.set_cell("A11", "x");
        ws.set_cell("B11", "y");
        ws.add_table(Table::new("NewModelTbl", "A10:B11")).unwrap();
    }
    wb.save(&path).unwrap();

    // Internal <table id> from every emitted part.
    let mut ids = Vec::new();
    for n in 1..=3 {
        let xml = read_zip_entry(&path, &format!("xl/tables/table{n}.xml"));
        ids.push(attr_in(&xml, "id").unwrap());
    }
    let mut uniq = ids.clone();
    uniq.sort();
    uniq.dedup();
    assert_eq!(
        uniq.len(),
        3,
        "table ids must be unique workbook-wide: {ids:?}"
    );
    // Verbatim tables kept their original ids; the model table avoided them.
    assert!(ids.contains(&"1".to_string()));
    assert!(ids.contains(&"2".to_string()));

    let wb2 = Workbook::open(&path).unwrap();
    let names: Vec<&str> = wb2
        .active()
        .unwrap()
        .tables()
        .iter()
        .map(|t| t.display_name.as_str())
        .collect();
    assert_eq!(names.len(), 3);
    assert!(names.contains(&"SalesTable"));
    assert!(names.contains(&"Inventory"));
    assert!(names.contains(&"NewModelTbl"));

    fs::remove_file(path).ok();
}

#[test]
fn tables_readonly_access_keeps_table_verbatim() {
    let path = temp_path("oxlsx_tables_readonly.xlsx");
    fs::copy("samples/tables_totals.xlsx", &path).unwrap();
    let original_table1 = read_zip_entry(&path, "xl/tables/table1.xml");

    let mut wb = Workbook::open(&path).unwrap();
    {
        // Read-only access (by-name lookup through tables()) must NOT mark dirty.
        let ws = wb.active().unwrap();
        let found = ws.tables().iter().find(|t| t.display_name == "SalesTable");
        assert!(found.is_some());
    }
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("H1", "unrelated");
    }
    wb.save(&path).unwrap();

    let saved_table1 = read_zip_entry(&path, "xl/tables/table1.xml");
    assert_eq!(
        saved_table1, original_table1,
        "read-only access must leave the table clean and verbatim"
    );

    fs::remove_file(path).ok();
}

// --- Hyperlink Slice 1: byte-identity guard (Scenario 5) -------------------

/// Adding the `target_mode` field to `SheetRelEntry` MUST NOT change the
/// serialization of existing comment/table/printerSettings rels. The
/// discriminator: RMW `samples/tables_totals.xlsx` (whose sheet rels are two
/// `table` relationships with no `TargetMode`) and assert that the re-emitted
/// sheet rels carry NO `TargetMode` attribute, still reference both table
/// parts, and that the table part itself stays byte-for-byte identical (the
/// existing no-repair / lossless-RMW byte-equality discriminator).
#[test]
fn existing_rels_remain_byte_identical_without_hyperlinks() {
    let path = temp_path("oxlsx_hyperlink_byte_identity.xlsx");
    fs::copy("samples/tables_totals.xlsx", &path).unwrap();

    let original_table1 = read_zip_entry(&path, "xl/tables/table1.xml");

    let mut wb = Workbook::open(&path).unwrap();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("H10", "unrelated"); // outside every table / hyperlink
    }
    wb.save(&path).unwrap();

    // The sheet rels must NOT gain a TargetMode attribute on the legacy table
    // rels — the whole point of defaulting `target_mode` to `None`.
    let sheet_rels = read_zip_entry(&path, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(
        !sheet_rels.contains("TargetMode"),
        "no TargetMode may appear on non-hyperlink rels: {sheet_rels}"
    );

    // Both table relationships still resolve to their parts.
    let table_targets: Vec<String> = sheet_rels
        .split("<Relationship")
        .skip(1)
        .filter(|frag| {
            attr_in(frag, "Type")
                .map(|t| t.ends_with("/table"))
                .unwrap_or(false)
        })
        .filter_map(|frag| attr_in(frag, "Target"))
        .collect();
    assert_eq!(
        table_targets.len(),
        2,
        "both table rels preserved: {sheet_rels}"
    );
    assert!(table_targets.iter().any(|t| t.contains("table1.xml")));
    assert!(table_targets.iter().any(|t| t.contains("table2.xml")));

    // The table part is still re-emitted byte-for-byte (lossless-RMW guard).
    let saved_table1 = read_zip_entry(&path, "xl/tables/table1.xml");
    assert_eq!(
        saved_table1, original_table1,
        "clean table part must stay byte-identical after target_mode was added"
    );

    fs::remove_file(path).ok();
}

// --- Hyperlink Slice 2: reader/writer round-trip + RMW (Scenarios 1-4, 6) ---

/// Scenario 1: open the openpyxl-authored fixture and read the external
/// hyperlink attached to A1, resolving `r:id` → external rel target.
#[test]
fn hyperlink_read_from_existing_workbook() {
    let wb = Workbook::open("samples/hyperlinks.xlsx").unwrap();
    let ws = wb.active().unwrap();
    let hyperlink = ws.cell("A1").unwrap().hyperlink().unwrap();
    assert_eq!(hyperlink.target, "https://example.com");
}

/// Scenario 2: author an external hyperlink on a new workbook, save, reopen.
/// The target round-trips, `<hyperlinks>` is emitted AFTER `<mergeCells>`, and
/// the sheet rel carries `TargetMode="External"`.
#[test]
fn hyperlink_write_new_workbook() {
    let path = temp_path("oxlsx_hyperlink_write_new.xlsx");
    {
        let mut wb = Workbook::new();
        let ws = wb.active_mut().unwrap();
        ws.set_cell("A1", "link");
        ws.merge_cells("C1:D1");
        ws.set_cell_hyperlink("A1", "http://rust-lang.org");
        wb.save(&path).unwrap();
    }

    // Target round-trips through a reopen.
    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.active()
            .unwrap()
            .cell("A1")
            .unwrap()
            .hyperlink()
            .unwrap()
            .target,
        "http://rust-lang.org"
    );

    // `<hyperlinks>` must come strictly AFTER `<mergeCells>` (CT_Worksheet order;
    // misplacement triggers Excel repair).
    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    let merge_pos = sheet_xml.find("<mergeCells").expect("mergeCells present");
    let hyperlinks_pos = sheet_xml.find("<hyperlinks").expect("hyperlinks present");
    assert!(
        merge_pos < hyperlinks_pos,
        "<hyperlinks> must be emitted after <mergeCells>: {sheet_xml}"
    );

    // External rel present with TargetMode="External".
    let rels = read_zip_entry(&path, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(
        rels.contains("TargetMode=\"External\""),
        "external hyperlink rel must carry TargetMode=External: {rels}"
    );
    assert!(rels.contains("http://rust-lang.org"), "rel target: {rels}");

    fs::remove_file(path).ok();
}

/// Scenario 3: RMW preserves an existing external hyperlink and its
/// `tooltip`/`display`, plus the unrelated external rel, when an unrelated cell
/// is edited.
#[test]
fn hyperlink_rmw_preserves_existing() {
    let path = temp_path("oxlsx_hyperlink_rmw_preserve.xlsx");
    fs::copy("samples/hyperlinks.xlsx", &path).unwrap();

    {
        let mut wb = Workbook::open(&path).unwrap();
        wb.active_mut().unwrap().set_cell("B2", "unrelated edit");
        wb.save(&path).unwrap();
    }

    let wb2 = Workbook::open(&path).unwrap();
    let ws = wb2.active().unwrap();
    let hyperlink = ws.cell("A1").unwrap().hyperlink().unwrap();
    assert_eq!(hyperlink.target, "https://example.com");
    assert_eq!(hyperlink.tooltip.as_deref(), Some("Example"));
    assert_eq!(hyperlink.display.as_deref(), Some("Example Site"));

    let rels = read_zip_entry(&path, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(
        rels.contains("TargetMode=\"External\"") && rels.contains("https://example.com"),
        "unrelated external hyperlink rel preserved on RMW: {rels}"
    );

    fs::remove_file(path).ok();
}

/// Scenario 4: a sheet holding a hyperlink AND a comment AND a table must
/// round-trip with unique, non-colliding rIds.
#[test]
fn hyperlink_coexists_with_comments_and_tables() {
    let path = temp_path("oxlsx_hyperlink_coexist.xlsx");
    {
        let mut wb = Workbook::new();
        let ws = wb.active_mut().unwrap();
        ws.set_cell("A1", "header");
        ws.set_cell("B1", "h2");
        ws.set_cell("A2", "r1");
        ws.set_cell("B2", "r2");
        ws.set_cell("A3", "r3");
        ws.set_cell("B3", "r4");
        ws.set_cell_comment(
            "A1",
            Comment {
                text: "note".to_string(),
                author: "Al".to_string(),
            },
        );
        ws.add_table(Table::new("CoTable", "A1:B3")).unwrap();
        ws.set_cell("A4", "link");
        ws.set_cell_hyperlink("A4", "https://example.org");
        wb.save(&path).unwrap();
    }

    let wb2 = Workbook::open(&path).unwrap();
    let ws = wb2.active().unwrap();
    assert_eq!(
        ws.cell("A4").unwrap().hyperlink().unwrap().target,
        "https://example.org"
    );
    assert!(
        ws.cell("A1").unwrap().comment().is_some(),
        "comment round-trips"
    );
    assert_eq!(ws.tables().len(), 1, "table round-trips");

    // Every sheet rId must be unique (hyperlink + comment + vml + table).
    let rels = read_zip_entry(&path, "xl/worksheets/_rels/sheet1.xml.rels");
    let ids = relationship_ids(&rels);
    let mut unique = ids.clone();
    unique.sort();
    unique.dedup();
    assert_eq!(
        unique.len(),
        ids.len(),
        "duplicate relationship Id found: {rels}"
    );
    assert!(
        rels.contains("TargetMode=\"External\""),
        "hyperlink rel present: {rels}"
    );

    fs::remove_file(path).ok();
}

/// Scenario 6: an internal `location`-only hyperlink (no rId) survives RMW
/// verbatim — no rId is fabricated and no external target is invented.
#[test]
fn internal_location_hyperlink_preserved_on_rmw() {
    let path = temp_path("oxlsx_hyperlink_internal_rmw.xlsx");
    fs::copy("samples/hyperlinks.xlsx", &path).unwrap();

    {
        let mut wb = Workbook::open(&path).unwrap();
        wb.active_mut().unwrap().set_cell("E5", "unrelated");
        wb.save(&path).unwrap();
    }

    let wb2 = Workbook::open(&path).unwrap();
    let ws = wb2.active().unwrap();
    let hyperlink = ws.cell("B1").unwrap().hyperlink().unwrap();
    assert_eq!(hyperlink.location.as_deref(), Some("Sheet!A1"));
    assert!(
        hyperlink.target.is_empty(),
        "internal hyperlink must not fabricate an external target/rId"
    );

    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(
        sheet_xml.contains("location=\"Sheet!A1\""),
        "internal location hyperlink preserved: {sheet_xml}"
    );

    fs::remove_file(path).ok();
}

/// Sheet-level `<autoFilter>` survives a write/reopen round trip, and the
/// element is emitted after `</sheetData>` and before `<mergeCells>` when both
/// are present (CT_Worksheet child ordering).
#[test]
fn auto_filter_round_trip_write() {
    let path = temp_path("oxlsx_auto_filter_write.xlsx");

    let mut wb = Workbook::new();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_cell("A1", "h");
        ws.merge_cells("A5:C5");
        ws.set_auto_filter(Some("A1:C5"));
    }
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(wb2.active().unwrap().auto_filter(), Some("A1:C5"));

    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(
        sheet_xml.contains("<autoFilter ref=\"A1:C5\""),
        "autoFilter element present: {sheet_xml}"
    );

    let filter_pos = sheet_xml.find("<autoFilter").expect("autoFilter present");
    let merge_pos = sheet_xml.find("<mergeCells").expect("mergeCells present");
    let data_end = sheet_xml.find("</sheetData>").expect("sheetData present");
    assert!(
        data_end < filter_pos && filter_pos < merge_pos,
        "autoFilter must sit after </sheetData> and before <mergeCells>: {sheet_xml}"
    );

    fs::remove_file(path).ok();
}

/// A sheet-level autofilter authored by openpyxl is read into `auto_filter`.
#[test]
fn auto_filter_read_from_existing() {
    let wb = Workbook::open("samples/autofilter.xlsx").unwrap();
    assert_eq!(wb.active().unwrap().auto_filter(), Some("A1:C3"));
}

/// Editing an unrelated cell preserves the sheet-level autofilter across RMW.
#[test]
fn auto_filter_rmw_preserves() {
    let path = temp_path("oxlsx_auto_filter_rmw.xlsx");
    fs::copy("samples/autofilter.xlsx", &path).unwrap();

    {
        let mut wb = Workbook::open(&path).unwrap();
        assert_eq!(wb.active().unwrap().auto_filter(), Some("A1:C3"));
        wb.active_mut().unwrap().set_cell("E10", "unrelated");
        wb.save(&path).unwrap();
    }

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(wb2.active().unwrap().auto_filter(), Some("A1:C3"));

    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(
        sheet_xml.contains("<autoFilter ref=\"A1:C3\""),
        "autoFilter preserved on RMW: {sheet_xml}"
    );

    fs::remove_file(path).ok();
}

// --- Conditional formatting Slice 1: Dxf infra + gated <dxfs> emission ------

/// Empty dxf registry MUST emit NOTHING: a workbook with no conditional
/// formatting writes no `<dxfs>` in styles.xml, keeping output byte-identical to
/// the pre-CF behavior. Explicitly re-checks the tables_totals byte-equality
/// discriminator so a regression here surfaces in the same test.
#[test]
fn no_cf_keeps_styles_byte_identical() {
    let path = temp_path("oxlsx_no_cf_styles.xlsx");
    fs::copy("samples/tables_totals.xlsx", &path).unwrap();

    // tables_totals.xlsx has NO conditional formatting and NO <dxfs>.
    let source_styles = read_zip_entry(&path, "xl/styles.xml");
    assert!(
        !source_styles.contains("<dxfs"),
        "fixture must have no dxfs"
    );
    let original_table1 = read_zip_entry(&path, "xl/tables/table1.xml");

    let mut wb = Workbook::open(&path).unwrap();
    wb.active_mut().unwrap().set_cell("H10", "unrelated");
    wb.save(&path).unwrap();

    // The empty registry gate must keep <dxfs> out of styles.xml entirely.
    let styles_xml = read_zip_entry(&path, "xl/styles.xml");
    assert!(
        !styles_xml.contains("<dxfs"),
        "no-CF workbook must not emit <dxfs>: {styles_xml}"
    );

    // Byte-equality discriminator: the clean table is re-emitted verbatim.
    let saved_table1 = read_zip_entry(&path, "xl/tables/table1.xml");
    assert_eq!(
        saved_table1, original_table1,
        "clean table must stay byte-for-byte after RMW"
    );

    // Reopens cleanly.
    let wb2 = Workbook::open(&path).unwrap();
    assert!(wb2.active().is_some());

    fs::remove_file(path).ok();
}

/// RMW preserves source `<dxfs>`: opening an openpyxl-authored file that already
/// has a dxf, editing an unrelated cell, and saving keeps the dxf in styles.xml
/// (count unchanged, fill colors intact).
#[test]
fn rmw_preserves_source_dxfs() {
    let path = temp_path("oxlsx_rmw_dxfs.xlsx");
    fs::copy("samples/conditional_format.xlsx", &path).unwrap();

    // The fixture has exactly one dxf with a solid FFC7CE fill.
    let source_styles = read_zip_entry(&path, "xl/styles.xml");
    assert!(
        source_styles.contains("<dxfs count=\"1\""),
        "fixture must start with one dxf: {source_styles}"
    );

    let mut wb = Workbook::open(&path).unwrap();
    wb.active_mut().unwrap().set_cell("C5", "unrelated");
    wb.save(&path).unwrap();

    let styles_xml = read_zip_entry(&path, "xl/styles.xml");
    assert!(
        styles_xml.contains("<dxfs count=\"1\""),
        "source dxf count must be preserved on RMW: {styles_xml}"
    );
    assert!(
        styles_xml.contains("<dxf>"),
        "the dxf element must survive RMW: {styles_xml}"
    );
    assert!(
        styles_xml.contains("patternType=\"solid\""),
        "preserved dxf fill pattern intact: {styles_xml}"
    );
    assert!(
        styles_xml.contains("00FFC7CE"),
        "preserved dxf fill color intact: {styles_xml}"
    );

    // Reopens cleanly and the dxf is re-readable.
    let wb2 = Workbook::open(&path).unwrap();
    assert!(wb2.active().is_some());

    fs::remove_file(path).ok();
}

// --- Conditional formatting Slice 2: rule model + emission + RMW CF ----------

fn solid_fill_dxf(rgb: &str) -> Dxf {
    Dxf {
        font: None,
        fill: Some(Fill {
            pattern_type: "solid".to_string(),
            fg_color: Some(Color::Argb(rgb.to_string())),
            bg_color: Some(Color::Argb(rgb.to_string())),
        }),
    }
}

/// Scenario 1: a FormulaRule (`type="expression"`) serializes a
/// `<conditionalFormatting>` block with an XML-escaped `<formula>` and its
/// differential format is registered as the sole `<dxfs>` entry.
#[test]
fn formula_rule_write_and_dxf_emitted() {
    let path = temp_path("oxlsx_cf_formula_rule.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.set_cell("A1", 1.0_f64);
    ws.add_conditional_formatting(
        "A1:A10",
        ConditionalRule::formula(vec!["$A1>5".to_string()], solid_fill_dxf("00FFC7CE")),
    )
    .unwrap();
    wb.save(&path).unwrap();

    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(
        sheet_xml.contains("<conditionalFormatting sqref=\"A1:A10\">"),
        "missing conditionalFormatting block: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("type=\"expression\""),
        "missing expression type: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("priority=\"1\""),
        "missing priority: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("dxfId=\"0\""),
        "missing dxfId: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("<formula>$A1&gt;5</formula>"),
        "formula must be XML-escaped: {sheet_xml}"
    );

    let styles_xml = read_zip_entry(&path, "xl/styles.xml");
    assert!(
        styles_xml.contains("<dxfs count=\"1\">"),
        "single dxf must be emitted: {styles_xml}"
    );
    assert!(
        styles_xml.contains("patternType=\"solid\""),
        "dxf fill pattern emitted: {styles_xml}"
    );

    let wb2 = Workbook::open(&path).unwrap();
    assert!(wb2.active().is_some());

    fs::remove_file(path).ok();
}

/// Scenario 2: a CellIsRule (`type="cellIs"`) emits an `operator` attribute and
/// its operand `<formula>`.
#[test]
fn cell_is_rule_write() {
    let path = temp_path("oxlsx_cf_cell_is_rule.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.set_cell("A1", 1.0_f64);
    ws.add_conditional_formatting(
        "A1:A10",
        ConditionalRule::cell_is(
            "greaterThan",
            vec!["5".to_string()],
            solid_fill_dxf("00FFC7CE"),
        ),
    )
    .unwrap();
    wb.save(&path).unwrap();

    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    assert!(
        sheet_xml.contains("type=\"cellIs\""),
        "missing cellIs type: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("operator=\"greaterThan\""),
        "missing operator: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("<formula>5</formula>"),
        "missing operand formula: {sheet_xml}"
    );

    fs::remove_file(path).ok();
}

/// Scenario 3: conditional formatting written by oxlsx is re-readable by oxlsx —
/// type, formulas, priority, and the linked differential format all survive.
#[test]
fn conditional_formatting_round_trip() {
    let path = temp_path("oxlsx_cf_round_trip.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.set_cell("A1", 1.0_f64);
    ws.add_conditional_formatting(
        "A1:A10",
        ConditionalRule::cell_is(
            "lessThan",
            vec!["3".to_string()],
            solid_fill_dxf("00C6EFCE"),
        ),
    )
    .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let ws2 = wb2.active().unwrap();
    let cf = ws2.conditional_formatting();
    assert_eq!(cf.len(), 1, "one conditional formatting block expected");
    assert_eq!(cf[0].sqref, "A1:A10");
    assert_eq!(cf[0].rules.len(), 1);
    let rule = &cf[0].rules[0];
    assert_eq!(rule.type_ext, "cellIs");
    assert_eq!(rule.operator.as_deref(), Some("lessThan"));
    assert_eq!(rule.formulas, vec!["3".to_string()]);
    assert_eq!(rule.priority, Some(1));
    let dxf = rule.dxf.as_ref().expect("rule must resolve its dxf");
    let fill = dxf.fill.as_ref().expect("dxf has a fill");
    assert_eq!(fill.fg_color, Some(Color::Argb("00C6EFCE".to_string())));

    fs::remove_file(path).ok();
}

/// Scenario 5: RMW of an openpyxl-authored file with an unmodeled `colorScale`
/// rule (raw) plus a modeled formula rule preserves BOTH source rules and the
/// source dxf, while a newly added rule's dxf appends without collision.
#[test]
fn cf_rmw_preserves_source_dxfs_and_rules() {
    let path = temp_path("oxlsx_cf_rmw.xlsx");
    fs::copy("samples/conditional_format_mixed.xlsx", &path).unwrap();

    // The fixture starts with exactly one dxf (the formula rule's fill).
    let source_styles = read_zip_entry(&path, "xl/styles.xml");
    assert!(
        source_styles.contains("<dxfs count=\"1\""),
        "fixture must start with one dxf: {source_styles}"
    );

    let mut wb = Workbook::open(&path).unwrap();
    let ws = wb.active_mut().unwrap();
    let new_dxf = Dxf {
        font: Some(Font {
            bold: true,
            color: Some(Color::Argb("009C0006".to_string())),
            ..Font::default()
        }),
        fill: None,
    };
    ws.add_conditional_formatting(
        "B1:B3",
        ConditionalRule::formula(vec!["$B1>0".to_string()], new_dxf),
    )
    .unwrap();
    wb.save(&path).unwrap();

    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    // Source unmodeled colorScale survives as raw XML.
    assert!(
        sheet_xml.contains("type=\"colorScale\""),
        "unmodeled colorScale rule must survive: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("<colorScale>"),
        "colorScale child must survive verbatim: {sheet_xml}"
    );
    // Source modeled formula rule survives.
    assert!(
        sheet_xml.contains("<formula>$A2&gt;5</formula>"),
        "source formula rule must survive: {sheet_xml}"
    );
    // New rule present.
    assert!(
        sheet_xml.contains("sqref=\"B1:B3\""),
        "new rule sqref must be present: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("<formula>$B1&gt;0</formula>"),
        "new rule formula must be present: {sheet_xml}"
    );

    // New dxf appended after the preserved source dxf (count grows to 2),
    // and the new rule references dxfId >= 1 (no collision with source id 0).
    let styles_xml = read_zip_entry(&path, "xl/styles.xml");
    assert!(
        styles_xml.contains("<dxfs count=\"2\""),
        "new dxf must append after the preserved source dxf: {styles_xml}"
    );
    assert!(
        sheet_xml.contains("dxfId=\"1\""),
        "new rule's dxfId must be 1 (non-colliding): {sheet_xml}"
    );

    let wb2 = Workbook::open(&path).unwrap();
    assert!(wb2.active().is_some());

    fs::remove_file(path).ok();
}

/// Scenario 6: multiple rules registered against the same sqref get distinct
/// sequential priorities, and a `stop_if_true` rule serializes `stopIfTrue="1"`.
#[test]
fn multiple_rules_priorities_and_stopiftrue() {
    let path = temp_path("oxlsx_cf_multi.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.set_cell("A1", 1.0_f64);
    ws.add_conditional_formatting(
        "A1:A10",
        ConditionalRule::formula(vec!["$A1>9".to_string()], solid_fill_dxf("00FFC7CE")),
    )
    .unwrap();
    ws.add_conditional_formatting(
        "A1:A10",
        ConditionalRule::formula(vec!["$A1>5".to_string()], solid_fill_dxf("00FFEB9C"))
            .with_stop_if_true(true),
    )
    .unwrap();
    ws.add_conditional_formatting(
        "A1:A10",
        ConditionalRule::cell_is(
            "greaterThan",
            vec!["1".to_string()],
            solid_fill_dxf("00C6EFCE"),
        ),
    )
    .unwrap();
    wb.save(&path).unwrap();

    let sheet_xml = read_zip_entry(&path, "xl/worksheets/sheet1.xml");
    // Same sqref groups into a single block.
    assert_eq!(
        sheet_xml.matches("<conditionalFormatting").count(),
        1,
        "same-sqref rules must group into one block: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("priority=\"1\""),
        "priority 1: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("priority=\"2\""),
        "priority 2: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("priority=\"3\""),
        "priority 3: {sheet_xml}"
    );
    assert_eq!(
        sheet_xml.matches("stopIfTrue=\"1\"").count(),
        1,
        "exactly the stop_if_true rule serializes stopIfTrue=\"1\": {sheet_xml}"
    );

    fs::remove_file(path).ok();
}

// ── T-21: samples/styles.xlsx — font strike parsing ──────────────────────────

#[test]
fn test_font_strike_parsing() {
    let wb = Workbook::open("samples/styles.xlsx").unwrap();
    let ws = wb.sheet(0).unwrap();
    let cell = ws.cell("A1").unwrap();
    assert!(
        cell.font().unwrap().strike,
        "A1 must have strikethrough set"
    );
}

// ── T-22: samples/styles.xlsx — font color RGB ───────────────────────────────

#[test]
fn test_font_color_rgb() {
    let wb = Workbook::open("samples/styles.xlsx").unwrap();
    let ws = wb.sheet(0).unwrap();

    // A1: red strikethrough font — color FFFF0000
    let a1 = ws.cell("A1").unwrap();
    assert_eq!(
        a1.font().unwrap().color,
        Some(Color::Argb("FFFF0000".to_string())),
        "A1 font color must be red FFFF0000"
    );

    // B1: orange font — color FFFF6600
    let b1 = ws.cell("B1").unwrap();
    assert_eq!(
        b1.font().unwrap().color,
        Some(Color::Argb("FFFF6600".to_string())),
        "B1 font color must be orange FFFF6600"
    );
}

// ── T-23: samples/styles.xlsx — fill start_color RGB ─────────────────────────

#[test]
fn test_fill_start_color_rgb() {
    let wb = Workbook::open("samples/styles.xlsx").unwrap();
    let ws = wb.sheet(0).unwrap();

    // A2: solid grey fill — fgColor FFB0B0B0
    let a2 = ws.cell("A2").unwrap();
    let fill = a2.fill().unwrap();
    assert_eq!(
        fill.start_color(),
        Some(&Color::Argb("FFB0B0B0".to_string())),
        "A2 fill start_color must be grey FFB0B0B0"
    );
}

// ── T-24: samples/styles.xlsx — fill color tint ──────────────────────────────

#[test]
fn test_color_tint() {
    let wb = Workbook::open("samples/styles.xlsx").unwrap();
    let ws = wb.sheet(0).unwrap();

    // B2: theme=4, tint=-0.25
    let b2 = ws.cell("B2").unwrap();
    let fill = b2.fill().unwrap();
    let color = fill.start_color().expect("B2 fill must have a start_color");
    match color {
        Color::Theme(theme, tint) => {
            assert_eq!(*theme, 4, "B2 fill theme index must be 4");
            let tint_val = tint.expect("B2 fill must have a tint");
            assert!(
                (tint_val - (-0.25_f64)).abs() < 1e-6,
                "B2 fill tint must be -0.25, got {tint_val}"
            );
        }
        other => panic!("B2 fill color must be Color::Theme, got {other:?}"),
    }
}

// ── T-25: Cell row() and column() accessors ───────────────────────────────────

#[test]
fn test_cell_row_column() {
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    ws.set_cell("A1", "v");
    ws.set_cell("B3", "v");
    ws.set_cell("Z26", "v");
    ws.set_cell("AA1", "v");

    let ws = wb.active().unwrap();

    let a1 = ws.cell("A1").unwrap();
    assert_eq!(a1.row(), 1, "A1 row must be 1");
    assert_eq!(a1.column(), 1, "A1 column must be 1");

    let b3 = ws.cell("B3").unwrap();
    assert_eq!(b3.row(), 3, "B3 row must be 3");
    assert_eq!(b3.column(), 2, "B3 column must be 2");

    let z26 = ws.cell("Z26").unwrap();
    assert_eq!(z26.row(), 26, "Z26 row must be 26");
    assert_eq!(z26.column(), 26, "Z26 column must be 26");

    let aa1 = ws.cell("AA1").unwrap();
    assert_eq!(aa1.row(), 1, "AA1 row must be 1");
    assert_eq!(aa1.column(), 27, "AA1 column must be 27");
}

// ── T-27: Parse verification — strike and tint survive read ──────────────────

#[test]
fn test_round_trip_strike_and_tint() {
    let wb = Workbook::open("samples/styles.xlsx").unwrap();
    let ws = wb.sheet(0).unwrap();

    // A1: strike must survive parse
    let a1 = ws.cell("A1").unwrap();
    assert!(
        a1.font().unwrap().strike,
        "strike must survive parse from styles.xlsx"
    );
    assert_eq!(
        a1.font().unwrap().color,
        Some(Color::Argb("FFFF0000".to_string())),
        "A1 font color must survive parse"
    );

    // B2: tint must survive parse
    let b2 = ws.cell("B2").unwrap();
    let fill = b2.fill().unwrap();
    let color = fill
        .start_color()
        .expect("B2 fill must have a start_color after parse");
    match color {
        Color::Theme(theme, tint) => {
            assert_eq!(*theme, 4, "B2 theme must survive parse");
            let tint_val = tint.expect("B2 tint must survive parse");
            assert!(
                (tint_val - (-0.25_f64)).abs() < 1e-6,
                "B2 tint must survive parse, got {tint_val}"
            );
        }
        other => panic!("B2 fill color must remain Color::Theme after parse, got {other:?}"),
    }
}

// ── Issue #85 (#47 sub-slice 2): Macro-enabled (.xlsm) keep_vba support ──────

fn make_xlsm_fixture(include_vba_binary: bool) -> (tempfile::TempDir, Vec<u8>, Vec<u8>) {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("macro.xlsm");
    let vba_bytes = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1synthetic-vba-project-payload".to_vec();
    let vba_data_bytes =
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><vbaSuppData/>"#.to_vec();

    let mut source = ZipArchive::new(fs::File::open("samples/test.xlsx").unwrap()).unwrap();
    let mut writer = ZipWriter::new(fs::File::create(&path).unwrap());
    let options = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);

    for i in 0..source.len() {
        let mut entry = source.by_index(i).unwrap();
        let name = entry.name().to_string();
        match name.as_str() {
            "[Content_Types].xml" => {
                let mut xml = String::new();
                entry.read_to_string(&mut xml).unwrap();
                xml = xml.replace(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                    "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
                );
                xml = xml.replace(
                    "</Types>",
                    concat!(
                        r#"<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>"#,
                        r#"<Override PartName="/xl/vbaData.xml" ContentType="application/vnd.ms-word.vbaData+xml"/>"#,
                        "</Types>",
                    ),
                );
                writer.start_file(&name, options).unwrap();
                writer.write_all(xml.as_bytes()).unwrap();
            }
            "xl/workbook.xml" => {
                let mut xml = String::new();
                entry.read_to_string(&mut xml).unwrap();
                xml = xml.replace(
                    "<bookViews>",
                    r#"<workbookPr codeName="ThisWorkbook"/><bookViews>"#,
                );
                writer.start_file(&name, options).unwrap();
                writer.write_all(xml.as_bytes()).unwrap();
            }
            "xl/_rels/workbook.xml.rels" => {
                let mut xml = String::new();
                entry.read_to_string(&mut xml).unwrap();
                xml = xml.replace(
                    "</Relationships>",
                    r#"<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>"#,
                );
                writer.start_file(&name, options).unwrap();
                writer.write_all(xml.as_bytes()).unwrap();
            }
            _ => writer.raw_copy_file(entry).unwrap(),
        }
    }

    if include_vba_binary {
        writer.start_file("xl/vbaProject.bin", options).unwrap();
        writer.write_all(&vba_bytes).unwrap();
        writer.start_file("xl/vbaData.xml", options).unwrap();
        writer.write_all(&vba_data_bytes).unwrap();
    }

    writer.finish().unwrap();
    (dir, vba_bytes, vba_data_bytes)
}

#[test]
fn xlsm_keep_vba_preserves_vba_project_rels_code_name_and_content_type() {
    let (dir, vba_bytes, vba_data_bytes) = make_xlsm_fixture(true);
    let src = dir.path().join("macro.xlsm");
    let out = dir.path().join("edited.xlsm");

    let mut wb = Workbook::open_with_options(&src, OpenOptions::new().keep_vba(true)).unwrap();
    assert!(wb.keep_vba());
    wb.active_mut().unwrap().set_cell("A2", " 001 ");
    wb.save(&out).unwrap();

    // Byte-for-byte VBA parts preserved.
    let mut zip = ZipArchive::new(fs::File::open(&out).unwrap()).unwrap();
    let mut saved_vba = Vec::new();
    zip.by_name("xl/vbaProject.bin")
        .expect("xl/vbaProject.bin must be preserved")
        .read_to_end(&mut saved_vba)
        .unwrap();
    assert_eq!(saved_vba, vba_bytes);

    let mut saved_vba_data = Vec::new();
    zip.by_name("xl/vbaData.xml")
        .expect("xl/vbaData.xml must be preserved")
        .read_to_end(&mut saved_vba_data)
        .unwrap();
    assert_eq!(saved_vba_data, vba_data_bytes);

    // workbook.xml.rels carries vbaProject relationship with unique rIds.
    let wb_rels = read_zip_entry(&out, "xl/_rels/workbook.xml.rels");
    assert!(
        wb_rels.contains("http://schemas.microsoft.com/office/2006/relationships/vbaProject"),
        "missing vbaProject rel: {wb_rels}"
    );
    assert!(wb_rels.contains(r#"Target="vbaProject.bin""#), "{wb_rels}");
    let ids = relationship_ids(&wb_rels);
    let mut unique = ids.clone();
    unique.sort();
    unique.dedup();
    assert_eq!(unique.len(), ids.len(), "duplicate rIds in {wb_rels}");

    // workbook.xml preserves workbookPr/@codeName before <bookViews>.
    let wb_xml = read_zip_entry(&out, "xl/workbook.xml");
    let pr_pos = wb_xml
        .find(r#"<workbookPr codeName="ThisWorkbook"/>"#)
        .expect("workbookPr codeName must be preserved");
    let views_pos = wb_xml.find("<bookViews>").expect("bookViews present");
    assert!(pr_pos < views_pos, "workbookPr must precede bookViews");

    // [Content_Types].xml preserves macro-enabled workbook & VBA types.
    let ct_xml = read_zip_entry(&out, "[Content_Types].xml");
    assert!(
        ct_xml.contains("application/vnd.ms-excel.sheet.macroEnabled.main+xml"),
        "macro-enabled workbook content type lost: {ct_xml}"
    );
    assert!(
        ct_xml.contains("application/vnd.ms-office.vbaProject"),
        "vbaProject content type lost: {ct_xml}"
    );

    // Reopens cleanly with keep_vba(true).
    let reopened = Workbook::open_with_options(&out, OpenOptions::new().keep_vba(true)).unwrap();
    assert!(reopened.keep_vba());
    let ws = reopened.active().unwrap();
    assert_eq!(ws.cell("A1").unwrap().text(), Some("Hola"));
    assert_eq!(ws.cell("A2").unwrap().text(), Some(" 001 "));
}

#[test]
fn xlsm_default_open_strips_vba_parts_rels_and_macro_content_type() {
    let (dir, _, _) = make_xlsm_fixture(true);
    let src = dir.path().join("macro.xlsm");
    let out = dir.path().join("clean.xlsx");

    let mut wb = Workbook::open(&src).unwrap();
    assert!(!wb.keep_vba());
    wb.active_mut().unwrap().set_cell("C1", 99.0_f64);
    wb.save(&out).unwrap();

    assert!(!zip_has_entry(&out, "xl/vbaProject.bin"));
    assert!(!zip_has_entry(&out, "xl/vbaData.xml"));

    let wb_rels = read_zip_entry(&out, "xl/_rels/workbook.xml.rels");
    assert!(!wb_rels.contains("vbaProject"), "{wb_rels}");

    let wb_xml = read_zip_entry(&out, "xl/workbook.xml");
    assert!(!wb_xml.contains("codeName"), "{wb_xml}");

    let ct_xml = read_zip_entry(&out, "[Content_Types].xml");
    assert!(
        ct_xml
            .contains("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"),
        "expected standard xlsx workbook content type: {ct_xml}"
    );
    assert!(!ct_xml.contains("macroEnabled"), "{ct_xml}");
    assert!(!ct_xml.contains("vbaProject"), "{ct_xml}");
    assert!(!ct_xml.contains("vbaData"), "{ct_xml}");
}

#[test]
fn xlsm_keep_vba_fails_explicitly_when_vba_part_missing() {
    let (dir, _, _) = make_xlsm_fixture(false);
    let broken = dir.path().join("macro.xlsm");

    let err = Workbook::open_with_options(&broken, OpenOptions::new().keep_vba(true)).unwrap_err();
    assert!(
        matches!(err, OxlsxError::MissingPart(ref part) if part.contains("vbaProject.bin")),
        "expected MissingPart for vbaProject.bin, got: {err:?}"
    );
}

// ── Issue #87 (#47 sub-slice 3): Advanced formula behavior ────────────────────

fn make_formula_fixture(
    sheet_xml: &str,
    with_calc_chain: bool,
) -> (tempfile::TempDir, std::path::PathBuf) {
    let dir = tempfile::tempdir().unwrap();
    let base = dir.path().join("base.xlsx");
    let mut wb = Workbook::new();
    let ws = wb.active_mut().unwrap();
    // Create a date-formatted cell so style id 1 is a date format in styles.xml.
    ws.set_cell("A7", NaiveDate::from_ymd_opt(2025, 1, 21).unwrap());
    wb.save(&base).unwrap();

    let out = dir.path().join("formulas.xlsx");
    let src_file = std::fs::File::open(&base).unwrap();
    let mut src = zip::ZipArchive::new(src_file).unwrap();
    let dst_file = std::fs::File::create(&out).unwrap();
    let mut dst = zip::ZipWriter::new(dst_file);
    let opts = zip::write::SimpleFileOptions::default();

    for i in 0..src.len() {
        let mut entry = src.by_index(i).unwrap();
        let name = entry.name().to_string();
        let mut bytes = Vec::new();
        std::io::Read::read_to_end(&mut entry, &mut bytes).unwrap();
        let replaced = match name.as_str() {
            "xl/worksheets/sheet1.xml" => sheet_xml.as_bytes().to_vec(),
            "[Content_Types].xml" if with_calc_chain => {
                let xml = String::from_utf8(bytes).unwrap().replace(
                    "</Types>",
                    r#"<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>"#,
                );
                xml.into_bytes()
            }
            "xl/_rels/workbook.xml.rels" if with_calc_chain => {
                let xml = String::from_utf8(bytes).unwrap().replace(
                    "</Relationships>",
                    r#"<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>"#,
                );
                xml.into_bytes()
            }
            _ => bytes,
        };
        dst.start_file(&name, opts).unwrap();
        std::io::Write::write_all(&mut dst, &replaced).unwrap();
    }

    if with_calc_chain {
        dst.start_file("xl/calcChain.xml", opts).unwrap();
        std::io::Write::write_all(
            &mut dst,
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="A1" i="1"/></calcChain>"#,
        )
        .unwrap();
    }
    dst.finish().unwrap();
    (dir, out)
}

#[test]
fn data_only_reads_cached_formula_values_across_types_in_eager_and_readonly() {
    let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><f>1+2</f><v>3</v></c></row>
    <row r="2"><c r="A2" t="str"><f>"hi"&amp;"!"</f><v>hi!</v></c></row>
    <row r="3"><c r="A3" t="str"><f>" a "</f><v> a </v></c></row>
    <row r="4"><c r="A4" t="b"><f>1=1</f><v>1</v></c></row>
    <row r="5"><c r="A5" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>
    <row r="6"><c r="A6" t="e"><v>#N/A</v></c></row>
    <row r="7"><c r="A7" s="1"><f>DATE(2025,1,21)</f><v>45678</v></c></row>
    <row r="8"><c r="A8"><f>SUM(A1:A2)</f></c></row>
    <row r="9"><c r="A9" t="str"><f>""</f><v></v></c></row>
    <row r="10"><c r="A10" t="str"><v> literal </v></c></row>
  </sheetData>
</worksheet>"#;
    let (_dir, path) = make_formula_fixture(sheet_xml, false);

    // Formula mode (default, data_only = false): eager + readonly
    let wb = Workbook::open(&path).unwrap();
    assert!(!wb.data_only());
    let ws = wb.active().unwrap();
    assert_eq!(
        ws.cell("A1").unwrap().value(),
        &Value::Formula("1+2".into())
    );
    assert_eq!(
        ws.cell("A2").unwrap().value(),
        &Value::Formula("\"hi\"&\"!\"".into())
    );
    assert_eq!(
        ws.cell("A5").unwrap().value(),
        &Value::Formula("1/0".into())
    );
    assert_eq!(
        ws.cell("A6").unwrap().value(),
        &Value::String("#N/A".into())
    );
    assert_eq!(
        ws.cell("A7").unwrap().value(),
        &Value::Formula("DATE(2025,1,21)".into())
    );
    assert_eq!(
        ws.cell("A8").unwrap().value(),
        &Value::Formula("SUM(A1:A2)".into())
    );
    assert_eq!(
        ws.cell("A10").unwrap().value(),
        &Value::String(" literal ".into())
    );

    // Cached-value mode (data_only = true): eager
    let wb_data = Workbook::open_with_options(&path, OpenOptions::new().data_only(true)).unwrap();
    assert!(wb_data.data_only());
    let ws_data = wb_data.active().unwrap();
    assert_eq!(ws_data.cell("A1").unwrap().value(), &Value::Number(3.0));
    assert_eq!(
        ws_data.cell("A2").unwrap().value(),
        &Value::String("hi!".into())
    );
    assert_eq!(
        ws_data.cell("A3").unwrap().value(),
        &Value::String(" a ".into())
    );
    assert_eq!(ws_data.cell("A4").unwrap().value(), &Value::Bool(true));
    assert_eq!(
        ws_data.cell("A5").unwrap().value(),
        &Value::String("#DIV/0!".into())
    );
    assert_eq!(
        ws_data.cell("A6").unwrap().value(),
        &Value::String("#N/A".into())
    );
    assert_eq!(
        ws_data.cell("A7").unwrap().value(),
        &Value::Date(NaiveDate::from_ymd_opt(2025, 1, 21).unwrap())
    );
    assert_eq!(ws_data.cell("A8").unwrap().value(), &Value::Empty);
    assert_eq!(ws_data.cell("A9").unwrap().value(), &Value::Empty);
    assert_eq!(
        ws_data.cell("A10").unwrap().value(),
        &Value::String(" literal ".into())
    );

    // Cached-value mode (data_only = true): streaming readonly
    let ro =
        Workbook::open_readonly_with_options(&path, OpenOptions::new().data_only(true)).unwrap();
    assert!(ro.data_only());
    let rows: Vec<_> = ro
        .active()
        .unwrap()
        .try_rows()
        .collect::<Result<Vec<_>, _>>()
        .unwrap();
    assert_eq!(rows.len(), 10);
    let by_ref: std::collections::HashMap<_, _> = rows
        .iter()
        .flatten()
        .map(|cell| (cell.reference().to_string(), cell.value().clone()))
        .collect();
    assert_eq!(by_ref.get("A1"), Some(&Value::Number(3.0)));
    assert_eq!(by_ref.get("A2"), Some(&Value::String("hi!".into())));
    assert_eq!(by_ref.get("A3"), Some(&Value::String(" a ".into())));
    assert_eq!(by_ref.get("A4"), Some(&Value::Bool(true)));
    assert_eq!(by_ref.get("A5"), Some(&Value::String("#DIV/0!".into())));
    assert_eq!(by_ref.get("A6"), Some(&Value::String("#N/A".into())));
    assert_eq!(
        by_ref.get("A7"),
        Some(&Value::Date(NaiveDate::from_ymd_opt(2025, 1, 21).unwrap()))
    );
    assert_eq!(by_ref.get("A8"), Some(&Value::Empty));
    assert_eq!(by_ref.get("A9"), Some(&Value::Empty));
    assert_eq!(by_ref.get("A10"), Some(&Value::String(" literal ".into())));
}

#[test]
fn shared_formulas_expand_in_eager_and_readonly_and_read_cache_in_data_only() {
    let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><v>5</v></c>
      <c r="B1"><f t="shared" ref="B1:B3" si="0">A1*$D$1+Sheet2!C$1+LOG10(A1)&amp;"A1"</f><v>10</v></c>
    </row>
    <row r="2">
      <c r="A2"><v>10</v></c>
      <c r="B2"><f t="shared" si="0"/><v>20</v></c>
    </row>
    <row r="3">
      <c r="A3"><v>15</v></c>
      <c r="B3"><f t="shared" si="0"/><v>30</v></c>
    </row>
  </sheetData>
</worksheet>"#;
    let (_dir, path) = make_formula_fixture(sheet_xml, false);

    let wb = Workbook::open(&path).unwrap();
    let ws = wb.active().unwrap();
    assert_eq!(
        ws.cell("B1").unwrap().value(),
        &Value::Formula(r#"A1*$D$1+Sheet2!C$1+LOG10(A1)&"A1""#.into())
    );
    assert_eq!(
        ws.cell("B2").unwrap().value(),
        &Value::Formula(r#"A2*$D$1+Sheet2!C$1+LOG10(A2)&"A1""#.into())
    );
    assert_eq!(
        ws.cell("B3").unwrap().value(),
        &Value::Formula(r#"A3*$D$1+Sheet2!C$1+LOG10(A3)&"A1""#.into())
    );

    let ro = Workbook::open_readonly(&path).unwrap();
    let ro_rows: Vec<_> = ro
        .active()
        .unwrap()
        .try_rows()
        .collect::<Result<Vec<_>, _>>()
        .unwrap();
    assert_eq!(
        ro_rows[1][1].value(),
        &Value::Formula(r#"A2*$D$1+Sheet2!C$1+LOG10(A2)&"A1""#.into())
    );
    assert_eq!(
        ro_rows[2][1].value(),
        &Value::Formula(r#"A3*$D$1+Sheet2!C$1+LOG10(A3)&"A1""#.into())
    );

    let wb_data = Workbook::open_with_options(&path, OpenOptions::new().data_only(true)).unwrap();
    let ws_data = wb_data.active().unwrap();
    assert_eq!(ws_data.cell("B1").unwrap().value(), &Value::Number(10.0));
    assert_eq!(ws_data.cell("B2").unwrap().value(), &Value::Number(20.0));
    assert_eq!(ws_data.cell("B3").unwrap().value(), &Value::Number(30.0));
}

#[test]
fn unsupported_array_and_datatable_formulas_fail_explicitly_unless_data_only() {
    let array_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="C1"><f t="array" ref="C1:C2">A1:A2*2</f><v>6</v></c>
    </row>
  </sheetData>
</worksheet>"#;
    let (_dir_a, array_path) = make_formula_fixture(array_xml, false);

    let err = Workbook::open(&array_path).unwrap_err();
    assert!(
        matches!(err, OxlsxError::UnsupportedFormula { ref cell, ref kind } if cell == "C1" && kind == "array"),
        "expected UnsupportedFormula for array, got: {err:?}"
    );
    let ro = Workbook::open_readonly(&array_path).unwrap();
    let ro_err = ro
        .active()
        .unwrap()
        .try_rows()
        .collect::<Result<Vec<_>, _>>()
        .unwrap_err();
    assert!(
        matches!(ro_err, OxlsxError::UnsupportedFormula { ref cell, ref kind } if cell == "C1" && kind == "array"),
        "expected UnsupportedFormula in readonly for array, got: {ro_err:?}"
    );

    let wb_data =
        Workbook::open_with_options(&array_path, OpenOptions::new().data_only(true)).unwrap();
    assert_eq!(
        wb_data.active().unwrap().cell("C1").unwrap().value(),
        &Value::Number(6.0)
    );

    let table_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="D1"><f t="dataTable" dt2D="1" ref="D1:E2" r1="A1" r2="B1"/><v>42</v></c>
    </row>
  </sheetData>
</worksheet>"#;
    let (_dir_t, table_path) = make_formula_fixture(table_xml, false);
    let err = Workbook::open(&table_path).unwrap_err();
    assert!(
        matches!(err, OxlsxError::UnsupportedFormula { ref cell, ref kind } if cell == "D1" && kind == "dataTable"),
        "expected UnsupportedFormula for dataTable, got: {err:?}"
    );
    let wb_data =
        Workbook::open_with_options(&table_path, OpenOptions::new().data_only(true)).unwrap();
    assert_eq!(
        wb_data.active().unwrap().cell("D1").unwrap().value(),
        &Value::Number(42.0)
    );
}

#[test]
fn save_strips_stale_calc_chain_and_emits_full_calc_on_load() {
    let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><f>1+2</f><v>3</v></c>
    </row>
  </sheetData>
</worksheet>"#;
    let (dir, src) = make_formula_fixture(sheet_xml, true);
    let out = dir.path().join("saved.xlsx");

    let mut wb = Workbook::open(&src).unwrap();
    wb.active_mut().unwrap().set_cell("B1", 99.0_f64);
    wb.save(&out).unwrap();

    let mut zip = ZipArchive::new(fs::File::open(&out).unwrap()).unwrap();
    let entries: Vec<String> = (0..zip.len())
        .map(|i| zip.by_index(i).unwrap().name().to_string())
        .collect();
    assert!(
        !entries
            .iter()
            .any(|name| name.eq_ignore_ascii_case("xl/calcChain.xml")),
        "stale xl/calcChain.xml must be stripped on save: {entries:?}"
    );

    let ct_xml = read_zip_entry(&out, "[Content_Types].xml");
    assert!(
        !ct_xml.contains("calcChain"),
        "calcChain content-type override must be stripped: {ct_xml}"
    );

    let wb_rels = read_zip_entry(&out, "xl/_rels/workbook.xml.rels");
    assert!(
        !wb_rels.contains("calcChain"),
        "calcChain rel must not be emitted: {wb_rels}"
    );

    let wb_xml = read_zip_entry(&out, "xl/workbook.xml");
    assert!(
        wb_xml.contains(r#"<calcPr fullCalcOnLoad="1"/>"#),
        "expected fullCalcOnLoad in workbook.xml: {wb_xml}"
    );
}

// ── Issue #89 (#47 sub-slice 1): Number format & sheet management primitives ─

#[test]
fn cell_number_format_and_sheet_management_round_trip() {
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("formatted_sheets.xlsx");

    let mut wb = Workbook::new();
    {
        let ws = wb.active_mut().unwrap();
        ws.set_title("Summary");
        ws.set_cell("A1", 1234.5_f64);
        ws.set_cell_number_format("A1", "#,##0.00");
        ws.set_cell_font(
            "A1",
            Font {
                name: "Arial".to_string(),
                size: 14.0,
                bold: true,
                italic: true,
                strike: true,
                color: Some(Color::Argb("00FF0000".to_string())),
            },
        );
        ws.set_cell_fill(
            "A1",
            Fill {
                pattern_type: "solid".to_string(),
                fg_color: Some(Color::Argb("00FFFF00".to_string())),
                bg_color: None,
            },
        );
    }

    wb.create_sheet("Temp").set_cell("A1", "remove-me");
    wb.create_sheet("Keep").set_cell("A1", "kept");
    assert_eq!(wb.sheetnames(), vec!["Summary", "Temp", "Keep"]);

    let removed = wb.remove_sheet("Temp").expect("Temp sheet should exist");
    assert_eq!(removed.title(), "Temp");
    assert!(wb.remove_sheet("Missing").is_none());
    assert_eq!(wb.sheetnames(), vec!["Summary", "Keep"]);

    wb.save(&out).unwrap();

    let reopened = Workbook::open(&out).unwrap();
    assert_eq!(reopened.sheetnames(), vec!["Summary", "Keep"]);
    let summary = reopened.sheet_by_name("Summary").unwrap();
    let a1 = summary.cell("A1").unwrap();
    assert_eq!(a1.value(), &Value::Number(1234.5));
    assert_eq!(a1.number_format(), Some("#,##0.00"));
    let font = a1.font().unwrap();
    assert_eq!(font.name, "Arial");
    assert_eq!(font.size, 14.0);
    assert!(font.bold && font.italic && font.strike);
    assert_eq!(font.color, Some(Color::Argb("00FF0000".to_string())));
    let fill = a1.fill().unwrap();
    assert_eq!(fill.pattern_type, "solid");
    assert_eq!(fill.fg_color, Some(Color::Argb("00FFFF00".to_string())));
}
