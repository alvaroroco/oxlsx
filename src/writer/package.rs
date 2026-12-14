use super::xml::{write_empty, write_end, write_start, write_zip_entry, xml_writer_with_decl};
use crate::OxlsxError;
use quick_xml::events::{BytesStart, Event};
use quick_xml::{Reader, Writer};
use std::collections::HashSet;
use std::fs::File;
use std::io::{Read, Write};
use std::path::Path;
use tempfile::NamedTempFile;
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

const XLSX_WORKBOOK_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const XLSM_WORKBOOK_CONTENT_TYPE: &str = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";

pub(crate) fn is_vba_part(name: &str) -> bool {
    let lower = name.to_ascii_lowercase();
    lower.starts_with("xl/vba") || lower == "xl/_rels/vbaproject.bin.rels"
}

pub(crate) fn is_calc_chain_part(name: &str) -> bool {
    name.eq_ignore_ascii_case("xl/calcchain.xml")
}

pub(super) fn commit_atomic(
    path: &Path,
    write_temp: impl FnOnce(&Path) -> Result<File, OxlsxError>,
) -> Result<(), OxlsxError> {
    match std::fs::symlink_metadata(path) {
        Ok(metadata) if metadata.file_type().is_symlink() => {
            return Err(OxlsxError::InvalidFormat(
                "refusing to replace a symbolic-link destination".to_string(),
            ));
        }
        Ok(_) => {}
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => {}
        Err(error) => return Err(error.into()),
    }

    // Replacement metadata guarantee: preserve `std::fs::Permissions`
    // (Unix mode bits; Windows readonly attribute). ACLs, ownership changes,
    // extended attributes, and timestamps are intentionally NOT claimed by
    // this cross-platform API and require platform-specific acceptance tests.
    let destination_permissions = match std::fs::metadata(path) {
        Ok(metadata) => Some(metadata.permissions()),
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => None,
        Err(error) => return Err(error.into()),
    };
    let parent = normalized_parent(path);
    let temp = new_sibling_temp(parent, destination_permissions.as_ref())?;
    let mut completed = write_temp(temp.path())?;
    completed.flush()?;
    apply_permissions_before_commit(&completed, destination_permissions.as_ref())?;
    completed.sync_all()?;
    drop(completed);
    let windows_permissions_cleared =
        prepare_windows_destination_for_replace(path, destination_permissions.as_ref())?;
    if let Err(error) = temp.persist(path) {
        restore_windows_destination_permissions(
            path,
            destination_permissions.as_ref(),
            windows_permissions_cleared,
        );
        return Err(OxlsxError::Io(error.error));
    }
    apply_permissions_after_commit(path, destination_permissions.as_ref());
    // The atomic rename is the public commit point. Directory sync strengthens
    // crash durability where supported, but the public save contract does not
    // promise crash-durable directory entries. A post-commit sync failure must
    // therefore never be reported as an ordinary save failure or poison the
    // state of NativeWorkbookWriter after the destination was replaced.
    let _ = sync_parent_directory(parent);
    Ok(())
}

#[cfg(not(windows))]
fn apply_permissions_before_commit(
    completed: &File,
    permissions: Option<&std::fs::Permissions>,
) -> Result<(), OxlsxError> {
    if let Some(permissions) = permissions {
        completed.set_permissions(permissions.clone())?;
    }
    Ok(())
}

#[cfg(windows)]
fn apply_permissions_before_commit(
    _completed: &File,
    _permissions: Option<&std::fs::Permissions>,
) -> Result<(), OxlsxError> {
    // Do not make the temporary file readonly: a failed persist would then be
    // unable to remove it. The readonly attribute is restored after commit.
    Ok(())
}

#[cfg(windows)]
fn apply_permissions_after_commit(path: &Path, permissions: Option<&std::fs::Permissions>) {
    if let Some(permissions) = permissions {
        // Commit already succeeded, so an attribute-restoration error cannot be
        // reported as an ordinary save failure. This preserves the readonly
        // attribute when Windows permits it; ACL preservation is not claimed.
        let _ = std::fs::set_permissions(path, permissions.clone());
    }
}

#[cfg(not(windows))]
fn apply_permissions_after_commit(_path: &Path, _permissions: Option<&std::fs::Permissions>) {}

fn normalized_parent(path: &Path) -> &Path {
    path.parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."))
}

#[cfg(unix)]
fn new_sibling_temp(
    parent: &Path,
    destination_permissions: Option<&std::fs::Permissions>,
) -> Result<NamedTempFile, std::io::Error> {
    use std::os::unix::fs::PermissionsExt;

    // Match File::create's 0o666 request for new files, allowing the process
    // umask to restrict it. Replacements request the prior mode and later apply
    // it exactly after writing, because umask must not alter existing intent.
    let requested = destination_permissions
        .cloned()
        .unwrap_or_else(|| std::fs::Permissions::from_mode(0o666));
    tempfile::Builder::new()
        .permissions(requested)
        .tempfile_in(parent)
}

#[cfg(not(unix))]
fn new_sibling_temp(
    parent: &Path,
    _destination_permissions: Option<&std::fs::Permissions>,
) -> Result<NamedTempFile, std::io::Error> {
    NamedTempFile::new_in(parent)
}

#[cfg(windows)]
fn prepare_windows_destination_for_replace(
    path: &Path,
    permissions: Option<&std::fs::Permissions>,
) -> Result<bool, OxlsxError> {
    let Some(permissions) = permissions.filter(|permissions| permissions.readonly()) else {
        return Ok(false);
    };
    let mut writable = permissions.clone();
    writable.set_readonly(false);
    std::fs::set_permissions(path, writable)?;
    Ok(true)
}

#[cfg(not(windows))]
fn prepare_windows_destination_for_replace(
    _path: &Path,
    _permissions: Option<&std::fs::Permissions>,
) -> Result<bool, OxlsxError> {
    Ok(false)
}

#[cfg(windows)]
fn restore_windows_destination_permissions(
    path: &Path,
    permissions: Option<&std::fs::Permissions>,
    permissions_were_cleared: bool,
) {
    if permissions_were_cleared && let Some(permissions) = permissions {
        let _ = std::fs::set_permissions(path, permissions.clone());
    }
}

#[cfg(not(windows))]
fn restore_windows_destination_permissions(
    _path: &Path,
    _permissions: Option<&std::fs::Permissions>,
    _permissions_were_cleared: bool,
) {
}

#[cfg(unix)]
fn sync_parent_directory(parent: &Path) -> Result<(), OxlsxError> {
    #[cfg(test)]
    if take_injected_directory_sync_failure() {
        return Err(std::io::Error::other("injected directory sync failure").into());
    }
    File::open(parent)?.sync_all()?;
    Ok(())
}

#[cfg(not(unix))]
fn sync_parent_directory(_parent: &Path) -> Result<(), OxlsxError> {
    #[cfg(test)]
    if take_injected_directory_sync_failure() {
        return Err(std::io::Error::other("injected directory sync failure").into());
    }
    Ok(())
}

#[cfg(test)]
thread_local! {
    static DIRECTORY_SYNC_FAILURE: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

#[cfg(test)]
fn take_injected_directory_sync_failure() -> bool {
    DIRECTORY_SYNC_FAILURE.with(|failure| failure.replace(false))
}

#[cfg(test)]
pub(super) fn inject_directory_sync_failure_once() {
    DIRECTORY_SYNC_FAILURE.with(|failure| failure.set(true));
}

pub(super) fn copy_unknown_entries(
    zip: &mut ZipWriter<File>,
    source: &Path,
    written_entries: &HashSet<String>,
    sheet_count: usize,
    preserve_original: bool,
    keep_vba: bool,
) -> Result<(), OxlsxError> {
    let source_file = File::open(source)?;
    let mut archive = ZipArchive::new(source_file)?;

    for index in 0..archive.len() {
        let source_entry = archive.by_index(index)?;
        let name = source_entry.name().to_string();
        if written_entries.contains(&name)
            || is_writer_owned_entry(&name, sheet_count, preserve_original, keep_vba)
        {
            continue;
        }
        zip.raw_copy_file(source_entry)?;
    }

    Ok(())
}

fn is_writer_owned_entry(
    name: &str,
    sheet_count: usize,
    preserve_original: bool,
    keep_vba: bool,
) -> bool {
    if !preserve_original && (name == "[Content_Types].xml" || name == "_rels/.rels") {
        return true;
    }

    if !keep_vba && is_vba_part(name) {
        return true;
    }

    // Stale calculation chains trigger Excel repair dialogs once sheets or
    // formulas are re-emitted; mirror openpyxl by always omitting them.
    if is_calc_chain_part(name) {
        return true;
    }

    if name == "xl/workbook.xml"
        || name == "xl/_rels/workbook.xml.rels"
        || name == "xl/styles.xml"
        || name == "xl/sharedStrings.xml"
    {
        return true;
    }

    // Table parts are always re-emitted from the in-memory model, so the writer
    // owns them; never blindly copy the originals (which would duplicate or
    // orphan them after re-numbering).
    if name.starts_with("xl/tables/") {
        return true;
    }

    if name.starts_with("xl/worksheets/sheet") && name.ends_with(".xml") {
        return true;
    }

    let _ = sheet_count;
    false
}

pub(super) fn write_content_types(
    zip: &mut ZipWriter<File>,
    options: SimpleFileOptions,
    sheet_count: usize,
    has_shared_strings: bool,
    commented_sheets: &[usize],
    total_tables: usize,
) -> Result<(), OxlsxError> {
    let mut xml = xml_writer_with_decl()?;
    write_start(
        &mut xml,
        "Types",
        &[(
            "xmlns",
            "http://schemas.openxmlformats.org/package/2006/content-types",
        )],
    )?;

    write_empty(
        &mut xml,
        "Default",
        &[
            ("Extension", "rels"),
            (
                "ContentType",
                "application/vnd.openxmlformats-package.relationships+xml",
            ),
        ],
    )?;
    write_empty(
        &mut xml,
        "Default",
        &[("Extension", "xml"), ("ContentType", "application/xml")],
    )?;
    if !commented_sheets.is_empty() {
        write_empty(
            &mut xml,
            "Default",
            &[
                ("Extension", "vml"),
                (
                    "ContentType",
                    "application/vnd.openxmlformats-officedocument.vmlDrawing",
                ),
            ],
        )?;
    }
    write_empty(
        &mut xml,
        "Override",
        &[
            ("PartName", "/xl/workbook.xml"),
            (
                "ContentType",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
            ),
        ],
    )?;
    write_empty(
        &mut xml,
        "Override",
        &[
            ("PartName", "/xl/styles.xml"),
            (
                "ContentType",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
            ),
        ],
    )?;
    if has_shared_strings {
        write_empty(
            &mut xml,
            "Override",
            &[
                ("PartName", "/xl/sharedStrings.xml"),
                (
                    "ContentType",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml",
                ),
            ],
        )?;
    }
    for i in 1..=sheet_count {
        let part_name = format!("/xl/worksheets/sheet{i}.xml");
        write_empty(
            &mut xml,
            "Override",
            &[
                ("PartName", part_name.as_str()),
                (
                    "ContentType",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
                ),
            ],
        )?;
    }
    for sheet_idx in commented_sheets {
        let part_name = format!("/xl/comments{sheet_idx}.xml");
        write_empty(
            &mut xml,
            "Override",
            &[
                ("PartName", part_name.as_str()),
                (
                    "ContentType",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml",
                ),
            ],
        )?;
    }
    for number in 1..=total_tables {
        let part_name = format!("/xl/tables/table{number}.xml");
        write_empty(
            &mut xml,
            "Override",
            &[
                ("PartName", part_name.as_str()),
                (
                    "ContentType",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
                ),
            ],
        )?;
    }

    write_end(&mut xml, "Types")?;
    write_zip_entry(zip, options, "[Content_Types].xml", xml.into_inner())
}

pub(super) struct ContentTypesManifest<'a> {
    pub sheet_count: usize,
    pub commented_sheets: &'a [usize],
    pub total_tables: usize,
    pub has_shared_strings: bool,
    pub keep_vba: bool,
}

pub(super) fn write_content_types_from_source(
    zip: &mut ZipWriter<File>,
    options: SimpleFileOptions,
    source: &Path,
    manifest: &ContentTypesManifest<'_>,
) -> Result<(), OxlsxError> {
    let sheet_count = manifest.sheet_count;
    let commented_sheets = manifest.commented_sheets;
    let total_tables = manifest.total_tables;
    let has_shared_strings = manifest.has_shared_strings;
    let keep_vba = manifest.keep_vba;
    let source_file = File::open(source)?;
    let mut archive = ZipArchive::new(source_file)?;
    let mut xml = String::new();
    archive
        .by_name("[Content_Types].xml")?
        .read_to_string(&mut xml)?;

    xml = strip_package_content_types(&xml, !keep_vba)?;

    // Reconcile worksheet overrides when sheets were added or removed during RMW.
    for n in (sheet_count + 1)..=1000 {
        let pattern_no_space = format!(
            r#"<Override PartName="/xl/worksheets/sheet{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#
        );
        xml = xml.replace(&pattern_no_space, "");
        let pattern_with_space = format!(
            r#"<Override PartName="/xl/worksheets/sheet{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml" />"#
        );
        xml = xml.replace(&pattern_with_space, "");
    }
    let mut missing_sheet_overrides = String::new();
    for idx in 1..=sheet_count {
        let part_name = format!("/xl/worksheets/sheet{idx}.xml");
        if !xml.contains(part_name.as_str()) {
            missing_sheet_overrides.push_str(&format!(
                r#"<Override PartName="{part_name}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#
            ));
        }
    }
    if !missing_sheet_overrides.is_empty() {
        xml = xml.replace("</Types>", &format!("{missing_sheet_overrides}</Types>"));
    }

    // FIX 1: Strip ALL existing `/xl/tables/tableN.xml` overrides before appending
    // the writer-owned ones. The writer owns all table parts (see `is_writer_owned_entry`),
    // so we renumber them to `1..=total_tables` and discard stale indices.
    // Support BOTH whitespace formats: `"/>` (oxlsx-written) and `" />` (openpyxl-written).
    for n in 1..=1000 {
        // Format WITHOUT space before "/>":
        let pattern_no_space = format!(
            r#"<Override PartName="/xl/tables/table{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>"#
        );
        xml = xml.replace(&pattern_no_space, "");

        // Format WITH space before "/>":
        let pattern_with_space = format!(
            r#"<Override PartName="/xl/tables/table{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml" />"#
        );
        xml = xml.replace(&pattern_with_space, "");
    }

    if !xml.contains("Extension=\"vml\"") && !commented_sheets.is_empty() {
        xml = xml.replace(
            "</Types>",
            "<Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/></Types>",
        );
    }

    for sheet_idx in commented_sheets {
        let part_name = format!("/xl/comments{sheet_idx}.xml");
        if xml.contains(part_name.as_str()) {
            continue;
        }

        let override_xml = format!(
            "<Override PartName=\"{part_name}\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml\"/>"
        );
        xml = xml.replace("</Types>", format!("{override_xml}</Types>").as_str());
    }

    // FIX 8: Accumulate ALL table overrides BEFORE doing a single replace (O(N) not O(N^2)).
    let mut table_overrides = String::new();
    for number in 1..=total_tables {
        let part_name = format!("/xl/tables/table{number}.xml");
        let override_xml = format!(
            "<Override PartName=\"{part_name}\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\"/>"
        );
        table_overrides.push_str(&override_xml);
    }
    if !table_overrides.is_empty() {
        xml = xml.replace("</Types>", format!("{table_overrides}</Types>").as_str());
    }

    // CRITICAL FIX: Inject sharedStrings Override when writer creates xl/sharedStrings.xml
    // but source manifest lacks it (e.g., RMW of openpyxl-authored file with inline strings).
    if has_shared_strings && !xml.contains("/xl/sharedStrings.xml") {
        let shared_strings_override = r#"<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>"#;
        xml = xml.replace(
            "</Types>",
            format!("{shared_strings_override}</Types>").as_str(),
        );
    }

    write_zip_entry(zip, options, "[Content_Types].xml", xml.into_bytes())
}

fn strip_package_content_types(xml: &str, strip_vba: bool) -> Result<String, OxlsxError> {
    let has_vba = strip_vba
        && (xml.contains("macroEnabled") || xml.contains("vbaProject") || xml.contains("vbaData"));
    let has_calc_chain = xml.contains("calcChain") || xml.contains("calcchain");
    if !has_vba && !has_calc_chain {
        return Ok(xml.to_string());
    }

    let mut reader = Reader::from_str(xml);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    let mut buf = Vec::new();
    let mut skipping_depth = 0usize;

    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) => {
                if skipping_depth > 0 {
                    skipping_depth += 1;
                } else if should_drop_content_type(&e, strip_vba)? {
                    skipping_depth = 1;
                } else if strip_vba {
                    writer.write_event(Event::Start(downgrade_macro_workbook_type(&e)?))?;
                } else {
                    writer.write_event(Event::Start(e))?;
                }
            }
            Event::Empty(e) => {
                if skipping_depth == 0 && !should_drop_content_type(&e, strip_vba)? {
                    if strip_vba {
                        writer.write_event(Event::Empty(downgrade_macro_workbook_type(&e)?))?;
                    } else {
                        writer.write_event(Event::Empty(e))?;
                    }
                }
            }
            Event::End(e) => {
                if skipping_depth > 0 {
                    skipping_depth -= 1;
                } else {
                    writer.write_event(Event::End(e))?;
                }
            }
            Event::Eof => break,
            other => {
                if skipping_depth == 0 {
                    writer.write_event(other)?;
                }
            }
        }
        buf.clear();
    }

    String::from_utf8(writer.into_inner())
        .map_err(|err| OxlsxError::InvalidFormat(format!("invalid UTF-8 in content types: {err}")))
}

fn should_drop_content_type(elem: &BytesStart<'_>, strip_vba: bool) -> Result<bool, OxlsxError> {
    let name = elem.local_name();
    if name.as_ref() != b"Default" && name.as_ref() != b"Override" {
        return Ok(false);
    }
    for attr in elem.attributes().with_checks(false) {
        let attr = attr.map_err(|err| OxlsxError::Xml(err.into()))?;
        let value = attr.unescape_value()?;
        if attr.key.as_ref() == b"ContentType" && value.contains("calcChain") {
            return Ok(true);
        }
        if attr.key.as_ref() == b"PartName" && is_calc_chain_part(value.trim_start_matches('/')) {
            return Ok(true);
        }
        if strip_vba {
            if attr.key.as_ref() == b"ContentType"
                && (value.contains("vbaProject") || value.contains("vbaData"))
            {
                return Ok(true);
            }
            if attr.key.as_ref() == b"PartName" && is_vba_part(value.trim_start_matches('/')) {
                return Ok(true);
            }
        }
    }
    Ok(false)
}

fn downgrade_macro_workbook_type<'a>(
    elem: &BytesStart<'a>,
) -> Result<BytesStart<'static>, OxlsxError> {
    let mut rebuilt = BytesStart::new(String::from_utf8_lossy(elem.name().as_ref()).into_owned());
    for attr in elem.attributes().with_checks(false) {
        let attr = attr.map_err(|err| OxlsxError::Xml(err.into()))?;
        let key = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
        let value = attr.unescape_value()?;
        if attr.key.as_ref() == b"ContentType" && value.as_ref() == XLSM_WORKBOOK_CONTENT_TYPE {
            rebuilt.push_attribute((key.as_str(), XLSX_WORKBOOK_CONTENT_TYPE));
        } else {
            rebuilt.push_attribute((key.as_str(), value.as_ref()));
        }
    }
    Ok(rebuilt)
}

pub(super) fn write_root_rels(
    zip: &mut ZipWriter<File>,
    options: SimpleFileOptions,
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
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
            ),
            ("Target", "xl/workbook.xml"),
        ],
    )?;
    write_end(&mut xml, "Relationships")?;
    write_zip_entry(zip, options, "_rels/.rels", xml.into_inner())
}
