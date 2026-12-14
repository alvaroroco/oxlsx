use crate::OxlsxError;
use quick_xml::Writer;
use quick_xml::events::{BytesDecl, BytesEnd, BytesStart, Event};
use std::fs::File;
use std::io::Write;
use zip::ZipWriter;
use zip::write::SimpleFileOptions;

pub(super) fn write_zip_entry(
    zip: &mut ZipWriter<File>,
    options: SimpleFileOptions,
    name: &str,
    data: Vec<u8>,
) -> Result<(), OxlsxError> {
    zip.start_file(name, options)?;
    zip.write_all(&data)?;
    Ok(())
}

pub(super) fn xml_writer_with_decl() -> Result<Writer<Vec<u8>>, OxlsxError> {
    let mut xml = Writer::new(Vec::new());
    xml.write_event(Event::Decl(BytesDecl::new(
        "1.0",
        Some("UTF-8"),
        Some("yes"),
    )))?;
    Ok(xml)
}

pub(super) fn write_start(
    xml: &mut Writer<Vec<u8>>,
    name: &str,
    attrs: &[(&str, &str)],
) -> Result<(), OxlsxError> {
    let mut elem = BytesStart::new(name);
    for (k, v) in attrs {
        elem.push_attribute((*k, *v));
    }
    xml.write_event(Event::Start(elem))?;
    Ok(())
}

pub(super) fn write_empty(
    xml: &mut Writer<Vec<u8>>,
    name: &str,
    attrs: &[(&str, &str)],
) -> Result<(), OxlsxError> {
    let mut elem = BytesStart::new(name);
    for (k, v) in attrs {
        elem.push_attribute((*k, *v));
    }
    xml.write_event(Event::Empty(elem))?;
    Ok(())
}

pub(super) fn write_end(xml: &mut Writer<Vec<u8>>, name: &str) -> Result<(), OxlsxError> {
    xml.write_event(Event::End(BytesEnd::new(name)))?;
    Ok(())
}
