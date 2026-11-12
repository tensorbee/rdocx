//! Custom properties from `docProps/custom.xml`.

use std::io::Write;

use quick_xml::events::{BytesDecl, BytesEnd, BytesStart, BytesText, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use quick_xml::{Reader, Writer, XmlVersion};

use crate::error::{OxmlError, Result};
use crate::raw_xml::{capture_element, capture_empty_element};
use crate::xml::{extra_namespace_declarations, local_name};
use crate::xml_text::read_element_text;

const CUSTOM_PROPERTIES_NS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
const VARIANT_TYPES_NS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";

/// A typed value stored in a custom document property.
#[derive(Debug, Clone, PartialEq)]
pub enum CustomPropertyValue {
    /// An ANSI string (`vt:lpstr`).
    Lpstr(String),
    /// A Unicode string (`vt:lpwstr`).
    Lpwstr(String),
    /// A signed 32-bit integer (`vt:i4`).
    I4(i32),
    /// A 64-bit floating-point number (`vt:r8`).
    R8(f64),
    /// A Boolean (`vt:bool`).
    Bool(bool),
    /// An ISO 8601 file time (`vt:filetime`).
    FileTime(String),
    /// An explicitly empty value (`vt:empty`).
    Empty,
    /// An unsupported `vt:*` value preserved as its complete XML subtree.
    Raw(Vec<u8>),
}

/// One property in `docProps/custom.xml`.
#[derive(Debug, Clone, PartialEq)]
pub struct CustomProperty {
    pub fmtid: String,
    pub pid: i32,
    pub name: Option<String>,
    pub value: CustomPropertyValue,
}

/// The ordered custom-property collection.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CustomProperties {
    pub properties: Vec<CustomProperty>,
    extra_namespaces: Vec<(String, String)>,
}

impl CustomProperties {
    /// Parse a `docProps/custom.xml` part.
    pub fn from_xml(xml: &[u8]) -> Result<Self> {
        if !custom_property_namespaces_are_valid(xml) {
            return Err(OxmlError::UnexpectedElement(
                "custom properties namespace".to_owned(),
            ));
        }
        let mut reader = Reader::from_reader(xml);
        let mut properties = Self::default();
        let mut root_open = false;
        let mut root_closed = false;
        let mut buf = Vec::new();

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref element)) => {
                    let qualified_name = element.name();
                    let name = local_name(qualified_name.as_ref());
                    if name == b"Properties" {
                        if root_open || root_closed {
                            return Err(OxmlError::UnexpectedElement("Properties".to_owned()));
                        }
                        root_open = true;
                        properties
                            .extra_namespaces
                            .extend(extra_namespace_declarations(element)?);
                    } else if !root_open {
                        return Err(OxmlError::UnexpectedElement(
                            String::from_utf8_lossy(name).into_owned(),
                        ));
                    } else if name == b"property" {
                        properties
                            .properties
                            .push(parse_property(&mut reader, element)?);
                    } else {
                        return Err(OxmlError::UnexpectedElement(
                            String::from_utf8_lossy(name).into_owned(),
                        ));
                    }
                }
                Ok(Event::Empty(ref element)) => {
                    let qualified_name = element.name();
                    let name = local_name(qualified_name.as_ref());
                    if name == b"Properties" {
                        if root_open || root_closed {
                            return Err(OxmlError::UnexpectedElement("Properties".to_owned()));
                        }
                        root_closed = true;
                    } else if !root_open {
                        return Err(OxmlError::UnexpectedElement(
                            String::from_utf8_lossy(name).into_owned(),
                        ));
                    } else if name == b"property" {
                        return Err(OxmlError::MissingElement(
                            "custom property value".to_owned(),
                        ));
                    } else {
                        return Err(OxmlError::UnexpectedElement(
                            String::from_utf8_lossy(name).into_owned(),
                        ));
                    }
                }
                Ok(Event::End(ref element))
                    if local_name(element.name().as_ref()) == b"Properties" =>
                {
                    if !root_open {
                        return Err(OxmlError::UnexpectedElement("Properties".to_owned()));
                    }
                    root_open = false;
                    root_closed = true;
                }
                Ok(Event::Eof) => break,
                Err(error) => return Err(error.into()),
                _ => {}
            }
            buf.clear();
        }

        if root_closed {
            Ok(properties)
        } else {
            Err(OxmlError::MissingElement("Properties root".to_owned()))
        }
    }

    /// Serialize a `docProps/custom.xml` part.
    pub fn to_xml(&self) -> Result<Vec<u8>> {
        let mut writer = Writer::new(Vec::new());
        writer.write_event(Event::Decl(BytesDecl::new(
            "1.0",
            Some("UTF-8"),
            Some("yes"),
        )))?;

        let mut root = BytesStart::new("Properties");
        root.push_attribute(("xmlns", CUSTOM_PROPERTIES_NS));
        root.push_attribute(("xmlns:vt", VARIANT_TYPES_NS));
        for (name, value) in &self.extra_namespaces {
            root.push_attribute((name.as_str(), value.as_str()));
        }
        writer.write_event(Event::Start(root))?;

        for property in &self.properties {
            write_property(&mut writer, property)?;
        }

        writer.write_event(Event::End(BytesEnd::new("Properties")))?;
        Ok(writer.into_inner())
    }
}

fn custom_property_namespaces_are_valid(xml: &[u8]) -> bool {
    let mut reader = NsReader::from_reader(xml);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut saw_root = false;
    loop {
        let Ok((namespace, event)) = reader.read_resolved_event_into(&mut buffer) else {
            return false;
        };
        let is_start = matches!(event, Event::Start(_));
        if let Event::Start(ref element) | Event::Empty(ref element) = event {
            let valid = match depth {
                0 => {
                    matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == CUSTOM_PROPERTIES_NS.as_bytes())
                        && local_name(element.name().as_ref()) == b"Properties"
                }
                1 => {
                    matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == CUSTOM_PROPERTIES_NS.as_bytes())
                        && local_name(element.name().as_ref()) == b"property"
                        && property_attributes_are_unqualified(&reader, element)
                }
                2 => {
                    matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == VARIANT_TYPES_NS.as_bytes())
                }
                _ => true,
            };
            if !valid {
                return false;
            }
            saw_root = true;
            if is_start {
                let Some(next_depth) = depth.checked_add(1) else {
                    return false;
                };
                depth = next_depth;
            }
        } else if matches!(event, Event::End(_)) {
            depth = depth.saturating_sub(1);
        } else if matches!(event, Event::Eof) {
            return saw_root && depth == 0;
        }
        buffer.clear();
    }
}

fn property_attributes_are_unqualified(reader: &NsReader<&[u8]>, element: &BytesStart<'_>) -> bool {
    element.attributes().all(|attribute| {
        let Ok(attribute) = attribute else {
            return false;
        };
        let name = attribute.key.as_ref();
        (name == b"xmlns" || name.starts_with(b"xmlns:"))
            || matches!(
                reader.resolver().resolve_attribute(attribute.key).0,
                ResolveResult::Unbound
            )
    })
}

fn parse_property(reader: &mut Reader<&[u8]>, start: &BytesStart<'_>) -> Result<CustomProperty> {
    let fmtid = required_attribute(start, b"fmtid")?;
    let pid_text = required_attribute(start, b"pid")?;
    let pid = pid_text.parse().map_err(|_| {
        OxmlError::InvalidValue(format!(
            "custom property pid must be an integer, got {pid_text:?}"
        ))
    })?;
    let name = optional_attribute(start, b"name")?;
    let mut value = None;
    let mut buf = Vec::new();

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(ref element)) => {
                if value.is_some() {
                    return Err(OxmlError::InvalidValue(
                        "custom property has more than one value".to_owned(),
                    ));
                }
                value = Some(parse_value_element(reader, element)?);
            }
            Ok(Event::Empty(ref element)) => {
                if value.is_some() {
                    return Err(OxmlError::InvalidValue(
                        "custom property has more than one value".to_owned(),
                    ));
                }
                value = Some(parse_empty_value(element)?);
            }
            Ok(Event::End(ref element)) if local_name(element.name().as_ref()) == b"property" => {
                break;
            }
            Ok(Event::Eof) => break,
            Err(error) => return Err(error.into()),
            _ => {}
        }
        buf.clear();
    }

    Ok(CustomProperty {
        fmtid,
        pid,
        name,
        value: value
            .ok_or_else(|| OxmlError::MissingElement("custom property value".to_owned()))?,
    })
}

fn parse_value_element(
    reader: &mut Reader<&[u8]>,
    element: &BytesStart<'_>,
) -> Result<CustomPropertyValue> {
    let qualified_name = element.name();
    let name = local_name(qualified_name.as_ref());
    match name {
        b"lpstr" => Ok(CustomPropertyValue::Lpstr(read_element_text(
            reader,
            element.name(),
        ))),
        b"lpwstr" => Ok(CustomPropertyValue::Lpwstr(read_element_text(
            reader,
            element.name(),
        ))),
        b"i4" => {
            let text = read_element_text(reader, element.name());
            let value = text.trim().parse().map_err(|_| {
                OxmlError::InvalidValue(format!("vt:i4 must be an integer, got {text:?}"))
            })?;
            Ok(CustomPropertyValue::I4(value))
        }
        b"r8" => {
            let text = read_element_text(reader, element.name());
            Ok(CustomPropertyValue::R8(parse_r8(&text)?))
        }
        b"bool" => {
            let text = read_element_text(reader, element.name());
            Ok(CustomPropertyValue::Bool(parse_bool(&text)?))
        }
        b"filetime" => Ok(CustomPropertyValue::FileTime(read_element_text(
            reader,
            element.name(),
        ))),
        b"empty" => {
            reader.read_to_end_into(element.name(), &mut Vec::new())?;
            Ok(CustomPropertyValue::Empty)
        }
        _ => Ok(CustomPropertyValue::Raw(capture_element(reader, element)?)),
    }
}

fn parse_empty_value(element: &BytesStart<'_>) -> Result<CustomPropertyValue> {
    match local_name(element.name().as_ref()) {
        b"lpstr" => Ok(CustomPropertyValue::Lpstr(String::new())),
        b"lpwstr" => Ok(CustomPropertyValue::Lpwstr(String::new())),
        b"i4" => Err(OxmlError::InvalidValue(
            "vt:i4 must be an integer, got an empty value".to_owned(),
        )),
        b"r8" => Err(OxmlError::InvalidValue(
            "vt:r8 must be a number, got an empty value".to_owned(),
        )),
        b"bool" => Err(OxmlError::InvalidValue(
            "vt:bool must be a Boolean, got an empty value".to_owned(),
        )),
        b"filetime" => Ok(CustomPropertyValue::FileTime(String::new())),
        b"empty" => Ok(CustomPropertyValue::Empty),
        _ => Ok(CustomPropertyValue::Raw(capture_empty_element(element)?)),
    }
}

fn optional_attribute(element: &BytesStart<'_>, expected: &[u8]) -> Result<Option<String>> {
    for attribute in element.attributes() {
        let attribute = attribute?;
        if local_name(attribute.key.as_ref()) == expected {
            return Ok(Some(
                attribute
                    .decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder())?
                    .into_owned(),
            ));
        }
    }
    Ok(None)
}

fn required_attribute(element: &BytesStart<'_>, expected: &[u8]) -> Result<String> {
    optional_attribute(element, expected)?.ok_or_else(|| {
        OxmlError::MissingElement(format!(
            "custom property {} attribute",
            String::from_utf8_lossy(expected)
        ))
    })
}

fn parse_bool(text: &str) -> Result<bool> {
    match text.trim() {
        "true" | "1" => Ok(true),
        "false" | "0" => Ok(false),
        _ => Err(OxmlError::InvalidValue(format!(
            "vt:bool must be a Boolean, got {text:?}"
        ))),
    }
}

fn parse_r8(text: &str) -> Result<f64> {
    match text.trim() {
        "INF" => Ok(f64::INFINITY),
        "-INF" => Ok(f64::NEG_INFINITY),
        "NaN" => Ok(f64::NAN),
        value => value
            .parse()
            .map_err(|_| OxmlError::InvalidValue(format!("vt:r8 must be a number, got {text:?}"))),
    }
}

fn write_property(writer: &mut Writer<Vec<u8>>, property: &CustomProperty) -> Result<()> {
    let mut start = BytesStart::new("property");
    let fmtid = escape_property_attribute(&property.fmtid);
    start.push_attribute(("fmtid".as_bytes(), fmtid.as_bytes()));
    let pid = property.pid.to_string();
    start.push_attribute(("pid", pid.as_str()));
    if let Some(name) = &property.name {
        let name = escape_property_attribute(name);
        start.push_attribute(("name".as_bytes(), name.as_bytes()));
    }
    writer.write_event(Event::Start(start))?;
    write_value(writer, &property.value)?;
    writer.write_event(Event::End(BytesEnd::new("property")))?;
    Ok(())
}

// The pinned quick-xml escape plus tab, line feed and carriage return as
// decimal references, because attribute value normalization on read turns each
// literal one into a space. Pushed through the raw byte tuple, which copies it
// unchanged. Namespace declarations at the root keep the plain tuple.
fn escape_property_attribute(value: &str) -> String {
    quick_xml::escape::escape(value)
        .replace('\t', "&#9;")
        .replace('\n', "&#10;")
        .replace('\r', "&#13;")
}

fn write_value(writer: &mut Writer<Vec<u8>>, value: &CustomPropertyValue) -> Result<()> {
    match value {
        CustomPropertyValue::Lpstr(value) => write_text(writer, "vt:lpstr", value),
        CustomPropertyValue::Lpwstr(value) => write_text(writer, "vt:lpwstr", value),
        CustomPropertyValue::I4(value) => write_text(writer, "vt:i4", &value.to_string()),
        CustomPropertyValue::R8(value) => write_text(writer, "vt:r8", r8_text(*value).as_ref()),
        CustomPropertyValue::Bool(value) => write_text(writer, "vt:bool", &value.to_string()),
        CustomPropertyValue::FileTime(value) => write_text(writer, "vt:filetime", value),
        CustomPropertyValue::Empty => {
            writer.write_event(Event::Empty(BytesStart::new("vt:empty")))?;
            Ok(())
        }
        CustomPropertyValue::Raw(raw) => {
            writer.get_mut().write_all(raw)?;
            Ok(())
        }
    }
}

fn r8_text(value: f64) -> String {
    if value.is_nan() {
        "NaN".to_owned()
    } else if value == f64::INFINITY {
        "INF".to_owned()
    } else if value == f64::NEG_INFINITY {
        "-INF".to_owned()
    } else {
        value.to_string()
    }
}

fn write_text(writer: &mut Writer<Vec<u8>>, tag: &str, value: &str) -> Result<()> {
    writer.write_event(Event::Start(BytesStart::new(tag)))?;
    writer.write_event(Event::Text(BytesText::new(value)))?;
    writer.write_event(Event::End(BytesEnd::new(tag)))?;
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    const FMTID: &str = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";

    #[test]
    fn custom_property_value_types_round_trip() {
        let xml = format!(
            r#"<Properties xmlns="{CUSTOM_PROPERTIES_NS}" xmlns:vt="{VARIANT_TYPES_NS}">
<property fmtid="{FMTID}" pid="2" name="Wide &amp; text"><vt:lpwstr>hello &amp; goodbye</vt:lpwstr></property>
<property fmtid="{FMTID}" pid="3" name="Narrow"><vt:lpstr>plain</vt:lpstr></property>
<property fmtid="{FMTID}" pid="4" name="Count"><vt:i4>-42</vt:i4></property>
<property fmtid="{FMTID}" pid="5" name="Ratio"><vt:r8>1.25</vt:r8></property>
<property fmtid="{FMTID}" pid="6" name="Flag"><vt:bool>1</vt:bool></property>
<property fmtid="{FMTID}" pid="7" name="When"><vt:filetime>2026-07-30T08:15:00Z</vt:filetime></property>
<property fmtid="{FMTID}" pid="8" name="Nothing"><vt:empty/></property>
</Properties>"#
        );
        let properties = CustomProperties::from_xml(xml.as_bytes()).unwrap();
        assert_eq!(properties.properties.len(), 7);
        assert_eq!(
            properties.properties[0].name.as_deref(),
            Some("Wide & text")
        );
        assert_eq!(
            properties.properties[0].value,
            CustomPropertyValue::Lpwstr("hello & goodbye".to_owned())
        );
        assert_eq!(properties.properties[2].value, CustomPropertyValue::I4(-42));
        assert_eq!(
            properties.properties[4].value,
            CustomPropertyValue::Bool(true)
        );
        assert_eq!(properties.properties[6].value, CustomPropertyValue::Empty);

        let output = properties.to_xml().unwrap();
        assert_eq!(CustomProperties::from_xml(&output).unwrap(), properties);
    }

    // F-X314 A12. A property name holding tab, LF or CR is written with
    // decimal references and reads back exactly. The extra namespace
    // declaration keeps its bytes.
    #[test]
    fn custom_property_names_round_trip_whitespace() {
        let samples = [
            ("a\tb", "a&#9;b"),
            ("a\nb", "a&#10;b"),
            ("a\rb", "a&#13;b"),
            ("a\r\nb", "a&#13;&#10;b"),
            ("a\t\tb", "a&#9;&#9;b"),
            ("\tab\t", "&#9;ab&#9;"),
        ];
        let xml = format!(
            r#"<Properties xmlns="{CUSTOM_PROPERTIES_NS}" xmlns:vt="{VARIANT_TYPES_NS}" xmlns:x="urn:x"><property fmtid="{FMTID}" pid="2" name="seed"><vt:lpwstr>v</vt:lpwstr></property></Properties>"#
        );
        let mut properties = CustomProperties::from_xml(xml.as_bytes()).unwrap();
        let template = properties.properties[0].clone();
        properties.properties.clear();
        for (index, (name, _)) in samples.iter().enumerate() {
            let mut property = template.clone();
            property.pid = i32::try_from(index).unwrap() + 2;
            property.name = Some((*name).to_owned());
            properties.properties.push(property);
        }
        let output = String::from_utf8(properties.to_xml().unwrap()).unwrap();
        assert!(output.contains(r#" xmlns:x="urn:x""#), "{output}");
        for (_, written) in samples {
            assert!(
                output.contains(&format!(r#" name="{written}">"#)),
                "{written} in {output}"
            );
        }
        assert!(
            !output
                .bytes()
                .any(|byte| matches!(byte, b'\t' | b'\n' | b'\r')),
            "{output}"
        );
        let reread = CustomProperties::from_xml(output.as_bytes()).unwrap();
        let names = reread
            .properties
            .iter()
            .map(|property| property.name.clone().unwrap())
            .collect::<Vec<_>>();
        assert_eq!(
            names,
            samples
                .iter()
                .map(|(name, _)| (*name).to_owned())
                .collect::<Vec<_>>()
        );
        assert_eq!(reread, properties);
    }

    #[test]
    fn unknown_custom_property_value_is_preserved_verbatim() {
        let xml = format!(
            r#"<Properties xmlns="{CUSTOM_PROPERTIES_NS}" xmlns:v="{VARIANT_TYPES_NS}"><property fmtid="{FMTID}" pid="2" name="Unsigned"><v:ui4>4294967295</v:ui4></property></Properties>"#
        );
        let properties = CustomProperties::from_xml(xml.as_bytes()).unwrap();
        let expected = br#"<v:ui4>4294967295</v:ui4>"#;
        assert_eq!(
            properties.properties[0].value,
            CustomPropertyValue::Raw(expected.to_vec())
        );
        let output = properties.to_xml().unwrap();
        assert!(
            output
                .windows(expected.len())
                .any(|window| window == expected)
        );
        assert!(
            std::str::from_utf8(&output)
                .unwrap()
                .contains(&format!(r#"xmlns:v="{VARIANT_TYPES_NS}""#))
        );
        assert_eq!(CustomProperties::from_xml(&output).unwrap(), properties);
    }

    #[test]
    fn malformed_custom_properties_are_rejected() {
        assert!(CustomProperties::from_xml(b"").is_err());
        assert!(CustomProperties::from_xml(b"<Wrong/>").is_err());
        assert!(CustomProperties::from_xml(b"<Properties>").is_err());

        let missing_pid = format!(
            r#"<Properties xmlns="{CUSTOM_PROPERTIES_NS}" xmlns:vt="{VARIANT_TYPES_NS}"><property fmtid="{FMTID}"><vt:i4>1</vt:i4></property></Properties>"#
        );
        assert!(CustomProperties::from_xml(missing_pid.as_bytes()).is_err());

        let two_values = format!(
            r#"<Properties xmlns="{CUSTOM_PROPERTIES_NS}" xmlns:vt="{VARIANT_TYPES_NS}"><property fmtid="{FMTID}" pid="2"><vt:i4>1</vt:i4><vt:i4>2</vt:i4></property></Properties>"#
        );
        assert!(CustomProperties::from_xml(two_values.as_bytes()).is_err());

        for value in ["<vt:i4/>", "<vt:r8/>", "<vt:bool/>"] {
            let empty_typed_value = format!(
                r#"<Properties xmlns="{CUSTOM_PROPERTIES_NS}" xmlns:vt="{VARIANT_TYPES_NS}"><property fmtid="{FMTID}" pid="2">{value}</property></Properties>"#
            );
            assert!(CustomProperties::from_xml(empty_typed_value.as_bytes()).is_err());
        }
    }

    #[test]
    fn custom_property_projection_requires_expanded_names() {
        let aliased = format!(
            r#"<p:Properties xmlns:p="{CUSTOM_PROPERTIES_NS}" xmlns:v="{VARIANT_TYPES_NS}"><p:property fmtid="{FMTID}" pid="2" name="Tier"><v:lpwstr>Gold</v:lpwstr></p:property></p:Properties>"#
        );
        assert_eq!(
            CustomProperties::from_xml(aliased.as_bytes())
                .unwrap()
                .properties[0]
                .value,
            CustomPropertyValue::Lpwstr("Gold".to_owned())
        );
        for foreign in [
            r#"<x:Properties xmlns:x="urn:foreign"/>"#.to_owned(),
            format!(
                r#"<p:Properties xmlns:p="{CUSTOM_PROPERTIES_NS}" xmlns:v="{VARIANT_TYPES_NS}" xmlns:x="urn:foreign"><x:property fmtid="{FMTID}" pid="2"><v:i4>1</v:i4></x:property></p:Properties>"#
            ),
            format!(
                r#"<p:Properties xmlns:p="{CUSTOM_PROPERTIES_NS}" xmlns:v="{VARIANT_TYPES_NS}" xmlns:x="urn:foreign"><p:property fmtid="{FMTID}" pid="2"><x:i4>1</x:i4></p:property></p:Properties>"#
            ),
            format!(
                r#"<p:Properties xmlns:p="{CUSTOM_PROPERTIES_NS}" xmlns:v="{VARIANT_TYPES_NS}" xmlns:x="urn:foreign"><p:property x:fmtid="{FMTID}" x:pid="2"><v:i4>1</v:i4></p:property></p:Properties>"#
            ),
        ] {
            assert!(CustomProperties::from_xml(foreign.as_bytes()).is_err());
        }
    }
}
