use std::collections::HashMap;

use oxml_core::OxmlError;
use quick_xml::XmlVersion;
use quick_xml::events::BytesStart;

pub const A_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
pub const A_PREFIX: &str = "a";
pub const PIC_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/picture";
pub const PIC_PREFIX: &str = "pic";

/// Physical namespace bindings for a DrawingML fragment.
#[derive(Clone, Debug, Default)]
pub struct NamespaceBindings {
    default: Option<String>,
    prefixes: HashMap<String, String>,
}

impl NamespaceBindings {
    /// Build a scope from ordered declarations, with the last binding winning.
    pub fn from_entries(entries: &[(String, String)]) -> Self {
        let mut bindings = Self::default();
        for (prefix, uri) in entries {
            if prefix.is_empty() {
                bindings.default = Some(uri.clone());
            } else {
                bindings.prefixes.insert(prefix.clone(), uri.clone());
            }
        }
        bindings
    }

    /// Extend the inherited scope with this opening tag's local declarations.
    pub fn with_start(&self, start: &BytesStart<'_>) -> Result<Self, OxmlError> {
        let mut bindings = self.clone();
        for (name, value) in all_attributes(start)? {
            if name == "xmlns" {
                bindings.default = Some(value);
            } else if let Some(prefix) = name.strip_prefix("xmlns:") {
                bindings.prefixes.insert(prefix.to_owned(), value);
            }
        }
        Ok(bindings)
    }

    /// Resolve an element name against the scope, including the default namespace.
    pub fn element_uri<'a>(&'a self, name: &[u8]) -> Option<&'a str> {
        match qname_prefix(name) {
            Some(prefix) => self.prefixes.get(prefix).map(String::as_str),
            None => self.default.as_deref(),
        }
    }

    /// Resolve a prefixed attribute name. The default namespace never applies.
    pub fn attribute_uri<'a>(&'a self, name: &[u8]) -> Option<&'a str> {
        qname_prefix(name).and_then(|prefix| self.prefixes.get(prefix).map(String::as_str))
    }

    /// List bindings in stable prefix order, with an explicit default binding last.
    pub fn entries(&self) -> Vec<(String, String)> {
        let mut entries: Vec<_> = self
            .prefixes
            .iter()
            .map(|(prefix, uri)| (prefix.clone(), uri.clone()))
            .collect();
        sort_namespace_entries(&mut entries);
        if let Some(uri) = &self.default {
            entries.push((String::new(), uri.clone()));
        }
        entries
    }
}

/// Read attribute names and normalized values in source order.
pub fn all_attributes(start: &BytesStart<'_>) -> Result<Vec<(String, String)>, OxmlError> {
    let mut attributes = Vec::new();
    for attribute in start.attributes() {
        let attribute = attribute?;
        let name = std::str::from_utf8(attribute.key.as_ref())?.to_owned();
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())?
            .replace(['\r', '\n', '\t'], " ");
        attributes.push((name, value));
    }
    Ok(attributes)
}

fn qname_prefix(name: &[u8]) -> Option<&str> {
    let position = name.iter().position(|byte| *byte == b':')?;
    std::str::from_utf8(&name[..position]).ok()
}

fn sort_namespace_entries(entries: &mut [(String, String)]) {
    entries.sort_unstable_by(|left, right| left.0.cmp(&right.0));
}

/// Rejects a local binding that would change the meaning of a fixed `a:` tag.
///
/// Call this only for elements that a typed parser rewrites. Opaque elements
/// keep their producer namespace declarations and are not inspected.
pub(crate) fn reject_conflicting_a_prefix(element: &BytesStart<'_>) -> Result<(), OxmlError> {
    for attribute in element.attributes() {
        let attribute = attribute.map_err(OxmlError::from)?;
        if attribute.key.as_ref() == b"xmlns:a" {
            let value = attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder())
                .map_err(OxmlError::from)?;
            if !oxml_core::xml::is_same_ooxml_namespace_str(&value, A_NS) {
                return Err(OxmlError::InvalidValue(
                    "xmlns:a conflicts with the fixed DrawingML writer namespace".to_owned(),
                ));
            }
        }
    }
    Ok(())
}

/// Resolves the actual property fragment scope without rewriting source declarations.
pub(crate) fn property_namespace_scope(
    element: &BytesStart<'_>,
    inherited: &[(String, String)],
) -> Result<Vec<(String, String)>, OxmlError> {
    let mut scope = inherited.to_vec();
    if inherited.is_empty() {
        scope.push(("a".to_owned(), A_NS.to_owned()));
        let name = element.name();
        let spelling = std::str::from_utf8(name.as_ref()).map_err(OxmlError::from)?;
        let prefix = spelling.split_once(':').map_or("", |(prefix, _)| prefix);
        if !scope.iter().any(|(name, _)| name == prefix) {
            scope.push((prefix.to_owned(), A_NS.to_owned()));
        }
    }
    for attribute in element.attributes() {
        let attribute = attribute.map_err(OxmlError::from)?;
        let key = attribute.key.as_ref();
        let prefix = if key == b"xmlns" {
            Some("")
        } else if let Some(prefix) = key.strip_prefix(b"xmlns:") {
            Some(std::str::from_utf8(prefix).map_err(OxmlError::from)?)
        } else {
            None
        };
        if let Some(prefix) = prefix {
            let value = attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder())
                .map_err(OxmlError::from)?
                .into_owned();
            if let Some((_, old)) = scope.iter_mut().find(|(name, _)| name == prefix) {
                *old = value;
            } else {
                scope.push((prefix.to_owned(), value));
            }
        }
    }
    Ok(scope)
}

/// Checks a property child's expanded namespace before typed dispatch.
pub(crate) fn property_is_drawing(
    element: &BytesStart<'_>,
    inherited: &[(String, String)],
) -> Result<bool, OxmlError> {
    let scope = property_namespace_scope(element, inherited)?;
    let name = element.name();
    let spelling = std::str::from_utf8(name.as_ref()).map_err(OxmlError::from)?;
    let prefix = spelling.split_once(':').map_or("", |(prefix, _)| prefix);
    Ok(scope.iter().any(|(name, uri)| {
        name == prefix && oxml_core::xml::is_same_ooxml_namespace_str(uri, A_NS)
    }))
}

/// Typed property writers use `a:` tags. Opaque source never calls this check.
pub(crate) fn property_reject_writer_conflicts(
    scope: &[(String, String)],
) -> Result<(), OxmlError> {
    if scope.iter().any(|(prefix, uri)| {
        prefix == "a" && !oxml_core::xml::is_same_ooxml_namespace_str(uri, A_NS)
    }) {
        return Err(OxmlError::InvalidValue(
            "unsupported typed property binding: in-scope a namespace conflicts with the fixed DrawingML writer".to_owned(),
        ));
    }
    Ok(())
}

/// Parse an OOXML DrawingML percentage value into thousandths of a percent (`Percent1000`).
///
/// Accepts both Transitional integer thousandths (`"50000"`, `"-20000"`) and
/// ISO/IEC 29500-1 Strict `%`-suffixed decimal percentages (`"0%"`, `"67%"`,
/// `"62.5%"`, `"-20%"`, `"800%"`).
pub(crate) fn parse_ooxml_percent_i32(raw: &str) -> Option<i32> {
    let Some(body) = raw.strip_suffix('%') else {
        return raw.parse::<i32>().ok();
    };
    let (negative, unsigned) = match body.strip_prefix('-') {
        Some(rest) => (true, rest),
        None => (false, body),
    };
    let (int_part, frac_part) = match unsigned.split_once('.') {
        Some((int_str, frac_str)) => (int_str, Some(frac_str)),
        None => (unsigned, None),
    };
    if int_part.is_empty() || !int_part.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    if let Some(frac) = frac_part
        && (frac.is_empty() || !frac.bytes().all(|b| b.is_ascii_digit()))
    {
        return None;
    }
    let mut integer = 0u64;
    for byte in int_part.bytes() {
        integer = integer
            .checked_mul(10)?
            .checked_add(u64::from(byte - b'0'))?;
    }
    let mut magnitude = integer.checked_mul(1_000)?;
    if let Some(frac) = frac_part {
        let bytes = frac.as_bytes();
        let d0 = u64::from(bytes[0] - b'0');
        let d1 = bytes.get(1).map_or(0, |&b| u64::from(b - b'0'));
        let d2 = bytes.get(2).map_or(0, |&b| u64::from(b - b'0'));
        let round_up = u64::from(bytes.get(3).is_some_and(|&b| b >= b'5'));
        magnitude = magnitude.checked_add(d0 * 100 + d1 * 10 + d2 + round_up)?;
    }
    if negative {
        let min_mag = (i32::MAX as u64) + 1;
        if magnitude > min_mag {
            return None;
        }
        if magnitude == min_mag {
            Some(i32::MIN)
        } else {
            Some(-(magnitude as i32))
        }
    } else if magnitude <= i32::MAX as u64 {
        Some(magnitude as i32)
    } else {
        None
    }
}
