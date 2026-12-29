//! Border and tab stop types for paragraph formatting.

use std::borrow::Cow;

use quick_xml::events::attributes::Attribute;
use quick_xml::events::{BytesEnd, BytesStart, Event};
use quick_xml::name::QName;
use quick_xml::{Reader, Writer};

use crate::error::{OxmlError, Result};
use crate::namespace::{W_NS, matches_local_name};
use crate::numbering::word_prefixes_at;
use crate::properties::parse_integer_measurement;
use crate::shared::{ST_Border, ST_TabJc, ST_TabLeader};
use crate::text::push_attribute_value;
use crate::units::Twips;

const MAX_TAB_XML_DEPTH: usize = 64;

/// A single border edge (top, bottom, left, right, between).
#[derive(Debug, Clone, PartialEq)]
pub struct CT_BorderEdge {
    /// Border style
    pub val: ST_Border,
    /// Border width in eighths of a point
    pub sz: Option<u32>,
    /// Space between border and content in points
    pub space: Option<u32>,
    /// Border color as hex, e.g. "FF0000"
    pub color: Option<String>,
    /// Attributes this type does not model, in source order.
    ///
    /// `w:shadow`, `w:frame`, `w:themeColor`, `w:themeTint` and `w:themeShade`
    /// reach a serialized edge through here, as does any producer or foreign
    /// attribute. Names and values keep their stored spelling, and they are
    /// written back ahead of the modeled attributes. The value is serialized
    /// verbatim, so a caller storing one itself is storing attribute-value
    /// syntax and owns the escaping.
    pub extra_attributes: Vec<(String, String)>,
    /// Namespace-complete started edge source, including opaque child payload.
    /// Direct field edits merge owned attributes into this physical owner.
    pub source_xml: Option<Vec<u8>>,
}

/// Actual border and tab numeric decoding, shared with constructor admission.
#[derive(Clone, Copy)]
pub(crate) enum BorderMeasurement {
    Size(u32),
    Space(u32),
    TabPosition(i32),
}

impl BorderMeasurement {
    pub(crate) fn border_attribute(local: &[u8]) -> Option<Self> {
        match local {
            b"sz" => Some(Self::Size(0)),
            b"space" => Some(Self::Space(0)),
            _ => None,
        }
    }
    pub(crate) fn tab_attribute(local: &[u8]) -> Option<Self> {
        (local == b"pos").then_some(Self::TabPosition(0))
    }
    pub(crate) fn decode(self, element: &[u8], attribute: &[u8], value: &str) -> Result<Self> {
        Ok(match self {
            Self::Size(_) => Self::Size(parse_integer_measurement(element, attribute, value)?),
            Self::Space(_) => Self::Space(parse_integer_measurement(element, attribute, value)?),
            Self::TabPosition(_) => {
                Self::TabPosition(parse_integer_measurement(element, attribute, value)?)
            }
        })
    }
    fn apply_border(self, edge: &mut CT_BorderEdge) {
        match self {
            Self::Size(value) => edge.sz = Some(value),
            Self::Space(value) => edge.space = Some(value),
            Self::TabPosition(_) => unreachable!("border selector"),
        }
    }
}

impl CT_BorderEdge {
    pub fn new(val: ST_Border) -> Self {
        CT_BorderEdge {
            val,
            sz: None,
            space: None,
            color: None,
            extra_attributes: Vec::new(),
            source_xml: None,
        }
    }

    /// Select a literal color and remove only qualified competing theme selectors.
    pub fn set_literal_color(&mut self, color: &str) -> Result<()> {
        let generated;
        let raw = if let Some(raw) = &self.source_xml {
            raw.as_slice()
        } else {
            let mut start = BytesStart::new("w:border");
            start.push_attribute(("xmlns:w", W_NS));
            self.write_xml_attrs(&mut start);
            let mut writer = Writer::new(Vec::new());
            writer.write_event(Event::Empty(start))?;
            generated = writer.into_inner();
            generated.as_slice()
        };
        let mut reader = quick_xml::NsReader::from_reader(raw);
        let (_, event) = reader.read_resolved_event()?;
        let root = match event {
            Event::Start(root) | Event::Empty(root) => root,
            _ => return Err(OxmlError::InvalidValue("border source root missing".into())),
        };
        let mut remove = Vec::new();
        for attribute in root.attributes() {
            let attribute = attribute?;
            let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
            if matches!(namespace, quick_xml::name::ResolveResult::Bound(namespace) if crate::namespace::is_word_namespace(namespace.as_ref()))
                && matches!(local.as_ref(), b"themeColor" | b"themeTint" | b"themeShade")
            {
                remove.push(std::str::from_utf8(attribute.key.as_ref())?.to_owned());
            }
        }
        self.extra_attributes
            .retain(|(key, _)| !remove.contains(key));
        self.color = Some(color.to_owned());
        Ok(())
    }

    pub fn from_xml_attrs(e: &BytesStart) -> Result<Self> {
        let mut edge = CT_BorderEdge::new(ST_Border::None);

        for attr in e.attributes() {
            let attr = attr?;
            let key = attr.key.as_ref();
            let v = std::str::from_utf8(&attr.value)?;
            if matches_local_name(key, b"val") {
                edge.val = ST_Border::from_str(v).unwrap_or(edge.val);
            } else if let Some(measurement) =
                BorderMeasurement::border_attribute(attr.key.local_name().as_ref())
            {
                measurement
                    .decode(e.name().as_ref(), key, v)?
                    .apply_border(&mut edge);
            } else if matches_local_name(key, b"color") {
                edge.color = Some(v.to_string());
            } else {
                edge.extra_attributes
                    .push((std::str::from_utf8(key)?.to_owned(), v.to_owned()));
            }
        }

        Ok(edge)
    }

    pub(crate) fn from_xml_attrs_with_prefixes(
        e: &BytesStart,
        word_prefixes: &[String],
    ) -> Result<Self> {
        let mut edge = CT_BorderEdge::new(ST_Border::None);

        for attr in e.attributes() {
            let attr = attr?;
            let key = attr.key.as_ref();
            let value = std::str::from_utf8(&attr.value)?;
            if is_word_attribute(key, b"val", word_prefixes) {
                edge.val = ST_Border::from_str(value).unwrap_or(edge.val);
            } else if let Some(measurement) =
                BorderMeasurement::border_attribute(attr.key.local_name().as_ref()).filter(|_| {
                    is_word_attribute(key, attr.key.local_name().as_ref(), word_prefixes)
                })
            {
                measurement
                    .decode(e.name().as_ref(), key, value)?
                    .apply_border(&mut edge);
            } else if is_word_attribute(key, b"color", word_prefixes) {
                edge.color = Some(value.to_string());
            } else {
                edge.extra_attributes
                    .push((std::str::from_utf8(key)?.to_owned(), value.to_owned()));
            }
        }

        Ok(edge)
    }

    pub fn write_xml_attrs(&self, e: &mut BytesStart) {
        self.write_xml_attrs_core(e, "w", true);
    }

    fn modeled_xml_attributes<'a>(
        &'a self,
        size: &'a mut itoa::Buffer,
        space: &'a mut itoa::Buffer,
    ) -> [Option<(&'static str, &'a str)>; 4] {
        [
            Some(("val", self.val.to_str())),
            self.sz.map(|value| ("sz", size.format(value) as &str)),
            self.space
                .map(|value| ("space", space.format(value) as &str)),
            self.color.as_deref().map(|value| ("color", value)),
        ]
    }

    fn write_xml_attrs_core(
        &self,
        e: &mut BytesStart<'_>,
        word_prefix: &str,
        include_retained: bool,
    ) {
        for (name, value) in self.extra_attributes.iter().filter(|_| include_retained) {
            e.push_attribute(Attribute {
                key: QName(name.as_bytes()),
                value: Cow::Borrowed(value.as_bytes()),
            });
        }
        let (mut size, mut space) = (itoa::Buffer::new(), itoa::Buffer::new());
        for (name, value) in self
            .modeled_xml_attributes(&mut size, &mut space)
            .into_iter()
            .flatten()
        {
            push_attribute_value(e, format!("{word_prefix}:{name}").as_str(), value);
        }
    }

    fn write_guarded_attrs(
        &self,
        e: &mut crate::text::FieldXmlStart<'_, '_>,
        prefix: &str,
        include_retained: bool,
    ) -> Result<()> {
        for (name, value) in self.extra_attributes.iter().filter(|_| include_retained) {
            e.push_raw(name, value)?;
        }
        let (mut size, mut space) = (itoa::Buffer::new(), itoa::Buffer::new());
        for (name, value) in self
            .modeled_xml_attributes(&mut size, &mut space)
            .into_iter()
            .flatten()
        {
            e.push_word(prefix, name, value)?;
        }
        Ok(())
    }

    fn write_snapshot<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        name: &str,
        local: bool,
        include_retained: bool,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        let mut root = if local {
            crate::text::FieldXmlStart::word(
                "w",
                name.rsplit(':').next().unwrap_or(name),
                emission,
            )?
        } else {
            crate::text::FieldXmlStart::new(name, emission)?
        };
        self.write_guarded_attrs(&mut root, "w", include_retained)?;
        root.write(writer, true)
    }

    fn snapshot(
        &self,
        name: &str,
        local: bool,
        include_retained: bool,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<Vec<u8>> {
        if let Some(emission) = emission {
            let (output, _outer) = emission.new_source_record_output();
            let mut writer = Writer::new(output);
            self.write_snapshot(&mut writer, name, local, include_retained, Some(emission))?;
            Ok(writer.into_inner().into_mapped_parts().0)
        } else {
            let mut writer = Writer::new(Vec::new());
            self.write_snapshot(&mut writer, name, local, include_retained, None)?;
            Ok(writer.into_inner())
        }
    }

    /// Write this border edge as an empty element with the given tag name.
    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>, tag: &str) -> Result<()> {
        self.write_xml_in(
            writer,
            tag,
            crate::text::XmlWriteRole::Publication,
            None,
            None,
        )
    }

    pub(crate) fn write_xml_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        name: &str,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        self.write_xml_in_observed(writer, (name, None), role, source_context, emission, None)
    }

    pub(crate) fn write_xml_in_observed<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        qualified_name: (&str, Option<&str>),
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        mut styles: Option<(
            &mut crate::styles::StylesWriterObservation<'_>,
            crate::styles::StylesLayerFamily,
            u8,
        )>,
    ) -> Result<()> {
        let (name, actual_output_prefix) = qualified_name;
        let styles_start = styles
            .as_ref()
            .map(|(observer, _, _)| observer.position.get());
        let source =
            role == crate::text::XmlWriteRole::Source || crate::text::scoped_property_names(role);
        if let Some(raw) = &self.source_xml {
            let mut reader = Reader::from_reader(raw.as_slice());
            let Event::Start(start) = reader.read_event()? else {
                return Err(OxmlError::InvalidValue(
                    "started border source root missing".to_owned(),
                ));
            };
            let scope = crate::numbering::word_prefixes_at(&start, &[], None)?;
            let owned_root = (styles.is_some() || actual_output_prefix.is_some()) && {
                is_word_element(
                    start.name().as_ref(),
                    name.rsplit(':').next().unwrap_or(name).as_bytes(),
                    &scope,
                )
            };
            if actual_output_prefix.is_some() && !owned_root {
                return Err(OxmlError::InvalidValue(
                    "section border source root is not the selected Word edge".into(),
                ));
            }
            let before = Self::from_xml_attrs_with_prefixes(&start, &scope)?;
            // These are the same canonical snapshots consumed by the surgical
            // merger. Each is a distinct generated record, never input credit.
            let old = before.snapshot(
                name,
                source || actual_output_prefix.is_some(),
                !source && actual_output_prefix.is_none(),
                emission,
            )?;
            let generated = self.snapshot(
                name,
                source || actual_output_prefix.is_some(),
                !source && actual_output_prefix.is_none(),
                emission,
            )?;
            let result = crate::styles::merge_defaults_scalar_attributes_in(
                raw,
                Some(&old),
                Some(&generated),
                &scope,
                true,
                emission,
            )?;
            crate::text::PropertyReplayContext {
                role,
                original: source_context,
                foreign_word_namespace: None,
                emission,
                capture: None,
            }
            .check_raw(&result)?;
            let _transport = emission
                .map(|emission| emission.prepaid_xml_transport(&result))
                .transpose()?;
            writer.get_mut().write_all(&result)?;
            if owned_root
                && let (Some((observer, family, slot)), Some(start)) =
                    (styles.as_mut(), styles_start)
            {
                observer
                    .layer
                    .emitted(*family, *slot, None, start, observer.position.get());
            }
            return Ok(());
        }
        let mut root = if let Some(prefix) = actual_output_prefix {
            crate::text::FieldXmlStart::word(
                prefix,
                name.rsplit(':').next().unwrap_or(name),
                emission,
            )?
        } else if source {
            crate::text::FieldXmlStart::word(
                "w",
                name.rsplit(':').next().unwrap_or(name),
                emission,
            )?
        } else {
            crate::text::FieldXmlStart::new(name, emission)?
        };
        let prefix = if source || actual_output_prefix.is_some() {
            for (name, value) in &self.extra_attributes {
                root.push_raw(name, value)?;
            }
            Cow::Owned(root.qualify(&[], role, source_context)?)
        } else {
            Cow::Borrowed("w")
        };
        self.write_guarded_attrs(
            &mut root,
            &prefix,
            !source && actual_output_prefix.is_none(),
        )?;
        #[cfg(test)]
        crate::text::WORD_COMPOUND_EVENT_MATERIALIZATIONS
            .set(crate::text::WORD_COMPOUND_EVENT_MATERIALIZATIONS.get() + 1);
        if crate::text::scoped_property_names(role) || actual_output_prefix.is_some() {
            let destination = crate::text::emitted_bindings();
            crate::text::check_retained_property_attributes(
                root.element(),
                &self.extra_attributes,
                source_context.unwrap_or(&[]),
                &destination.genuine_bindings_for(&[]),
            )?;
        }
        root.write(writer, true)?;
        if let (Some((observer, family, slot)), Some(start)) = (styles.as_mut(), styles_start) {
            observer
                .layer
                .emitted(*family, *slot, None, start, observer.position.get());
        }
        Ok(())
    }
}

/// `CT_PBdr` — Paragraph borders (top, bottom, left, right, between, bar).
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CT_PBdr {
    pub top: Option<CT_BorderEdge>,
    pub bottom: Option<CT_BorderEdge>,
    pub left: Option<CT_BorderEdge>,
    pub right: Option<CT_BorderEdge>,
    pub between: Option<CT_BorderEdge>,
    pub bar: Option<CT_BorderEdge>,
}

impl CT_PBdr {
    /// Merge another paragraph-border layer edge by edge so overriding a subset
    /// of sides preserves inherited edges on other sides (ECMA-376 section 17.3.1.24).
    pub fn merge_from(&mut self, other: &Self) {
        if other.top.is_some() {
            self.top = other.top.clone();
        }
        if other.bottom.is_some() {
            self.bottom = other.bottom.clone();
        }
        if other.left.is_some() {
            self.left = other.left.clone();
        }
        if other.right.is_some() {
            self.right = other.right.clone();
        }
        if other.between.is_some() {
            self.between = other.between.clone();
        }
        if other.bar.is_some() {
            self.bar = other.bar.clone();
        }
    }

    pub fn from_xml(reader: &mut Reader<&[u8]>) -> Result<Self> {
        Self::from_xml_with_prefixes(reader, &["w".to_owned()])
    }

    pub(crate) fn from_xml_with_prefixes(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
    ) -> Result<Self> {
        Self::from_xml_with_styles_observation(reader, word_prefixes, None)
    }

    pub(crate) fn from_xml_with_styles_observation(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        mut styles: Option<&mut crate::styles::StylesLayerObservation>,
    ) -> Result<Self> {
        let mut bdr = CT_PBdr::default();
        let mut buf = Vec::new();
        let mut styles_event = 0usize;

        loop {
            let start = usize::try_from(reader.buffer_position()).ok();
            let occurrence = styles_event;
            if styles.is_some() {
                match styles_event.checked_add(1) {
                    Some(next) => styles_event = next,
                    None => styles.as_deref_mut().unwrap().invalid_coordinates(),
                }
            }
            let mut styles_slot = None;
            match reader.read_event_into(&mut buf) {
                Ok(Event::Empty(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if is_word_element(name.as_ref(), b"top", &prefixes) {
                        bdr.top = Some(CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_slot = Some(0);
                    } else if is_word_element(name.as_ref(), b"bottom", &prefixes) {
                        bdr.bottom =
                            Some(CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_slot = Some(1);
                    } else if is_word_element(name.as_ref(), b"left", &prefixes)
                        || is_word_element(name.as_ref(), b"start", &prefixes)
                    {
                        bdr.left = Some(CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_slot = Some(2);
                    } else if is_word_element(name.as_ref(), b"right", &prefixes)
                        || is_word_element(name.as_ref(), b"end", &prefixes)
                    {
                        bdr.right =
                            Some(CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_slot = Some(3);
                    } else if is_word_element(name.as_ref(), b"between", &prefixes) {
                        bdr.between =
                            Some(CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_slot = Some(4);
                    } else if is_word_element(name.as_ref(), b"bar", &prefixes) {
                        bdr.bar = Some(CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_slot = Some(5);
                    }
                }
                Ok(Event::Start(ref e)) => {
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    let name = e.name();
                    let slot = if is_word_element(name.as_ref(), b"top", &prefixes) {
                        Some((0u8, &mut bdr.top))
                    } else if is_word_element(name.as_ref(), b"bottom", &prefixes) {
                        Some((1u8, &mut bdr.bottom))
                    } else if is_word_element(name.as_ref(), b"left", &prefixes)
                        || is_word_element(name.as_ref(), b"start", &prefixes)
                    {
                        Some((2u8, &mut bdr.left))
                    } else if is_word_element(name.as_ref(), b"right", &prefixes)
                        || is_word_element(name.as_ref(), b"end", &prefixes)
                    {
                        Some((3u8, &mut bdr.right))
                    } else if is_word_element(name.as_ref(), b"between", &prefixes) {
                        Some((4u8, &mut bdr.between))
                    } else if is_word_element(name.as_ref(), b"bar", &prefixes) {
                        Some((5u8, &mut bdr.bar))
                    } else {
                        None
                    };
                    if let Some((actual_slot, slot)) = slot {
                        let mut edge = CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)?;
                        let trim_start = reader.config().trim_text_start;
                        let trim_end = reader.config().trim_text_end;
                        reader.config_mut().trim_text(false);
                        let captured = crate::raw_xml::capture_element(reader, e);
                        reader.config_mut().trim_text_start = trim_start;
                        reader.config_mut().trim_text_end = trim_end;
                        let mut bindings = crate::numbering::namespace_bindings(&prefixes);
                        for prefix in prefixes.iter().filter(|prefix| !prefix.starts_with('\0')) {
                            if !bindings.iter().any(|(name, _)| name == prefix) {
                                bindings.push((prefix.clone(), W_NS.to_owned()));
                            }
                        }
                        edge.source_xml = Some(crate::text::raw_with_external_bindings(
                            &captured?, &bindings,
                        )?);
                        *slot = Some(edge);
                        styles_slot = Some(actual_slot);
                    } else {
                        // The whole unknown owner is opaque. Descendants are
                        // never direct pBdr children, even with Word-like names
                        // or a locally rebound prefix. The enclosing source
                        // owner retains their bytes for style serialization.
                        crate::raw_xml::capture_element(reader, e)?;
                    }
                }
                Ok(Event::End(ref e)) if matches_local_name(e.name().as_ref(), b"pBdr") => {
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            if let (Some(observation), Some(slot), Some(start), Ok(end)) = (
                styles.as_deref_mut(),
                styles_slot,
                start,
                usize::try_from(reader.buffer_position()),
            ) {
                observation.assigned(
                    crate::styles::StylesLayerFamily::ParagraphBorders,
                    slot,
                    occurrence,
                    None,
                    start..end,
                    crate::styles::StylesSelection::Selected,
                );
            }
            buf.clear();
        }

        Ok(bdr)
    }

    pub(crate) fn from_source_xml(raw: &[u8]) -> Result<Self> {
        Self::from_source_xml_with_styles_observation(raw, None)
    }

    pub(crate) fn from_source_xml_with_styles_observation(
        raw: &[u8],
        mut styles: Option<&mut crate::styles::StylesLayerObservation>,
    ) -> Result<Self> {
        let mut reader = Reader::from_reader(raw);
        reader.config_mut().trim_text(false);
        let mut buffer = Vec::new();
        loop {
            let layer_start = usize::try_from(reader.buffer_position()).ok();
            match reader.read_event_into(&mut buffer)? {
                Event::Start(root) => {
                    let prefixes = word_prefixes_at(&root, &[], None)?;
                    if !is_word_element(root.name().as_ref(), b"pBdr", &prefixes) {
                        return Err(OxmlError::InvalidValue(
                            "expected owned Word pBdr root".to_owned(),
                        ));
                    }
                    let layer = styles.as_deref_mut().map(|observation| {
                        observation.enter_layer(
                            crate::styles::StylesLayerFamily::ParagraphBorders,
                            layer_start.unwrap_or(usize::MAX),
                            crate::document::reader_input_origin(
                                raw,
                                crate::document::CursorReadPosition::from_slice(&reader),
                            ),
                        )
                    });
                    let model = Self::from_xml_with_styles_observation(
                        &mut reader,
                        &prefixes,
                        styles.as_deref_mut(),
                    );
                    if let (Some(observation), Some(layer)) = (styles.as_deref_mut(), layer) {
                        observation.finish_layer(
                            layer,
                            usize::try_from(reader.buffer_position()).unwrap_or(usize::MAX),
                            model.is_ok(),
                        );
                    }
                    return model;
                }
                Event::Empty(root) => {
                    let prefixes = word_prefixes_at(&root, &[], None)?;
                    if is_word_element(root.name().as_ref(), b"pBdr", &prefixes) {
                        if let Some(observation) = styles.as_deref_mut() {
                            let layer = observation.enter_layer(
                                crate::styles::StylesLayerFamily::ParagraphBorders,
                                layer_start.unwrap_or(usize::MAX),
                                crate::document::reader_input_origin(
                                    raw,
                                    crate::document::CursorReadPosition::from_slice(&reader),
                                ),
                            );
                            observation.finish_layer(
                                layer,
                                usize::try_from(reader.buffer_position()).unwrap_or(usize::MAX),
                                true,
                            );
                        }
                        return Ok(Self::default());
                    }
                    return Err(OxmlError::InvalidValue(
                        "expected owned Word pBdr root".to_owned(),
                    ));
                }
                Event::Eof => return Err(OxmlError::InvalidValue("pBdr root missing".to_owned())),
                _ => {}
            }
            buffer.clear();
        }
    }

    pub(crate) fn merge_source(
        raw: &[u8],
        original_selected: &[u8],
        selected: Option<&Self>,
        selected_owner: bool,
    ) -> Result<Vec<u8>> {
        Self::merge_source_in(raw, original_selected, selected, selected_owner, None)
    }

    pub(crate) fn merge_source_in(
        raw: &[u8],
        original_selected: &[u8],
        selected: Option<&Self>,
        selected_owner: bool,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<Vec<u8>> {
        Self::merge_source_observed(
            raw,
            original_selected,
            selected,
            selected_owner,
            emission,
            None,
        )
    }

    pub(crate) fn merge_source_observed(
        raw: &[u8],
        original_selected: &[u8],
        selected: Option<&Self>,
        selected_owner: bool,
        emission: Option<&crate::text::FieldXmlEmission>,
        styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    ) -> Result<Vec<u8>> {
        Self::merge_source_with_opening(
            raw,
            original_selected,
            selected,
            selected_owner,
            emission,
            styles,
            None,
        )
    }

    pub(crate) fn merge_source_with_opening(
        raw: &[u8],
        original_selected: &[u8],
        selected: Option<&Self>,
        selected_owner: bool,
        emission: Option<&crate::text::FieldXmlEmission>,
        mut styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
        opening: Option<&mut crate::paragraph_properties::PropertyOpeningCopy>,
    ) -> Result<Vec<u8>> {
        if !selected_owner || selected.is_none_or(Self::is_empty) {
            styles = None;
        }
        let before = Self::from_source_xml_with_styles_observation(
            if selected.is_none() {
                raw
            } else {
                original_selected
            },
            styles.as_deref_mut().map(|observer| &mut *observer.layer),
        )?;
        if selected.is_some_and(|selected| selected == &before) {
            if let Some(emission) = emission {
                emission.reserve_inner_xml(raw.len())?;
            }
            let copied = raw.to_vec();
            if let Some(opening) = opening {
                opening.copied(0..raw.len(), 0);
            }
            if let Some(observer) = styles.as_deref_mut() {
                observer.layer.copied_reader_emission(
                    crate::styles::StylesLayerFamily::ParagraphBorders,
                    copied.len(),
                );
            }
            return Ok(copied);
        }
        let before_xml = before.snapshot(emission)?;
        let empty = Self::default();
        let after_xml = selected.unwrap_or(&empty).snapshot(emission)?;
        crate::styles::merge_style_border_source_with_opening(
            raw,
            (Some(&before_xml), &after_xml),
            &[],
            selected_owner,
            emission,
            styles,
            opening,
        )
    }

    fn snapshot(&self, emission: Option<&crate::text::FieldXmlEmission>) -> Result<Vec<u8>> {
        if let Some(emission) = emission {
            let (output, _outer) = emission.new_source_record_output();
            let mut writer = Writer::new(output);
            self.write_xml_role_in(
                &mut writer,
                crate::text::XmlWriteRole::Publication,
                None,
                Some(emission),
            )?;
            Ok(writer.into_inner().into_mapped_parts().0)
        } else {
            let mut writer = Writer::new(Vec::new());
            self.to_xml(&mut writer)?;
            Ok(writer.into_inner())
        }
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_role_in(writer, crate::text::XmlWriteRole::Publication, None, None)
    }

    pub(crate) fn write_xml_role_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        self.write_xml_role_observed(writer, role, source_context, emission, None)
    }

    pub(crate) fn write_xml_role_observed<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        mut styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    ) -> Result<()> {
        let styles_frame = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::ParagraphBorders,
                u8::MAX,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        let source =
            role == crate::text::XmlWriteRole::Source || crate::text::scoped_property_names(role);
        let mut root = crate::text::FieldXmlStart::new("w:pBdr", emission)?;
        let prefix = if source {
            Cow::Owned(root.qualify(&[], role, source_context)?)
        } else {
            Cow::Borrowed("w")
        };
        let _property_scope = crate::text::scoped_property_names(role)
            .then(|| crate::text::emitted_binding_scope(root.element(), false, false))
            .transpose()?;
        root.write(writer, false)?;
        for (slot, (local, tag, edge)) in [
            ("top", "w:top", &self.top),
            ("left", "w:left", &self.left),
            ("bottom", "w:bottom", &self.bottom),
            ("right", "w:right", &self.right),
            ("between", "w:between", &self.between),
            ("bar", "w:bar", &self.bar),
        ]
        .into_iter()
        .enumerate()
        {
            if let Some(edge) = edge {
                // Writer order differs from the typed left/bottom slot order.
                let slot = [0, 2, 1, 3, 4, 5][slot];
                edge.write_xml_in_observed(
                    writer,
                    (if source { local } else { tag }, None),
                    role,
                    source_context,
                    emission,
                    styles.as_deref_mut().map(|observer| {
                        (
                            observer,
                            crate::styles::StylesLayerFamily::ParagraphBorders,
                            slot,
                        )
                    }),
                )?;
            }
        }
        if let Some(emission) = emission {
            emission.write_word_end(writer, &prefix, "pBdr")?;
        } else if source {
            writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:pBdr"))))?;
        } else {
            writer.write_event(Event::End(BytesEnd::new("w:pBdr")))?;
        }
        if let (Some(observer), Some(frame)) = (styles, styles_frame) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        Ok(())
    }

    pub fn is_empty(&self) -> bool {
        self.top.is_none()
            && self.bottom.is_none()
            && self.left.is_none()
            && self.right.is_none()
            && self.between.is_none()
            && self.bar.is_none()
    }
}

/// Successfully decoded owned Word tab positions from an actual document read.
#[doc(hidden)]
pub struct TabPositionFacts {
    entries: Vec<(String, i32)>,
}

impl TabPositionFacts {
    pub(crate) fn empty() -> Self {
        Self {
            entries: Vec::new(),
        }
    }

    fn search(&self, raw: &str) -> std::result::Result<usize, usize> {
        self.entries.binary_search_by(|(stored, _)| {
            #[cfg(debug_assertions)]
            crate::document::note_body_kernel_unit(10, 1);
            for (stored, input) in stored.bytes().zip(raw.bytes()) {
                #[cfg(debug_assertions)]
                crate::document::note_body_kernel_unit(11, 2);
                let order = stored.cmp(&input);
                if !order.is_eq() {
                    return order;
                }
            }
            stored.len().cmp(&raw.len())
        })
    }

    fn retain(&mut self, index: usize, raw: &str, value: i32) {
        #[cfg(debug_assertions)]
        {
            crate::document::note_body_kernel_unit(12, 1);
            crate::document::note_body_kernel_unit(27, 1);
        }
        let mut copy = String::new();
        if copy.try_reserve_exact(raw.len()).is_err() {
            #[cfg(debug_assertions)]
            crate::document::note_body_kernel_unit(28, 1);
            return;
        }
        #[cfg(debug_assertions)]
        {
            crate::document::note_body_kernel_unit(29, copy.capacity());
            crate::document::note_body_kernel_unit(27, 1);
        }
        #[cfg(debug_assertions)]
        let old_capacity = self.entries.capacity();
        if self.entries.try_reserve(1).is_err() {
            #[cfg(debug_assertions)]
            crate::document::note_body_kernel_unit(28, 1);
            return;
        }
        copy.push_str(raw);
        #[cfg(debug_assertions)]
        {
            crate::document::note_body_kernel_unit(13, copy.len());
            crate::document::note_body_kernel_unit(14, copy.capacity());
            crate::document::note_body_kernel_unit(15, self.entries.len() - index);
            let added = self.entries.capacity() - old_capacity;
            crate::document::note_body_kernel_capacity(
                29,
                added,
                std::mem::size_of::<(String, i32)>(),
            );
        }
        self.entries.insert(index, (copy, value));
    }
}

fn decode_tab_position(
    measurement: BorderMeasurement,
    element: &[u8],
    key: &[u8],
    raw: &str,
) -> Result<i32> {
    #[cfg(debug_assertions)]
    let observation = crate::document::enter_body_kernel_work(15);
    #[cfg(debug_assertions)]
    crate::document::note_body_kernel_unit(8, 1);
    let result = measurement.decode(element, key, raw);
    #[cfg(debug_assertions)]
    crate::document::leave_body_kernel_work(15, observation, result.is_ok());
    let BorderMeasurement::TabPosition(position) = result? else {
        unreachable!("tab selector");
    };
    #[cfg(debug_assertions)]
    crate::document::note_body_kernel_unit(9, 1);
    Ok(position)
}

/// A single tab stop definition.
#[derive(Debug, Clone)]
pub struct CT_TabStop {
    /// Tab stop alignment
    pub val: ST_TabJc,
    /// Position in twips
    pub pos: Twips,
    /// Leader character
    pub leader: Option<ST_TabLeader>,
    /// Original occurrence in a parsed tab collection, or `None` for a new tab.
    ///
    /// This preservation value is ignored by semantic equality. Callers moving
    /// a tab into another `CT_Tabs` collection should set it to `None`.
    pub source_occurrence: Option<usize>,
}

impl PartialEq for CT_TabStop {
    fn eq(&self, other: &Self) -> bool {
        self.val == other.val && self.pos == other.pos && self.leader == other.leader
    }
}

impl CT_TabStop {
    pub fn new(val: ST_TabJc, pos: Twips) -> Self {
        CT_TabStop {
            val,
            pos,
            leader: None,
            source_occurrence: None,
        }
    }

    pub fn from_xml_attrs(e: &BytesStart) -> Result<Self> {
        Self::from_xml_attrs_with_prefixes(e, &["w".to_string()])
    }

    /// Parse a tab stop using the in-scope WordprocessingML prefixes.
    pub fn from_xml_attrs_with_prefixes(e: &BytesStart, word_prefixes: &[String]) -> Result<Self> {
        Self::from_xml_attrs_with_prefixes_in(e, word_prefixes, None, None)
    }

    fn from_xml_attrs_with_prefixes_in(
        e: &BytesStart,
        word_prefixes: &[String],
        tab_positions: Option<&TabPositionFacts>,
        mut tab_position_output: Option<&mut TabPositionFacts>,
    ) -> Result<Self> {
        let prefixes = word_prefixes_at(e, word_prefixes, None)?;
        let mut val = ST_TabJc::Left;
        let mut pos = Twips(0);
        let mut leader = None;

        for attr in e.attributes() {
            let attr = attr?;
            let key = attr.key.as_ref();
            let v = std::str::from_utf8(&attr.value)?;
            if is_word_attribute(key, b"val", &prefixes) {
                val = ST_TabJc::from_str(v).unwrap_or(val);
            } else if let Some(measurement) =
                BorderMeasurement::tab_attribute(attr.key.local_name().as_ref())
                    .filter(|_| is_word_attribute(key, attr.key.local_name().as_ref(), &prefixes))
            {
                let decode = || decode_tab_position(measurement, e.name().as_ref(), key, v);
                let value = if let Some(pending) = tab_position_output.as_deref_mut() {
                    match pending.search(v) {
                        Ok(index) => pending.entries[index].1,
                        Err(insert_at) => {
                            let offered = tab_positions.and_then(|facts| {
                                let index = facts.search(v).ok()?;
                                Some(facts.entries[index].1)
                            });
                            let value = match offered {
                                Some(value) => value,
                                None => decode()?,
                            };
                            pending.retain(insert_at, v, value);
                            value
                        }
                    }
                } else {
                    decode()?
                };
                pos = Twips(value);
            } else if is_word_attribute(key, b"leader", &prefixes) {
                leader = ST_TabLeader::from_str(v).ok();
            }
        }

        Ok(CT_TabStop {
            val,
            pos,
            leader,
            source_occurrence: None,
        })
    }
}

fn is_word_name(name: &[u8], word_prefixes: &[String]) -> bool {
    let Some(separator) = name.iter().position(|byte| *byte == b':') else {
        return word_prefixes.iter().any(String::is_empty);
    };
    word_prefixes
        .iter()
        .any(|prefix| prefix.as_bytes() == &name[..separator])
}

fn is_word_element(name: &[u8], local: &[u8], word_prefixes: &[String]) -> bool {
    matches_local_name(name, local) && is_word_name(name, word_prefixes)
}

fn is_word_attribute(key: &[u8], local: &[u8], word_prefixes: &[String]) -> bool {
    let Some(separator) = key.iter().position(|byte| *byte == b':') else {
        return false;
    };
    key.get(separator + 1..) == Some(local)
        && word_prefixes
            .iter()
            .any(|prefix| prefix.as_bytes() == &key[..separator])
}

/// `CT_Tabs` — Collection of tab stop definitions.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CT_Tabs {
    pub tabs: Vec<CT_TabStop>,
}

impl CT_Tabs {
    pub fn from_xml(reader: &mut Reader<&[u8]>) -> Result<Self> {
        Self::from_xml_with_prefixes(reader, &["w".to_string()])
    }

    /// Parse tab stops using the in-scope WordprocessingML prefixes.
    pub fn from_xml_with_prefixes(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
    ) -> Result<Self> {
        Self::from_xml_with_styles_observation(reader, word_prefixes, None, None, None)
    }

    pub(crate) fn from_xml_with_styles_observation(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        mut styles: Option<&mut crate::styles::StylesLayerObservation>,
        tab_positions: Option<&TabPositionFacts>,
        mut tab_position_output: Option<&mut TabPositionFacts>,
    ) -> Result<Self> {
        let mut tabs = Vec::new();
        let mut buf = Vec::new();
        let mut styles_open_tab = None;
        let mut scopes = vec![word_prefixes.to_vec()];

        loop {
            let styles_start = usize::try_from(reader.buffer_position()).ok();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Empty(ref e)) => {
                    let prefixes = word_prefixes_at(e, scopes.last().expect("outer scope"), None)?;
                    if scopes.len() == 1 && is_word_element(e.name().as_ref(), b"tab", &prefixes) {
                        let mut tab = CT_TabStop::from_xml_attrs_with_prefixes_in(
                            e,
                            &prefixes,
                            tab_positions,
                            tab_position_output.as_deref_mut(),
                        )?;
                        tab.source_occurrence = Some(tabs.len());
                        tabs.push(tab);
                        if let (Some(observation), Some(start), Ok(end)) = (
                            styles.as_deref_mut(),
                            styles_start,
                            usize::try_from(reader.buffer_position()),
                        ) {
                            let item = tabs.len() - 1;
                            observation.assigned(
                                crate::styles::StylesLayerFamily::Tabs,
                                0,
                                item,
                                Some(item),
                                start..end,
                                crate::styles::StylesSelection::Selected,
                            );
                        }
                    }
                }
                Ok(Event::Start(ref e)) => {
                    if scopes.len() >= MAX_TAB_XML_DEPTH {
                        return Err(OxmlError::InvalidValue(format!(
                            "tab XML depth exceeds {MAX_TAB_XML_DEPTH}"
                        )));
                    }
                    let prefixes = word_prefixes_at(e, scopes.last().expect("outer scope"), None)?;
                    if scopes.len() == 1 && is_word_element(e.name().as_ref(), b"tab", &prefixes) {
                        let mut tab = CT_TabStop::from_xml_attrs_with_prefixes_in(
                            e,
                            &prefixes,
                            tab_positions,
                            tab_position_output.as_deref_mut(),
                        )?;
                        tab.source_occurrence = Some(tabs.len());
                        tabs.push(tab);
                        if styles.is_some() {
                            styles_open_tab = styles_start.map(|start| (tabs.len() - 1, start));
                        }
                    }
                    scopes.push(prefixes.into_owned());
                }
                Ok(Event::End(ref e)) => {
                    if scopes.len() == 1 && is_word_element(e.name().as_ref(), b"tabs", &scopes[0])
                    {
                        break;
                    }
                    if scopes.len() == 2
                        && let (Some(observation), Some((item, start)), Ok(end)) = (
                            styles.as_deref_mut(),
                            styles_open_tab.take(),
                            usize::try_from(reader.buffer_position()),
                        )
                    {
                        observation.assigned(
                            crate::styles::StylesLayerFamily::Tabs,
                            0,
                            item,
                            Some(item),
                            start..end,
                            crate::styles::StylesSelection::Selected,
                        );
                    }
                    if scopes.len() > 1 {
                        scopes.pop();
                    }
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        Ok(CT_Tabs { tabs })
    }

    /// Parse a retained standalone tabs root with its actual namespace bindings.
    pub fn from_source_xml(raw: &[u8]) -> Result<Self> {
        Self::from_source_xml_with_styles_observation(raw, None, None, None)
    }

    pub(crate) fn from_source_xml_with_styles_observation(
        raw: &[u8],
        mut styles: Option<&mut crate::styles::StylesLayerObservation>,
        tab_positions: Option<&TabPositionFacts>,
        tab_position_output: Option<&mut TabPositionFacts>,
    ) -> Result<Self> {
        let mut reader = Reader::from_reader(raw);
        reader.config_mut().trim_text(false);
        let mut buffer = Vec::new();
        loop {
            let layer_start = usize::try_from(reader.buffer_position()).ok();
            match reader.read_event_into(&mut buffer)? {
                Event::Start(root) => {
                    let prefixes = word_prefixes_at(&root, &[], None)?;
                    if !is_word_element(root.name().as_ref(), b"tabs", &prefixes) {
                        return Err(OxmlError::InvalidValue(
                            "expected owned Word tabs root".to_owned(),
                        ));
                    }
                    let layer = styles.as_deref_mut().map(|observation| {
                        observation.enter_layer(
                            crate::styles::StylesLayerFamily::Tabs,
                            layer_start.unwrap_or(usize::MAX),
                            crate::document::reader_input_origin(
                                raw,
                                crate::document::CursorReadPosition::from_slice(&reader),
                            ),
                        )
                    });
                    let model = Self::from_xml_with_styles_observation(
                        &mut reader,
                        &prefixes,
                        styles.as_deref_mut(),
                        tab_positions,
                        tab_position_output,
                    );
                    if let (Some(observation), Some(layer)) = (styles.as_deref_mut(), layer) {
                        observation.finish_layer(
                            layer,
                            usize::try_from(reader.buffer_position()).unwrap_or(usize::MAX),
                            model.is_ok(),
                        );
                    }
                    return model;
                }
                Event::Empty(root) => {
                    let prefixes = word_prefixes_at(&root, &[], None)?;
                    if is_word_element(root.name().as_ref(), b"tabs", &prefixes) {
                        if let Some(observation) = styles.as_deref_mut() {
                            let layer = observation.enter_layer(
                                crate::styles::StylesLayerFamily::Tabs,
                                layer_start.unwrap_or(usize::MAX),
                                crate::document::reader_input_origin(
                                    raw,
                                    crate::document::CursorReadPosition::from_slice(&reader),
                                ),
                            );
                            observation.finish_layer(
                                layer,
                                usize::try_from(reader.buffer_position()).unwrap_or(usize::MAX),
                                true,
                            );
                        }
                        return Ok(Self::default());
                    }
                    return Err(OxmlError::InvalidValue(
                        "expected owned Word tabs root".to_owned(),
                    ));
                }
                Event::Eof => return Err(OxmlError::InvalidValue("tabs root missing".to_owned())),
                _ => {}
            }
            buffer.clear();
        }
    }

    /// Project exact known alignment and leader tokens from one owned source occurrence.
    pub fn source_tokens(
        raw: &[u8],
        occurrence: usize,
    ) -> Result<(ST_TabJc, Option<ST_TabLeader>)> {
        Self::from_source_xml(raw)?;
        crate::numbering::tabs_source_tokens(raw, occurrence)
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_role_in(writer, crate::text::XmlWriteRole::Publication, None, None)
    }
    pub(crate) fn write_xml_role_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        self.write_xml_role_observed(writer, role, source_context, emission, None)
    }

    pub(crate) fn write_xml_role_observed<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        mut styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    ) -> Result<()> {
        if self.tabs.is_empty() {
            return Ok(());
        }
        let styles_frame = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Tabs,
                u8::MAX,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        let source =
            role == crate::text::XmlWriteRole::Source || crate::text::scoped_property_names(role);
        let mut root = crate::text::FieldXmlStart::new("w:tabs", emission)?;
        let prefix = if source {
            Cow::Owned(root.qualify(&[], role, source_context)?)
        } else {
            Cow::Borrowed("w")
        };
        let _property_scope = crate::text::scoped_property_names(role)
            .then(|| crate::text::emitted_binding_scope(root.element(), false, false))
            .transpose()?;
        root.write(writer, false)?;
        let mut buf = itoa::Buffer::new();
        for (item, tab) in self.tabs.iter().enumerate() {
            let styles_start = styles.as_ref().map(|observer| observer.position.get());
            let mut start = if source {
                crate::text::FieldXmlStart::word(&prefix, "tab", emission)?
            } else {
                crate::text::FieldXmlStart::new("w:tab", emission)?
            };
            start.push_word(&prefix, "val", tab.val.to_str())?;
            start.push_word(&prefix, "pos", buf.format(tab.pos.0))?;
            if let Some(leader) = tab.leader {
                start.push_word(&prefix, "leader", leader.to_str())?;
            }
            start.write(writer, true)?;
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), styles_start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Tabs,
                    0,
                    Some(item),
                    start,
                    observer.position.get(),
                );
            }
        }
        if let Some(emission) = emission {
            emission.write_word_end(writer, &prefix, "tabs")?;
        } else if source {
            writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:tabs"))))?;
        } else {
            writer.write_event(Event::End(BytesEnd::new("w:tabs")))?;
        }
        if let (Some(observer), Some(frame)) = (styles, styles_frame) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn border_edge_retains_shadow_frame_and_theme_attributes() {
        let source = concat!(
            r#"<w:pBdr><w:top xmlns:ext="urn:producer" w:val="single" w:sz="8""#,
            r#" w:shadow="1" w:frame="1" w:themeColor="accent1" w:themeTint="66""#,
            r#" w:themeShade="BF" ext:mark="kept" w:space="1" w:color="4F81BD"/></w:pBdr>"#,
        );
        let mut reader = Reader::from_str(source);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) if matches_local_name(e.name().as_ref(), b"pBdr") => break,
                Ok(Event::Eof) => panic!("missing pBdr start"),
                _ => {}
            }
            buf.clear();
        }
        let borders = CT_PBdr::from_xml(&mut reader).unwrap();
        let top = borders.top.clone().expect("a typed top edge");
        assert_eq!(top.val, ST_Border::Single);
        assert_eq!(top.sz, Some(8));
        assert_eq!(top.space, Some(1));
        assert_eq!(top.color.as_deref(), Some("4F81BD"));
        assert_eq!(
            top.extra_attributes,
            vec![
                ("xmlns:ext".to_owned(), "urn:producer".to_owned()),
                ("w:shadow".to_owned(), "1".to_owned()),
                ("w:frame".to_owned(), "1".to_owned()),
                ("w:themeColor".to_owned(), "accent1".to_owned()),
                ("w:themeTint".to_owned(), "66".to_owned()),
                ("w:themeShade".to_owned(), "BF".to_owned()),
                ("ext:mark".to_owned(), "kept".to_owned()),
            ]
        );

        let mut output = Vec::new();
        borders.to_xml(&mut Writer::new(&mut output)).unwrap();
        assert_eq!(
            String::from_utf8(output).unwrap(),
            concat!(
                r#"<w:pBdr><w:top xmlns:ext="urn:producer" w:shadow="1" w:frame="1""#,
                r#" w:themeColor="accent1" w:themeTint="66" w:themeShade="BF" ext:mark="kept""#,
                r#" w:val="single" w:sz="8" w:space="1" w:color="4F81BD"/></w:pBdr>"#,
            )
        );
    }

    #[test]
    fn nil_border_spelling_survives_reserialization() {
        let source = concat!(
            r#"<q:pBdr xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
            r#"<q:top q:val="nil"/><q:bottom q:val="none"/></q:pBdr>"#,
        );
        let mut reader = Reader::from_str(source);
        loop {
            match reader.read_event() {
                Ok(Event::Start(_)) => break,
                Ok(Event::Eof) => panic!("missing pBdr start"),
                _ => {}
            }
        }
        let mut borders = CT_PBdr::from_xml_with_prefixes(&mut reader, &["q".to_owned()]).unwrap();
        let top = borders.top.as_ref().unwrap();
        assert_eq!(top.val, ST_Border::Nil);
        assert_eq!(borders.bottom.as_ref().unwrap().val, ST_Border::None);

        let mut output = Vec::new();
        borders.to_xml(&mut Writer::new(&mut output)).unwrap();
        let output = String::from_utf8(output).unwrap();
        assert!(output.contains(r#"<w:top w:val="nil"/>"#), "{output}");
        assert!(output.contains(r#"<w:bottom w:val="none"/>"#), "{output}");

        borders.top.as_mut().unwrap().val = ST_Border::Single;
        let mut output = Vec::new();
        borders.to_xml(&mut Writer::new(&mut output)).unwrap();
        assert!(
            String::from_utf8(output)
                .unwrap()
                .contains(r#"<w:top w:val="single"/>"#)
        );
    }

    #[test]
    fn round_trip_borders() {
        let bdr = CT_PBdr {
            top: Some(CT_BorderEdge {
                val: ST_Border::Single,
                sz: Some(4),
                space: Some(1),
                color: Some("000000".to_string()),
                extra_attributes: Vec::new(),
                source_xml: None,
            }),
            bottom: Some(CT_BorderEdge {
                val: ST_Border::Double,
                sz: Some(6),
                space: Some(2),
                color: Some("FF0000".to_string()),
                extra_attributes: Vec::new(),
                source_xml: None,
            }),
            ..Default::default()
        };

        let mut output = Vec::new();
        let mut writer = Writer::new(&mut output);
        bdr.to_xml(&mut writer).unwrap();
        let xml = String::from_utf8(output).unwrap();

        let full = xml.to_string();
        let mut reader = Reader::from_str(&full);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();
        // Skip to pBdr start
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) if matches_local_name(e.name().as_ref(), b"pBdr") => {
                    break;
                }
                _ => {}
            }
            buf.clear();
        }
        let parsed = CT_PBdr::from_xml(&mut reader).unwrap();

        assert_eq!(parsed.top.as_ref().unwrap().val, ST_Border::Single);
        assert_eq!(parsed.top.as_ref().unwrap().sz, Some(4));
        assert_eq!(parsed.bottom.as_ref().unwrap().val, ST_Border::Double);
        assert!(parsed.left.is_none());
    }

    #[test]
    fn round_trip_tabs() {
        let tabs = CT_Tabs {
            tabs: vec![
                CT_TabStop {
                    val: ST_TabJc::Left,
                    pos: Twips(720),
                    leader: None,
                    source_occurrence: None,
                },
                CT_TabStop {
                    val: ST_TabJc::Center,
                    pos: Twips(4320),
                    leader: Some(ST_TabLeader::Dot),
                    source_occurrence: None,
                },
                CT_TabStop {
                    val: ST_TabJc::Right,
                    pos: Twips(8640),
                    leader: Some(ST_TabLeader::Hyphen),
                    source_occurrence: None,
                },
            ],
        };

        let mut output = Vec::new();
        let mut writer = Writer::new(&mut output);
        tabs.to_xml(&mut writer).unwrap();
        let xml = String::from_utf8(output).unwrap();

        let mut reader = Reader::from_str(&xml);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) if matches_local_name(e.name().as_ref(), b"tabs") => {
                    break;
                }
                _ => {}
            }
            buf.clear();
        }
        let parsed = CT_Tabs::from_xml(&mut reader).unwrap();

        assert_eq!(parsed.tabs.len(), 3);
        assert_eq!(parsed.tabs[0].val, ST_TabJc::Left);
        assert_eq!(parsed.tabs[0].pos, Twips(720));
        assert_eq!(parsed.tabs[1].val, ST_TabJc::Center);
        assert_eq!(parsed.tabs[1].leader, Some(ST_TabLeader::Dot));
        assert_eq!(parsed.tabs[2].val, ST_TabJc::Right);
        assert_eq!(parsed.tabs[0].source_occurrence, Some(0));
        assert_eq!(parsed.tabs[1].source_occurrence, Some(1));
    }

    #[test]
    fn namespace_aware_tabs_ignore_foreign_same_local_children() {
        let xml = r#"<q:tabs xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:ext="urn:producer"><ext:tab ext:val="right" ext:pos="99"/><q:tab q:val="left" q:pos="720"/></q:tabs>"#;
        let mut reader = Reader::from_str(xml);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(_)) => break,
                Ok(Event::Eof) => panic!("missing tabs start"),
                _ => {}
            }
            buf.clear();
        }
        let parsed = CT_Tabs::from_xml_with_prefixes(&mut reader, &["q".to_string()]).unwrap();
        assert_eq!(parsed.tabs.len(), 1);
        assert_eq!(parsed.tabs[0].pos, Twips(720));
        assert_eq!(parsed.tabs[0].source_occurrence, Some(0));

        let mut constructed = CT_TabStop::new(ST_TabJc::Left, Twips(720));
        assert_eq!(parsed.tabs[0], constructed);
        constructed.source_occurrence = Some(99);
        assert_eq!(parsed.tabs[0], constructed);
    }

    #[test]
    fn namespace_aware_tabs_track_shadows_and_expanded_tab_elements() {
        let xml = r#"<q:tabs xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><foreign xmlns="urn:producer" xmlns:q="urn:producer"><q:tab q:val="right" q:pos="99"/><q:tabs><q:tab q:val="right" q:pos="100"/></q:tabs></foreign><q:tab q:val="left" q:pos="720"></q:tab><q:tab q:val="right" q:pos="1440"/></q:tabs>"#;
        let mut reader = Reader::from_str(xml);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(_)) => break,
                Ok(Event::Eof) => panic!("missing tabs start"),
                event => {
                    event.unwrap();
                }
            }
            buf.clear();
        }

        let parsed = CT_Tabs::from_xml_with_prefixes(&mut reader, &["q".to_string()]).unwrap();
        assert_eq!(parsed.tabs.len(), 2);
        assert_eq!(parsed.tabs[0].pos, Twips(720));
        assert_eq!(parsed.tabs[0].source_occurrence, Some(0));
        assert_eq!(parsed.tabs[1].pos, Twips(1440));
        assert_eq!(parsed.tabs[1].source_occurrence, Some(1));

        let default_xml = r#"<tabs xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><foreign xmlns="urn:producer"><tab val="right" pos="99"/><tabs><tab val="right" pos="100"/></tabs></foreign><tab xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:val="center" w:pos="2160"></tab></tabs>"#;
        let mut reader = Reader::from_str(default_xml);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(_)) => break,
                Ok(Event::Eof) => panic!("missing default tabs start"),
                event => {
                    event.unwrap();
                }
            }
            buf.clear();
        }
        let parsed = CT_Tabs::from_xml_with_prefixes(&mut reader, &[String::new()]).unwrap();
        assert_eq!(parsed.tabs.len(), 1);
        assert_eq!(parsed.tabs[0].val, ST_TabJc::Center);
        assert_eq!(parsed.tabs[0].pos, Twips(2160));
        assert_eq!(parsed.tabs[0].source_occurrence, Some(0));
    }

    #[test]
    fn namespace_aware_tabs_reject_deep_distinct_aliases_normally() {
        let mut xml = format!(r#"<q:tabs xmlns:q="{W_NS}">"#);
        for depth in 0..MAX_TAB_XML_DEPTH {
            xml.push_str(&format!(r#"<n{depth}:unknown xmlns:n{depth}="{W_NS}">"#));
        }
        for depth in (0..MAX_TAB_XML_DEPTH).rev() {
            xml.push_str(&format!("</n{depth}:unknown>"));
        }
        xml.push_str("</q:tabs>");

        let mut reader = Reader::from_str(&xml);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(_)) => break,
                Ok(Event::Eof) => panic!("missing tabs start"),
                event => {
                    event.unwrap();
                }
            }
            buf.clear();
        }
        let error = CT_Tabs::from_xml_with_prefixes(&mut reader, &["q".to_string()])
            .expect_err("deep alias nesting must be bounded");
        assert!(error.to_string().contains("tab XML depth exceeds 64"));
    }

    #[test]
    fn border_edge_all_styles_round_trip() {
        // Test that all border styles serialize and deserialize correctly
        let styles = [
            ST_Border::None,
            ST_Border::Single,
            ST_Border::Thick,
            ST_Border::Double,
            ST_Border::Dotted,
            ST_Border::Dashed,
            ST_Border::DotDash,
            ST_Border::Wave,
        ];

        for &style in &styles {
            let bdr = CT_PBdr {
                top: Some(CT_BorderEdge {
                    val: style,
                    sz: Some(8),
                    space: Some(0),
                    color: Some("FF00FF".to_string()),
                    extra_attributes: Vec::new(),
                    source_xml: None,
                }),
                ..Default::default()
            };

            let mut output = Vec::new();
            let mut writer = Writer::new(&mut output);
            bdr.to_xml(&mut writer).unwrap();
            let xml = String::from_utf8(output).unwrap();

            let mut reader = Reader::from_str(&xml);
            reader.config_mut().trim_text(true);
            let mut buf = Vec::new();
            loop {
                match reader.read_event_into(&mut buf) {
                    Ok(Event::Start(ref e)) if matches_local_name(e.name().as_ref(), b"pBdr") => {
                        break;
                    }
                    _ => {}
                }
                buf.clear();
            }
            let parsed = CT_PBdr::from_xml(&mut reader).unwrap();
            let top = parsed.top.as_ref().unwrap();
            assert_eq!(
                top.val, style,
                "Border style round-trip failed for {style:?}"
            );
            assert_eq!(top.sz, Some(8));
            assert_eq!(top.color.as_deref(), Some("FF00FF"));
        }
    }
    #[test]
    fn fx200_border_parser_never_promotes_opaque_wrapper_descendants_or_shadowed_prefixes() {
        for opaque in [
            r#"<f:opaque><q:bottom q:val='double'></q:bottom></f:opaque>"#,
            r#"<f:opaque xmlns:q='urn:shadow'><q:bottom q:val='double'></q:bottom><w:left w:val='double'/></f:opaque>"#,
        ] {
            let source = format!(
                r#"<w:pPr xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:foreign"><q:pBdr>{opaque}<q:right q:val='single'></q:right></q:pBdr></w:pPr>"#
            );
            let parsed =
                crate::numbering::parse_scoped_ppr(source.as_bytes(), &["w".to_owned()]).unwrap();
            let borders = parsed.borders.as_ref().unwrap();
            assert!(borders.bottom.is_none() && borders.left.is_none() && borders.top.is_none());
            assert_eq!(borders.right.as_ref().unwrap().val, ST_Border::Single);
            assert!(borders.right.as_ref().unwrap().source_xml.is_some());
            let mut writer = Writer::new(Vec::new());
            borders.to_xml(&mut writer).unwrap();
            let wrapped = format!(
                r#"<w:pPr xmlns:w="{W_NS}">{}</w:pPr>"#,
                std::str::from_utf8(writer.get_ref()).unwrap()
            );
            let reopened =
                crate::numbering::parse_scoped_ppr(wrapped.as_bytes(), &["w".to_owned()]).unwrap();
            let actual = reopened.borders.as_ref().unwrap();
            assert!(actual.bottom.is_none() && actual.left.is_none());
            assert_eq!(actual.right.as_ref().unwrap().val, ST_Border::Single);
        }
    }
}
