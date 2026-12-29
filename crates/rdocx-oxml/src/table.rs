//! Table elements: `CT_Tbl`, `CT_Row`, `CT_Tc` and related types.

use crate::text::XmlWriteRole;
use quick_xml::events::{BytesEnd, BytesStart, Event};
use quick_xml::{Reader, Writer, XmlVersion};

use crate::borders::CT_BorderEdge;
use crate::content_control::{CT_Sdt, SdtContent, SdtOwner};
use crate::drawing::AnchorAlignH;
use crate::error::{OxmlError, Result};
use crate::namespace::matches_local_name;
use crate::numbering::{
    local_namespace_overrides, merged_owner_bindings, namespace_bindings, word_prefixes_at,
};
use crate::properties::{
    CT_Shd, get_word_val_attr, is_word_attribute, is_word_element, parse_integer_measurement,
    parse_word_toggle,
};
use crate::raw_xml::{capture_element, capture_empty_element};
use crate::revision::{CT_Revision, RevisionKind};
#[cfg(test)]
use crate::shared::ST_Border;
use crate::shared::ST_Jc;
use crate::text::{
    CT_P, ROOT_ATTRIBUTES_POSITION, capture_root_attribute_record, is_root_attribute_record,
};
use crate::units::Twips;

/// Concrete scalar kernels used by ordinary constructors and source facts.
#[derive(Clone, Copy)]
pub(crate) enum TableScalar {
    Measurement,
    Unsigned,
    PositiveSpan,
    Merge,
}
impl TableScalar {
    pub(crate) fn for_names(element: &[u8], attribute: &[u8]) -> Option<Self> {
        match (element, attribute) {
            (
                b"tblW" | b"tblInd" | b"tblCellSpacing" | b"tcW" | b"wBefore" | b"wAfter"
                | b"gridCol",
                b"w",
            )
            | (
                b"tblpPr",
                b"leftFromText" | b"rightFromText" | b"topFromText" | b"bottomFromText" | b"tblpX"
                | b"tblpY",
            )
            | (b"trHeight", b"val") => Some(Self::Measurement),
            (
                b"tblStyleRowBandSize" | b"tblStyleColBandSize" | b"gridBefore" | b"gridAfter",
                b"val",
            ) => Some(Self::Unsigned),
            (b"gridSpan", b"val") => Some(Self::PositiveSpan),
            (b"vMerge", b"val") => Some(Self::Merge),
            _ => None,
        }
    }

    pub(crate) fn unsigned(self, value: &str) -> Result<u32> {
        let value = value.parse()?;
        if matches!(self, Self::PositiveSpan) && value == 0 {
            return Err(OxmlError::InvalidValue(
                "w:gridSpan must be positive".to_owned(),
            ));
        }
        Ok(value)
    }
    pub(crate) fn merge(value: Option<&str>) -> Result<VMerge> {
        match value {
            Some("restart") => Ok(VMerge::Restart),
            Some("continue") | None => Ok(VMerge::Continue),
            Some(value) => Err(OxmlError::InvalidValue(format!(
                "invalid w:vMerge value {value}"
            ))),
        }
    }
    pub(crate) fn decode(self, element: &[u8], attribute: &[u8], value: &str) -> Result<()> {
        match self {
            Self::Measurement => {
                parse_integer_measurement::<i32>(element, attribute, value).map(|_| ())
            }
            Self::Unsigned | Self::PositiveSpan => self.unsigned(value).map(|_| ()),
            Self::Merge => Self::merge(Some(value)).map(|_| ()),
        }
    }
}

pub(crate) const MAX_RECOGNIZED_TABLE_NESTING: usize = 32;
/// Known sequence boundaries for the concrete table, row and cell owners.
/// Unknown preserved children do not change a modeled boundary.
pub(crate) fn checked_owner_child_slot(parent: &[u8], child: &[u8]) -> Result<Option<(u8, bool)>> {
    let slot = match (parent, child) {
        (b"tbl", b"tblPr") | (b"tr", b"tblPrEx") | (b"tc", b"tcPr") => Some((0, false)),
        (b"tbl", b"tblGrid") | (b"tr", b"trPr") => Some((1, false)),
        (b"tbl", b"tr" | b"sdt") | (b"tr", b"tc" | b"sdt") => Some((2, true)),
        (b"tc", b"p" | b"tbl" | b"sdt") => Some((1, true)),
        (
            b"tbl" | b"tr" | b"tc",
            b"p" | b"r" | b"tbl" | b"tr" | b"tc" | b"tblPr" | b"tblGrid" | b"tblPrEx" | b"trPr"
            | b"tcPr" | b"pPr" | b"rPr" | b"sectPr",
        ) => {
            return Err(OxmlError::InvalidValue(
                "element XML has a known child at the wrong table owner".into(),
            ));
        }
        _ => None,
    };
    Ok(slot)
}
/// Check native table property values only on their actual checked owner route.
/// Ordinary imported-source readers retain their preservation behavior.
pub(crate) fn validate_checked_property_child(
    element: &BytesStart<'_>,
    prefixes: &[String],
    parent: &[u8],
) -> Result<bool> {
    let name = element.local_name();
    let local = name.as_ref();
    let value = get_word_val_attr(element, prefixes)?;
    let recognized = match (parent, local) {
        (b"tblPr" | b"tblPrEx", b"jc") => {
            if value
                .as_deref()
                .is_none_or(|value| ST_Jc::from_str(value).is_err())
            {
                return Err(OxmlError::InvalidValue(
                    "element XML table justification requires a valid w:val".into(),
                ));
            }
            true
        }
        (b"tcPr", b"gridSpan") => {
            if value
                .as_deref()
                .and_then(|value| value.parse::<u32>().ok())
                .is_none_or(|span| span == 0)
            {
                return Err(OxmlError::InvalidValue(
                    "element XML cell gridSpan requires a positive w:val".into(),
                ));
            }
            true
        }
        (b"tcPr", b"hMerge" | b"vMerge") => {
            if value
                .as_deref()
                .is_some_and(|value| !matches!(value, "restart" | "continue"))
            {
                return Err(OxmlError::InvalidValue(
                    "element XML cell merge has an invalid w:val".into(),
                ));
            }
            true
        }
        (b"tcPr", b"vAlign") => {
            if value
                .as_deref()
                .is_none_or(|value| !matches!(value, "top" | "center" | "bottom" | "both"))
            {
                return Err(OxmlError::InvalidValue(
                    "element XML cell alignment requires a valid w:val".into(),
                ));
            }
            true
        }
        (b"tblPr" | b"tblPrEx", b"tblW" | b"tblInd" | b"tblCellSpacing") | (b"tcPr", b"tcW") => {
            for attribute in element.attributes() {
                let attribute = attribute?;
                if is_word_attribute(attribute.key.as_ref(), b"type", prefixes) {
                    let value = attribute
                        .decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder())?;
                    if !matches!(value.as_ref(), "auto" | "nil" | "dxa" | "pct") {
                        return Err(OxmlError::InvalidValue(
                            "element XML table width has an invalid type".into(),
                        ));
                    }
                }
            }
            true
        }
        (b"tblPr" | b"tblPrEx", b"tblLayout") => {
            let mut found = false;
            for attribute in element.attributes() {
                let attribute = attribute?;
                if is_word_attribute(attribute.key.as_ref(), b"type", prefixes) {
                    let value = attribute
                        .decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder())?;
                    if !matches!(value.as_ref(), "fixed" | "autofit") {
                        return Err(OxmlError::InvalidValue(
                            "element XML table layout has an invalid type".into(),
                        ));
                    }
                    found = true;
                }
            }
            if !found {
                return Err(OxmlError::InvalidValue(
                    "element XML table layout requires w:type".into(),
                ));
            }
            true
        }
        _ => false,
    };
    Ok(recognized)
}

/// Write any captured raw XML that belongs immediately before position `pos`.
///
/// Table children we do not model are stored as `(position, raw)` pairs so
/// they can be put back where they were found, the same way `CT_P` handles
/// its own unknown children.
fn write_extras_at<W: std::io::Write>(
    writer: &mut Writer<W>,
    extra_xml: &[(usize, Vec<u8>)],
    pos: usize,
) -> Result<()> {
    for (at, raw) in extra_xml {
        if *at == pos {
            writer.get_mut().write_all(raw)?;
        }
    }
    Ok(())
}

// MAX is public assigning-occurrence DATA at this owner only, never Source proof.
fn write_cnf_style_occurrences<W: std::io::Write>(
    writer: &mut Writer<W>,
    extra_xml: &[(usize, Vec<u8>)],
    value: Option<&str>,
    context: &crate::text::PropertyReplayContext<'_>,
    prefix: &str,
    family: crate::styles::StylesLayerFamily,
    mut styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
) -> Result<()> {
    let selected = extra_xml.iter().rposition(|(at, _)| *at == usize::MAX);
    let mut occurrence = 0usize;
    for (index, (at, raw)) in extra_xml.iter().enumerate() {
        if *at != 0 && *at != usize::MAX {
            continue;
        }
        if *at == usize::MAX {
            let frame = styles.as_deref_mut().map(|observer| {
                let start = observer.position.get();
                observer.layer.begin_property(
                    family,
                    0,
                    occurrence,
                    start..start.saturating_add(1),
                    false,
                )
            });
            let written = crate::properties::write_cnf_style_source(
                writer,
                raw,
                value,
                context,
                family,
                value.is_some() && Some(index) != selected,
            );
            if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), frame) {
                observer.layer.finish_property(
                    frame,
                    Some(observer.position.get()),
                    written.is_ok(),
                    true,
                );
            }
            written?;
        } else {
            // Unmarked public DATA keeps the original direct raw contract.
            writer.get_mut().write_all(raw)?;
        }
        occurrence = occurrence
            .checked_add(1)
            .ok_or_else(|| OxmlError::InvalidValue("cnfStyle source occurrence overflow".into()))?;
    }
    if selected.is_none()
        && let Some(value) = value
    {
        let frame = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                family,
                0,
                occurrence,
                start..start.saturating_add(1),
                false,
            )
        });
        let written = (|| -> Result<()> {
            let mut element =
                crate::text::FieldXmlStart::word(prefix, "cnfStyle", context.emission)?;
            element.push_word(prefix, "val", value)?;
            element.write(writer, true)
        })();
        if let (Some(observer), Some(frame)) = (styles, frame) {
            observer.layer.finish_property(
                frame,
                Some(observer.position.get()),
                written.is_ok(),
                true,
            );
        }
        written?;
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)] // Preserve the actual boundary and inherited emission contexts.
fn write_boundary<W: std::io::Write>(
    writer: &mut Writer<W>,
    extra_xml: &[(usize, Vec<u8>)],
    controls: &[(usize, usize, CT_Sdt)],
    pos: usize,
    replay: &crate::text::PropertyReplayContext<'_>,
    delivery: Option<&crate::document::ParagraphRootDelivery<'_>>,
    control_step: fn(usize) -> crate::text::WordBlockComponent,
    work: &mut crate::text::WordOperationWork,
) -> Result<()> {
    let extras = extra_xml
        .iter()
        .filter(|(at, _)| *at == pos)
        .map(|(_, raw)| raw)
        .collect::<Vec<_>>();
    for raw_before in 0..=extras.len() {
        for (index, (_, _, control)) in controls
            .iter()
            .enumerate()
            .filter(|(_, (at, before, _))| *at == pos && *before == raw_before)
        {
            let _node_step = delivery.and_then(|seen| seen.descend(control_step(index)));
            control.write_xml_role_in(writer, replay, work, delivery)?;
        }
        if let Some(raw) = extras.get(raw_before) {
            writer.get_mut().write_all(raw)?;
        }
    }
    Ok(())
}

fn preserved_table_raw_bindings(scope: &[String]) -> Vec<(String, String)> {
    namespace_bindings(scope)
        .into_iter()
        .filter(|(prefix, namespace)| prefix != "w" || namespace != crate::namespace::W_NS)
        .collect()
}

// ---- Table border types ----

/// `CT_TblBorders` — Table-level borders.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CT_TblBorders {
    pub top: Option<CT_BorderEdge>,
    pub bottom: Option<CT_BorderEdge>,
    pub left: Option<CT_BorderEdge>,
    pub right: Option<CT_BorderEdge>,
    pub inside_h: Option<CT_BorderEdge>,
    pub inside_v: Option<CT_BorderEdge>,
    /// Other border edges retained verbatim.
    pub extra_xml: Vec<Vec<u8>>,
}

impl CT_TblBorders {
    pub fn from_xml(reader: &mut Reader<&[u8]>) -> Result<Self> {
        Self::from_xml_with_prefixes_and_owner_bindings(reader, &["w".to_owned()], &[])
    }

    fn from_xml_with_prefixes_and_owner_bindings(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
    ) -> Result<Self> {
        Self::from_xml_with_styles_observation(reader, word_prefixes, owner_bindings, None)
    }

    pub(crate) fn from_xml_with_styles_observation(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        mut styles: Option<&mut crate::styles::StylesLayerObservation>,
    ) -> Result<Self> {
        let mut borders = CT_TblBorders::default();
        let mut buf = Vec::new();
        let mut styles_event = 0usize;

        loop {
            let styles_start = usize::try_from(reader.buffer_position()).ok();
            let occurrence = styles_event;
            if styles.is_some() {
                match styles_event.checked_add(1) {
                    Some(next) => styles_event = next,
                    None => styles.as_deref_mut().unwrap().invalid_coordinates(),
                }
            }
            let mut styles_slot = None;
            let event = reader.read_event_into(&mut buf);
            match event {
                Ok(Event::Empty(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if is_word_element(name.as_ref(), b"top", &prefixes) {
                        borders.top =
                            Some(CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_slot = Some(0);
                    } else if is_word_element(name.as_ref(), b"bottom", &prefixes) {
                        borders.bottom =
                            Some(CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_slot = Some(1);
                    } else if is_word_element(name.as_ref(), b"left", &prefixes)
                        || is_word_element(name.as_ref(), b"start", &prefixes)
                    {
                        borders.left =
                            Some(CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_slot = Some(2);
                    } else if is_word_element(name.as_ref(), b"right", &prefixes)
                        || is_word_element(name.as_ref(), b"end", &prefixes)
                    {
                        borders.right =
                            Some(CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_slot = Some(3);
                    } else if is_word_element(name.as_ref(), b"insideH", &prefixes) {
                        borders.inside_h =
                            Some(CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_slot = Some(4);
                    } else if is_word_element(name.as_ref(), b"insideV", &prefixes) {
                        borders.inside_v =
                            Some(CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_slot = Some(5);
                    } else {
                        borders
                            .extra_xml
                            .push(crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                owner_bindings,
                            )?);
                    }
                }
                Ok(Event::Start(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    let mut parsed_edge = true;
                    if is_word_element(name.as_ref(), b"top", &prefixes) {
                        if let Ok(edge) = CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)
                        {
                            borders.top = Some(edge);
                            styles_slot = Some(0);
                        } else {
                            parsed_edge = false;
                        }
                    } else if is_word_element(name.as_ref(), b"bottom", &prefixes) {
                        if let Ok(edge) = CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)
                        {
                            borders.bottom = Some(edge);
                            styles_slot = Some(1);
                        } else {
                            parsed_edge = false;
                        }
                    } else if is_word_element(name.as_ref(), b"left", &prefixes)
                        || is_word_element(name.as_ref(), b"start", &prefixes)
                    {
                        if let Ok(edge) = CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)
                        {
                            borders.left = Some(edge);
                            styles_slot = Some(2);
                        } else {
                            parsed_edge = false;
                        }
                    } else if is_word_element(name.as_ref(), b"right", &prefixes)
                        || is_word_element(name.as_ref(), b"end", &prefixes)
                    {
                        if let Ok(edge) = CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)
                        {
                            borders.right = Some(edge);
                            styles_slot = Some(3);
                        } else {
                            parsed_edge = false;
                        }
                    } else if is_word_element(name.as_ref(), b"insideH", &prefixes) {
                        if let Ok(edge) = CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)
                        {
                            borders.inside_h = Some(edge);
                            styles_slot = Some(4);
                        } else {
                            parsed_edge = false;
                        }
                    } else if is_word_element(name.as_ref(), b"insideV", &prefixes) {
                        if let Ok(edge) = CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)
                        {
                            borders.inside_v = Some(edge);
                            styles_slot = Some(5);
                        } else {
                            parsed_edge = false;
                        }
                    } else {
                        parsed_edge = false;
                    }
                    if parsed_edge {
                        reader.read_to_end_into(e.name(), &mut Vec::new())?;
                    } else {
                        borders
                            .extra_xml
                            .push(crate::text::raw_with_external_bindings(
                                &capture_element(reader, e)?,
                                owner_bindings,
                            )?);
                    }
                }
                Ok(Event::End(ref e))
                    if matches_local_name(e.name().as_ref(), b"tblBorders")
                        || matches_local_name(e.name().as_ref(), b"tcBorders") =>
                {
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            if let (Some(observation), Some(slot), Some(start), Ok(end)) = (
                styles.as_deref_mut(),
                styles_slot,
                styles_start,
                usize::try_from(reader.buffer_position()),
            ) {
                observation.assigned(
                    crate::styles::StylesLayerFamily::TableBorders,
                    slot,
                    occurrence,
                    None,
                    start..end,
                    crate::styles::StylesSelection::Selected,
                );
            }
            buf.clear();
        }

        Ok(borders)
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>, tag: &str) -> Result<()> {
        self.write_xml_core(writer, tag, XmlWriteRole::Publication, None, None)
    }

    fn write_xml_core<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        tag: &str,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        self.write_xml_observed(writer, tag, role, source_context, emission, None)
    }

    fn write_xml_observed<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        tag: &str,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        mut styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    ) -> Result<()> {
        let styles_frame = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::TableBorders,
                u8::MAX,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        let source = role == XmlWriteRole::Source;
        let mut root = crate::text::FieldXmlStart::new(tag, emission)?;
        let prefix = if source {
            Some(root.qualify(&[], role, source_context)?)
        } else {
            None
        };
        root.write(writer, false)?;
        for (slot, (local, qualified, edge)) in [
            ("top", "w:top", &self.top),
            ("left", "w:left", &self.left),
            ("bottom", "w:bottom", &self.bottom),
            ("right", "w:right", &self.right),
            ("insideH", "w:insideH", &self.inside_h),
            ("insideV", "w:insideV", &self.inside_v),
        ]
        .into_iter()
        .enumerate()
        {
            if let Some(edge) = edge {
                let slot = [0, 2, 1, 3, 4, 5][slot];
                edge.write_xml_in_observed(
                    writer,
                    (if source { local } else { qualified }, None),
                    role,
                    source_context,
                    emission,
                    styles.as_deref_mut().map(|observer| {
                        (
                            observer,
                            crate::styles::StylesLayerFamily::TableBorders,
                            slot,
                        )
                    }),
                )?;
            }
        }
        for raw in &self.extra_xml {
            writer.get_mut().write_all(raw)?;
        }
        if let Some(prefix) = prefix {
            let local = tag.split_once(':').map_or(tag, |(_, local)| local);
            if let Some(emission) = emission {
                emission.write_word_end(writer, &prefix, local)?;
            } else {
                writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:{local}"))))?;
            }
        } else if let Some(emission) = emission {
            emission.write_end_name(writer, tag)?;
        } else {
            writer.write_event(Event::End(BytesEnd::new(tag)))?;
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
            && self.inside_h.is_none()
            && self.inside_v.is_none()
            && self.extra_xml.is_empty()
    }

    /// Classify a single raw border XML fragment as `w:tl2br` (`Some(true)`),
    /// `w:tr2bl` (`Some(false)`), or another border element (`None`) without
    /// cloning.
    #[doc(hidden)]
    pub fn raw_diagonal_edge(raw: &[u8]) -> Option<(bool, CT_BorderEdge)> {
        let default_prefixes = ["w".to_owned()];
        let mut reader = Reader::from_reader(raw);
        let mut buf = Vec::new();
        while let Ok(event) = reader.read_event_into(&mut buf) {
            match event {
                Event::Empty(ref e) | Event::Start(ref e) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, &default_prefixes, None).ok()?;
                    if is_word_element(name.as_ref(), b"tl2br", &prefixes) {
                        return CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)
                            .ok()
                            .map(|edge| (true, edge));
                    } else if is_word_element(name.as_ref(), b"tr2bl", &prefixes) {
                        return CT_BorderEdge::from_xml_attrs_with_prefixes(e, &prefixes)
                            .ok()
                            .map(|edge| (false, edge));
                    }
                    return None;
                }
                Event::Eof => return None,
                _ => {}
            }
            buf.clear();
        }
        None
    }

    /// Parse diagonal cell border edges (`w:tl2br`, `w:tr2bl`) retained in
    /// `extra_xml` without altering the modeled six-slot border structure or
    /// round-trip serialization.
    #[doc(hidden)]
    pub fn diagonal_borders(&self) -> (Option<CT_BorderEdge>, Option<CT_BorderEdge>) {
        let mut tl2br = None;
        let mut tr2bl = None;
        for raw in &self.extra_xml {
            if let Some((is_tl2br, edge)) = Self::raw_diagonal_edge(raw) {
                if is_tl2br {
                    tl2br = Some(edge);
                } else {
                    tr2bl = Some(edge);
                }
            }
        }
        (tl2br, tr2bl)
    }
}

/// Table cell margin (a single edge width).
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CT_TblCellMar {
    pub top: Option<Twips>,
    pub bottom: Option<Twips>,
    pub left: Option<Twips>,
    pub right: Option<Twips>,
}

impl CT_TblCellMar {
    fn parse_edge(e: &BytesStart, word_prefixes: &[String]) -> Result<Option<Twips>> {
        for attr in e.attributes() {
            let attr = attr?;
            if is_word_attribute(attr.key.as_ref(), b"w", word_prefixes) {
                let value = std::str::from_utf8(&attr.value)?;
                let val = parse_integer_measurement(e.name().as_ref(), attr.key.as_ref(), value)?;
                return Ok(Some(Twips(val)));
            }
        }
        Ok(None)
    }

    pub fn from_xml(reader: &mut Reader<&[u8]>) -> Result<Self> {
        Self::from_xml_with_prefixes(reader, &["w".to_owned()])
    }

    fn from_xml_with_prefixes(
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
        let mut mar = CT_TblCellMar::default();
        let mut buf = Vec::new();
        let mut styles_event = 0usize;
        let mut styles_depth = 0usize;

        loop {
            let styles_start = usize::try_from(reader.buffer_position()).ok();
            let occurrence = styles_event;
            if styles.is_some() {
                match styles_event.checked_add(1) {
                    Some(next) => styles_event = next,
                    None => styles.as_deref_mut().unwrap().invalid_coordinates(),
                }
            }
            let mut styles_slot = None;
            let event = reader.read_event_into(&mut buf);
            let mut styles_enter = matches!(&event, Ok(Event::Start(_)));
            let styles_leave = matches!(&event, Ok(Event::End(_)));
            match event {
                Ok(Event::Empty(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if is_word_element(name.as_ref(), b"top", &prefixes) {
                        mar.top = Self::parse_edge(e, &prefixes)?;
                        styles_slot = Some(0);
                    } else if is_word_element(name.as_ref(), b"bottom", &prefixes) {
                        mar.bottom = Self::parse_edge(e, &prefixes)?;
                        styles_slot = Some(1);
                    } else if is_word_element(name.as_ref(), b"left", &prefixes)
                        || is_word_element(name.as_ref(), b"start", &prefixes)
                    {
                        mar.left = Self::parse_edge(e, &prefixes)?;
                        styles_slot = Some(2);
                    } else if is_word_element(name.as_ref(), b"right", &prefixes)
                        || is_word_element(name.as_ref(), b"end", &prefixes)
                    {
                        mar.right = Self::parse_edge(e, &prefixes)?;
                        styles_slot = Some(3);
                    }
                }
                Ok(Event::Start(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    let mut consumed = true;
                    if is_word_element(name.as_ref(), b"top", &prefixes) {
                        if let Ok(edge) = Self::parse_edge(e, &prefixes) {
                            mar.top = edge;
                            styles_slot = Some(0);
                        }
                    } else if is_word_element(name.as_ref(), b"bottom", &prefixes) {
                        if let Ok(edge) = Self::parse_edge(e, &prefixes) {
                            mar.bottom = edge;
                            styles_slot = Some(1);
                        }
                    } else if is_word_element(name.as_ref(), b"left", &prefixes)
                        || is_word_element(name.as_ref(), b"start", &prefixes)
                    {
                        if let Ok(edge) = Self::parse_edge(e, &prefixes) {
                            mar.left = edge;
                            styles_slot = Some(2);
                        }
                    } else if is_word_element(name.as_ref(), b"right", &prefixes)
                        || is_word_element(name.as_ref(), b"end", &prefixes)
                    {
                        if let Ok(edge) = Self::parse_edge(e, &prefixes) {
                            mar.right = edge;
                            styles_slot = Some(3);
                        }
                    } else {
                        consumed = false;
                    }
                    if consumed {
                        reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        styles_enter = false;
                    }
                }
                Ok(Event::End(ref e))
                    if matches_local_name(e.name().as_ref(), b"tblCellMar")
                        || matches_local_name(e.name().as_ref(), b"tcMar") =>
                {
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            if let (Some(observation), Some(slot), Some(start), Ok(end)) = (
                styles.as_deref_mut(),
                styles_slot,
                styles_start,
                usize::try_from(reader.buffer_position()),
            ) {
                observation.assigned(
                    crate::styles::StylesLayerFamily::Margins,
                    slot,
                    occurrence,
                    None,
                    start..end,
                    if styles_depth == 0 {
                        crate::styles::StylesSelection::Selected
                    } else {
                        crate::styles::StylesSelection::Unproved
                    },
                );
            }
            // Only observation tracks permissive legacy nesting. The old
            // reader and its assignments remain untouched.
            if styles.is_some() {
                if styles_enter {
                    match styles_depth.checked_add(1) {
                        Some(next) => styles_depth = next,
                        None => styles.as_deref_mut().unwrap().invalid_coordinates(),
                    }
                } else if styles_leave {
                    match styles_depth.checked_sub(1) {
                        Some(next) => styles_depth = next,
                        None => styles.as_deref_mut().unwrap().invalid_coordinates(),
                    }
                }
            }
            buf.clear();
        }

        if styles_depth != 0
            && let Some(observation) = styles
        {
            observation.decline();
        }
        Ok(mar)
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.to_xml_with_tag(writer, "w:tblCellMar")
    }

    fn to_xml_with_tag<W: std::io::Write>(&self, writer: &mut Writer<W>, tag: &str) -> Result<()> {
        self.write_xml_in(writer, tag, None)
    }

    fn write_xml_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        tag: &str,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        self.write_xml_observed(writer, tag, emission, None)
    }

    fn write_xml_observed<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        tag: &str,
        emission: Option<&crate::text::FieldXmlEmission>,
        mut styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    ) -> Result<()> {
        let styles_frame = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Margins,
                u8::MAX,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        crate::text::FieldXmlStart::new(tag, emission)?.write(writer, false)?;

        fn write_edge<W: std::io::Write>(
            writer: &mut Writer<W>,
            tag: &str,
            val: Twips,
            emission: Option<&crate::text::FieldXmlEmission>,
        ) -> Result<()> {
            let mut buf = itoa::Buffer::new();
            let mut e = crate::text::FieldXmlStart::new(tag, emission)?;
            e.push("w:w", buf.format(val.0))?;
            e.push("w:type", "dxa")?;
            e.write(writer, true)?;
            Ok(())
        }

        if let Some(t) = self.top {
            let start = styles.as_ref().map(|observer| observer.position.get());
            write_edge(writer, "w:top", t, emission)?;
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Margins,
                    0,
                    None,
                    start,
                    observer.position.get(),
                );
            }
        }
        if let Some(l) = self.left {
            let start = styles.as_ref().map(|observer| observer.position.get());
            write_edge(writer, "w:left", l, emission)?;
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Margins,
                    2,
                    None,
                    start,
                    observer.position.get(),
                );
            }
        }
        if let Some(b) = self.bottom {
            let start = styles.as_ref().map(|observer| observer.position.get());
            write_edge(writer, "w:bottom", b, emission)?;
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Margins,
                    1,
                    None,
                    start,
                    observer.position.get(),
                );
            }
        }
        if let Some(r) = self.right {
            let start = styles.as_ref().map(|observer| observer.position.get());
            write_edge(writer, "w:right", r, emission)?;
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), start) {
                observer.layer.emitted(
                    crate::styles::StylesLayerFamily::Margins,
                    3,
                    None,
                    start,
                    observer.position.get(),
                );
            }
        }

        if let Some(emission) = emission {
            emission.write_end_name(writer, tag)?;
        } else {
            writer.write_event(Event::End(BytesEnd::new(tag)))?;
        }
        if let (Some(observer), Some(frame)) = (styles, styles_frame) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        Ok(())
    }
}

// ---- Table width ----

/// Table width specification.
#[derive(Debug, Clone, PartialEq)]
pub struct CT_TblWidth {
    /// Width value
    pub w: i32,
    /// Width type: "dxa" (twips), "pct" (50ths of a percent), "auto", "nil"
    pub width_type: String,
}

impl CT_TblWidth {
    pub fn dxa(twips: i32) -> Self {
        CT_TblWidth {
            w: twips,
            width_type: "dxa".to_string(),
        }
    }

    pub fn pct(fiftieths: i32) -> Self {
        CT_TblWidth {
            w: fiftieths,
            width_type: "pct".to_string(),
        }
    }

    pub fn auto() -> Self {
        CT_TblWidth {
            w: 0,
            width_type: "auto".to_string(),
        }
    }

    pub fn from_xml_attrs(e: &BytesStart) -> Result<Self> {
        let word_prefixes = word_prefixes_at(e, &["w".to_owned()], None)?.into_owned();
        Self::from_xml_attrs_with_prefixes(e, &word_prefixes)
    }

    fn from_xml_attrs_with_prefixes(e: &BytesStart, word_prefixes: &[String]) -> Result<Self> {
        let mut w = 0;
        let mut width_type = "dxa".to_string();

        for attr in e.attributes() {
            let attr = attr?;
            let key = attr.key.as_ref();
            let val = std::str::from_utf8(&attr.value)?;
            if is_word_attribute(key, b"w", word_prefixes) {
                w = parse_integer_measurement(e.name().as_ref(), key, val)?;
            } else if is_word_attribute(key, b"type", word_prefixes) {
                width_type = val.to_string();
            }
        }

        Ok(CT_TblWidth { w, width_type })
    }

    pub fn write_xml<W: std::io::Write>(&self, writer: &mut Writer<W>, tag: &str) -> Result<()> {
        self.write_xml_core(writer, tag, XmlWriteRole::Publication, None, None)
    }

    fn write_xml_core<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        tag: &str,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        let mut e = crate::text::FieldXmlStart::new(tag, emission)?;
        let prefix = if role == XmlWriteRole::Source {
            e.qualify(&[], role, source_context)?
        } else {
            "w".to_owned()
        };
        let mut buf = itoa::Buffer::new();
        e.push_word(&prefix, "w", buf.format(self.w))?;
        e.push_word(&prefix, "type", self.width_type.as_str())?;
        e.write(writer, true)?;
        Ok(())
    }
}

// ---- Table grid column ----

/// `CT_TblGridCol` — A column definition in the table grid.
#[derive(Debug, Clone, PartialEq)]
pub struct CT_TblGridCol {
    /// Column width in twips
    pub width: Twips,
}

// ---- Floating table position ----

/// `ST_TblAnchor` — what a floating table's offset is measured from.
///
/// Three values, not the eight of `ST_RelativeFromH`. A parse type that
/// admitted the other five would admit states `w:tblpPr` cannot write.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ST_TblAnchor {
    Margin,
    Page,
    Text,
}

impl ST_TblAnchor {
    /// Parse an anchor. An unrecognised value reads as no anchor, which falls
    /// back to Word's default rather than inventing a position.
    pub fn parse(value: &str) -> Option<Self> {
        match value {
            "margin" => Some(Self::Margin),
            "page" => Some(Self::Page),
            "text" => Some(Self::Text),
            _ => None,
        }
    }

    pub fn to_str(self) -> &'static str {
        match self {
            Self::Margin => "margin",
            Self::Page => "page",
            Self::Text => "text",
        }
    }
}

/// `ST_YAlign` — the vertical alignment spelling `w:tblpYSpec` accepts.
///
/// A separate type from `AnchorAlignV` because `tblpYSpec` adds `inline`.
/// Folding that into an optional alignment plus a flag would make an inline
/// spec that also carries an alignment representable.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ST_YAlign {
    Inline,
    Top,
    Center,
    Bottom,
    Inside,
    Outside,
}

impl ST_YAlign {
    /// Parse an alignment. An unrecognised value reads as no alignment.
    pub fn parse(value: &str) -> Option<Self> {
        match value {
            "inline" => Some(Self::Inline),
            "top" => Some(Self::Top),
            "center" => Some(Self::Center),
            "bottom" => Some(Self::Bottom),
            "inside" => Some(Self::Inside),
            "outside" => Some(Self::Outside),
            _ => None,
        }
    }

    pub fn to_str(self) -> &'static str {
        match self {
            Self::Inline => "inline",
            Self::Top => "top",
            Self::Center => "center",
            Self::Bottom => "bottom",
            Self::Inside => "inside",
            Self::Outside => "outside",
        }
    }
}

/// `ST_TblOverlap` — whether a floating table may overlap another float.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ST_TblOverlap {
    Never,
    Overlap,
}

impl ST_TblOverlap {
    /// Parse an overlap policy. An unrecognised value reads as absent.
    pub fn parse(value: &str) -> Option<Self> {
        match value {
            "never" => Some(Self::Never),
            "overlap" => Some(Self::Overlap),
            _ => None,
        }
    }

    pub fn to_str(self) -> &'static str {
        match self {
            Self::Never => "never",
            Self::Overlap => "overlap",
        }
    }
}

/// `CT_TblPPr` — the floating table position.
///
/// Modeled and authored here. Layout reads it in F-268b, so a floating table
/// round-trips exactly and renders in the flow until then.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CT_TblPPr {
    pub left_from_text: Option<Twips>,
    pub right_from_text: Option<Twips>,
    pub top_from_text: Option<Twips>,
    pub bottom_from_text: Option<Twips>,
    pub horz_anchor: Option<ST_TblAnchor>,
    pub vert_anchor: Option<ST_TblAnchor>,
    pub tbl_p_x: Option<Twips>,
    /// `w:tblpXSpec`, which reuses the drawing anchor's five horizontal
    /// alignments because the two vocabularies are identical.
    pub tbl_p_x_spec: Option<AnchorAlignH>,
    pub tbl_p_y: Option<Twips>,
    pub tbl_p_y_spec: Option<ST_YAlign>,
}

#[allow(non_snake_case)]
impl CT_TblPPr {
    fn from_xml_attrs_with_prefixes(e: &BytesStart, word_prefixes: &[String]) -> Result<Self> {
        let mut position = CT_TblPPr::default();
        for attr in e.attributes() {
            let attr = attr?;
            let key = attr.key.as_ref();
            let value = std::str::from_utf8(&attr.value)?;
            let measurement = || parse_integer_measurement(e.name().as_ref(), key, value);
            if is_word_attribute(key, b"leftFromText", word_prefixes) {
                position.left_from_text = Some(Twips(measurement()?));
            } else if is_word_attribute(key, b"rightFromText", word_prefixes) {
                position.right_from_text = Some(Twips(measurement()?));
            } else if is_word_attribute(key, b"topFromText", word_prefixes) {
                position.top_from_text = Some(Twips(measurement()?));
            } else if is_word_attribute(key, b"bottomFromText", word_prefixes) {
                position.bottom_from_text = Some(Twips(measurement()?));
            } else if is_word_attribute(key, b"horzAnchor", word_prefixes) {
                position.horz_anchor = ST_TblAnchor::parse(value);
            } else if is_word_attribute(key, b"vertAnchor", word_prefixes) {
                position.vert_anchor = ST_TblAnchor::parse(value);
            } else if is_word_attribute(key, b"tblpX", word_prefixes) {
                position.tbl_p_x = Some(Twips(measurement()?));
            } else if is_word_attribute(key, b"tblpXSpec", word_prefixes) {
                position.tbl_p_x_spec = AnchorAlignH::parse(value);
            } else if is_word_attribute(key, b"tblpY", word_prefixes) {
                position.tbl_p_y = Some(Twips(measurement()?));
            } else if is_word_attribute(key, b"tblpYSpec", word_prefixes) {
                position.tbl_p_y_spec = ST_YAlign::parse(value);
            }
        }
        Ok(position)
    }

    pub fn write_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_role(writer, XmlWriteRole::Publication, None)
    }

    pub(crate) fn write_xml_role<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
    ) -> Result<()> {
        self.write_xml_role_in(writer, role, source_context, None)
    }

    pub(crate) fn write_xml_role_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        let mut start = crate::text::FieldXmlStart::new("w:tblpPr", emission)?;
        let prefix = if role == XmlWriteRole::Source {
            start.qualify(&[], role, source_context)?
        } else {
            "w".to_owned()
        };

        let mut buf = itoa::Buffer::new();
        let mut e = start;
        for (name, value) in [
            ("leftFromText", self.left_from_text),
            ("rightFromText", self.right_from_text),
            ("topFromText", self.top_from_text),
            ("bottomFromText", self.bottom_from_text),
        ] {
            if let Some(value) = value {
                e.push_word(&prefix, name, buf.format(value.0))?;
            }
        }
        if let Some(anchor) = self.horz_anchor {
            e.push_word(&prefix, "horzAnchor", anchor.to_str())?;
        }
        if let Some(anchor) = self.vert_anchor {
            e.push_word(&prefix, "vertAnchor", anchor.to_str())?;
        }
        if let Some(spec) = self.tbl_p_x_spec {
            e.push_word(&prefix, "tblpXSpec", spec.to_str())?;
        }
        if let Some(value) = self.tbl_p_x {
            e.push_word(&prefix, "tblpX", buf.format(value.0))?;
        }
        if let Some(spec) = self.tbl_p_y_spec {
            e.push_word(&prefix, "tblpYSpec", spec.to_str())?;
        }
        if let Some(value) = self.tbl_p_y {
            e.push_word(&prefix, "tblpY", buf.format(value.0))?;
        }
        e.write(writer, true)?;
        Ok(())
    }
}

// ---- Table properties ----

/// `CT_TblPr` — Table properties.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CT_TblPr {
    /// Table style ID
    pub style_id: Option<String>,
    /// `w:tblpPr` — the floating table position.
    ///
    /// Boxed, like the other composite members of this family, so a table
    /// stays cheap on the stack. Test threads build whole documents by value
    /// against a 2 MiB ceiling.
    pub float_position: Option<Box<CT_TblPPr>>,
    /// `w:tblOverlap` — whether this float may overlap another.
    pub overlap: Option<ST_TblOverlap>,
    /// `w:bidiVisual` — reverse visual column placement.
    pub bidi_visual: Option<bool>,
    /// `w:tblStyleRowBandSize` — rows per horizontal conditional band.
    ///
    /// A count, not a length, so no unit constructor applies. Absent means one
    /// row per band, which is what Word assumes.
    pub row_band_size: Option<u32>,
    /// `w:tblStyleColBandSize` — columns per vertical conditional band.
    pub column_band_size: Option<u32>,
    /// Table width
    pub width: Option<CT_TblWidth>,
    /// Table alignment
    pub jc: Option<ST_Jc>,
    /// `w:tblCellSpacing` — the gap between adjacent cell content boxes.
    pub cell_spacing: Option<CT_TblWidth>,
    /// Table borders
    pub borders: Option<CT_TblBorders>,
    /// Default cell margins
    pub cell_margin: Option<CT_TblCellMar>,
    /// Table layout: "fixed" or "autofit"
    pub layout: Option<String>,
    /// Table indent from left margin
    pub indent: Option<CT_TblWidth>,
    /// Table shading/background
    pub shading: Option<CT_Shd>,
    /// Which parts of the table style's conditional formatting apply.
    pub look: Option<CT_TblLook>,
    /// `w:tblCaption` — the accessible table caption.
    pub caption: Option<String>,
    /// `w:tblDescription` — the accessible table description.
    pub description: Option<String>,
    /// Prior table properties from the schema-final `w:tblPrChange`.
    pub change: Option<CT_Revision>,
    /// Malformed table property changes retained verbatim.
    pub revision_xml: Vec<Vec<u8>>,
    /// Unmodelled property children retained at their schema insertion slots.
    #[doc(hidden)]
    pub extra_xml: Vec<(usize, Vec<u8>)>,
}

/// `w:tblLook` — which parts of a table style's conditional formatting apply.
///
/// The style reference in `w:tblStyle` says *which* style to use. This says
/// which of its conditional parts to turn on: header row emphasis, banding,
/// first-column formatting. Dropping it leaves the style name intact and the
/// table rendered with base formatting only, which reads as the style having
/// been lost.
///
/// `w:val` is a legacy bitmask carrying the same information. Both are kept,
/// because writers disagree about which one to emit and readers disagree about
/// which one to trust.
#[derive(Debug, Clone, PartialEq, Default)]
#[allow(non_snake_case)]
pub struct CT_TblLook {
    /// Legacy bitmask form, e.g. "04A0".
    pub val: Option<String>,
    pub first_row: Option<bool>,
    pub last_row: Option<bool>,
    pub first_column: Option<bool>,
    pub last_column: Option<bool>,
    pub no_h_band: Option<bool>,
    pub no_v_band: Option<bool>,
}

/// Read an OOXML boolean attribute, which may be written as 1/0 or true/false.
fn parse_ooxml_bool(value: &str) -> Option<bool> {
    match value {
        "1" | "true" | "on" => Some(true),
        "0" | "false" | "off" => Some(false),
        _ => None,
    }
}

fn ooxml_bool_str(value: bool) -> &'static str {
    if value { "1" } else { "0" }
}

#[allow(non_snake_case)]
impl CT_TblLook {
    pub fn from_xml_attrs(e: &BytesStart) -> Result<Self> {
        let mut look = CT_TblLook::default();
        for attr in e.attributes().flatten() {
            let value = std::str::from_utf8(&attr.value)?;
            let key = attr.key.as_ref();
            if matches_local_name(key, b"val") {
                look.val = Some(value.to_string());
            } else if matches_local_name(key, b"firstRow") {
                look.first_row = parse_ooxml_bool(value);
            } else if matches_local_name(key, b"lastRow") {
                look.last_row = parse_ooxml_bool(value);
            } else if matches_local_name(key, b"firstColumn") {
                look.first_column = parse_ooxml_bool(value);
            } else if matches_local_name(key, b"lastColumn") {
                look.last_column = parse_ooxml_bool(value);
            } else if matches_local_name(key, b"noHBand") {
                look.no_h_band = parse_ooxml_bool(value);
            } else if matches_local_name(key, b"noVBand") {
                look.no_v_band = parse_ooxml_bool(value);
            }
        }
        Ok(look)
    }

    fn from_xml_attrs_with_prefixes(e: &BytesStart, word_prefixes: &[String]) -> Result<Self> {
        let mut look = CT_TblLook::default();
        for attr in e.attributes().flatten() {
            let value = std::str::from_utf8(&attr.value)?;
            let key = attr.key.as_ref();
            if is_word_attribute(key, b"val", word_prefixes) {
                look.val = Some(value.to_string());
            } else if is_word_attribute(key, b"firstRow", word_prefixes) {
                look.first_row = parse_ooxml_bool(value);
            } else if is_word_attribute(key, b"lastRow", word_prefixes) {
                look.last_row = parse_ooxml_bool(value);
            } else if is_word_attribute(key, b"firstColumn", word_prefixes) {
                look.first_column = parse_ooxml_bool(value);
            } else if is_word_attribute(key, b"lastColumn", word_prefixes) {
                look.last_column = parse_ooxml_bool(value);
            } else if is_word_attribute(key, b"noHBand", word_prefixes) {
                look.no_h_band = parse_ooxml_bool(value);
            } else if is_word_attribute(key, b"noVBand", word_prefixes) {
                look.no_v_band = parse_ooxml_bool(value);
            }
        }
        Ok(look)
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_in(writer, None)
    }

    fn write_xml_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        let mut e = crate::text::FieldXmlStart::new("w:tblLook", emission)?;
        if let Some(ref val) = self.val {
            e.push("w:val", val.as_str())?;
        }
        for (name, value) in [
            ("w:firstRow", self.first_row),
            ("w:lastRow", self.last_row),
            ("w:firstColumn", self.first_column),
            ("w:lastColumn", self.last_column),
            ("w:noHBand", self.no_h_band),
            ("w:noVBand", self.no_v_band),
        ] {
            if let Some(value) = value {
                e.push(name, ooxml_bool_str(value))?;
            }
        }
        e.write(writer, true)?;
        Ok(())
    }
}

#[allow(non_snake_case)]
impl CT_TblPr {
    pub fn from_xml(reader: &mut Reader<&[u8]>) -> Result<Self> {
        Self::from_xml_with_prefixes(reader, &["w".to_owned()])
    }

    pub(crate) fn from_xml_with_prefixes(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
    ) -> Result<Self> {
        Self::from_xml_with_prefixes_and_owner_bindings(reader, word_prefixes, &[])
    }

    pub(crate) fn from_xml_with_prefixes_and_owner_bindings(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
    ) -> Result<Self> {
        Self::from_xml_with_styles_observation(reader, word_prefixes, owner_bindings, None, None)
    }

    pub(crate) fn from_xml_with_styles_observation(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        styles: Option<&mut crate::styles::StylesLayerObservation>,
        completed_end: Option<(&[u8], &mut Option<usize>)>,
    ) -> Result<Self> {
        Self::from_xml_with_end_tag(
            reader,
            word_prefixes,
            owner_bindings,
            styles,
            completed_end,
            b"tblPr",
        )
    }

    fn from_xml_with_end_tag(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        mut styles: Option<&mut crate::styles::StylesLayerObservation>,
        mut completed_end: Option<(&[u8], &mut Option<usize>)>,
        end_local_name: &[u8],
    ) -> Result<Self> {
        let mut pr = CT_TblPr::default();
        let mut change_raw_index = 0usize;
        let mut boundary = 0usize;
        let mut buf = Vec::new();
        let mut styles_event = 0usize;

        loop {
            let styles_start = usize::try_from(reader.buffer_position()).ok();
            let current_styles_event = styles_event;
            if styles.is_some() {
                match styles_event.checked_add(1) {
                    Some(next) => styles_event = next,
                    None => styles.as_deref_mut().unwrap().invalid_coordinates(),
                }
            }
            let mut styles_slot = None;
            let mut styles_assigned = false;
            let mut styles_composite = false;
            match reader.read_event_into(&mut buf) {
                Ok(Event::Empty(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    let (at, next) = tbl_pr_raw_boundary(name.as_ref(), boundary, &prefixes);
                    styles_slot = u8::try_from(at).ok();
                    if is_word_element(name.as_ref(), b"tblStyle", &prefixes) {
                        pr.style_id = get_word_val_attr(e, &prefixes)?;
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"tblpPr", &prefixes) {
                        pr.float_position = Some(Box::new(
                            CT_TblPPr::from_xml_attrs_with_prefixes(e, &prefixes)?,
                        ));
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"tblOverlap", &prefixes) {
                        pr.overlap = get_word_val_attr(e, &prefixes)?
                            .as_deref()
                            .and_then(ST_TblOverlap::parse);
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"bidiVisual", &prefixes) {
                        pr.bidi_visual = Some(parse_word_toggle(e, &prefixes)?);
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"tblCellSpacing", &prefixes) {
                        pr.cell_spacing =
                            Some(CT_TblWidth::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"tblCaption", &prefixes) {
                        // Free text, decoded once. A malformed entity is kept
                        // verbatim rather than failing the parse.
                        pr.caption = get_word_val_attr(e, &prefixes)?;
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"tblDescription", &prefixes) {
                        pr.description = get_word_val_attr(e, &prefixes)?;
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"tblStyleRowBandSize", &prefixes) {
                        if let Some(val) = get_word_val_attr(e, &prefixes)? {
                            pr.row_band_size = Some(TableScalar::Unsigned.unsigned(&val)?);
                            styles_assigned = true;
                        }
                    } else if is_word_element(name.as_ref(), b"tblStyleColBandSize", &prefixes) {
                        if let Some(val) = get_word_val_attr(e, &prefixes)? {
                            pr.column_band_size = Some(TableScalar::Unsigned.unsigned(&val)?);
                            styles_assigned = true;
                        }
                    } else if is_word_element(name.as_ref(), b"tblW", &prefixes) {
                        pr.width = Some(CT_TblWidth::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"jc", &prefixes) {
                        if let Some(val) = get_word_val_attr(e, &prefixes)? {
                            pr.jc = ST_Jc::from_str(&val).ok();
                            styles_assigned = true;
                        }
                    } else if is_word_element(name.as_ref(), b"tblLayout", &prefixes) {
                        for attribute in e.attributes() {
                            let attribute = attribute?;
                            if is_word_attribute(attribute.key.as_ref(), b"type", &prefixes) {
                                pr.layout =
                                    Some(std::str::from_utf8(&attribute.value)?.to_string());
                                styles_assigned = true;
                                break;
                            }
                        }
                    } else if is_word_element(name.as_ref(), b"tblInd", &prefixes) {
                        pr.indent = Some(CT_TblWidth::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"shd", &prefixes) {
                        pr.shading = Some(CT_Shd::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"tblLook", &prefixes) {
                        pr.look = Some(CT_TblLook::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"tblPrChange", &prefixes) {
                        let raw = crate::text::raw_with_external_bindings(
                            &capture_empty_element(e)?,
                            owner_bindings,
                        )?;
                        if let Some(revision) = CT_Revision::from_raw(raw.clone(), &prefixes) {
                            if let Some(previous) = pr.change.replace(revision) {
                                pr.revision_xml
                                    .insert(change_raw_index, previous.into_raw_xml());
                            }
                            change_raw_index = pr.revision_xml.len();
                        } else {
                            pr.revision_xml.push(raw);
                        }
                    } else if matches_local_name(name.as_ref(), b"tblPrChange") {
                        pr.revision_xml
                            .push(crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                owner_bindings,
                            )?);
                    } else {
                        pr.extra_xml.push((
                            at,
                            crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                owner_bindings,
                            )?,
                        ));
                    }
                    boundary = next;
                }
                Ok(Event::Start(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    let (at, next) = tbl_pr_raw_boundary(name.as_ref(), boundary, &prefixes);
                    styles_slot = u8::try_from(at).ok();
                    if is_word_element(name.as_ref(), b"tblStyle", &prefixes) {
                        if let Ok(val) = get_word_val_attr(e, &prefixes) {
                            pr.style_id = val;
                            styles_assigned = true;
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"tblpPr", &prefixes) {
                        if let Ok(val) = CT_TblPPr::from_xml_attrs_with_prefixes(e, &prefixes) {
                            pr.float_position = Some(Box::new(val));
                            styles_assigned = true;
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"tblOverlap", &prefixes) {
                        if let Ok(val) = get_word_val_attr(e, &prefixes) {
                            pr.overlap = val.as_deref().and_then(ST_TblOverlap::parse);
                            styles_assigned = true;
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"bidiVisual", &prefixes) {
                        // A toggle a producer wrote with an explicit end tag.
                        pr.bidi_visual = Some(parse_word_toggle(e, &prefixes)?);
                        styles_assigned = true;
                        reader.read_to_end_into(e.name(), &mut Vec::new())?;
                    } else if is_word_element(name.as_ref(), b"tblCellSpacing", &prefixes) {
                        if let Ok(val) = CT_TblWidth::from_xml_attrs_with_prefixes(e, &prefixes) {
                            pr.cell_spacing = Some(val);
                            styles_assigned = true;
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"tblW", &prefixes) {
                        if let Ok(val) = CT_TblWidth::from_xml_attrs_with_prefixes(e, &prefixes) {
                            pr.width = Some(val);
                            styles_assigned = true;
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"jc", &prefixes) {
                        if let Ok(val) = get_word_val_attr(e, &prefixes) {
                            if let Some(val) = val {
                                pr.jc = ST_Jc::from_str(&val).ok();
                                styles_assigned = true;
                            }
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"tblLayout", &prefixes) {
                        let parsed_layout = (|| -> Result<Option<String>> {
                            for attribute in e.attributes() {
                                let attribute = attribute?;
                                if is_word_attribute(attribute.key.as_ref(), b"type", &prefixes) {
                                    return Ok(Some(
                                        std::str::from_utf8(&attribute.value)?.to_string(),
                                    ));
                                }
                            }
                            Ok(None)
                        })();
                        if let Ok(layout) = parsed_layout {
                            if let Some(layout) = layout {
                                pr.layout = Some(layout);
                                styles_assigned = true;
                            }
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"tblInd", &prefixes) {
                        if let Ok(val) = CT_TblWidth::from_xml_attrs_with_prefixes(e, &prefixes) {
                            pr.indent = Some(val);
                            styles_assigned = true;
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"shd", &prefixes) {
                        if let Ok(val) = CT_Shd::from_xml_attrs_with_prefixes(e, &prefixes) {
                            pr.shading = Some(val);
                            styles_assigned = true;
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"tblLook", &prefixes) {
                        if let Ok(val) = CT_TblLook::from_xml_attrs_with_prefixes(e, &prefixes) {
                            pr.look = Some(val);
                            styles_assigned = true;
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"tblBorders", &prefixes) {
                        let local_bindings = local_namespace_overrides(e, word_prefixes)?;
                        let border_bindings =
                            merged_owner_bindings(owner_bindings, &local_bindings);
                        let frame = styles.as_deref_mut().and_then(|observation| {
                            styles_start.map(|start| {
                                observation.begin_property(
                                    crate::styles::StylesLayerFamily::Table,
                                    10,
                                    current_styles_event,
                                    start..start.saturating_add(1),
                                    false,
                                )
                            })
                        });
                        let parsed = CT_TblBorders::from_xml_with_styles_observation(
                            reader,
                            &prefixes,
                            &border_bindings,
                            styles.as_deref_mut(),
                        );
                        if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame) {
                            observation.finish_property(
                                frame,
                                usize::try_from(reader.buffer_position()).ok(),
                                parsed.is_ok(),
                                false,
                            );
                        }
                        pr.borders = Some(parsed?);
                        styles_assigned = true;
                        styles_composite = styles.is_some();
                    } else if is_word_element(name.as_ref(), b"tblCellMar", &prefixes) {
                        let frame = styles.as_deref_mut().and_then(|observation| {
                            styles_start.map(|start| {
                                observation.begin_property(
                                    crate::styles::StylesLayerFamily::Table,
                                    13,
                                    current_styles_event,
                                    start..start.saturating_add(1),
                                    false,
                                )
                            })
                        });
                        let parsed = CT_TblCellMar::from_xml_with_styles_observation(
                            reader,
                            &prefixes,
                            styles.as_deref_mut(),
                        );
                        if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame) {
                            observation.finish_property(
                                frame,
                                usize::try_from(reader.buffer_position()).ok(),
                                parsed.is_ok(),
                                false,
                            );
                        }
                        pr.cell_margin = Some(parsed?);
                        styles_assigned = true;
                        styles_composite = styles.is_some();
                    } else if is_word_element(name.as_ref(), b"tblPrChange", &prefixes) {
                        let raw = crate::text::raw_with_external_bindings(
                            &capture_element(reader, e)?,
                            owner_bindings,
                        )?;
                        if let Some(revision) = CT_Revision::from_raw(raw.clone(), &prefixes) {
                            if let Some(previous) = pr.change.replace(revision) {
                                pr.revision_xml
                                    .insert(change_raw_index, previous.into_raw_xml());
                            }
                            change_raw_index = pr.revision_xml.len();
                        } else {
                            pr.revision_xml.push(raw);
                        }
                    } else if matches_local_name(name.as_ref(), b"tblPrChange") {
                        pr.revision_xml
                            .push(crate::text::raw_with_external_bindings(
                                &capture_element(reader, e)?,
                                owner_bindings,
                            )?);
                    } else {
                        pr.extra_xml.push((
                            at,
                            crate::text::raw_with_external_bindings(
                                &capture_element(reader, e)?,
                                owner_bindings,
                            )?,
                        ));
                    }
                    boundary = next;
                }
                Ok(Event::End(ref e)) if matches_local_name(e.name().as_ref(), end_local_name) => {
                    if let Some((expected, completed)) = completed_end.as_mut()
                        && e.name().as_ref() == *expected
                    {
                        **completed = usize::try_from(reader.buffer_position()).ok();
                    }
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            if styles_assigned
                && !styles_composite
                && let Some(observation) = styles.as_deref_mut()
            {
                if let (Some(slot), Some(start), Ok(end)) = (
                    styles_slot,
                    styles_start,
                    usize::try_from(reader.buffer_position()),
                ) {
                    observation.assigned(
                        crate::styles::StylesLayerFamily::Table,
                        slot,
                        current_styles_event,
                        None,
                        start..end,
                        crate::styles::StylesSelection::Selected,
                    );
                } else {
                    observation.invalid_coordinates();
                }
            }
            buf.clear();
        }

        Ok(pr)
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_role(writer, XmlWriteRole::Publication, None)
    }

    pub(crate) fn write_xml_role<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
    ) -> Result<()> {
        self.write_xml_role_in(writer, role, source_context, None)
    }

    pub(crate) fn write_xml_role_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        self.write_xml_role_observed(writer, role, source_context, emission, None)
    }

    pub(crate) fn write_xml_role_observed<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        mut styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    ) -> Result<()> {
        let styles_root = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                u8::MAX,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        let mut root = crate::text::FieldXmlStart::new("w:tblPr", emission)?;
        let prefix = if role == XmlWriteRole::Source {
            root.qualify(&[], role, source_context)?
        } else {
            "w".to_owned()
        };
        root.write(writer, false)?;

        write_extras_at(writer, &self.extra_xml, 0)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                0,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref style_id) = self.style_id {
            let mut e = crate::text::FieldXmlStart::word(&prefix, "tblStyle", emission)?;
            e.push_word(&prefix, "val", style_id.as_str())?;
            e.write(writer, true)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 1)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                1,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(position) = &self.float_position {
            position.write_xml_role_in(writer, role, source_context, emission)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 2)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                2,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(overlap) = self.overlap {
            let mut e = crate::text::FieldXmlStart::word(&prefix, "tblOverlap", emission)?;
            e.push_word(&prefix, "val", overlap.to_str())?;
            e.write(writer, true)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 3)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                3,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(bidi) = self.bidi_visual {
            crate::run_properties::write_word_toggle(
                writer,
                "bidiVisual",
                bidi,
                role,
                source_context,
                emission,
                &[],
            )?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 4)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                4,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(size) = self.row_band_size {
            let mut buffer = itoa::Buffer::new();
            let mut e = crate::text::FieldXmlStart::word(&prefix, "tblStyleRowBandSize", emission)?;
            e.push_word(&prefix, "val", buffer.format(size))?;
            e.write(writer, true)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 5)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                5,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(size) = self.column_band_size {
            let mut buffer = itoa::Buffer::new();
            let mut e = crate::text::FieldXmlStart::word(&prefix, "tblStyleColBandSize", emission)?;
            e.push_word(&prefix, "val", buffer.format(size))?;
            e.write(writer, true)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 6)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                6,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref width) = self.width {
            width.write_xml_core(writer, "w:tblW", role, source_context, emission)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 7)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                7,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(jc) = self.jc {
            let mut e = crate::text::FieldXmlStart::word(&prefix, "jc", emission)?;
            e.push_word(&prefix, "val", jc.to_str())?;
            e.write(writer, true)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 8)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                8,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref spacing) = self.cell_spacing {
            spacing.write_xml_core(writer, "w:tblCellSpacing", role, source_context, emission)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 9)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                9,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref indent) = self.indent {
            indent.write_xml_core(writer, "w:tblInd", role, source_context, emission)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 10)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                10,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref borders) = self.borders
            && !borders.is_empty()
        {
            borders.write_xml_observed(
                writer,
                "w:tblBorders",
                role,
                source_context,
                emission,
                styles.as_deref_mut(),
            )?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 11)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                11,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref shd) = self.shading {
            if role == XmlWriteRole::Source {
                shd.write_xml_in(writer, "shd", role, source_context, emission)?;
            } else {
                shd.write_xml_in(writer, "w:shd", role, source_context, emission)?;
            }
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 12)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                12,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref layout) = self.layout {
            let mut e = crate::text::FieldXmlStart::word(&prefix, "tblLayout", emission)?;
            e.push_word(&prefix, "type", layout.as_str())?;
            e.write(writer, true)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 13)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                13,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref cell_margin) = self.cell_margin {
            cell_margin.write_xml_observed(
                writer,
                "w:tblCellMar",
                emission,
                styles.as_deref_mut(),
            )?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 14)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                14,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref look) = self.look {
            look.write_xml_in(writer, emission)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 15)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                15,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref caption) = self.caption {
            let mut e = crate::text::FieldXmlStart::word(&prefix, "tblCaption", emission)?;
            e.push_word(&prefix, "val", caption.as_str())?;
            e.write(writer, true)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 16)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Table,
                16,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref description) = self.description {
            let mut e = crate::text::FieldXmlStart::word(&prefix, "tblDescription", emission)?;
            e.push_word(&prefix, "val", description.as_str())?;
            e.write(writer, true)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 17)?;
        write_extras_at(writer, &self.extra_xml, 18)?;
        for raw in &self.revision_xml {
            writer.get_mut().write_all(raw)?;
        }
        if let Some(change) = &self.change {
            change.write_xml_with_role_override(writer, None, role, source_context, emission)?;
        }

        if let Some(emission) = emission {
            emission.write_word_end(writer, &prefix, "tblPr")?;
        } else {
            writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:tblPr"))))?;
        }
        if let (Some(observer), Some(frame)) = (styles, styles_root) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        Ok(())
    }
}

fn tbl_pr_raw_boundary(name: &[u8], current: usize, word_prefixes: &[String]) -> (usize, usize) {
    let schema_children = [
        b"tblStyle".as_slice(),
        b"tblpPr".as_slice(),
        b"tblOverlap".as_slice(),
        b"bidiVisual".as_slice(),
        b"tblStyleRowBandSize".as_slice(),
        b"tblStyleColBandSize".as_slice(),
        b"tblW".as_slice(),
        b"jc".as_slice(),
        b"tblCellSpacing".as_slice(),
        b"tblInd".as_slice(),
        b"tblBorders".as_slice(),
        b"shd".as_slice(),
        b"tblLayout".as_slice(),
        b"tblCellMar".as_slice(),
        b"tblLook".as_slice(),
        b"tblCaption".as_slice(),
        b"tblDescription".as_slice(),
        b"tblPrChange".as_slice(),
    ];

    schema_children
        .iter()
        .position(|child| is_word_element(name, child, word_prefixes))
        .map_or((current, current), |index| (index, index + 1))
}

// ---- Table grid ----

/// `CT_TblGrid` — Defines the column structure of a table.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CT_TblGrid {
    /// Active columns used for current table layout.
    pub columns: Vec<CT_TblGridCol>,
    /// The preserved historical `w:tblGridChange` subtree, when present.
    ///
    /// Historical columns are retained for round-trip fidelity and never
    /// participate in current table layout.
    pub grid_change_xml: Option<Vec<u8>>,
    /// Unmodelled direct children retained verbatim.
    pub extra_xml: Vec<Vec<u8>>,
}

#[allow(non_snake_case)]
impl CT_TblGrid {
    pub fn from_xml(reader: &mut Reader<&[u8]>) -> Result<Self> {
        Self::from_xml_with_prefixes(reader, &["w".to_owned()])
    }

    pub(crate) fn from_xml_with_prefixes(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
    ) -> Result<Self> {
        let mut columns = Vec::new();
        let mut grid_change_xml = None;
        let mut extra_xml = Vec::new();
        let mut buf = Vec::new();

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Empty(ref e)) => {
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if is_word_element(e.name().as_ref(), b"gridCol", &prefixes) {
                        columns.push(Self::parse_grid_column(e, &prefixes)?);
                    } else {
                        let raw = capture_empty_element(e)?;
                        extra_xml.push(crate::text::raw_with_external_bindings(
                            &raw,
                            &preserved_table_raw_bindings(&prefixes),
                        )?);
                    }
                }
                Ok(Event::Start(ref e)) => {
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if is_word_element(e.name().as_ref(), b"gridCol", &prefixes) {
                        columns.push(Self::parse_grid_column(e, &prefixes)?);
                        capture_element(reader, e)?;
                    } else if is_word_element(e.name().as_ref(), b"tblGridChange", &prefixes) {
                        if grid_change_xml.is_some() {
                            return Err(OxmlError::InvalidValue(
                                "duplicate w:tblGridChange".to_owned(),
                            ));
                        }
                        let raw = capture_element(reader, e)?;
                        grid_change_xml = Some(crate::text::raw_with_external_bindings(
                            &raw,
                            &preserved_table_raw_bindings(&prefixes),
                        )?);
                    } else {
                        let raw = capture_element(reader, e)?;
                        extra_xml.push(crate::text::raw_with_external_bindings(
                            &raw,
                            &preserved_table_raw_bindings(&prefixes),
                        )?);
                    }
                }
                Ok(Event::End(ref e))
                    if is_word_element(e.name().as_ref(), b"tblGrid", word_prefixes) =>
                {
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        Ok(CT_TblGrid {
            columns,
            grid_change_xml,
            extra_xml,
        })
    }

    fn parse_grid_column(
        element: &BytesStart<'_>,
        word_prefixes: &[String],
    ) -> Result<CT_TblGridCol> {
        let mut width = Twips(0);
        for attr in element.attributes() {
            let attr = attr?;
            if is_word_attribute(attr.key.as_ref(), b"w", word_prefixes) {
                let value = std::str::from_utf8(&attr.value)?;
                width = Twips(parse_integer_measurement(
                    element.name().as_ref(),
                    attr.key.as_ref(),
                    value,
                )?);
            }
        }
        Ok(CT_TblGridCol { width })
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_role(writer, XmlWriteRole::Publication, None)
    }

    pub(crate) fn write_xml_role<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
    ) -> Result<()> {
        self.write_xml_role_in(writer, role, source_context, None)
    }

    pub(crate) fn write_xml_role_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        let mut start = crate::text::FieldXmlStart::new("w:tblGrid", emission)?;
        let prefix = if role == XmlWriteRole::Source {
            start.qualify(&[], role, source_context)?
        } else {
            "w".to_owned()
        };

        let mut buf = itoa::Buffer::new();
        start.write(writer, false)?;

        for col in &self.columns {
            let mut e = crate::text::FieldXmlStart::word(&prefix, "gridCol", emission)?;
            e.push_word(&prefix, "w", buf.format(col.width.0))?;
            e.write(writer, true)?;
        }

        for raw in &self.extra_xml {
            writer.get_mut().write_all(raw)?;
        }
        if let Some(raw) = &self.grid_change_xml {
            writer.get_mut().write_all(raw)?;
        }

        if let Some(emission) = emission {
            emission.write_word_end(writer, &prefix, "tblGrid")?;
        } else {
            writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:tblGrid"))))?;
        }
        Ok(())
    }
}

// ---- Row properties ----

/// Vertical merge state for a cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum VMerge {
    /// Start of a vertical merge group
    Restart,
    /// Continuation of the merge group above
    Continue,
}

/// `CT_TrPr` — Table row properties.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CT_TrPr {
    /// Row height in twips
    pub height: Option<Twips>,
    /// Row height rule: "exact" or "atLeast"
    pub height_rule: Option<String>,
    /// Repeat as header row on each page
    pub header: Option<bool>,
    /// Row alignment
    pub jc: Option<ST_Jc>,
    /// Number of grid columns omitted before the first cell.
    pub grid_before: Option<u32>,
    /// Number of grid columns omitted after the final cell.
    pub grid_after: Option<u32>,
    /// `w:wBefore` — the width of the omitted leading grid columns.
    pub width_before: Option<CT_TblWidth>,
    /// `w:wAfter` — the width of the omitted trailing grid columns.
    pub width_after: Option<CT_TblWidth>,
    /// `w:tblCellSpacing` — this row's gap between cell content boxes.
    pub cell_spacing: Option<CT_TblWidth>,
    /// `w:hidden` — the row is authored but not displayed.
    pub hidden: Option<bool>,
    /// Allow row to break across pages
    pub cant_split: Option<bool>,
    /// `w:cnfStyle` — which conditional parts of the table style this row is.
    ///
    /// Word writes this alongside `w:tblLook` and needs both to reproduce a
    /// styled table. Dropping it loses the header-row and banding emphasis.
    pub cnf_style: Option<String>,
    /// Contextual row insertion and deletion markers in schema order.
    pub revision_markers: Vec<CT_Revision>,
    /// Malformed row markers retained verbatim.
    pub revision_xml: Vec<Vec<u8>>,
    /// Schema slots for malformed row markers, parallel to `revision_xml`.
    #[doc(hidden)]
    pub revision_xml_positions: Vec<usize>,
    /// Other row properties retained at their schema insertion slots.
    /// Position `usize::MAX` marks an assigning Empty Word `cnfStyle` carrier.
    /// Its original XML is retained, with only Word `val` owned by `cnf_style`.
    /// Valid caller-built marks have the same DATA semantics. Malformed or
    /// non-Word marks refuse serialization and never supply Source authority.
    pub extra_xml: Vec<(usize, Vec<u8>)>,
    /// Whether `extra_xml` holds a Word `w:moveFrom` marker with an id and an
    /// author, which `Document::accept_all` removes the row for.
    #[doc(hidden)]
    pub moved_away: bool,
}

#[allow(non_snake_case)]
impl CT_TrPr {
    /// Whether this row carries tracked Word row-level revisions (`w:ins`,
    /// `w:del`, `w:moveFrom`, `w:moveTo`, or `w:trPrChange`).
    pub fn has_tracked_revision(&self) -> bool {
        !self.revision_markers.is_empty()
            || self.moved_away
            || self.extra_xml.iter().any(|(_, raw)| {
                raw_extra_has_word_revision(
                    raw,
                    &[
                        (
                            b"trPrChange",
                            RevisionKind::TablePropertyChange,
                            true,
                            false,
                        ),
                        (b"moveFrom", RevisionKind::MoveFrom, true, true),
                        (b"moveTo", RevisionKind::MoveTo, true, true),
                    ],
                )
            })
    }

    pub fn from_xml(reader: &mut Reader<&[u8]>) -> Result<Self> {
        Self::from_xml_with_prefixes_and_owner_bindings(reader, &["w".to_owned()], &[])
    }

    fn from_xml_with_prefixes_and_owner_bindings(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
    ) -> Result<Self> {
        Self::from_xml_with_styles_observation(reader, word_prefixes, owner_bindings, None)
    }

    pub(crate) fn from_xml_with_styles_observation(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        mut styles: Option<&mut crate::styles::StylesLayerObservation>,
    ) -> Result<Self> {
        let mut pr = CT_TrPr::default();
        let mut boundary = 0usize;
        let mut buf = Vec::new();
        let mut styles_event = 0usize;

        loop {
            let styles_start = usize::try_from(reader.buffer_position()).ok();
            let current_styles_event = styles_event;
            if styles.is_some() {
                match styles_event.checked_add(1) {
                    Some(next) => styles_event = next,
                    None => styles.as_deref_mut().unwrap().invalid_coordinates(),
                }
            }
            let mut styles_slot = None;
            let mut styles_assigned = false;
            match reader.read_event_into(&mut buf) {
                Ok(Event::Empty(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    let (at, next) = tr_pr_raw_boundary(name.as_ref(), boundary, &prefixes);
                    styles_slot = u8::try_from(at).ok();
                    if is_word_element(name.as_ref(), b"trHeight", &prefixes) {
                        for attr in e.attributes() {
                            let attr = attr?;
                            let key = attr.key.as_ref();
                            let val = std::str::from_utf8(&attr.value)?;
                            if is_word_attribute(key, b"val", &prefixes) {
                                pr.height = Some(Twips(parse_integer_measurement(
                                    name.as_ref(),
                                    key,
                                    val,
                                )?));
                                styles_assigned = true;
                            } else if is_word_attribute(key, b"hRule", &prefixes) {
                                pr.height_rule = Some(val.to_string());
                                styles_assigned = true;
                            }
                        }
                    } else if is_word_element(name.as_ref(), b"tblHeader", &prefixes) {
                        pr.header = Some(parse_word_toggle(e, &prefixes)?);
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"jc", &prefixes) {
                        if let Some(val) = get_word_val_attr(e, &prefixes)? {
                            pr.jc = ST_Jc::from_str(&val).ok();
                            styles_assigned = true;
                        }
                    } else if is_word_element(name.as_ref(), b"gridBefore", &prefixes) {
                        pr.grid_before = get_word_val_attr(e, &prefixes)?
                            .map(|value| TableScalar::Unsigned.unsigned(&value))
                            .transpose()?;
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"gridAfter", &prefixes) {
                        pr.grid_after = get_word_val_attr(e, &prefixes)?
                            .map(|value| TableScalar::Unsigned.unsigned(&value))
                            .transpose()?;
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"wBefore", &prefixes) {
                        pr.width_before =
                            Some(CT_TblWidth::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"wAfter", &prefixes) {
                        pr.width_after =
                            Some(CT_TblWidth::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"tblCellSpacing", &prefixes) {
                        pr.cell_spacing =
                            Some(CT_TblWidth::from_xml_attrs_with_prefixes(e, &prefixes)?);
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"hidden", &prefixes) {
                        pr.hidden = Some(parse_word_toggle(e, &prefixes)?);
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"cnfStyle", &prefixes) {
                        pr.cnf_style = get_word_val_attr(e, &prefixes)?;
                        pr.extra_xml.push((
                            usize::MAX,
                            crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                owner_bindings,
                            )?,
                        ));
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"cantSplit", &prefixes) {
                        pr.cant_split = Some(parse_word_toggle(e, &prefixes)?);
                        styles_assigned = true;
                    } else if is_word_element(name.as_ref(), b"ins", &prefixes)
                        || is_word_element(name.as_ref(), b"del", &prefixes)
                    {
                        let raw = crate::text::raw_with_external_bindings(
                            &capture_empty_element(e)?,
                            owner_bindings,
                        )?;
                        if let Some(revision) = CT_Revision::from_raw(raw.clone(), &prefixes) {
                            pr.revision_markers.push(revision);
                        } else {
                            pr.revision_xml.push(raw);
                            pr.revision_xml_positions.push(at);
                        }
                    } else {
                        let raw = crate::text::raw_with_external_bindings(
                            &capture_empty_element(e)?,
                            owner_bindings,
                        )?;
                        pr.moved_away |= is_word_element(name.as_ref(), b"moveFrom", &prefixes)
                            && CT_Revision::from_raw(raw.clone(), &prefixes).is_some();
                        pr.extra_xml.push((at, raw));
                    }
                    boundary = next;
                }
                Ok(Event::Start(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    let (at, next) = tr_pr_raw_boundary(name.as_ref(), boundary, &prefixes);
                    styles_slot = u8::try_from(at).ok();
                    if is_word_element(name.as_ref(), b"trHeight", &prefixes) {
                        let parsed = (|| -> Result<(Option<Twips>, Option<String>)> {
                            let mut height = None;
                            let mut rule = None;
                            for attr in e.attributes() {
                                let attr = attr?;
                                let key = attr.key.as_ref();
                                let val = std::str::from_utf8(&attr.value)?;
                                if is_word_attribute(key, b"val", &prefixes) {
                                    height = Some(Twips(parse_integer_measurement(
                                        name.as_ref(),
                                        key,
                                        val,
                                    )?));
                                } else if is_word_attribute(key, b"hRule", &prefixes) {
                                    rule = Some(val.to_string());
                                }
                            }
                            Ok((height, rule))
                        })();
                        if let Ok((height, rule)) = parsed {
                            if let Some(height) = height {
                                pr.height = Some(height);
                                styles_assigned = true;
                            }
                            if let Some(rule) = rule {
                                pr.height_rule = Some(rule);
                                styles_assigned = true;
                            }
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"tblHeader", &prefixes) {
                        pr.header = Some(parse_word_toggle(e, &prefixes)?);
                        styles_assigned = true;
                        reader.read_to_end_into(e.name(), &mut Vec::new())?;
                    } else if is_word_element(name.as_ref(), b"jc", &prefixes) {
                        if let Ok(val) = get_word_val_attr(e, &prefixes) {
                            if let Some(val) = val {
                                pr.jc = ST_Jc::from_str(&val).ok();
                                styles_assigned = true;
                            }
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"gridBefore", &prefixes) {
                        let parsed = get_word_val_attr(e, &prefixes).and_then(|val| {
                            val.map(|v| TableScalar::Unsigned.unsigned(&v)).transpose()
                        });
                        if let Ok(val) = parsed {
                            pr.grid_before = val;
                            styles_assigned = true;
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"gridAfter", &prefixes) {
                        let parsed = get_word_val_attr(e, &prefixes).and_then(|val| {
                            val.map(|v| TableScalar::Unsigned.unsigned(&v)).transpose()
                        });
                        if let Ok(val) = parsed {
                            pr.grid_after = val;
                            styles_assigned = true;
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"wBefore", &prefixes) {
                        if let Ok(val) = CT_TblWidth::from_xml_attrs_with_prefixes(e, &prefixes) {
                            pr.width_before = Some(val);
                            styles_assigned = true;
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"wAfter", &prefixes) {
                        if let Ok(val) = CT_TblWidth::from_xml_attrs_with_prefixes(e, &prefixes) {
                            pr.width_after = Some(val);
                            styles_assigned = true;
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"tblCellSpacing", &prefixes) {
                        if let Ok(val) = CT_TblWidth::from_xml_attrs_with_prefixes(e, &prefixes) {
                            pr.cell_spacing = Some(val);
                            styles_assigned = true;
                            reader.read_to_end_into(e.name(), &mut Vec::new())?;
                        } else {
                            pr.extra_xml.push((
                                at,
                                crate::text::raw_with_external_bindings(
                                    &capture_element(reader, e)?,
                                    owner_bindings,
                                )?,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"cantSplit", &prefixes) {
                        pr.cant_split = Some(parse_word_toggle(e, &prefixes)?);
                        styles_assigned = true;
                        reader.read_to_end_into(e.name(), &mut Vec::new())?;
                    } else if is_word_element(e.name().as_ref(), b"hidden", &prefixes) {
                        pr.hidden = Some(parse_word_toggle(e, &prefixes)?);
                        styles_assigned = true;
                        reader.read_to_end_into(e.name(), &mut Vec::new())?;
                    } else if is_word_element(e.name().as_ref(), b"ins", &prefixes)
                        || is_word_element(e.name().as_ref(), b"del", &prefixes)
                    {
                        let raw = crate::text::raw_with_external_bindings(
                            &capture_element(reader, e)?,
                            owner_bindings,
                        )?;
                        if let Some(revision) = CT_Revision::from_raw(raw.clone(), &prefixes) {
                            pr.revision_markers.push(revision);
                        } else {
                            pr.revision_xml.push(raw);
                            pr.revision_xml_positions.push(at);
                        }
                    } else {
                        let raw = crate::text::raw_with_external_bindings(
                            &capture_element(reader, e)?,
                            owner_bindings,
                        )?;
                        pr.moved_away |= is_word_element(e.name().as_ref(), b"moveFrom", &prefixes)
                            && CT_Revision::from_raw(raw.clone(), &prefixes).is_some();
                        pr.extra_xml.push((at, raw));
                    }
                    boundary = next;
                }
                Ok(Event::End(ref e)) if matches_local_name(e.name().as_ref(), b"trPr") => {
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            if styles_assigned && let Some(observation) = styles.as_deref_mut() {
                if let (Some(slot), Some(start), Ok(end)) = (
                    styles_slot,
                    styles_start,
                    usize::try_from(reader.buffer_position()),
                ) {
                    observation.assigned(
                        crate::styles::StylesLayerFamily::Row,
                        slot,
                        current_styles_event,
                        None,
                        start..end,
                        crate::styles::StylesSelection::Selected,
                    );
                } else {
                    observation.invalid_coordinates();
                }
            }
            buf.clear();
        }

        Ok(pr)
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_role(writer, XmlWriteRole::Publication, None)
    }

    pub(crate) fn write_xml_role<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
    ) -> Result<()> {
        self.write_xml_role_in(writer, role, source_context, None)
    }

    pub(crate) fn write_xml_role_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        self.write_xml_role_observed(writer, role, source_context, emission, None)
    }

    pub(crate) fn write_xml_role_observed<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        mut styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    ) -> Result<()> {
        let _source_scope =
            (role == XmlWriteRole::Source).then(|| crate::text::root_binding_scope(0));
        if self.is_empty() {
            return Ok(());
        }

        let styles_root = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Row,
                u8::MAX,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        let mut root = crate::text::FieldXmlStart::new("w:trPr", emission)?;
        let prefix = if role == XmlWriteRole::Source {
            root.qualify(&[], role, source_context)?
        } else {
            "w".to_owned()
        };
        root.write(writer, false)?;

        // cnfStyle comes first in the schema sequence for both trPr and tcPr.
        write_cnf_style_occurrences(
            writer,
            &self.extra_xml,
            self.cnf_style.as_deref(),
            &crate::text::PropertyReplayContext {
                capture: None,
                role,
                original: source_context,
                foreign_word_namespace: None,
                emission,
            },
            &prefix,
            crate::styles::StylesLayerFamily::Row,
            styles.as_deref_mut(),
        )?;
        write_extras_at(writer, &self.extra_xml, 1)?;
        write_extras_at(writer, &self.extra_xml, 2)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Row,
                2,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(grid_before) = self.grid_before {
            let mut buffer = itoa::Buffer::new();
            let mut e = crate::text::FieldXmlStart::word(&prefix, "gridBefore", emission)?;
            e.push_word(&prefix, "val", buffer.format(grid_before))?;
            e.write(writer, true)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 3)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Row,
                3,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(grid_after) = self.grid_after {
            let mut buffer = itoa::Buffer::new();
            let mut e = crate::text::FieldXmlStart::word(&prefix, "gridAfter", emission)?;
            e.push_word(&prefix, "val", buffer.format(grid_after))?;
            e.write(writer, true)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 4)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Row,
                4,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref width) = self.width_before {
            width.write_xml_core(writer, "w:wBefore", role, source_context, emission)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 5)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Row,
                5,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref width) = self.width_after {
            width.write_xml_core(writer, "w:wAfter", role, source_context, emission)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 6)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Row,
                6,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(cant_split) = self.cant_split {
            crate::run_properties::write_word_toggle(
                writer,
                "cantSplit",
                cant_split,
                role,
                source_context,
                emission,
                &[],
            )?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 7)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Row,
                7,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(height) = self.height {
            let mut buf = itoa::Buffer::new();
            let mut e = crate::text::FieldXmlStart::word(&prefix, "trHeight", emission)?;
            e.push_word(&prefix, "val", buf.format(height.0))?;
            if let Some(ref rule) = self.height_rule {
                e.push_word(&prefix, "hRule", rule.as_str())?;
            }
            e.write(writer, true)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 8)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Row,
                8,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(header) = self.header {
            crate::run_properties::write_word_toggle(
                writer,
                "tblHeader",
                header,
                role,
                source_context,
                emission,
                &[],
            )?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 9)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Row,
                9,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref spacing) = self.cell_spacing {
            spacing.write_xml_core(writer, "w:tblCellSpacing", role, source_context, emission)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 10)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Row,
                10,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(jc) = self.jc {
            let mut e = crate::text::FieldXmlStart::word(&prefix, "jc", emission)?;
            e.push_word(&prefix, "val", jc.to_str())?;
            e.write(writer, true)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 11)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Row,
                11,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(hidden) = self.hidden {
            crate::run_properties::write_word_toggle(
                writer,
                "hidden",
                hidden,
                role,
                source_context,
                emission,
                &[],
            )?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 12)?;
        self.write_revision_xml_at(writer, 12)?;
        for revision in self
            .revision_markers
            .iter()
            .filter(|revision| revision.kind() == RevisionKind::Insertion)
        {
            revision.write_xml_with_role_override(writer, None, role, source_context, emission)?;
        }
        write_extras_at(writer, &self.extra_xml, 13)?;
        self.write_revision_xml_at(writer, 13)?;
        for revision in self
            .revision_markers
            .iter()
            .filter(|revision| revision.kind() == RevisionKind::Deletion)
        {
            revision.write_xml_with_role_override(writer, None, role, source_context, emission)?;
        }
        if self.revision_xml_positions.len() != self.revision_xml.len() {
            for raw in &self.revision_xml {
                writer.get_mut().write_all(raw)?;
            }
        }
        for revision in self.revision_markers.iter().filter(|revision| {
            !matches!(
                revision.kind(),
                RevisionKind::Insertion | RevisionKind::Deletion
            )
        }) {
            revision.write_xml_with_role_override(writer, None, role, source_context, emission)?;
        }
        write_extras_at(writer, &self.extra_xml, 14)?;
        write_extras_at(writer, &self.extra_xml, 15)?;

        if let Some(emission) = emission {
            emission.write_word_end(writer, &prefix, "trPr")?;
        } else {
            writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:trPr"))))?;
        }
        if let (Some(observer), Some(frame)) = (styles, styles_root) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        Ok(())
    }

    fn is_empty(&self) -> bool {
        self.height.is_none()
            && self.header.is_none()
            && self.jc.is_none()
            && self.cant_split.is_none()
            && self.cnf_style.is_none()
            && self.grid_before.is_none()
            && self.grid_after.is_none()
            && self.width_before.is_none()
            && self.width_after.is_none()
            && self.cell_spacing.is_none()
            && self.hidden.is_none()
            && self.revision_markers.is_empty()
            && self.revision_xml.is_empty()
            && self.revision_xml_positions.is_empty()
            && self.extra_xml.is_empty()
    }

    fn write_revision_xml_at<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        position: usize,
    ) -> Result<()> {
        if self.revision_xml_positions.len() == self.revision_xml.len() {
            for (raw, _) in self
                .revision_xml
                .iter()
                .zip(&self.revision_xml_positions)
                .filter(|(_, at)| **at == position)
            {
                writer.get_mut().write_all(raw)?;
            }
        }
        Ok(())
    }
}

fn tr_pr_raw_boundary(name: &[u8], current: usize, word_prefixes: &[String]) -> (usize, usize) {
    let schema_children = [
        b"cnfStyle".as_slice(),
        b"divId".as_slice(),
        b"gridBefore".as_slice(),
        b"gridAfter".as_slice(),
        b"wBefore".as_slice(),
        b"wAfter".as_slice(),
        b"cantSplit".as_slice(),
        b"trHeight".as_slice(),
        b"tblHeader".as_slice(),
        b"tblCellSpacing".as_slice(),
        b"jc".as_slice(),
        b"hidden".as_slice(),
        b"ins".as_slice(),
        b"del".as_slice(),
        b"trPrChange".as_slice(),
    ];

    schema_children
        .iter()
        .position(|child| is_word_element(name, child, word_prefixes))
        .map_or((current, current), |index| (index, index + 1))
}

// ---- Cell properties ----

/// `ST_VerticalJc` -- vertical alignment within a cell or a section page.
///
/// `#[non_exhaustive]` so a later ECMA value is an addition rather than a
/// second breaking change for every downstream match.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum ST_VerticalJc {
    Top,
    Center,
    Bottom,
    /// `both`, ECMA's vertical distribution. Laid out as `Top` for now.
    Both,
}

impl ST_VerticalJc {
    pub fn from_str(s: &str) -> Self {
        match s {
            "center" => Self::Center,
            "bottom" => Self::Bottom,
            "both" => Self::Both,
            _ => Self::Top,
        }
    }

    pub fn to_str(self) -> &'static str {
        match self {
            Self::Top => "top",
            Self::Center => "center",
            Self::Bottom => "bottom",
            Self::Both => "both",
        }
    }
}

/// `CT_TcPr` — Table cell properties.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CT_TcPr {
    /// Cell width
    pub width: Option<CT_TblWidth>,
    /// Horizontal merge (number of grid columns spanned)
    pub grid_span: Option<u32>,
    /// Legacy horizontal merge state.
    pub h_merge: Option<String>,
    /// Vertical merge
    pub v_merge: Option<VMerge>,
    /// Cell borders
    pub borders: Option<CT_TblBorders>,
    /// Cell shading
    pub shading: Option<CT_Shd>,
    /// Vertical alignment
    pub v_align: Option<ST_VerticalJc>,
    /// No-wrap text
    pub no_wrap: Option<bool>,
    /// Per-cell margins.
    pub cell_margin: Option<CT_TblCellMar>,
    /// Text direction
    pub text_direction: Option<String>,
    /// `w:cnfStyle` — which conditional parts of the table style this cell is.
    pub cnf_style: Option<String>,
    /// Unmodelled property children retained at their schema insertion slots.
    /// Position `usize::MAX` marks an assigning Empty or Start Word `cnfStyle`
    /// carrier. Its children and opaque attributes remain original XML, while
    /// `cnf_style` owns only Word `val`. Valid caller-built marks have the same
    /// DATA semantics. Invalid marks refuse and never supply Source authority.
    #[doc(hidden)]
    pub extra_xml: Vec<(usize, Vec<u8>)>,
}

#[allow(non_snake_case)]
impl CT_TcPr {
    /// Whether this cell carries tracked Word cell-level revisions
    /// (`w:cellIns`, `w:cellDel`, `w:cellMerge`, or `w:tcPrChange`).
    pub fn has_tracked_revision(&self) -> bool {
        self.extra_xml.iter().any(|(_, raw)| {
            raw_extra_has_word_revision(
                raw,
                &[
                    (b"cellIns", RevisionKind::Insertion, true, true),
                    (b"cellDel", RevisionKind::Deletion, true, true),
                    (b"cellMerge", RevisionKind::TablePropertyChange, true, true),
                    (
                        b"tcPrChange",
                        RevisionKind::TablePropertyChange,
                        true,
                        false,
                    ),
                ],
            )
        })
    }

    /// Whether this cell carries a tracked `<w:cellIns>` insertion revision.
    pub fn has_cell_insertion(&self) -> bool {
        self.extra_xml.iter().any(|(slot, raw)| {
            *slot == 14
                && raw_extra_has_word_revision(
                    raw,
                    &[(b"cellIns", RevisionKind::Insertion, true, true)],
                )
        })
    }

    /// Return `(v_merge, v_merge_orig)` from a `<w:cellMerge>` revision element
    /// preserved in `extra_xml` (slot 16), if present (ECMA-376 section 17.13.5.6).
    ///
    /// Reading the preserved slot-16 element directly keeps raw XML bytes and
    /// schema slot ordering untouched through save and reopen.
    pub fn cell_merge_states(&self) -> Option<(Option<VMerge>, Option<VMerge>)> {
        let parse_state = |val: &str| match val.trim() {
            "cont" => Some(VMerge::Continue),
            "rest" => Some(VMerge::Restart),
            _ => None,
        };
        for (slot, raw) in &self.extra_xml {
            if *slot != 16 {
                continue;
            }
            let mut reader = quick_xml::NsReader::from_reader(raw.as_slice());
            let mut buf = Vec::new();
            while let Ok((ns, event)) = reader.read_resolved_event_into(&mut buf) {
                match event {
                    Event::Start(ref e) | Event::Empty(ref e) => {
                        let is_word_ns = match ns {
                            quick_xml::name::ResolveResult::Bound(ns) => {
                                crate::namespace::is_word_namespace(ns.as_ref())
                            }
                            quick_xml::name::ResolveResult::Unknown(prefix) => {
                                prefix.as_slice() == b"w"
                            }
                            quick_xml::name::ResolveResult::Unbound => false,
                        };
                        if is_word_ns && e.local_name().as_ref() == b"cellMerge" {
                            let mut v_merge = None;
                            let mut v_merge_orig = None;
                            for attr in e.attributes().flatten() {
                                let (attr_ns, local) =
                                    reader.resolver().resolve_attribute(attr.key);
                                let attr_is_word = match attr_ns {
                                    quick_xml::name::ResolveResult::Bound(ns) => {
                                        crate::namespace::is_word_namespace(ns.as_ref())
                                    }
                                    quick_xml::name::ResolveResult::Unknown(prefix) => {
                                        prefix.as_slice() == b"w"
                                    }
                                    quick_xml::name::ResolveResult::Unbound => false,
                                };
                                if !attr_is_word {
                                    continue;
                                }
                                let Ok(val) = attr.decoded_and_normalized_value(
                                    XmlVersion::Implicit1_0,
                                    e.decoder(),
                                ) else {
                                    continue;
                                };
                                if local.as_ref() == b"vMerge" {
                                    v_merge = parse_state(&val);
                                } else if local.as_ref() == b"vMergeOrig" {
                                    v_merge_orig = parse_state(&val);
                                }
                            }
                            return Some((v_merge, v_merge_orig));
                        }
                        break;
                    }
                    Event::Eof => break,
                    _ => {}
                }
                buf.clear();
            }
        }
        None
    }

    fn has_slot_toggle(&self, target_slot: usize, local_name: &[u8]) -> bool {
        let mut enabled = false;
        for (slot, raw) in &self.extra_xml {
            if *slot != target_slot {
                continue;
            }
            let mut reader = quick_xml::NsReader::from_reader(raw.as_slice());
            let mut buf = Vec::new();
            while let Ok((ns, event)) = reader.read_resolved_event_into(&mut buf) {
                match event {
                    Event::Start(ref e) | Event::Empty(ref e) => {
                        let is_word_ns = match ns {
                            quick_xml::name::ResolveResult::Bound(ns) => {
                                crate::namespace::is_word_namespace(ns.as_ref())
                            }
                            quick_xml::name::ResolveResult::Unknown(prefix) => {
                                prefix.as_slice() == b"w"
                            }
                            quick_xml::name::ResolveResult::Unbound => false,
                        };
                        if is_word_ns && e.local_name().as_ref() == local_name {
                            let val = e.attributes().flatten().find_map(|attr| {
                                let (attr_ns, local) =
                                    reader.resolver().resolve_attribute(attr.key);
                                let is_word_val = local.as_ref() == b"val"
                                    && match attr_ns {
                                        quick_xml::name::ResolveResult::Bound(ns) => {
                                            crate::namespace::is_word_namespace(ns.as_ref())
                                        }
                                        quick_xml::name::ResolveResult::Unknown(prefix) => {
                                            prefix.as_slice() == b"w"
                                        }
                                        quick_xml::name::ResolveResult::Unbound => false,
                                    };
                                is_word_val
                                    .then(|| {
                                        crate::properties::attribute_text(&attr, e.decoder())
                                            .ok()
                                            .map(|s| s.trim().to_ascii_lowercase())
                                    })
                                    .flatten()
                            });
                            enabled = !matches!(val.as_deref(), Some("0" | "false" | "off"));
                        }
                        break;
                    }
                    Event::Eof => break,
                    _ => {}
                }
                buf.clear();
            }
        }
        enabled
    }

    /// Whether `<w:tcFitText/>` is enabled in the cell's preserved `extra_xml`
    /// (slot 10, ECMA-376 section 17.4.66).
    ///
    /// Reading the preserved slot-10 element directly keeps raw XML bytes and
    /// schema slot ordering untouched through save and reopen.
    pub fn tc_fit_text(&self) -> bool {
        self.has_slot_toggle(10, b"tcFitText")
    }

    /// Whether `<w:hideMark/>` is enabled in the cell's preserved `extra_xml`.
    ///
    /// Reading the preserved slot-12 element directly keeps raw XML bytes and
    /// schema slot ordering untouched through save and reopen.
    pub fn hide_mark(&self) -> bool {
        self.has_slot_toggle(12, b"hideMark")
    }

    pub fn from_xml(reader: &mut Reader<&[u8]>) -> Result<Self> {
        Self::from_xml_with_prefixes_and_owner_bindings(reader, &["w".to_owned()], &[])
    }

    fn from_xml_with_prefixes_and_owner_bindings(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
    ) -> Result<Self> {
        Self::from_xml_with_styles_observation(reader, word_prefixes, owner_bindings, None)
    }

    pub(crate) fn from_xml_with_styles_observation(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        mut styles: Option<&mut crate::styles::StylesLayerObservation>,
    ) -> Result<Self> {
        let mut pr = CT_TcPr::default();
        let mut boundary = 0;
        let mut buf = Vec::new();
        let mut styles_event = 0usize;

        loop {
            let styles_start = usize::try_from(reader.buffer_position()).ok();
            let current_styles_event = styles_event;
            if styles.is_some() {
                match styles_event.checked_add(1) {
                    Some(next) => styles_event = next,
                    None => styles.as_deref_mut().unwrap().invalid_coordinates(),
                }
            }
            let mut styles_slot = None;
            let mut styles_assigned = false;
            let mut styles_composite = false;
            match reader.read_event_into(&mut buf) {
                Ok(Event::Empty(ref e)) => {
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    let (at, next) = tc_pr_raw_boundary(e.name().as_ref(), boundary, &prefixes);
                    styles_slot = u8::try_from(at).ok();
                    if is_word_element(e.name().as_ref(), b"cnfStyle", &prefixes) {
                        Self::parse_property_element(e, &mut pr, &prefixes, &mut styles_assigned)?;
                        pr.extra_xml.push((
                            usize::MAX,
                            crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                owner_bindings,
                            )?,
                        ));
                        boundary = next;
                    } else if Self::parse_property_element(
                        e,
                        &mut pr,
                        &prefixes,
                        &mut styles_assigned,
                    )? {
                        boundary = next;
                    } else {
                        pr.extra_xml.push((
                            at,
                            crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                owner_bindings,
                            )?,
                        ));
                        boundary = next;
                    }
                }
                Ok(Event::Start(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    let (at, next) = tc_pr_raw_boundary(name.as_ref(), boundary, &prefixes);
                    styles_slot = u8::try_from(at).ok();
                    if is_word_element(name.as_ref(), b"tcBorders", &prefixes) {
                        let local_bindings = local_namespace_overrides(e, word_prefixes)?;
                        let border_bindings =
                            merged_owner_bindings(owner_bindings, &local_bindings);
                        let frame = styles.as_deref_mut().and_then(|observation| {
                            styles_start.map(|start| {
                                observation.begin_property(
                                    crate::styles::StylesLayerFamily::Cell,
                                    5,
                                    current_styles_event,
                                    start..start.saturating_add(1),
                                    false,
                                )
                            })
                        });
                        let parsed = CT_TblBorders::from_xml_with_styles_observation(
                            reader,
                            &prefixes,
                            &border_bindings,
                            styles.as_deref_mut(),
                        );
                        if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame) {
                            observation.finish_property(
                                frame,
                                usize::try_from(reader.buffer_position()).ok(),
                                parsed.is_ok(),
                                false,
                            );
                        }
                        pr.borders = Some(parsed?);
                        styles_assigned = true;
                        styles_composite = styles.is_some();
                        boundary = next;
                    } else if is_word_element(name.as_ref(), b"tcMar", &prefixes) {
                        let frame = styles.as_deref_mut().and_then(|observation| {
                            styles_start.map(|start| {
                                observation.begin_property(
                                    crate::styles::StylesLayerFamily::Cell,
                                    8,
                                    current_styles_event,
                                    start..start.saturating_add(1),
                                    false,
                                )
                            })
                        });
                        let parsed = CT_TblCellMar::from_xml_with_styles_observation(
                            reader,
                            &prefixes,
                            styles.as_deref_mut(),
                        );
                        if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame) {
                            observation.finish_property(
                                frame,
                                usize::try_from(reader.buffer_position()).ok(),
                                parsed.is_ok(),
                                false,
                            );
                        }
                        pr.cell_margin = Some(parsed?);
                        styles_assigned = true;
                        styles_composite = styles.is_some();
                        boundary = next;
                    } else if is_word_element(name.as_ref(), b"cnfStyle", &prefixes) {
                        Self::parse_property_element(e, &mut pr, &prefixes, &mut styles_assigned)?;
                        pr.extra_xml.push((
                            usize::MAX,
                            crate::text::raw_with_external_bindings(
                                &capture_element(reader, e)?,
                                owner_bindings,
                            )?,
                        ));
                        boundary = next;
                    } else if Self::parse_property_element(
                        e,
                        &mut pr,
                        &prefixes,
                        &mut styles_assigned,
                    )? {
                        reader.read_to_end_into(name, &mut Vec::new())?;
                        boundary = next;
                    } else {
                        pr.extra_xml.push((
                            at,
                            crate::text::raw_with_external_bindings(
                                &capture_element(reader, e)?,
                                owner_bindings,
                            )?,
                        ));
                        boundary = next;
                    }
                }
                Ok(Event::End(ref e)) if matches_local_name(e.name().as_ref(), b"tcPr") => {
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            if styles_assigned
                && !styles_composite
                && let Some(observation) = styles.as_deref_mut()
            {
                if let (Some(slot), Some(start), Ok(end)) = (
                    styles_slot,
                    styles_start,
                    usize::try_from(reader.buffer_position()),
                ) {
                    observation.assigned(
                        crate::styles::StylesLayerFamily::Cell,
                        slot,
                        current_styles_event,
                        None,
                        start..end,
                        crate::styles::StylesSelection::Selected,
                    );
                } else {
                    observation.invalid_coordinates();
                }
            }
            buf.clear();
        }

        Ok(pr)
    }

    fn parse_property_element(
        e: &BytesStart<'_>,
        pr: &mut Self,
        word_prefixes: &[String],
        styles_assigned: &mut bool,
    ) -> Result<bool> {
        let name = e.name();
        if is_word_element(name.as_ref(), b"tcW", word_prefixes) {
            pr.width = Some(CT_TblWidth::from_xml_attrs_with_prefixes(e, word_prefixes)?);
            *styles_assigned = true;
        } else if is_word_element(name.as_ref(), b"gridSpan", word_prefixes) {
            if let Some(val) = get_word_val_attr(e, word_prefixes)? {
                let span = TableScalar::PositiveSpan.unsigned(&val)?;
                pr.grid_span = Some(span);
                *styles_assigned = true;
            }
        } else if is_word_element(name.as_ref(), b"hMerge", word_prefixes) {
            pr.h_merge = Some(get_word_val_attr(e, word_prefixes)?.unwrap_or_default());
            *styles_assigned = true;
        } else if is_word_element(name.as_ref(), b"vMerge", word_prefixes) {
            pr.v_merge = Some(TableScalar::merge(
                get_word_val_attr(e, word_prefixes)?.as_deref(),
            )?);
            *styles_assigned = true;
        } else if is_word_element(name.as_ref(), b"vAlign", word_prefixes) {
            if let Some(val) = get_word_val_attr(e, word_prefixes)? {
                pr.v_align = Some(ST_VerticalJc::from_str(&val));
                *styles_assigned = true;
            }
        } else if is_word_element(name.as_ref(), b"shd", word_prefixes) {
            pr.shading = Some(CT_Shd::from_xml_attrs_with_prefixes(e, word_prefixes)?);
            *styles_assigned = true;
        } else if is_word_element(name.as_ref(), b"cnfStyle", word_prefixes) {
            pr.cnf_style = get_word_val_attr(e, word_prefixes)?;
            *styles_assigned = true;
        } else if is_word_element(name.as_ref(), b"noWrap", word_prefixes) {
            pr.no_wrap = Some(parse_word_toggle(e, word_prefixes)?);
            *styles_assigned = true;
        } else if is_word_element(name.as_ref(), b"tcMar", word_prefixes) {
            // This leaf path handles self-closing containers. Keep genuine
            // unknown attributes raw rather than hiding them behind a default.
            for attribute in e.attributes() {
                let attribute = attribute?;
                let key = attribute.key.as_ref();
                if key != b"xmlns" && !key.starts_with(b"xmlns:") {
                    return Ok(false);
                }
            }
            pr.cell_margin = Some(CT_TblCellMar::default());
            *styles_assigned = true;
        } else if is_word_element(name.as_ref(), b"textDirection", word_prefixes)
            && let Some(val) = get_word_val_attr(e, word_prefixes)?
        {
            pr.text_direction = Some(val);
            *styles_assigned = true;
        } else {
            return Ok(false);
        }
        Ok(true)
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_role(writer, XmlWriteRole::Publication, None)
    }

    pub(crate) fn write_xml_role<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
    ) -> Result<()> {
        self.write_xml_role_in(writer, role, source_context, None)
    }

    pub(crate) fn write_xml_role_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> Result<()> {
        self.write_xml_role_observed(writer, role, source_context, emission, None)
    }

    pub(crate) fn write_xml_role_observed<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        mut styles: Option<&mut crate::styles::StylesWriterObservation<'_>>,
    ) -> Result<()> {
        if self.is_empty() {
            return Ok(());
        }

        let styles_root = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Cell,
                u8::MAX,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        let mut start = crate::text::FieldXmlStart::new("w:tcPr", emission)?;
        let prefix = if role == XmlWriteRole::Source {
            start.qualify(&[], role, source_context)?
        } else {
            "w".to_owned()
        };

        start.write(writer, false)?;

        write_cnf_style_occurrences(
            writer,
            &self.extra_xml,
            self.cnf_style.as_deref(),
            &crate::text::PropertyReplayContext {
                capture: None,
                role,
                original: source_context,
                foreign_word_namespace: None,
                emission,
            },
            &prefix,
            crate::styles::StylesLayerFamily::Cell,
            styles.as_deref_mut(),
        )?;
        write_extras_at(writer, &self.extra_xml, 1)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Cell,
                1,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref width) = self.width {
            width.write_xml_core(writer, "w:tcW", role, source_context, emission)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 2)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Cell,
                2,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(grid_span) = self.grid_span
            && grid_span > 1
        {
            let mut buf = itoa::Buffer::new();
            let mut e = crate::text::FieldXmlStart::word(&prefix, "gridSpan", emission)?;
            e.push_word(&prefix, "val", buf.format(grid_span))?;
            e.write(writer, true)?;
        }

        // Unmodelled w:hMerge is preserved at boundary 3.
        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 3)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Cell,
                3,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(h_merge) = &self.h_merge {
            let mut e = crate::text::FieldXmlStart::word(&prefix, "hMerge", emission)?;
            if !h_merge.is_empty() {
                e.push_word(&prefix, "val", h_merge.as_str())?;
            }
            e.write(writer, true)?;
        }
        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 4)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Cell,
                4,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref vm) = self.v_merge {
            let mut e = crate::text::FieldXmlStart::word(&prefix, "vMerge", emission)?;
            match vm {
                VMerge::Restart => e.push_word(&prefix, "val", "restart")?,
                VMerge::Continue => {} // empty element
            }
            e.write(writer, true)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 5)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Cell,
                5,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref borders) = self.borders
            && !borders.is_empty()
        {
            borders.write_xml_observed(
                writer,
                "w:tcBorders",
                role,
                source_context,
                emission,
                styles.as_deref_mut(),
            )?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 6)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Cell,
                6,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref shd) = self.shading {
            if role == XmlWriteRole::Source {
                shd.write_xml_in(writer, "shd", role, source_context, emission)?;
            } else {
                shd.write_xml_in(writer, "w:shd", role, source_context, emission)?;
            }
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 7)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Cell,
                7,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(no_wrap) = self.no_wrap {
            crate::run_properties::write_word_toggle(
                writer,
                "noWrap",
                no_wrap,
                role,
                source_context,
                emission,
                &[],
            )?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 8)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Cell,
                8,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref cell_margin) = self.cell_margin {
            cell_margin.write_xml_observed(writer, "w:tcMar", emission, styles.as_deref_mut())?;
        }
        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 9)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Cell,
                9,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref td) = self.text_direction {
            let mut e = crate::text::FieldXmlStart::word(&prefix, "textDirection", emission)?;
            e.push_word(&prefix, "val", td.as_str())?;
            e.write(writer, true)?;
        }

        // Unmodelled w:tcFitText is preserved at boundary 10.
        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        write_extras_at(writer, &self.extra_xml, 10)?;
        write_extras_at(writer, &self.extra_xml, 11)?;
        let styles_field = styles.as_deref_mut().map(|observer| {
            let start = observer.position.get();
            observer.layer.begin_property(
                crate::styles::StylesLayerFamily::Cell,
                11,
                0,
                start..start.saturating_add(1),
                false,
            )
        });
        if let Some(ref va) = self.v_align {
            let mut e = crate::text::FieldXmlStart::word(&prefix, "vAlign", emission)?;
            e.push_word(&prefix, "val", va.to_str())?;
            e.write(writer, true)?;
        }

        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), styles_field) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        // The remaining standard Word children occupy boundaries 12 to 17.
        for boundary in 12..=18 {
            write_extras_at(writer, &self.extra_xml, boundary)?;
        }

        if let Some(emission) = emission {
            emission.write_word_end(writer, &prefix, "tcPr")?;
        } else {
            writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:tcPr"))))?;
        }
        if let (Some(observer), Some(frame)) = (styles, styles_root) {
            observer
                .layer
                .finish_property(frame, Some(observer.position.get()), true, true);
        }
        Ok(())
    }

    #[doc(hidden)]
    pub fn is_empty(&self) -> bool {
        self.width.is_none()
            && self.grid_span.is_none()
            && self.h_merge.is_none()
            && self.v_merge.is_none()
            && self.borders.is_none()
            && self.shading.is_none()
            && self.v_align.is_none()
            && self.no_wrap.is_none()
            && self.cell_margin.is_none()
            && self.text_direction.is_none()
            && self.cnf_style.is_none()
            && self.extra_xml.is_empty()
    }
}

fn tc_pr_raw_boundary(name: &[u8], current: usize, word_prefixes: &[String]) -> (usize, usize) {
    if is_word_element(name, b"cnfStyle", word_prefixes) {
        (0, 1)
    } else if is_word_element(name, b"tcW", word_prefixes) {
        (1, 2)
    } else if is_word_element(name, b"gridSpan", word_prefixes) {
        (2, 3)
    } else if is_word_element(name, b"hMerge", word_prefixes) {
        (3, 4)
    } else if is_word_element(name, b"vMerge", word_prefixes) {
        (4, 5)
    } else if is_word_element(name, b"tcBorders", word_prefixes) {
        (5, 6)
    } else if is_word_element(name, b"shd", word_prefixes) {
        (6, 7)
    } else if is_word_element(name, b"noWrap", word_prefixes) {
        (7, 8)
    } else if is_word_element(name, b"tcMar", word_prefixes) {
        (8, 9)
    } else if is_word_element(name, b"textDirection", word_prefixes) {
        (9, 10)
    } else if is_word_element(name, b"tcFitText", word_prefixes) {
        (10, 11)
    } else if is_word_element(name, b"vAlign", word_prefixes) {
        (11, 12)
    } else if is_word_element(name, b"hideMark", word_prefixes) {
        (12, 13)
    } else if is_word_element(name, b"headers", word_prefixes) {
        (13, 14)
    } else if is_word_element(name, b"cellIns", word_prefixes) {
        (14, 15)
    } else if is_word_element(name, b"cellDel", word_prefixes) {
        (15, 16)
    } else if is_word_element(name, b"cellMerge", word_prefixes) {
        (16, 17)
    } else if is_word_element(name, b"tcPrChange", word_prefixes) {
        (17, 18)
    } else {
        (current, current)
    }
}

/// Join removed grid spans to the preceding survivor. A leading removal joins
/// the next survivor. An empty projected row contributes no cells.
#[doc(hidden)]
pub fn project_tracked_cell_spans(cells: &[(u32, bool)]) -> Option<Vec<Option<u32>>> {
    let mut result = vec![None; cells.len()];
    let mut previous = None;
    let mut leading = 0_u32;
    for (index, &(span, removed)) in cells.iter().enumerate() {
        if span == 0 {
            return None;
        }
        if removed {
            if let Some(at) = previous {
                let prior: Option<u32> = result[at];
                result[at] = Some(prior?.checked_add(span)?);
            } else {
                leading = leading.checked_add(span)?;
            }
        } else {
            result[index] = Some(span.checked_add(std::mem::take(&mut leading))?);
            previous = Some(index);
        }
    }
    Some(result)
}

fn raw_extra_has_word_revision(xml: &[u8], specs: &[(&[u8], RevisionKind, bool, bool)]) -> bool {
    let mut reader = Reader::from_reader(xml);
    let (start, empty) = match reader.read_event() {
        Ok(Event::Empty(start)) => (start, true),
        Ok(Event::Start(start)) => (start, false),
        _ => return false,
    };
    let canonical = ["w".to_owned()];
    let Ok(prefixes) = word_prefixes_at(&start, &canonical, None) else {
        return false;
    };
    let Some(&(_, _, _, empty_body_only)) =
        specs.iter().find(|(local, kind, require_author, _)| {
            is_word_element(start.name().as_ref(), local, &prefixes)
                && crate::revision::RevisionHeader::read_for_kind(
                    &start,
                    &prefixes,
                    *require_author,
                    *kind,
                )
                .is_ok()
        })
    else {
        return false;
    };
    if !empty {
        if empty_body_only {
            loop {
                match reader.read_event() {
                    Ok(Event::Text(text)) if text.as_ref().iter().all(u8::is_ascii_whitespace) => {}
                    Ok(Event::End(end)) if end.name() == start.name() => break,
                    _ => return false,
                }
            }
        } else {
            let mut depth = 1usize;
            while depth > 0 {
                match reader.read_event() {
                    Ok(Event::Start(_)) => depth += 1,
                    Ok(Event::End(end)) => {
                        depth -= 1;
                        if depth == 0 && end.name() != start.name() {
                            return false;
                        }
                    }
                    Ok(Event::Empty(_) | Event::Text(_) | Event::CData(_) | Event::Comment(_)) => {}
                    _ => return false,
                }
            }
        }
    }
    matches!(reader.read_event(), Ok(Event::Eof))
}

fn qualified_cell_revision_author(xml: &[u8], tag: &[u8], kind: RevisionKind) -> Option<String> {
    let mut reader = Reader::from_reader(xml);
    let (start, empty) = match reader.read_event() {
        Ok(Event::Empty(start)) => (start, true),
        Ok(Event::Start(start)) => (start, false),
        _ => return None,
    };
    let canonical = ["w".to_owned()];
    let prefixes = word_prefixes_at(&start, &canonical, None).ok()?;
    if !is_word_element(start.name().as_ref(), tag, &prefixes) {
        return None;
    }
    let header =
        crate::revision::RevisionHeader::read_for_kind(&start, &prefixes, true, kind).ok()?;
    if !empty {
        loop {
            match reader.read_event() {
                Ok(Event::Text(text)) if text.as_ref().iter().all(u8::is_ascii_whitespace) => {}
                Ok(Event::End(end)) if end.name() == start.name() => break,
                _ => return None,
            }
        }
    }
    matches!(reader.read_event(), Ok(Event::Eof)).then_some(header.author)
}

// ---- Table cell ----

/// Content that can appear inside a table cell.
#[derive(Debug, Clone, PartialEq)]
pub enum CellContent {
    /// A paragraph.
    Paragraph(CT_P),
    /// A nested table.
    Table(CT_Tbl),
    /// A paragraph-level content control.
    ContentControl(CT_Sdt),
}

/// `CT_Tc` — A table cell containing paragraphs and possibly nested tables.
#[derive(Debug, Clone, PartialEq)]
pub struct CT_Tc {
    pub properties: Option<CT_TcPr>,
    /// Cell content (paragraphs and nested tables).
    pub content: Vec<CellContent>,
    /// Raw XML for children we do not model, tagged with the content index they
    /// appeared before so they can be written back in place.
    pub extra_xml: Vec<(usize, Vec<u8>)>,
}

#[allow(non_snake_case)]
impl CT_Tc {
    /// Return the author of a qualified pending `<w:cellDel>` on this cell, if any.
    #[doc(hidden)]
    pub fn cell_deletion_author(&self) -> Option<String> {
        self.properties.as_ref().and_then(|properties| {
            properties
                .extra_xml
                .iter()
                .filter(|(position, _)| *position == 15)
                .find_map(|(_, xml)| {
                    qualified_cell_revision_author(xml, b"cellDel", RevisionKind::Deletion)
                })
        })
    }

    /// Return the author of a qualified pending `<w:cellIns>` on this cell, if any.
    #[doc(hidden)]
    pub fn cell_insertion_author(&self) -> Option<String> {
        self.properties.as_ref().and_then(|properties| {
            properties
                .extra_xml
                .iter()
                .filter(|(position, _)| *position == 14)
                .find_map(|(_, xml)| {
                    qualified_cell_revision_author(xml, b"cellIns", RevisionKind::Insertion)
                })
        })
    }

    /// Whether a qualified pending deletion under this cell's properties removes it.
    #[doc(hidden)]
    pub fn accepted_view_removes(&self) -> bool {
        self.cell_deletion_author().is_some()
    }

    /// Return `(v_merge, v_merge_orig)` from a `<w:cellMerge>` revision element
    /// preserved in `CT_TcPr::extra_xml` (slot 16), if present.
    #[doc(hidden)]
    pub fn cell_merge_states(&self) -> Option<(Option<VMerge>, Option<VMerge>)> {
        self.properties
            .as_ref()
            .and_then(CT_TcPr::cell_merge_states)
    }

    /// Report whether one raw cell carrier retains root attributes.
    #[doc(hidden)]
    pub fn raw_is_root_attributes(position: usize, raw: &[u8]) -> bool {
        position == ROOT_ATTRIBUTES_POSITION && is_root_attribute_record(raw)
    }

    /// Parse one namespace-complete checked tc owner before staging.
    #[doc(hidden)]
    pub fn from_xml_fragment_checked(xml: &[u8]) -> Result<Self> {
        let admitted = crate::document::admit_word_source(xml, &[], None, None)?;
        crate::text::validate_word_owner_fragment(xml, b"tc", true)?;
        let capture = admitted.body_capture().ok_or_else(|| {
            OxmlError::InvalidValue("Body raw namespace accounting state unavailable".into())
        })?;
        let mut controls = crate::document::WordParseContext {
            body_lexicals: None,
            namespace_read: None,
            cursor: Some(admitted.controls()),
            capture: Some(&capture),
        };
        let mut reader = Reader::from_reader(xml);
        loop {
            match reader.read_event()? {
                Event::Start(root) => {
                    let prefixes = word_prefixes_at(&root, &[], None)?;
                    let bindings = local_namespace_overrides(&root, &[])?;
                    let mut model = Self::from_xml_with_prefixes_and_owner_bindings_at_depth(
                        &mut reader,
                        &prefixes,
                        &bindings,
                        0,
                        Some(&root),
                        Some(&mut controls),
                    )?;
                    model.retain_root_attributes(&root, &prefixes)?;
                    capture.finish()?;
                    return Ok(model);
                }
                Event::Empty(root) => {
                    let prefixes = word_prefixes_at(&root, &[], None)?;
                    let mut model = Self::new();
                    model.retain_root_attributes(&root, &prefixes)?;
                    capture.finish()?;
                    return Ok(model);
                }
                Event::Eof => return Err(OxmlError::MissingElement("element XML tc owner".into())),
                _ => {}
            }
        }
    }

    /// Retain the actual source owner attributes in the existing raw carrier.
    pub(crate) fn retain_root_attributes(
        &mut self,
        root: &BytesStart<'_>,
        prefixes: &[String],
    ) -> Result<()> {
        if let Some(record) = capture_root_attribute_record(root, prefixes)? {
            self.extra_xml.push((ROOT_ATTRIBUTES_POSITION, record));
        }
        Ok(())
    }

    pub fn new() -> Self {
        CT_Tc {
            properties: None,
            // OOXML requires at least one paragraph per cell
            content: vec![CellContent::Paragraph(CT_P::new())],
            extra_xml: Vec::new(),
        }
    }

    /// Get all paragraphs in this cell (excludes nested tables).
    pub fn paragraphs(&self) -> Vec<&CT_P> {
        let mut paragraphs = Vec::new();
        self.collect_paragraphs(&mut paragraphs);
        paragraphs
    }

    /// Get mutable reference to paragraphs (backward compatibility).
    pub fn paragraphs_mut(&mut self) -> Vec<&mut CT_P> {
        self.content
            .iter_mut()
            .filter_map(|c| match c {
                CellContent::Paragraph(p) => Some(p),
                CellContent::Table(_) | CellContent::ContentControl(_) => None,
            })
            .collect()
    }

    pub fn text(&self) -> String {
        self.paragraphs()
            .iter()
            .map(|p| p.text())
            .collect::<Vec<_>>()
            .join("\n")
    }

    pub fn from_xml(reader: &mut Reader<&[u8]>) -> Result<Self> {
        let admitted = crate::document::admit_word_reader(
            reader,
            &["w".to_owned()],
            b"tc",
            Some(crate::namespace::W_NS),
        )?;
        let capture = admitted.body_capture().ok_or_else(|| {
            OxmlError::InvalidValue("Body raw namespace accounting state unavailable".into())
        })?;
        let mut context = crate::document::WordParseContext {
            body_lexicals: None,
            namespace_read: None,
            cursor: Some(admitted.controls()),
            capture: Some(&capture),
        };
        let parsed = Self::from_xml_with_prefixes_and_owner_bindings_at_depth(
            reader,
            &["w".to_string()],
            &[],
            0,
            None,
            Some(&mut context),
        )?;
        capture.finish()?;
        Ok(parsed)
    }

    pub(crate) fn from_xml_with_prefixes_and_owner_bindings_at_depth(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        table_depth: usize,
        root: Option<&BytesStart<'_>>,
        context: Option<&mut crate::document::WordParseContext<'_, '_>>,
    ) -> Result<Self> {
        Self::from_xml_with_prefixes_and_owner_bindings_at_depth_and_maps(
            reader,
            word_prefixes,
            owner_bindings,
            table_depth,
            root,
            context,
            None,
        )
    }

    pub(crate) fn from_xml_with_prefixes_and_owner_bindings_at_depth_and_maps(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        table_depth: usize,
        root: Option<&BytesStart<'_>>,
        mut context: Option<&mut crate::document::WordParseContext<'_, '_>>,
        destination_maps: Option<&mut crate::text::WordBlockSourceMaps>,
    ) -> Result<Self> {
        let capture = context.as_ref().and_then(|context| context.capture);
        let mut pending_maps =
            destination_maps
                .as_ref()
                .map(|maps| crate::text::WordBlockSourceMaps {
                    collect_word_texts: maps.collect_word_texts,
                    collect_properties: maps.collect_properties,
                    ..Default::default()
                });
        let mut source_maps = pending_maps.as_mut();

        let raw_owner_bindings =
            crate::text::bindings_outside_retained_root(owner_bindings, root, word_prefixes)?;
        let mut properties = None;
        let mut content = Vec::new();
        let mut extra_xml = Vec::new();
        let mut buf = Vec::new();

        loop {
            let event_start = reader.buffer_position();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if is_word_element(name.as_ref(), b"tcPr", &prefixes) {
                        let local_bindings = local_namespace_overrides(e, word_prefixes)?;
                        let property_bindings =
                            merged_owner_bindings(owner_bindings, &local_bindings);
                        properties = Some(CT_TcPr::from_xml_with_prefixes_and_owner_bindings(
                            reader,
                            &prefixes,
                            &property_bindings,
                        )?);
                    } else if is_word_element(name.as_ref(), b"p", &prefixes) {
                        let mut maps = source_maps.as_ref().map(|_| Vec::new());
                        let collect_word = source_maps
                            .as_ref()
                            .is_some_and(|maps| maps.collect_word_texts);
                        let mut word_texts = Vec::new();
                        let collect_properties = source_maps
                            .as_ref()
                            .is_some_and(|maps| maps.collect_properties);
                        let mut ordinary = Vec::new();
                        let mut nested = crate::text::WordBlockSourceMaps::default();
                        let _lexical_role = context
                            .as_ref()
                            .and_then(|context| context.body_lexicals)
                            .and_then(|lexical| lexical.descend(reader, content.len()));
                        let mut delimiters = None;
                        let observe_delimiters = context
                            .as_ref()
                            .and_then(|context| context.namespace_read)
                            .is_some_and(
                                crate::document::NamespaceReadCapture::wants_ordinary_delimiters,
                            );
                        let paragraph = CT_P::from_xml_with_read_output(
                            reader,
                            &prefixes,
                            Some(e),
                            context
                                .as_deref_mut()
                                .map(crate::document::WordParseContext::paragraph_inputs),
                            crate::text::WordParagraphReadOutput {
                                delimiters: observe_delimiters.then_some(&mut delimiters),
                                extra_maps: maps.as_mut(),
                                text_facts: collect_word.then_some(&mut word_texts),
                                ordinary: collect_properties.then_some(&mut ordinary),
                                nested_maps: collect_word.then_some(&mut nested),
                                ..Default::default()
                            },
                        )?;
                        let word_texts = collect_word.then(|| {
                            context
                                .as_deref()
                                .and_then(|context| context.cursor.as_ref())
                                .and_then(|cursor| cursor.paragraph_word_facts(reader, word_texts))
                                .map(|mut facts| {
                                    facts.nested = std::mem::take(&mut nested);
                                    facts
                                })
                        });
                        if let (Some(output), Some(maps)) = (source_maps.as_deref_mut(), maps) {
                            let mut child = nested;
                            child.paragraph(maps);
                            child.ordinary = ordinary;
                            if let Some(facts) = word_texts {
                                child.word_texts.push((Vec::new(), facts));
                            }
                            output.append(
                                crate::text::WordBlockComponent::CellContent(content.len()),
                                child,
                            );
                        }
                        if let Some(capture) =
                            context.as_ref().and_then(|context| context.namespace_read)
                        {
                            capture.paragraph(
                                reader,
                                event_start,
                                false,
                                delimiters,
                                &paragraph,
                                Some(crate::text::WordBlockComponent::CellContent(content.len())),
                            );
                        }
                        content.push(CellContent::Paragraph(paragraph));
                    } else if is_word_element(name.as_ref(), b"tbl", &prefixes) {
                        let local_bindings = local_namespace_overrides(e, word_prefixes)?;
                        let table_bindings = merged_owner_bindings(owner_bindings, &local_bindings);
                        let mut child_maps =
                            source_maps
                                .as_ref()
                                .map(|maps| crate::text::WordBlockSourceMaps {
                                    collect_word_texts: maps.collect_word_texts,
                                    collect_properties: maps.collect_properties,
                                    ..Default::default()
                                });
                        let mut table =
                            CT_Tbl::from_xml_with_prefixes_and_owner_bindings_at_depth_and_maps(
                                reader,
                                &prefixes,
                                &table_bindings,
                                table_depth.saturating_add(1),
                                Some(e),
                                context.as_deref_mut(),
                                child_maps.as_mut(),
                            )?;
                        table.retain_root_attributes(e, &prefixes)?;
                        if let (Some(output), Some(child)) =
                            (source_maps.as_deref_mut(), child_maps)
                        {
                            output.append(
                                crate::text::WordBlockComponent::CellContent(content.len()),
                                child,
                            );
                        }
                        content.push(CellContent::Table(table));
                    } else if is_word_element(name.as_ref(), b"sdt", &prefixes) {
                        let namespace = context
                            .as_deref()
                            .and_then(|context| context.namespace_read);
                        let (captured, birth) = match namespace {
                            Some(seen) => {
                                seen.capture_without_field_cursor(reader, e, event_start)?
                            }
                            None => (capture_element(reader, e)?, Ok(None)),
                        };
                        let captured_map = context
                            .as_deref()
                            .and_then(|context| context.cursor.as_ref())
                            .and_then(|facts| {
                                facts.captured_map(
                                    crate::document::CursorReadPosition::from_slice(reader),
                                    event_start..reader.buffer_position(),
                                    &captured,
                                )
                            });
                        let (raw, captured_map, suffix) =
                            crate::text::raw_with_external_bindings_and_map(
                                &captured,
                                &raw_owner_bindings,
                                None,
                                captured_map,
                                capture,
                            )?;
                        let child_read = namespace.map(|seen| seen.captured(&raw, birth, suffix));
                        let mut child_maps =
                            source_maps
                                .as_ref()
                                .map(|maps| crate::text::WordBlockSourceMaps {
                                    collect_word_texts: maps.collect_word_texts,
                                    collect_properties: maps.collect_properties,
                                    ..Default::default()
                                });
                        if let Some(sdt) = CT_Sdt::from_raw_with_reference_order(
                            &raw,
                            &prefixes,
                            SdtOwner::Cell,
                            context
                                .as_deref_mut()
                                .map(|ctx| (ctx.cursor.as_mut(), ctx.capture))
                                .unwrap_or((None, None)),
                            captured_map,
                            (child_maps.as_mut(), child_read.as_ref()),
                            None,
                        ) {
                            if let (Some(output), Some(child)) =
                                (source_maps.as_deref_mut(), child_maps)
                            {
                                output.append(
                                    crate::text::WordBlockComponent::CellContent(content.len()),
                                    child,
                                );
                            }
                            if let (Some(parent), Some(child)) = (namespace, child_read) {
                                parent.accept(
                                    child,
                                    Some(crate::text::WordBlockComponent::CellContent(
                                        content.len(),
                                    )),
                                );
                            }
                            content.push(CellContent::ContentControl(sdt));
                        } else {
                            extra_xml.push((content.len(), raw));
                        }
                    } else {
                        // Content controls (w:sdt), bookmarks and revision
                        // marks live here. Keep them verbatim rather than
                        // dropping the subtree, which used to delete every
                        // paragraph wrapped in a content control.
                        extra_xml.push((
                            content.len(),
                            crate::text::raw_with_external_bindings(
                                &capture_element(reader, e)?,
                                &raw_owner_bindings,
                            )?,
                        ));
                    }
                }
                Ok(Event::Empty(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if is_word_element(name.as_ref(), b"p", &prefixes) {
                        let paragraph = CT_P::from_empty_root(e, &prefixes)?;
                        if let Some(output) = source_maps.as_deref_mut() {
                            let mut child = crate::text::WordBlockSourceMaps::default();
                            child.paragraph(vec![None; paragraph.extra_xml.len()]);
                            if output.collect_word_texts {
                                child.word_texts.push((Vec::new(), None));
                            }
                            output.append(
                                crate::text::WordBlockComponent::CellContent(content.len()),
                                child,
                            );
                        }
                        if let Some(capture) =
                            context.as_ref().and_then(|context| context.namespace_read)
                        {
                            capture.paragraph(
                                reader,
                                event_start,
                                true,
                                None,
                                &paragraph,
                                Some(crate::text::WordBlockComponent::CellContent(content.len())),
                            );
                        }
                        content.push(CellContent::Paragraph(paragraph));
                    } else if is_word_element(name.as_ref(), b"tbl", &prefixes) {
                        content.push(CellContent::Table(CT_Tbl::new()));
                    } else if !is_word_element(name.as_ref(), b"tcPr", &prefixes) {
                        extra_xml.push((
                            content.len(),
                            crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                &raw_owner_bindings,
                            )?,
                        ));
                    }
                }
                Ok(Event::End(ref e)) if matches_local_name(e.name().as_ref(), b"tc") => {
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        if let Some(capture) = capture {
            capture.admit_namespace(0)?;
        }
        if let (Some(destination), Some(pending)) = (destination_maps, pending_maps) {
            destination.paragraphs.extend(pending.paragraphs);
            destination.word_texts.extend(pending.word_texts);
            destination.word_runs.extend(pending.word_runs);
            destination.word_raws.extend(pending.word_raws);
            destination.ordinary.extend(pending.ordinary);
        }
        Ok(CT_Tc {
            properties,
            content,
            extra_xml,
        })
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_role(writer, XmlWriteRole::Publication, None)
    }

    pub(crate) fn writer_field_roots(&self) -> Vec<&crate::text::Field> {
        let mut fields = Vec::new();
        for child in &self.content {
            fields.extend(match child {
                CellContent::Paragraph(paragraph) => paragraph.writer_field_roots(),
                CellContent::Table(table) => table.writer_field_roots(),
                CellContent::ContentControl(control) => control.writer_field_roots(),
            });
        }
        fields
    }

    pub(crate) fn write_xml_role<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
    ) -> Result<()> {
        let mut work = crate::text::WordOperationWork::model_fields(self.writer_field_roots())?;
        self.write_xml_role_in(
            writer,
            &crate::text::PropertyReplayContext {
                role,
                original: source_context,
                foreign_word_namespace: None,
                emission: None,
                capture: None,
            },
            &mut work,
            None,
        )
    }

    pub(crate) fn write_xml_role_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        replay: &crate::text::PropertyReplayContext<'_>,
        work: &mut crate::text::WordOperationWork,
        delivery: Option<&crate::document::ParagraphRootDelivery<'_>>,
    ) -> Result<()> {
        let role = replay.role;
        let source_context = replay.original;
        let emission = replay.emission;
        let _source_scope =
            (role == XmlWriteRole::Source).then(|| crate::text::root_binding_scope(0));
        crate::document::admit_word_model(crate::document::WordOwner::Cell(self))?;
        let mut start = crate::text::FieldXmlStart::new("w:tc", emission)?;
        let mut original_local = Vec::<(String, String)>::new();
        for (position, raw) in &self.extra_xml {
            if Self::raw_is_root_attributes(*position, raw)
                && let Some(local) = start.root_record(raw, None, role, Some(replay))?
            {
                for (prefix, uri) in local {
                    original_local.retain(|(known, _)| known != &prefix);
                    original_local.push((prefix, uri));
                }
            }
        }
        let (published, namespace_own) = work.start_namespace_node(
            writer,
            role,
            delivery,
            crate::document::NamespaceModelNode::Cell(self),
            None,
        );
        crate::text::push_publication_declarations(&mut start, namespace_own)?;
        let prefix = if role == XmlWriteRole::Source {
            start.qualify(&[], role, source_context)?
        } else {
            start.restore_word_binding()?;
            "w".to_owned()
        };
        let local = crate::text::raw_namespace_declarations(start.element(), None)?;
        let mut context = source_context.unwrap_or(&[]).to_vec();
        if role == XmlWriteRole::Source {
            for (name, uri) in &local {
                context.retain(|(known, _)| *known != name);
                context.push((name, uri));
            }
        } else {
            for (name, uri) in &original_local {
                context.retain(|(known, _)| *known != name);
                context.push((name.as_str(), uri.as_str()));
            }
        }
        let source_context = (role == XmlWriteRole::Source
            || source_context.is_some()
            || !original_local.is_empty())
        .then_some(context.as_slice());
        let _owner_scope = crate::text::emitted_binding_scope(start.element(), false, false)?;
        start.write(writer, false)?;

        if let Some(ref props) = self.properties {
            props.write_xml_role_in(writer, role, source_context, emission)?;
        }

        for (idx, item) in self.content.iter().enumerate() {
            write_extras_at(writer, &self.extra_xml, idx)?;
            let _node_step = delivery
                .and_then(|seen| seen.descend(crate::text::WordBlockComponent::CellContent(idx)));
            match item {
                CellContent::Paragraph(p) => p.write_xml_core_in(
                    writer,
                    None,
                    &crate::text::PropertyReplayContext {
                        role,
                        original: source_context,
                        foreign_word_namespace: None,
                        emission,
                        capture: replay.capture,
                    },
                    work,
                    delivery,
                )?,
                CellContent::Table(tbl) => tbl.write_xml_role_in(
                    writer,
                    &crate::text::PropertyReplayContext {
                        role,
                        original: source_context,
                        foreign_word_namespace: None,
                        emission,
                        capture: replay.capture,
                    },
                    work,
                    delivery,
                )?,
                CellContent::ContentControl(sdt) => sdt.write_xml_role_in(
                    writer,
                    &crate::text::PropertyReplayContext {
                        role,
                        original: source_context,
                        foreign_word_namespace: None,
                        emission,
                        capture: replay.capture,
                    },
                    work,
                    delivery,
                )?,
            }
        }
        write_extras_at(writer, &self.extra_xml, self.content.len())?;

        if let Some(emission) = emission {
            emission.write_word_end(writer, &prefix, "tc")?;
        } else {
            writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:tc"))))?;
        }
        work.finish_namespace_node(writer, published);
        Ok(())
    }

    pub(crate) fn collect_controls<'a>(&'a self, controls: &mut Vec<&'a CT_Sdt>) {
        for content in &self.content {
            match content {
                CellContent::Paragraph(paragraph) => paragraph.collect_controls(controls),
                CellContent::Table(table) => table.collect_controls(controls),
                CellContent::ContentControl(sdt) => {
                    controls.push(sdt);
                    sdt.collect_controls(SdtOwner::Cell, controls);
                }
            }
        }
    }

    pub(crate) fn collect_paragraphs<'a>(&'a self, paragraphs: &mut Vec<&'a CT_P>) {
        for content in &self.content {
            match content {
                CellContent::Paragraph(paragraph) => paragraphs.push(paragraph),
                CellContent::ContentControl(sdt) => {
                    sdt.collect_paragraphs(SdtOwner::Cell, paragraphs)
                }
                CellContent::Table(_) => {}
            }
        }
    }

    pub(crate) fn collect_tables<'a>(&'a self, tables: &mut Vec<&'a CT_Tbl>) {
        for content in &self.content {
            match content {
                CellContent::Table(table) => tables.push(table),
                CellContent::ContentControl(sdt) => sdt.collect_tables(SdtOwner::Cell, tables),
                CellContent::Paragraph(_) => {}
            }
        }
    }
}

impl Default for CT_Tc {
    fn default() -> Self {
        Self::new()
    }
}

// ---- Table row ----

/// `CT_Row` — A table row containing cells.
#[derive(Debug, Clone, PartialEq)]
pub struct CT_Row {
    /// The optional Word table-property exception for this row.
    ///
    /// Its contents affect table presentation only. The complete raw element
    /// remains the serialization source because the layout model does not
    /// interpret every table-property variant.
    pub table_property_exception: Option<Vec<u8>>,
    pub properties: Option<CT_TrPr>,
    pub cells: Vec<CT_Tc>,
    /// Raw XML for children we do not model, tagged with the cell index they
    /// appeared before so they can be written back in place. The attributes
    /// of the `w:tr` start tag, such as `w:rsidR` or `w14:paraId`, are kept in
    /// one record at position `usize::MAX`, which no cell boundary reaches.
    pub extra_xml: Vec<(usize, Vec<u8>)>,
    /// Typed cell controls at `(cell index, raw children before, control)`.
    pub content_controls: Vec<(usize, usize, CT_Sdt)>,
}

#[allow(non_snake_case)]
impl CT_Row {
    pub fn new() -> Self {
        CT_Row {
            table_property_exception: None,
            properties: None,
            cells: Vec::new(),
            extra_xml: Vec::new(),
            content_controls: Vec::new(),
        }
    }

    /// Parse the preserved row-level `w:tblPrEx` bytes into table properties
    /// for layout, keeping `table_property_exception` untouched for round-trip
    /// serialization.
    pub fn parsed_table_property_exception(&self) -> Option<CT_TblPr> {
        let raw = self.table_property_exception.as_deref()?;
        let mut reader = Reader::from_reader(raw);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) => {
                    let default_prefixes = ["w".to_owned()];
                    let prefixes = word_prefixes_at(e, &default_prefixes, None).ok()?;
                    if !is_word_element(e.name().as_ref(), b"tblPrEx", &prefixes) {
                        return None;
                    }
                    let parsed = CT_TblPr::from_xml_with_end_tag(
                        &mut reader,
                        &prefixes,
                        &[],
                        None,
                        None,
                        b"tblPrEx",
                    )
                    .ok()?;
                    return (parsed != CT_TblPr::default()).then_some(parsed);
                }
                Ok(Event::Empty(_) | Event::Eof) => return None,
                Err(_) => return None,
                _ => {}
            }
            buf.clear();
        }
    }

    /// Whether the preserved row-level `w:tblPrEx` carries a tracked
    /// `w:tblPrExChange` child element.
    pub fn has_tbl_pr_ex_change(&self) -> bool {
        let Some(raw) = self.table_property_exception.as_deref() else {
            return false;
        };
        let mut reader = Reader::from_reader(raw);
        let mut buf = Vec::new();
        let mut root_prefixes: Option<Vec<String>> = None;
        let mut depth = 0usize;
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) => {
                    if depth == 0 {
                        let default_prefixes = ["w".to_owned()];
                        let Ok(prefixes) = word_prefixes_at(e, &default_prefixes, None) else {
                            return false;
                        };
                        if !is_word_element(e.name().as_ref(), b"tblPrEx", &prefixes) {
                            return false;
                        }
                        root_prefixes = Some(prefixes.into_owned());
                    } else if depth == 1
                        && let Some(ref base) = root_prefixes
                    {
                        let Ok(prefixes) = word_prefixes_at(e, base, None) else {
                            return false;
                        };
                        if is_word_element(e.name().as_ref(), b"tblPrExChange", &prefixes) {
                            return true;
                        }
                    }
                    depth += 1;
                }
                Ok(Event::Empty(ref e)) => {
                    if depth == 1
                        && let Some(ref base) = root_prefixes
                    {
                        let Ok(prefixes) = word_prefixes_at(e, base, None) else {
                            return false;
                        };
                        if is_word_element(e.name().as_ref(), b"tblPrExChange", &prefixes) {
                            return true;
                        }
                    } else if depth == 0 {
                        return false;
                    }
                }
                Ok(Event::End(_)) => {
                    depth = depth.saturating_sub(1);
                    if depth == 0 {
                        return false;
                    }
                }
                Ok(Event::Eof) | Err(_) => return false,
                _ => {}
            }
            buf.clear();
        }
    }

    /// Whether accepting every tracked change removes this row, which is the
    /// row rule of `Document::accept_all`: its `w:trPr` carries a `w:del`
    /// marker, or a `w:moveFrom` marker with an id and an author kept as
    /// preserved XML ([`CT_TrPr::moved_away`]).
    #[doc(hidden)]
    pub fn accepted_view_removes(&self) -> bool {
        self.properties.as_ref().is_some_and(|properties| {
            properties.moved_away
                || properties
                    .revision_markers
                    .iter()
                    .any(|marker| marker.kind() == RevisionKind::Deletion)
        }) || self.all_owned_cells_removed()
    }

    fn all_owned_cells_removed(&self) -> bool {
        if self.cells.iter().any(|cell| !cell.accepted_view_removes()) {
            return false;
        }
        let mut any_cell = !self.cells.is_empty();
        let mut controls = self
            .content_controls
            .iter()
            .map(|(_, _, control)| control)
            .collect::<Vec<_>>();
        while let Some(control) = controls.pop() {
            for item in &control.content {
                match item {
                    crate::content_control::SdtContent::Cell(cell) => {
                        if !cell.accepted_view_removes() {
                            return false;
                        }
                        any_cell = true;
                    }
                    crate::content_control::SdtContent::ContentControl(nested) => {
                        controls.push(nested)
                    }
                    _ => {}
                }
            }
        }
        any_cell
    }

    /// Report whether one raw row carrier retains root attributes.
    #[doc(hidden)]
    pub fn raw_is_root_attributes(position: usize, raw: &[u8]) -> bool {
        position == ROOT_ATTRIBUTES_POSITION && is_root_attribute_record(raw)
    }

    pub(crate) fn from_empty_root(root: &BytesStart<'_>, word_prefixes: &[String]) -> Result<Self> {
        let mut row = Self::new();
        if let Some(record) = capture_root_attribute_record(root, word_prefixes)? {
            row.extra_xml.push((ROOT_ATTRIBUTES_POSITION, record));
        }
        Ok(row)
    }

    pub fn from_xml(reader: &mut Reader<&[u8]>) -> Result<Self> {
        let admitted = crate::document::admit_word_reader(
            reader,
            &["w".to_owned()],
            b"tr",
            Some(crate::namespace::W_NS),
        )?;
        let capture = admitted.body_capture().ok_or_else(|| {
            OxmlError::InvalidValue("Body raw namespace accounting state unavailable".into())
        })?;
        let mut context = crate::document::WordParseContext {
            body_lexicals: None,
            namespace_read: None,
            cursor: Some(admitted.controls()),
            capture: Some(&capture),
        };
        let parsed = Self::from_xml_with_prefixes_and_owner_bindings_at_depth(
            reader,
            &["w".to_string()],
            &[],
            0,
            None,
            Some(&mut context),
        )?;
        capture.finish()?;
        Ok(parsed)
    }

    pub(crate) fn from_xml_with_prefixes_and_owner_bindings_at_depth(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        table_depth: usize,
        root: Option<&BytesStart<'_>>,
        context: Option<&mut crate::document::WordParseContext<'_, '_>>,
    ) -> Result<Self> {
        Self::from_xml_with_prefixes_and_owner_bindings_at_depth_and_maps(
            reader,
            word_prefixes,
            owner_bindings,
            table_depth,
            root,
            context,
            None,
        )
    }

    pub(crate) fn from_xml_with_prefixes_and_owner_bindings_at_depth_and_maps(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        table_depth: usize,
        root: Option<&BytesStart<'_>>,
        mut context: Option<&mut crate::document::WordParseContext<'_, '_>>,
        destination_maps: Option<&mut crate::text::WordBlockSourceMaps>,
    ) -> Result<Self> {
        let capture = context.as_ref().and_then(|context| context.capture);
        let mut pending_maps =
            destination_maps
                .as_ref()
                .map(|maps| crate::text::WordBlockSourceMaps {
                    collect_word_texts: maps.collect_word_texts,
                    collect_properties: maps.collect_properties,
                    ..Default::default()
                });
        let mut source_maps = pending_maps.as_mut();

        let mut table_property_exception = None;
        let mut properties = None;
        let mut cells = Vec::new();
        let mut extra_xml = Vec::new();
        let mut content_controls = Vec::new();
        let mut buf = Vec::new();

        loop {
            let event_start = reader.buffer_position();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if is_word_element(name.as_ref(), b"tblPrEx", &prefixes)
                        && table_property_exception.is_none()
                    {
                        table_property_exception = Some(crate::text::raw_with_external_bindings(
                            &capture_element(reader, e)?,
                            owner_bindings,
                        )?);
                    } else if is_word_element(name.as_ref(), b"trPr", &prefixes) {
                        let local_bindings = local_namespace_overrides(e, word_prefixes)?;
                        let property_bindings =
                            merged_owner_bindings(owner_bindings, &local_bindings);
                        properties = Some(CT_TrPr::from_xml_with_prefixes_and_owner_bindings(
                            reader,
                            &prefixes,
                            &property_bindings,
                        )?);
                    } else if is_word_element(name.as_ref(), b"tc", &prefixes) {
                        let local_bindings = local_namespace_overrides(e, word_prefixes)?;
                        let cell_bindings = merged_owner_bindings(owner_bindings, &local_bindings);
                        let mut child_maps =
                            source_maps
                                .as_ref()
                                .map(|maps| crate::text::WordBlockSourceMaps {
                                    collect_word_texts: maps.collect_word_texts,
                                    collect_properties: maps.collect_properties,
                                    ..Default::default()
                                });
                        let namespace = context.as_ref().and_then(|context| context.namespace_read);
                        let first_root =
                            namespace.map(crate::document::NamespaceReadCapture::root_count);
                        let _lexical_role = context
                            .as_ref()
                            .and_then(|context| context.body_lexicals)
                            .and_then(|lexical| lexical.descend(reader, cells.len()));
                        let mut cell =
                            CT_Tc::from_xml_with_prefixes_and_owner_bindings_at_depth_and_maps(
                                reader,
                                &prefixes,
                                &cell_bindings,
                                table_depth,
                                Some(e),
                                context.as_deref_mut(),
                                child_maps.as_mut(),
                            )?;
                        cell.retain_root_attributes(e, &prefixes)?;
                        if let (Some(output), Some(child)) =
                            (source_maps.as_deref_mut(), child_maps)
                        {
                            output.append(
                                crate::text::WordBlockComponent::RowCell(cells.len()),
                                child,
                            );
                        }
                        if let (Some(capture), Some(first)) = (namespace, first_root) {
                            capture.enclose(
                                first,
                                crate::text::WordBlockComponent::RowCell(cells.len()),
                            );
                        }
                        cells.push(cell);
                    } else if is_word_element(name.as_ref(), b"sdt", &prefixes) {
                        let captured = capture_element(reader, e)?;
                        let captured_map = context
                            .as_deref()
                            .and_then(|context| context.cursor.as_ref())
                            .and_then(|facts| {
                                facts.captured_map(
                                    crate::document::CursorReadPosition::from_slice(reader),
                                    event_start..reader.buffer_position(),
                                    &captured,
                                )
                            });
                        let (raw, captured_map, _) =
                            crate::text::raw_with_external_bindings_and_map(
                                &captured,
                                owner_bindings,
                                None,
                                captured_map,
                                capture,
                            )?;
                        let mut child_maps =
                            source_maps
                                .as_ref()
                                .map(|maps| crate::text::WordBlockSourceMaps {
                                    collect_word_texts: maps.collect_word_texts,
                                    collect_properties: maps.collect_properties,
                                    ..Default::default()
                                });
                        if let Some(sdt) = CT_Sdt::from_raw_with_mapped_context_and_maps(
                            &raw,
                            &prefixes,
                            SdtOwner::Row,
                            context.as_deref_mut(),
                            captured_map,
                            child_maps.as_mut(),
                        ) {
                            if let (Some(output), Some(child)) =
                                (source_maps.as_deref_mut(), child_maps)
                            {
                                output.append(
                                    crate::text::WordBlockComponent::RowControl(
                                        content_controls.len(),
                                    ),
                                    child,
                                );
                            }
                            let raw_before = extra_xml
                                .iter()
                                .filter(|(at, _)| *at == cells.len())
                                .count();
                            content_controls.push((cells.len(), raw_before, sdt));
                        } else {
                            extra_xml.push((cells.len(), raw));
                        }
                    } else {
                        // A cell wrapped in a content control used to be
                        // dropped here, leaving a row with no cells at all.
                        extra_xml.push((
                            cells.len(),
                            crate::text::raw_with_external_bindings(
                                &capture_element(reader, e)?,
                                owner_bindings,
                            )?,
                        ));
                    }
                }
                Ok(Event::Empty(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if is_word_element(name.as_ref(), b"tblPrEx", &prefixes)
                        && table_property_exception.is_none()
                    {
                        table_property_exception = Some(crate::text::raw_with_external_bindings(
                            &capture_empty_element(e)?,
                            owner_bindings,
                        )?);
                    } else if is_word_element(name.as_ref(), b"tc", &prefixes) {
                        let mut cell = CT_Tc::new();
                        cell.retain_root_attributes(e, &prefixes)?;
                        if let Some(output) = source_maps.as_deref_mut() {
                            // CT_Tc::new creates this one empty paragraph. It
                            // has no physical paragraph or raw extra origins.
                            output.paragraphs.push((
                                vec![
                                    crate::text::WordBlockComponent::RowCell(cells.len()),
                                    crate::text::WordBlockComponent::CellContent(0),
                                ],
                                Vec::new(),
                            ));
                            if output.collect_word_texts {
                                output.word_texts.push((
                                    vec![
                                        crate::text::WordBlockComponent::RowCell(cells.len()),
                                        crate::text::WordBlockComponent::CellContent(0),
                                    ],
                                    None,
                                ));
                            }
                        }
                        cells.push(cell);
                    } else if !is_word_element(name.as_ref(), b"trPr", &prefixes) {
                        extra_xml.push((
                            cells.len(),
                            crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                owner_bindings,
                            )?,
                        ));
                    }
                }
                Ok(Event::End(ref e)) if matches_local_name(e.name().as_ref(), b"tr") => {
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        if let Some(record) = root
            .map(|root| capture_root_attribute_record(root, word_prefixes))
            .transpose()?
            .flatten()
        {
            extra_xml.push((ROOT_ATTRIBUTES_POSITION, record));
        }

        if let Some(capture) = capture {
            capture.admit_namespace(0)?;
        }
        if let (Some(destination), Some(pending)) = (destination_maps, pending_maps) {
            destination.paragraphs.extend(pending.paragraphs);
            destination.word_texts.extend(pending.word_texts);
            destination.word_runs.extend(pending.word_runs);
            destination.word_raws.extend(pending.word_raws);
            destination.ordinary.extend(pending.ordinary);
        }
        Ok(CT_Row {
            table_property_exception,
            properties,
            cells,
            extra_xml,
            content_controls,
        })
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_role(writer, XmlWriteRole::Publication, None)
    }

    pub(crate) fn writer_field_roots(&self) -> Vec<&crate::text::Field> {
        let mut fields = Vec::new();
        for cell in &self.cells {
            fields.extend(cell.writer_field_roots());
        }
        for (_, _, control) in &self.content_controls {
            fields.extend(control.writer_field_roots());
        }
        fields
    }

    pub(crate) fn write_xml_role<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
    ) -> Result<()> {
        let mut work = crate::text::WordOperationWork::model_fields(self.writer_field_roots())?;
        self.write_xml_role_in(
            writer,
            &crate::text::PropertyReplayContext {
                role,
                original: source_context,
                foreign_word_namespace: None,
                emission: None,
                capture: None,
            },
            &mut work,
            None,
        )
    }

    pub(crate) fn write_xml_role_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        replay: &crate::text::PropertyReplayContext<'_>,
        work: &mut crate::text::WordOperationWork,
        delivery: Option<&crate::document::ParagraphRootDelivery<'_>>,
    ) -> Result<()> {
        let role = replay.role;
        let source_context = replay.original;
        let emission = replay.emission;
        let _source_scope =
            (role == XmlWriteRole::Source).then(|| crate::text::root_binding_scope(0));
        crate::document::admit_word_model(crate::document::WordOwner::Row(self))?;
        let mut start = crate::text::FieldXmlStart::new("w:tr", emission)?;
        let mut original_local = Vec::<(String, String)>::new();
        for (position, raw) in &self.extra_xml {
            if Self::raw_is_root_attributes(*position, raw)
                && let Some(local) = start.root_record(raw, None, role, Some(replay))?
            {
                for (prefix, uri) in local {
                    original_local.retain(|(known, _)| known != &prefix);
                    original_local.push((prefix, uri));
                }
            }
        }
        let prefix = if role == XmlWriteRole::Source {
            start.qualify(&[], role, source_context)?
        } else {
            start.restore_word_binding()?;
            "w".to_owned()
        };
        let local = crate::text::raw_namespace_declarations(start.element(), None)?;
        let mut context = source_context.unwrap_or(&[]).to_vec();
        if role == XmlWriteRole::Source {
            for (name, uri) in &local {
                context.retain(|(known, _)| *known != name);
                context.push((name, uri));
            }
        } else {
            for (name, uri) in &original_local {
                context.retain(|(known, _)| *known != name);
                context.push((name.as_str(), uri.as_str()));
            }
        }
        let source_context = (role == XmlWriteRole::Source
            || source_context.is_some()
            || !original_local.is_empty())
        .then_some(context.as_slice());
        let _owner_scope = crate::text::emitted_binding_scope(start.element(), false, false)?;
        start.write(writer, false)?;

        if let Some(raw) = &self.table_property_exception {
            writer.get_mut().write_all(raw)?;
        }

        if let Some(ref props) = self.properties {
            props.write_xml_role_in(writer, role, source_context, emission)?;
        }

        for (idx, cell) in self.cells.iter().enumerate() {
            write_boundary(
                writer,
                &self.extra_xml,
                &self.content_controls,
                idx,
                &crate::text::PropertyReplayContext {
                    original: source_context,
                    ..*replay
                },
                delivery,
                crate::text::WordBlockComponent::RowControl,
                work,
            )?;
            let _node_step = delivery
                .and_then(|seen| seen.descend(crate::text::WordBlockComponent::RowCell(idx)));
            cell.write_xml_role_in(
                writer,
                &crate::text::PropertyReplayContext {
                    role,
                    original: source_context,
                    foreign_word_namespace: None,
                    emission,
                    capture: replay.capture,
                },
                work,
                delivery,
            )?;
        }
        write_boundary(
            writer,
            &self.extra_xml,
            &self.content_controls,
            self.cells.len(),
            &crate::text::PropertyReplayContext {
                original: source_context,
                ..*replay
            },
            delivery,
            crate::text::WordBlockComponent::RowControl,
            work,
        )?;

        if let Some(emission) = emission {
            emission.write_word_end(writer, &prefix, "tr")?;
        } else {
            writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:tr"))))?;
        }
        Ok(())
    }

    /// Return direct and content-control-wrapped cells in document order.
    pub fn cells(&self) -> Vec<&CT_Tc> {
        let mut cells = Vec::new();
        self.collect_cells(&mut cells);
        cells
    }

    pub(crate) fn collect_cells<'a>(&'a self, cells: &mut Vec<&'a CT_Tc>) {
        for index in 0..=self.cells.len() {
            for (_, _, sdt) in self
                .content_controls
                .iter()
                .filter(|(at, _, _)| *at == index)
            {
                sdt.collect_cells(SdtOwner::Row, cells);
            }
            if let Some(cell) = self.cells.get(index) {
                cells.push(cell);
            }
        }
    }

    pub(crate) fn collect_controls<'a>(&'a self, controls: &mut Vec<&'a CT_Sdt>) {
        for index in 0..=self.cells.len() {
            for (_, _, sdt) in self
                .content_controls
                .iter()
                .filter(|(at, _, _)| *at == index)
            {
                controls.push(sdt);
                sdt.collect_controls(SdtOwner::Row, controls);
            }
            if let Some(cell) = self.cells.get(index) {
                cell.collect_controls(controls);
            }
        }
    }

    pub(crate) fn collect_paragraphs<'a>(&'a self, paragraphs: &mut Vec<&'a CT_P>) {
        for index in 0..=self.cells.len() {
            for (_, _, sdt) in self
                .content_controls
                .iter()
                .filter(|(at, _, _)| *at == index)
            {
                sdt.collect_paragraphs(SdtOwner::Row, paragraphs);
            }
            if let Some(cell) = self.cells.get(index) {
                cell.collect_paragraphs(paragraphs);
            }
        }
    }
}

impl Default for CT_Row {
    fn default() -> Self {
        Self::new()
    }
}

// ---- Table ----

/// `CT_Tbl` — A table element containing rows.
#[derive(Debug, Clone, PartialEq)]
pub struct CT_Tbl {
    pub properties: Option<CT_TblPr>,
    pub grid: Option<CT_TblGrid>,
    pub rows: Vec<CT_Row>,
    /// Raw XML for children we do not model, tagged with the row index they
    /// appeared before so they can be written back in place.
    pub extra_xml: Vec<(usize, Vec<u8>)>,
    /// Typed row controls at `(row index, raw children before, control)`.
    pub content_controls: Vec<(usize, usize, CT_Sdt)>,
}

#[allow(non_snake_case)]
impl CT_Tbl {
    /// Whether this table carries tracked table-level or grid-level revisions
    /// (`w:tblPrChange` or `w:tblGridChange`).
    pub fn has_tracked_revision(&self) -> bool {
        self.properties
            .as_ref()
            .is_some_and(|properties| properties.change.is_some())
            || self.grid.as_ref().is_some_and(|grid| {
                grid.grid_change_xml.as_deref().is_some_and(|raw| {
                    raw_extra_has_word_revision(
                        raw,
                        &[(
                            b"tblGridChange",
                            RevisionKind::TablePropertyChange,
                            false,
                            false,
                        )],
                    )
                })
            })
    }

    /// Parse one namespace-complete checked tbl owner before staging.
    #[doc(hidden)]
    pub fn from_xml_fragment_checked(xml: &[u8]) -> Result<Self> {
        Self::from_xml_fragment_checked_with_work(xml, None)
    }

    #[doc(hidden)]
    pub fn from_xml_fragment_checked_with_work(
        xml: &[u8],
        parent: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> Result<Self> {
        let admitted = crate::document::admit_word_source(xml, &[], None, None)?;
        let owned = if parent.is_none() {
            admitted.body_capture()
        } else {
            None
        };
        let capture = parent.or(owned.as_ref()).ok_or_else(|| {
            OxmlError::InvalidValue("Body raw namespace accounting state unavailable".into())
        })?;
        let mut controls = crate::document::WordParseContext {
            body_lexicals: None,
            namespace_read: None,
            cursor: Some(admitted.controls()),
            capture: Some(capture),
        };
        let table = Self::from_xml_fragment_checked_in(xml, &mut controls, None)?;
        if let Some(work) = owned {
            work.finish()?;
        } else {
            capture.check_refusal()?;
        }
        Ok(table)
    }

    pub(crate) fn from_xml_fragment_checked_in(
        xml: &[u8],
        controls: &mut crate::document::WordParseContext<'_, '_>,
        mut maps: Option<&mut crate::text::WordBlockSourceMaps>,
    ) -> Result<Self> {
        #[cfg(test)]
        CHECKED_TABLE_READS.with(|count| count.set(count.get() + 1));
        crate::text::validate_word_owner_fragment(xml, b"tbl", true)?;
        let mut reader = Reader::from_reader(xml);
        loop {
            match reader.read_event()? {
                Event::Start(root) => {
                    let prefixes = word_prefixes_at(&root, &[], None)?;
                    let bindings = local_namespace_overrides(&root, &[])?;
                    let mut model =
                        Self::from_xml_with_prefixes_and_owner_bindings_at_depth_and_maps(
                            &mut reader,
                            &prefixes,
                            &bindings,
                            0,
                            Some(&root),
                            Some(&mut *controls),
                            maps.as_deref_mut(),
                        )?;
                    model.retain_root_attributes(&root, &prefixes)?;
                    return Ok(model);
                }
                Event::Empty(root) => {
                    let prefixes = word_prefixes_at(&root, &[], None)?;
                    let mut model = Self::new();
                    model.retain_root_attributes(&root, &prefixes)?;
                    return Ok(model);
                }
                Event::Eof => {
                    return Err(OxmlError::MissingElement("element XML tbl owner".into()));
                }
                _ => {}
            }
        }
    }

    /// Retain the actual source owner attributes in the existing raw carrier.
    pub(crate) fn retain_root_attributes(
        &mut self,
        root: &BytesStart<'_>,
        prefixes: &[String],
    ) -> Result<()> {
        if let Some(record) = capture_root_attribute_record(root, prefixes)? {
            self.extra_xml.push((ROOT_ATTRIBUTES_POSITION, record));
        }
        Ok(())
    }

    pub fn new() -> Self {
        CT_Tbl {
            properties: None,
            grid: None,
            rows: Vec::new(),
            extra_xml: Vec::new(),
            content_controls: Vec::new(),
        }
    }

    /// Whether accepting every tracked change removes this whole table, as
    /// `Document::accept_all` does: it has a row, and every row it owns, rows
    /// inside its row-level content controls included, is removed by
    /// [`CT_Row::accepted_view_removes`]. Rows of nested tables do not count.
    #[doc(hidden)]
    pub fn accepted_view_removes(&self) -> bool {
        fn control_rows<'a>(control: &'a CT_Sdt, rows: &mut Vec<&'a CT_Row>) {
            for content in &control.content {
                match content {
                    SdtContent::Row(row) => rows.push(row),
                    SdtContent::ContentControl(nested) => control_rows(nested, rows),
                    _ => {}
                }
            }
        }
        let mut rows = self.rows.iter().collect::<Vec<_>>();
        for (_, _, control) in &self.content_controls {
            control_rows(control, &mut rows);
        }
        !rows.is_empty() && rows.iter().all(|row| row.accepted_view_removes())
    }

    pub fn from_xml(reader: &mut Reader<&[u8]>) -> Result<Self> {
        let admitted = crate::document::admit_word_reader(
            reader,
            &["w".to_owned()],
            b"tbl",
            Some(crate::namespace::W_NS),
        )?;
        let capture = admitted.body_capture().ok_or_else(|| {
            OxmlError::InvalidValue("Body raw namespace accounting state unavailable".into())
        })?;
        let mut context = crate::document::WordParseContext {
            body_lexicals: None,
            namespace_read: None,
            cursor: Some(admitted.controls()),
            capture: Some(&capture),
        };
        let parsed = Self::from_xml_with_prefixes_and_owner_bindings_at_depth(
            reader,
            &["w".to_string()],
            &[],
            0,
            None,
            Some(&mut context),
        )?;
        capture.finish()?;
        Ok(parsed)
    }

    #[cfg(test)]
    pub(crate) fn from_xml_with_prefixes(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
    ) -> Result<Self> {
        Self::from_xml_with_prefixes_and_owner_bindings(reader, word_prefixes, &[])
    }

    #[cfg(test)]
    pub(crate) fn from_xml_with_prefixes_and_owner_bindings(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
    ) -> Result<Self> {
        Self::from_xml_with_prefixes_and_owner_bindings_at_depth(
            reader,
            word_prefixes,
            owner_bindings,
            0,
            None,
            None,
        )
    }

    pub(crate) fn from_xml_with_prefixes_and_owner_bindings_at_depth(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        table_depth: usize,
        root: Option<&BytesStart<'_>>,
        context: Option<&mut crate::document::WordParseContext<'_, '_>>,
    ) -> Result<Self> {
        Self::from_xml_with_prefixes_and_owner_bindings_at_depth_and_maps(
            reader,
            word_prefixes,
            owner_bindings,
            table_depth,
            root,
            context,
            None,
        )
    }

    pub(crate) fn from_xml_with_prefixes_and_owner_bindings_at_depth_and_maps(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
        owner_bindings: &[(String, String)],
        table_depth: usize,
        root: Option<&BytesStart<'_>>,
        mut context: Option<&mut crate::document::WordParseContext<'_, '_>>,
        destination_maps: Option<&mut crate::text::WordBlockSourceMaps>,
    ) -> Result<Self> {
        let capture = context.as_ref().and_then(|context| context.capture);
        let mut pending_maps =
            destination_maps
                .as_ref()
                .map(|maps| crate::text::WordBlockSourceMaps {
                    collect_word_texts: maps.collect_word_texts,
                    collect_properties: maps.collect_properties,
                    ..Default::default()
                });
        let mut source_maps = pending_maps.as_mut();

        let raw_owner_bindings =
            crate::text::bindings_outside_retained_root(owner_bindings, root, word_prefixes)?;
        if table_depth >= MAX_RECOGNIZED_TABLE_NESTING {
            return Err(OxmlError::InvalidValue(
                "recognized model nesting exceeds table limit".to_owned(),
            ));
        }
        let mut properties = None;
        let mut grid = None;
        let mut rows = Vec::new();
        let mut extra_xml = Vec::new();
        let mut content_controls = Vec::new();
        let mut buf = Vec::new();

        loop {
            let event_start = reader.buffer_position();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if is_word_element(name.as_ref(), b"tblPr", &prefixes) {
                        let local_bindings = local_namespace_overrides(e, word_prefixes)?;
                        let property_bindings =
                            merged_owner_bindings(owner_bindings, &local_bindings);
                        properties = Some(CT_TblPr::from_xml_with_prefixes_and_owner_bindings(
                            reader,
                            &prefixes,
                            &property_bindings,
                        )?);
                    } else if is_word_element(name.as_ref(), b"tblGrid", &prefixes) {
                        grid = Some(CT_TblGrid::from_xml_with_prefixes(reader, &prefixes)?);
                    } else if is_word_element(name.as_ref(), b"tr", &prefixes) {
                        let local_bindings = local_namespace_overrides(e, word_prefixes)?;
                        let row_bindings = merged_owner_bindings(owner_bindings, &local_bindings);
                        let mut child_maps =
                            source_maps
                                .as_ref()
                                .map(|maps| crate::text::WordBlockSourceMaps {
                                    collect_word_texts: maps.collect_word_texts,
                                    collect_properties: maps.collect_properties,
                                    ..Default::default()
                                });
                        let namespace = context.as_ref().and_then(|context| context.namespace_read);
                        let first_root =
                            namespace.map(crate::document::NamespaceReadCapture::root_count);
                        let _lexical_role = context
                            .as_ref()
                            .and_then(|context| context.body_lexicals)
                            .and_then(|lexical| lexical.descend(reader, rows.len()));
                        let row =
                            CT_Row::from_xml_with_prefixes_and_owner_bindings_at_depth_and_maps(
                                reader,
                                &prefixes,
                                &row_bindings,
                                table_depth,
                                Some(e),
                                context.as_deref_mut(),
                                child_maps.as_mut(),
                            )?;
                        if let (Some(output), Some(child)) =
                            (source_maps.as_deref_mut(), child_maps)
                        {
                            output.append(
                                crate::text::WordBlockComponent::TableRow(rows.len()),
                                child,
                            );
                        }
                        if let (Some(capture), Some(first)) = (namespace, first_root) {
                            capture.enclose(
                                first,
                                crate::text::WordBlockComponent::TableRow(rows.len()),
                            );
                        }
                        rows.push(row);
                    } else if is_word_element(name.as_ref(), b"sdt", &prefixes) {
                        let captured = capture_element(reader, e)?;
                        let captured_map = context
                            .as_deref()
                            .and_then(|context| context.cursor.as_ref())
                            .and_then(|facts| {
                                facts.captured_map(
                                    crate::document::CursorReadPosition::from_slice(reader),
                                    event_start..reader.buffer_position(),
                                    &captured,
                                )
                            });
                        let (raw, captured_map, _) =
                            crate::text::raw_with_external_bindings_and_map(
                                &captured,
                                &raw_owner_bindings,
                                None,
                                captured_map,
                                capture,
                            )?;
                        let mut child_maps =
                            source_maps
                                .as_ref()
                                .map(|maps| crate::text::WordBlockSourceMaps {
                                    collect_word_texts: maps.collect_word_texts,
                                    collect_properties: maps.collect_properties,
                                    ..Default::default()
                                });
                        if let Some(sdt) = CT_Sdt::from_raw_with_mapped_context_and_maps(
                            &raw,
                            &prefixes,
                            SdtOwner::Table,
                            context.as_deref_mut(),
                            captured_map,
                            child_maps.as_mut(),
                        ) {
                            if let (Some(output), Some(child)) =
                                (source_maps.as_deref_mut(), child_maps)
                            {
                                output.append(
                                    crate::text::WordBlockComponent::TableControl(
                                        content_controls.len(),
                                    ),
                                    child,
                                );
                            }
                            let raw_before =
                                extra_xml.iter().filter(|(at, _)| *at == rows.len()).count();
                            content_controls.push((rows.len(), raw_before, sdt));
                        } else {
                            extra_xml.push((rows.len(), raw));
                        }
                    } else if matches_local_name(name.as_ref(), b"tblGrid") {
                        let raw = capture_element(reader, e)?;
                        let raw_bindings = merged_owner_bindings(
                            owner_bindings,
                            &preserved_table_raw_bindings(&prefixes),
                        );
                        extra_xml.push((
                            rows.len(),
                            crate::text::raw_with_external_bindings(&raw, &raw_bindings)?,
                        ));
                    } else {
                        // Rows wrapped in a content control used to be dropped
                        // here, which silently deleted whole tables.
                        extra_xml.push((
                            rows.len(),
                            crate::text::raw_with_external_bindings(
                                &capture_element(reader, e)?,
                                &raw_owner_bindings,
                            )?,
                        ));
                    }
                }
                Ok(Event::Empty(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    // tblPr and tblGrid have fixed positions ahead of the rows,
                    // so a self-closing one must not be re-emitted from here.
                    if is_word_element(name.as_ref(), b"tblPr", &prefixes) {
                        properties = Some(CT_TblPr::default());
                    } else if is_word_element(name.as_ref(), b"tblGrid", &prefixes) {
                        grid = Some(CT_TblGrid::default());
                    } else if is_word_element(name.as_ref(), b"tr", &prefixes) {
                        rows.push(CT_Row::from_empty_root(e, &prefixes)?);
                    } else if matches_local_name(name.as_ref(), b"tblGrid") {
                        let raw = capture_empty_element(e)?;
                        let raw_bindings = merged_owner_bindings(
                            owner_bindings,
                            &preserved_table_raw_bindings(&prefixes),
                        );
                        extra_xml.push((
                            rows.len(),
                            crate::text::raw_with_external_bindings(&raw, &raw_bindings)?,
                        ));
                    } else if !is_word_element(name.as_ref(), b"tblPr", &prefixes) {
                        extra_xml.push((
                            rows.len(),
                            crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                &raw_owner_bindings,
                            )?,
                        ));
                    }
                }
                Ok(Event::End(ref e)) if matches_local_name(e.name().as_ref(), b"tbl") => {
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        if let Some(capture) = capture {
            capture.admit_namespace(0)?;
        }
        if let (Some(destination), Some(pending)) = (destination_maps, pending_maps) {
            destination.paragraphs.extend(pending.paragraphs);
            destination.word_texts.extend(pending.word_texts);
            destination.word_runs.extend(pending.word_runs);
            destination.word_raws.extend(pending.word_raws);
            destination.ordinary.extend(pending.ordinary);
        }
        Ok(CT_Tbl {
            properties,
            grid,
            rows,
            extra_xml,
            content_controls,
        })
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_role(writer, XmlWriteRole::Publication, None)
    }

    pub(crate) fn writer_field_roots(&self) -> Vec<&crate::text::Field> {
        let mut fields = Vec::new();
        for row in &self.rows {
            fields.extend(row.writer_field_roots());
        }
        for (_, _, control) in &self.content_controls {
            fields.extend(control.writer_field_roots());
        }
        fields
    }

    pub(crate) fn write_xml_role<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
    ) -> Result<()> {
        let mut work = crate::text::WordOperationWork::model_fields(self.writer_field_roots())?;
        self.write_xml_role_in(
            writer,
            &crate::text::PropertyReplayContext {
                role,
                original: source_context,
                foreign_word_namespace: None,
                emission: None,
                capture: None,
            },
            &mut work,
            None,
        )
    }

    pub(crate) fn write_xml_role_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        replay: &crate::text::PropertyReplayContext<'_>,
        work: &mut crate::text::WordOperationWork,
        delivery: Option<&crate::document::ParagraphRootDelivery<'_>>,
    ) -> Result<()> {
        let role = replay.role;
        let source_context = replay.original;
        let emission = replay.emission;
        let _source_scope =
            (role == XmlWriteRole::Source).then(|| crate::text::root_binding_scope(0));
        crate::document::admit_word_model(crate::document::WordOwner::Table(self))?;
        let mut start = crate::text::FieldXmlStart::new("w:tbl", emission)?;
        let mut original_local = Vec::<(String, String)>::new();
        for (position, raw) in &self.extra_xml {
            if *position == ROOT_ATTRIBUTES_POSITION
                && is_root_attribute_record(raw)
                && let Some(local) = start.root_record(raw, None, role, Some(replay))?
            {
                for (prefix, uri) in local {
                    original_local.retain(|(known, _)| known != &prefix);
                    original_local.push((prefix, uri));
                }
            }
        }
        let (published, namespace_own) = work.start_namespace_node(
            writer,
            role,
            delivery,
            crate::document::NamespaceModelNode::Table(self),
            None,
        );
        crate::text::push_publication_declarations(&mut start, namespace_own)?;
        let prefix = if role == XmlWriteRole::Source {
            start.qualify(&[], role, source_context)?
        } else {
            start.restore_word_binding()?;
            "w".to_owned()
        };
        let local = crate::text::raw_namespace_declarations(start.element(), None)?;
        let mut context = source_context.unwrap_or(&[]).to_vec();
        if role == XmlWriteRole::Source {
            for (name, uri) in &local {
                context.retain(|(known, _)| *known != name);
                context.push((name, uri));
            }
        } else {
            for (name, uri) in &original_local {
                context.retain(|(known, _)| *known != name);
                context.push((name.as_str(), uri.as_str()));
            }
        }
        let source_context = (role == XmlWriteRole::Source
            || source_context.is_some()
            || !original_local.is_empty())
        .then_some(context.as_slice());
        let _owner_scope = crate::text::emitted_binding_scope(start.element(), false, false)?;
        start.write(writer, false)?;

        if let Some(ref props) = self.properties {
            props.write_xml_role_in(writer, role, source_context, emission)?;
        }

        if let Some(ref grid) = self.grid {
            grid.write_xml_role_in(writer, role, source_context, emission)?;
        }

        for (idx, row) in self.rows.iter().enumerate() {
            write_boundary(
                writer,
                &self.extra_xml,
                &self.content_controls,
                idx,
                &crate::text::PropertyReplayContext {
                    original: source_context,
                    ..*replay
                },
                delivery,
                crate::text::WordBlockComponent::TableControl,
                work,
            )?;
            let _node_step = delivery
                .and_then(|seen| seen.descend(crate::text::WordBlockComponent::TableRow(idx)));
            row.write_xml_role_in(
                writer,
                &crate::text::PropertyReplayContext {
                    role,
                    original: source_context,
                    foreign_word_namespace: None,
                    emission,
                    capture: replay.capture,
                },
                work,
                delivery,
            )?;
        }
        write_boundary(
            writer,
            &self.extra_xml,
            &self.content_controls,
            self.rows.len(),
            &crate::text::PropertyReplayContext {
                original: source_context,
                ..*replay
            },
            delivery,
            crate::text::WordBlockComponent::TableControl,
            work,
        )?;

        if let Some(emission) = emission {
            emission.write_word_end(writer, &prefix, "tbl")?;
        } else {
            writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:tbl"))))?;
        }
        work.finish_namespace_node(writer, published);
        Ok(())
    }

    /// Return direct and content-control-wrapped rows in document order.
    pub fn rows(&self) -> Vec<&CT_Row> {
        let mut rows = Vec::new();
        self.collect_rows(&mut rows);
        rows
    }

    pub(crate) fn collect_rows<'a>(&'a self, rows: &mut Vec<&'a CT_Row>) {
        for index in 0..=self.rows.len() {
            for (_, _, sdt) in self
                .content_controls
                .iter()
                .filter(|(at, _, _)| *at == index)
            {
                sdt.collect_rows(SdtOwner::Table, rows);
            }
            if let Some(row) = self.rows.get(index) {
                rows.push(row);
            }
        }
    }

    pub(crate) fn collect_controls<'a>(&'a self, controls: &mut Vec<&'a CT_Sdt>) {
        for index in 0..=self.rows.len() {
            for (_, _, sdt) in self
                .content_controls
                .iter()
                .filter(|(at, _, _)| *at == index)
            {
                controls.push(sdt);
                sdt.collect_controls(SdtOwner::Table, controls);
            }
            if let Some(row) = self.rows.get(index) {
                row.collect_controls(controls);
            }
        }
    }

    pub(crate) fn collect_paragraphs<'a>(&'a self, paragraphs: &mut Vec<&'a CT_P>) {
        for index in 0..=self.rows.len() {
            for (_, _, sdt) in self
                .content_controls
                .iter()
                .filter(|(at, _, _)| *at == index)
            {
                sdt.collect_paragraphs(SdtOwner::Table, paragraphs);
            }
            if let Some(row) = self.rows.get(index) {
                row.collect_paragraphs(paragraphs);
            }
        }
    }
}

impl Default for CT_Tbl {
    fn default() -> Self {
        Self::new()
    }
}

/// Modeled source attributes follow the concrete table/grid/row/cell readers.
pub(crate) fn source_modeled_attributes(
    parent: &[u8],
    local: &[u8],
) -> Option<&'static [&'static [u8]]> {
    Some(match (parent, local) {
        (
            b"tblPr" | b"tblPrEx",
            b"tblStyle"
            | b"tblOverlap"
            | b"bidiVisual"
            | b"jc"
            | b"tblCaption"
            | b"tblDescription"
            | b"tblStyleRowBandSize"
            | b"tblStyleColBandSize",
        ) => &[b"val"],
        (b"tblPr" | b"tblPrEx", b"tblpPr") => &[
            b"leftFromText",
            b"rightFromText",
            b"topFromText",
            b"bottomFromText",
            b"vertAnchor",
            b"horzAnchor",
            b"tblpX",
            b"tblpXSpec",
            b"tblpY",
            b"tblpYSpec",
        ],
        (b"tblPr" | b"tblPrEx", b"tblW" | b"tblInd" | b"tblCellSpacing")
        | (b"trPr", b"wBefore" | b"wAfter" | b"tblCellSpacing")
        | (b"tcPr", b"tcW") => &[b"w", b"type"],
        (b"tblPr" | b"tblPrEx", b"tblLayout") => &[b"type"],
        (b"tblPr" | b"tblPrEx", b"tblLook") => &[
            b"val",
            b"firstRow",
            b"lastRow",
            b"firstColumn",
            b"lastColumn",
            b"noHBand",
            b"noVBand",
        ],
        (b"tblPr" | b"tblPrEx", b"shd") | (b"tcPr", b"shd") => {
            crate::properties::source_shading_attributes()
        }
        (b"tblPr" | b"tblPrEx", b"tblBorders" | b"tblCellMar" | b"tblPrChange")
        | (b"tcPr", b"tcBorders" | b"tcMar") => &[],
        (b"tblGrid", b"gridCol") => &[b"w"],
        (b"trPr", b"trHeight") => &[b"val", b"hRule"],
        (
            b"trPr",
            b"tblHeader" | b"jc" | b"gridBefore" | b"gridAfter" | b"hidden" | b"cnfStyle"
            | b"cantSplit",
        ) => &[b"val"],
        (
            b"tcPr",
            b"gridSpan" | b"hMerge" | b"vMerge" | b"vAlign" | b"cnfStyle" | b"noWrap"
            | b"textDirection",
        ) => &[b"val"],
        (b"tblCellMar" | b"tcMar", b"top" | b"left" | b"start" | b"bottom" | b"right" | b"end") => {
            &[b"w", b"type"]
        }
        (
            b"tblBorders" | b"tcBorders",
            b"top" | b"left" | b"start" | b"bottom" | b"right" | b"end" | b"insideH" | b"insideV",
        ) => crate::properties::source_border_attributes(),
        _ => return None,
    })
}

pub(crate) fn source_value_is_modeled(
    parent: &[u8],
    local: &[u8],
    key: &[u8],
    value: &str,
) -> bool {
    if parent == b"tcPr" && local == b"vAlign" && key == b"val" {
        return ST_VerticalJc::from_str(value).to_str() == value;
    }
    if parent == b"tcPr" && local == b"vMerge" && key == b"val" {
        return matches!(value, "restart" | "continue");
    }
    if key == b"val" && local == b"jc" && matches!(parent, b"tblPr" | b"tblPrEx" | b"trPr") {
        return ST_Jc::from_str(value).is_ok();
    }
    if key == b"val" && local == b"tblOverlap" {
        return ST_TblOverlap::parse(value).is_some();
    }
    if key == b"val"
        && matches!(
            (parent, local),
            (b"tblPr" | b"tblPrEx", b"bidiVisual")
                | (b"trPr", b"tblHeader" | b"hidden" | b"cantSplit")
                | (b"tcPr", b"noWrap")
        )
    {
        return parse_ooxml_bool(value).is_some();
    }
    if local == b"tblLook" && key != b"val" {
        return parse_ooxml_bool(value).is_some();
    }
    if local == b"tblpPr" {
        if matches!(key, b"horzAnchor" | b"vertAnchor") {
            return ST_TblAnchor::parse(value).is_some();
        }
        if key == b"tblpXSpec" {
            return AnchorAlignH::parse(value).is_some();
        }
        if key == b"tblpYSpec" {
            return ST_YAlign::parse(value).is_some();
        }
    }
    true
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn cnf_style_insertion_reserves_absent_mc_value_prefixes_with_none_partner() {
        let raw = br#"<cnfStyle xmlns='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006' mc:Ignorable='w rdocxW'/>"#;
        for value in [Some("100000000000"), None] {
            let context = crate::text::PropertyReplayContext {
                capture: None,
                role: XmlWriteRole::Source,
                original: None,
                foreign_word_namespace: None,
                emission: None,
            };
            let mut output = Writer::new(Vec::new());
            crate::properties::write_cnf_style_source(
                &mut output,
                raw,
                value,
                &context,
                crate::styles::StylesLayerFamily::Row,
                false,
            )
            .unwrap();
            let bytes = output.into_inner();
            if value.is_none() {
                assert_eq!(
                    bytes, raw,
                    "None preserves the entire original opaque carrier"
                );
            } else {
                let xml = std::str::from_utf8(&bytes).unwrap();
                assert!(xml.contains("mc:Ignorable='w rdocxW'"), "{xml}");
                assert!(
                    !xml.contains("xmlns:w=") && !xml.contains("xmlns:rdocxW="),
                    "unknown token bindings remain absent: {xml}"
                );
                assert!(xml.contains("xmlns:rdocxW1=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\""), "{xml}");
                assert!(xml.contains("rdocxW1:val=\"100000000000\""), "{xml}");
            }
        }
    }

    #[test]
    fn cnf_style_insertion_reserves_descendant_uses_in_actual_scopes_with_none_partner() {
        let raw = br#"<cnfStyle xmlns='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006'><w:leaf mc:ProcessContent='rdocxW:item'/><!--keep--><?keep data?></cnfStyle>"#;
        for value in [Some("001000000001"), None] {
            let context = crate::text::PropertyReplayContext {
                capture: None,
                role: XmlWriteRole::Source,
                original: None,
                foreign_word_namespace: None,
                emission: None,
            };
            let mut output = Writer::new(Vec::new());
            crate::properties::write_cnf_style_source(
                &mut output,
                raw,
                value,
                &context,
                crate::styles::StylesLayerFamily::Cell,
                false,
            )
            .unwrap();
            let bytes = output.into_inner();
            if value.is_none() {
                assert_eq!(
                    bytes, raw,
                    "None retains the original whole expanded carrier"
                );
            } else {
                let xml = std::str::from_utf8(&bytes).unwrap();
                assert!(xml.contains("<w:leaf mc:ProcessContent='rdocxW:item'/><!--keep--><?keep data?></cnfStyle>"), "{xml}");
                assert!(
                    !xml.contains("xmlns:w=") && !xml.contains("xmlns:rdocxW="),
                    "neither descendant name nor QName-value meaning changes: {xml}"
                );
                assert!(xml.contains("rdocxW1:val=\"001000000001\""), "{xml}");
            }
        }
        let scoped = br#"<cnfStyle xmlns='http://schemas.openxmlformats.org/wordprocessingml/2006/main'><w:leaf xmlns:w='urn:local'/></cnfStyle>"#;
        let context = crate::text::PropertyReplayContext {
            capture: None,
            role: XmlWriteRole::Source,
            original: None,
            foreign_word_namespace: None,
            emission: None,
        };
        let mut output = Writer::new(Vec::new());
        crate::properties::write_cnf_style_source(
            &mut output,
            scoped,
            Some("100000000000"),
            &context,
            crate::styles::StylesLayerFamily::Cell,
            false,
        )
        .unwrap();
        let bytes = output.into_inner();
        let xml = std::str::from_utf8(&bytes).unwrap();
        assert!(
            xml.contains("w:val=\"100000000000\""),
            "local child shadow does not occupy a root-only fresh binding: {xml}"
        );
        assert!(
            xml.contains("<w:leaf xmlns:w='urn:local'/></cnfStyle>"),
            "{xml}"
        );
    }

    #[test]
    fn cnf_style_row_start_stays_raw_and_cell_none_owns_only_word_val() {
        let expanded =
            r#"<w:cnfStyle w:val='100000000000' xmlns:x='urn:keep'><x:leaf/></w:cnfStyle>"#;
        let table = parse_table(&format!(
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:trPr>{expanded}</w:trPr><w:tc><w:p/></w:tc></w:tr>"#
        ));
        assert!(
            table.rows[0]
                .properties
                .as_ref()
                .unwrap()
                .cnf_style
                .is_none()
        );
        assert!(table_to_xml(&table).contains(expanded));
        let raw = r#"<cnfStyle xmlns='http://schemas.openxmlformats.org/wordprocessingml/2006/main' val='unowned' xmlns:x='urn:keep' x:flag='&nbsp;'><x:leaf/></cnfStyle>"#;
        let mut cell = CT_TcPr::default();
        cell.extra_xml.push((usize::MAX, raw.as_bytes().to_vec()));
        cell.cnf_style = Some("001000000001".into());
        let mut writer = Writer::new(Vec::new());
        cell.to_xml(&mut writer).unwrap();
        let output = String::from_utf8(writer.into_inner()).unwrap();
        assert!(
            output.contains("val='unowned'") && output.contains("x:flag='&nbsp;'"),
            "{output}"
        );
        assert!(
            output.contains(":val=\"001000000001\""),
            "new owned attribute is qualified: {output}"
        );
        assert!(output.contains("<x:leaf/></cnfStyle>"));
        cell.cnf_style = None;
        let mut writer = Writer::new(Vec::new());
        cell.to_xml(&mut writer).unwrap();
        let cleared = String::from_utf8(writer.into_inner()).unwrap();
        assert!(
            cleared.contains(raw),
            "val-less Word carrier keeps unqualified value and opaque bytes: {cleared}"
        );
    }

    #[test]
    fn cnf_style_table_ordinary_publication_uses_the_emitted_word_frame() {
        use crate::styles::StylesLayerFamily;

        let mut parent = BytesStart::new("q:owner");
        parent.push_attribute(("xmlns:q", crate::namespace::W_NS));
        parent.push_attribute(("xmlns:w", "urn:foreign"));
        parent.push_attribute(("xmlns:ext", "urn:foreign"));
        let _scope = crate::text::emitted_binding_scope(&parent, false, false).unwrap();
        let original = [
            ("q", crate::namespace::W_NS),
            ("w", "urn:foreign"),
            ("ext", "urn:foreign"),
        ];
        let genuine = br#"<q:cnfStyle q:val='100000000000' w:val='KEEP'/>"#.as_slice();
        let patched = br#"<q:cnfStyle q:val='010000000000' w:val='KEEP'/>"#.as_slice();
        for family in [StylesLayerFamily::Row, StylesLayerFamily::Cell] {
            for (role, original, raw, expected) in [
                (XmlWriteRole::Publication, None, genuine, Some(patched)),
                (
                    XmlWriteRole::Publication,
                    None,
                    br#"<ext:cnfStyle ext:val='100000000000'/>"#.as_slice(),
                    None,
                ),
                (
                    XmlWriteRole::Publication,
                    None,
                    br#"<w:cnfStyle w:val='100000000000'/>"#.as_slice(),
                    None,
                ),
                (
                    XmlWriteRole::Publication,
                    None,
                    br#"<q:cnfStyle xmlns:q='urn:shadow' q:val='100000000000'/>"#.as_slice(),
                    None,
                ),
                (XmlWriteRole::Source, None, genuine, None),
                (
                    XmlWriteRole::Source,
                    Some(original.as_slice()),
                    genuine,
                    Some(patched),
                ),
            ] {
                let context = crate::text::PropertyReplayContext {
                    capture: None,
                    role,
                    original,
                    foreign_word_namespace: None,
                    emission: None,
                };
                let mut output = Writer::new(Vec::new());
                output.write_event(Event::Start(parent.borrow())).unwrap();
                let boundary = output.get_ref().len();
                let result = crate::properties::write_cnf_style_source(
                    &mut output,
                    raw,
                    Some("010000000000"),
                    &context,
                    family,
                    false,
                );
                match expected {
                    Some(bytes) => {
                        result.unwrap();
                        assert_eq!(&output.get_ref()[boundary..], bytes);
                    }
                    None => {
                        assert!(matches!(
                            result,
                            Err(OxmlError::InvalidValue(message))
                                if message == "cnfStyle scalar source bounds missing"
                        ));
                        assert_eq!(output.get_ref().len(), boundary);
                    }
                }
            }
        }
    }

    #[test]
    fn cnf_style_table_source_publication_alias_and_shadow_controls() {
        const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let xml = format!(
            r#"<q:trPr xmlns:q='{W}' xmlns:w='urn:foreign' xmlns:x='urn:keep'><q:cnfStyle q:val='100000000001' x:flag='KEEP'/></q:trPr>"#
        );
        for role in [XmlWriteRole::Publication, XmlWriteRole::Source] {
            for value in [Some("100000000001"), Some("010000000100"), None] {
                let mut reader = Reader::from_str(&xml);
                assert!(matches!(reader.read_event().unwrap(), Event::Start(_)));
                let prefixes = vec![
                    "q".into(),
                    crate::numbering::namespace_binding("q", W),
                    crate::numbering::namespace_binding("w", "urn:foreign"),
                    crate::numbering::namespace_binding("x", "urn:keep"),
                ];
                let owners = vec![
                    ("q".into(), W.into()),
                    ("w".into(), "urn:foreign".into()),
                    ("x".into(), "urn:keep".into()),
                ];
                let mut row = CT_TrPr::from_xml_with_styles_observation(
                    &mut reader,
                    &prefixes,
                    &owners,
                    None,
                )
                .unwrap();
                assert_eq!(row.cnf_style.as_deref(), Some("100000000001"));
                row.cnf_style = value.map(str::to_owned);
                let scope = [("q", W), ("w", "urn:foreign"), ("x", "urn:keep")];
                let mut output = Writer::new(Vec::new());
                row.write_xml_role_in(&mut output, role, Some(&scope), None)
                    .unwrap();
                let text = String::from_utf8(output.into_inner()).unwrap();
                assert!(text.contains("x:flag='KEEP'"), "{text}");
                assert_eq!(text.matches("cnfStyle").count(), 1);
                let mut reader = Reader::from_str(&text);
                assert!(matches!(reader.read_event().unwrap(), Event::Start(_)));
                let reopened = CT_TrPr::from_xml_with_styles_observation(
                    &mut reader,
                    &prefixes,
                    &owners,
                    None,
                )
                .unwrap();
                assert_eq!(reopened.cnf_style.as_deref(), value);
            }
        }
        let mut destination = BytesStart::new("w:destination");
        destination.push_attribute(("xmlns:w", W));
        destination.push_attribute(("xmlns:x", "urn:shadow"));
        let _scope = crate::text::emitted_binding_scope(&destination, false, false).unwrap();
        let original = [("w", W), ("x", "urn:keep")];
        let context = crate::text::PropertyReplayContext {
            capture: None,
            role: XmlWriteRole::Publication,
            original: Some(&original),
            foreign_word_namespace: None,
            emission: None,
        };
        let mut refused = Writer::new(Vec::new());
        assert!(
            crate::properties::write_cnf_style_source(
                &mut refused,
                br#"<w:cnfStyle w:val='100000000000' x:flag='KEEP'/>"#,
                None,
                &context,
                crate::styles::StylesLayerFamily::Row,
                false
            )
            .is_err()
        );
        assert!(refused.into_inner().is_empty());
        let mut admitted = Writer::new(Vec::new());
        crate::properties::write_cnf_style_source(
            &mut admitted,
            br#"<w:cnfStyle w:val='100000000000' xmlns:x='urn:keep' x:flag='KEEP'/>"#,
            None,
            &context,
            crate::styles::StylesLayerFamily::Row,
            false,
        )
        .unwrap();
        assert!(
            String::from_utf8(admitted.into_inner())
                .unwrap()
                .contains("x:flag='KEEP'")
        );
    }

    #[test]
    fn cnf_style_table_styles_observation_keeps_actual_none_assignments() {
        use crate::styles::CT_Styles;
        const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let xml = format!(
            "<w:styles xmlns:w='{W}'><w:style w:type='table' w:styleId='Carrier'><w:trPr><w:cnfStyle w:val='100000000000' xmlns:x='urn:keep' x:first='R'/><w:cnfStyle xmlns:x='urn:keep' x:last='R'/></w:trPr><w:tcPr><w:cnfStyle w:val='001000000000' xmlns:x='urn:keep' x:cell='C'><x:leaf/></w:cnfStyle></w:tcPr></w:style></w:styles>"
        );
        for value in [None, Some("010000000001")] {
            let mut model = CT_Styles::from_xml(xml.as_bytes()).unwrap();
            assert!(
                model.styles[0]
                    .table_row_properties
                    .as_ref()
                    .unwrap()
                    .cnf_style
                    .is_none()
            );
            model.styles[0]
                .table_row_properties
                .as_mut()
                .unwrap()
                .cnf_style = value.map(str::to_owned);
            model.styles[0]
                .table_cell_properties
                .as_mut()
                .unwrap()
                .cnf_style = value.map(str::to_owned);
            let plan = model.full_publication_plan().unwrap();
            let output = plan.conservative_xml().to_vec();
            let text = std::str::from_utf8(&output).unwrap();
            assert!(
                text.contains("x:first='R'")
                    && text.contains("x:last='R'")
                    && text.contains("x:cell='C'"),
                "{text}"
            );
            assert!(text.contains("<x:leaf/></w:cnfStyle>"), "{text}");
            let reopened = CT_Styles::from_xml(&output).unwrap();
            assert_eq!(
                reopened.styles[0]
                    .table_row_properties
                    .as_ref()
                    .unwrap()
                    .cnf_style
                    .as_deref(),
                value
            );
            assert_eq!(
                reopened.styles[0]
                    .table_cell_properties
                    .as_ref()
                    .unwrap()
                    .cnf_style
                    .as_deref(),
                value
            );
            let (selected, namespace_qualification) = plan.into_namespace_plan(None);
            let ranges = namespace_qualification
                .expect("healthy Row/Cell Some and actual None assignment observation");
            assert!(
                ranges
                    .iter()
                    .all(|range| range.start <= range.end && range.end <= selected.len())
            );
            assert_eq!(selected, output);
        }
    }

    fn parse_table_result(xml: &str) -> Result<CT_Tbl> {
        let full = format!("<w:tbl>{xml}</w:tbl>");
        let mut reader = Reader::from_str(&full);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) if matches_local_name(e.name().as_ref(), b"tbl") => break,
                _ => {}
            }
            buf.clear();
        }
        CT_Tbl::from_xml(&mut reader)
    }

    fn parse_table(xml: &str) -> CT_Tbl {
        parse_table_result(xml).unwrap()
    }

    #[test]
    fn cnf_style_row_payload_survives_dirty_property_write_and_clear() {
        let raw = r#"<w:cnfStyle w:val='100000000001' w:firstRow='1' xmlns:x='urn:keep' x:flag='a&amp;b'/>"#;
        let mut table = parse_table(&format!(
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:trPr>{raw}<w:hidden w:val="0"/></w:trPr><w:tc><w:p/></w:tc></w:tr>"#
        ));
        let held = table.clone();
        assert_eq!(
            table.rows[0]
                .properties
                .as_ref()
                .unwrap()
                .cnf_style
                .as_deref(),
            Some("100000000001")
        );
        let written = table_to_xml(&table);
        assert!(
            written.contains(raw),
            "unchanged qualified row carrier and lexical payload: {written}"
        );
        assert_eq!(written.matches("<w:cnfStyle").count(), 1);
        table.rows[0].properties.as_mut().unwrap().cnf_style = Some("001000000010".into());
        let changed = table_to_xml(&table);
        assert!(changed.contains("w:val='001000000010'"), "{changed}");
        assert!(
            changed.contains("w:firstRow='1' xmlns:x='urn:keep' x:flag='a&amp;b'"),
            "{changed}"
        );
        assert_eq!(
            parse_table_result(
                changed
                    .strip_prefix("<w:tbl>")
                    .unwrap()
                    .strip_suffix("</w:tbl>")
                    .unwrap()
            )
            .unwrap()
            .rows[0]
                .properties
                .as_ref()
                .unwrap()
                .cnf_style
                .as_deref(),
            Some("001000000010")
        );
        assert_eq!(
            held.rows[0]
                .properties
                .as_ref()
                .unwrap()
                .cnf_style
                .as_deref(),
            Some("100000000001")
        );
        table.rows[0].properties.as_mut().unwrap().cnf_style = None;
        let cleared = table_to_xml(&table);
        assert!(
            !cleared.contains("w:val='100000000001'") && !cleared.contains("w:val='001000000010'"),
            "{cleared}"
        );
        assert!(
            cleared.contains("w:firstRow='1' xmlns:x='urn:keep' x:flag='a&amp;b'"),
            "{cleared}"
        );
        assert_eq!(cleared.matches("<w:cnfStyle").count(), 1);
        assert!(
            cleared.contains(r#"<w:hidden w:val="false"/>"#),
            "genuine Boolean neighbor: {cleared}"
        );
    }

    #[test]
    fn cnf_style_cell_payload_and_children_survive_dirty_write() {
        for expanded in [false, true] {
            let raw = if expanded {
                r#"<w:cnfStyle w:val='001000000001' xmlns:x='urn:keep' x:flag='a&amp;b'><x:payload x:v='KEEP'/><!--keep--><?keep data?></w:cnfStyle>"#
            } else {
                r#"<w:cnfStyle w:val='001000000001' xmlns:x='urn:keep' x:flag='a&amp;b'/>"#
            };
            let mut table = parse_table(&format!(
                r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:tcPr>{raw}<w:noWrap w:val="0"/></w:tcPr><w:p/></w:tc></w:tr>"#
            ));
            assert_eq!(
                table.rows[0].cells[0]
                    .properties
                    .as_ref()
                    .unwrap()
                    .cnf_style
                    .as_deref(),
                Some("001000000001")
            );
            let unchanged = table_to_xml(&table);
            assert!(
                unchanged.contains(raw),
                "actual Cell Empty/Start carrier: {unchanged}"
            );
            table.rows[0].cells[0]
                .properties
                .as_mut()
                .unwrap()
                .cnf_style = Some("010000000100".into());
            let changed = table_to_xml(&table);
            assert!(changed.contains("w:val='010000000100'"), "{changed}");
            assert!(changed.contains("x:flag='a&amp;b'"), "{changed}");
            if expanded {
                assert!(
                    changed
                        .contains("<x:payload x:v='KEEP'/><!--keep--><?keep data?></w:cnfStyle>"),
                    "{changed}"
                );
            }
            table.rows[0].cells[0]
                .properties
                .as_mut()
                .unwrap()
                .cnf_style = None;
            let cleared = table_to_xml(&table);
            assert!(cleared.contains("x:flag='a&amp;b'"), "{cleared}");
            assert!(
                !cleared.contains("w:val='001000000001'")
                    && !cleared.contains("w:val='010000000100'"),
                "{cleared}"
            );
            assert_eq!(cleared.matches("<w:cnfStyle").count(), 1);
        }
    }

    #[test]
    fn cnf_style_assigning_none_and_public_mark_keep_real_occurrence_order() {
        let first = r#"<w:cnfStyle w:val='100000000000' xmlns:x='urn:keep' x:id='first'/>"#;
        let last = r#"<w:cnfStyle xmlns:x='urn:keep' x:id='last'/>"#;
        let mut table = parse_table(&format!(
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:trPr>{first}{last}</w:trPr><w:tc><w:p/></w:tc></w:tr>"#
        ));
        assert!(
            table.rows[0]
                .properties
                .as_ref()
                .unwrap()
                .cnf_style
                .is_none(),
            "last real Empty row assigns None"
        );
        let cleared = table_to_xml(&table);
        assert!(
            cleared.contains("x:id='first'") && cleared.contains("x:id='last'"),
            "{cleared}"
        );
        assert!(
            !cleared.contains("w:val='100000000000'"),
            "earlier assignment cannot revive: {cleared}"
        );
        assert!(cleared.find("x:id='first'") < cleared.find("x:id='last'"));
        table.rows[0].properties.as_mut().unwrap().cnf_style = Some("010000000001".into());
        let changed = table_to_xml(&table);
        assert_eq!(changed.matches("<w:cnfStyle").count(), 2);
        assert!(
            changed.contains("w:val='100000000000'"),
            "earlier Some remains raw: {changed}"
        );
        assert!(
            changed.contains(r#"w:val="010000000001""#),
            "last val-less carrier receives current Some: {changed}"
        );
        let mut properties = CT_TrPr {
            cnf_style: Some("001000000001".into()),
            ..Default::default()
        };
        properties.extra_xml.push((usize::MAX, br#"<q:cnfStyle xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:keep" x:id="caller"/>"#.to_vec()));
        let mut output = Vec::new();
        properties.to_xml(&mut Writer::new(&mut output)).unwrap();
        let output = String::from_utf8(output).unwrap();
        assert!(
            output.contains(r#"x:id="caller""#),
            "caller-built marked DATA is emitted without source authority: {output}"
        );
        assert!(
            output.contains(r#"q:val="001000000001""#),
            "genuine bound nonempty Word alias: {output}"
        );
        assert_eq!(output.matches("cnfStyle").count(), 1);
    }

    #[test]
    fn cnf_style_marked_foreign_or_trailing_payload_refuses() {
        for raw in [
            br#"<x:cnfStyle xmlns:x="urn:foreign"/>"#.as_slice(),
            br#"<w:cnfStyle/><w:cnfStyle/>"#.as_slice(),
            br#"<w:hidden/>"#.as_slice(),
        ] {
            let mut properties = CT_TrPr::default();
            properties.extra_xml.push((usize::MAX, raw.to_vec()));
            let mut output = Vec::new();
            assert!(
                properties.to_xml(&mut Writer::new(&mut output)).is_err(),
                "invalid public assigning mark must not be silently ignored"
            );
        }
    }

    // F-X314 A4. The table style reference decodes once, the caption is not
    // decoded twice, and a malformed caption keeps its raw text.
    #[test]
    fn table_style_and_caption_decode_once() {
        let tbl = parse_table(concat!(
            r#"<w:tblPr><w:tblStyle w:val="T&amp;S"/>"#,
            r#"<w:tblCaption w:val="a&amp;amp;b"/><w:tblDescription w:val="c&#9;d"/></w:tblPr>"#,
            r#"<w:tblGrid><w:gridCol w:w="2500"/></w:tblGrid>"#,
            r#"<w:tr><w:tc><w:p><w:r><w:t>A1</w:t></w:r></w:p></w:tc></w:tr>"#,
        ));
        let properties = tbl.properties.unwrap();
        assert_eq!(properties.caption.as_deref(), Some("a&amp;b"));
        assert_eq!(properties.description.as_deref(), Some("c\td"));
        assert_eq!(properties.style_id.as_deref(), Some("T&S"));
        let mut output = Vec::new();
        properties.to_xml(&mut Writer::new(&mut output)).unwrap();
        let written = String::from_utf8(output).unwrap();
        for expected in [
            r#"<w:tblStyle w:val="T&amp;S"/>"#,
            r#"<w:tblCaption w:val="a&amp;amp;b"/>"#,
            r#"<w:tblDescription w:val="c&#9;d"/>"#,
        ] {
            assert!(written.contains(expected), "{expected} in {written}");
        }

        let tbl = parse_table(concat!(
            r#"<w:tblPr><w:tblCaption w:val="m&nbsp;n"/></w:tblPr>"#,
            r#"<w:tblGrid><w:gridCol w:w="2500"/></w:tblGrid>"#,
            r#"<w:tr><w:tc><w:p><w:r><w:t>A1</w:t></w:r></w:p></w:tc></w:tr>"#,
        ));
        assert_eq!(tbl.properties.unwrap().caption.as_deref(), Some("m&nbsp;n"));
    }

    fn parse_scoped_table(xml: &str) -> Result<CT_Tbl> {
        let mut reader = Reader::from_str(xml);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref element)) if element.local_name().as_ref() == b"tbl" => {
                    let prefixes = word_prefixes_at(element, &["w".to_owned()], None)?.into_owned();
                    let owner_bindings = local_namespace_overrides(element, &["w".to_owned()])?;
                    return CT_Tbl::from_xml_with_prefixes_and_owner_bindings(
                        &mut reader,
                        &prefixes,
                        &owner_bindings,
                    );
                }
                Ok(Event::Eof) => {
                    return Err(OxmlError::MissingElement("table".to_string()));
                }
                Err(error) => return Err(error.into()),
                Ok(_) => {}
            }
            buf.clear();
        }
    }

    #[test]
    fn parse_simple_table() {
        let tbl = parse_table(
            r#"<w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr>
               <w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="2500"/></w:tblGrid>
               <w:tr>
                 <w:tc><w:p><w:r><w:t>A1</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc>
               </w:tr>
               <w:tr>
                 <w:tc><w:p><w:r><w:t>A2</w:t></w:r></w:p></w:tc>
                 <w:tc><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc>
               </w:tr>"#,
        );
        assert_eq!(tbl.rows.len(), 2);
        assert_eq!(tbl.rows[0].cells.len(), 2);
        assert_eq!(tbl.rows[0].cells[0].text(), "A1");
        assert_eq!(tbl.rows[1].cells[1].text(), "B2");

        let grid = tbl.grid.unwrap();
        assert_eq!(grid.columns.len(), 2);
        assert_eq!(grid.columns[0].width, Twips(2500));

        let pr = tbl.properties.unwrap();
        assert_eq!(pr.width.as_ref().unwrap().w, 5000);
    }

    #[test]
    fn tracked_table_grid_change_is_namespace_aware() {
        let word_namespace = crate::namespace::W_NS;
        let canonical = parse_scoped_table(&format!(
            r#"<w:tbl xmlns:w="{word_namespace}"><w:tblGrid><w:gridCol w:w="600"/><w:tblGridChange w:id="3"><w:tblGrid/></w:tblGridChange></w:tblGrid></w:tbl>"#
        ))
        .expect("canonical Word table parses");
        assert_eq!(
            canonical.grid.as_ref().unwrap().columns,
            vec![CT_TblGridCol { width: Twips(600) }]
        );
        assert!(canonical.grid.unwrap().grid_change_xml.is_some());

        let foreign_grid =
            br#"<ext:tblGrid xmlns:ext="urn:producer"><ext:gridCol ext:w="700"/></ext:tblGrid>"#
                .as_slice();
        let foreign_column = br#"<ext:gridCol ext:w="800" xmlns:ext="urn:producer"/>"#.as_slice();
        let foreign_change =
            br#"<ext:tblGridChange ext:id="foreign" xmlns:ext="urn:producer"/>"#.as_slice();
        let table = parse_scoped_table(&format!(
            r#"<q:tbl xmlns:q="{word_namespace}" xmlns:ext="urn:producer">
                 <ext:tblGrid><ext:gridCol ext:w="700"/></ext:tblGrid>
                 <q:tblGrid>
                   <ext:gridCol ext:w="800"/>
                   <q:gridCol ext:w="999" q:w="1200"/>
                   <ext:tblGridChange ext:id="foreign"/>
                   <q:tblGridChange q:id="4"><q:tblGrid><q:gridCol q:w="9000"/></q:tblGrid></q:tblGridChange>
                 </q:tblGrid>
                 <q:tr><q:tc><q:p/></q:tc></q:tr>
               </q:tbl>"#
        ))
        .expect("aliased Word table parses");

        let grid = table.grid.as_ref().expect("Word grid is modeled");
        assert_eq!(grid.columns, vec![CT_TblGridCol { width: Twips(1200) }]);
        assert_eq!(
            grid.grid_change_xml.as_deref(),
            Some(
                format!(
                    r#"<q:tblGridChange q:id="4" xmlns:q="{word_namespace}"><q:tblGrid><q:gridCol q:w="9000"/></q:tblGrid></q:tblGridChange>"#
                )
                .as_bytes()
            )
        );
        assert!(grid.extra_xml.iter().any(|raw| raw == foreign_column));
        assert!(grid.extra_xml.iter().any(|raw| raw == foreign_change));
        assert!(table.extra_xml.iter().any(|(_, raw)| raw == foreign_grid));
    }

    #[test]
    fn tracked_table_grid_raw_xml_retains_ancestor_namespace_bindings() {
        let word_namespace = crate::namespace::W_NS;
        let table = parse_scoped_table(&format!(
            r#"<q:tbl xmlns:q="{word_namespace}" xmlns:ext="urn:producer">
                 <ext:tblGrid><ext:gridCol ext:w="700"/></ext:tblGrid>
                 <q:tblGrid>
                   <q:gridCol q:w="1200"/>
                   <ext:gridCol ext:w="800"/>
                   <q:tblGridChange q:id="4"><q:tblGrid><q:gridCol q:w="9000"/><ext:marker/></q:tblGrid></q:tblGridChange>
                 </q:tblGrid>
                 <q:tr><q:tc><q:p/></q:tc></q:tr>
               </q:tbl>"#
        ))
        .expect("ancestor-bound grid XML parses");

        let first = table_to_xml(&table);
        assert!(first.contains(&format!(r#"xmlns:q="{word_namespace}""#)));
        assert!(first.contains(r#"xmlns:ext="urn:producer""#));

        let reparsed = parse_scoped_table(&first).expect("bound grid XML reparses");
        let grid = reparsed.grid.as_ref().expect("active grid remains modeled");
        assert_eq!(grid.columns, vec![CT_TblGridCol { width: Twips(1200) }]);
        assert!(grid.grid_change_xml.is_some());
        assert_eq!(grid.extra_xml.len(), 1);
        assert_eq!(reparsed.extra_xml.len(), 1);

        let second = table_to_xml(&reparsed);
        assert_eq!(second, first, "normalized raw XML remains byte-identical");
    }

    #[test]
    fn duplicate_modeled_table_grid_changes_fail_closed() {
        let result = parse_table_result(
            r#"<w:tblGrid>
                 <w:gridCol w:w="1200"/>
                 <w:tblGridChange w:id="4"><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid></w:tblGridChange>
                 <w:tblGridChange w:id="5"><w:tblGrid><w:gridCol w:w="8000"/></w:tblGrid></w:tblGridChange>
               </w:tblGrid>"#,
        );
        assert!(
            matches!(result, Err(OxmlError::InvalidValue(message)) if message.contains("duplicate w:tblGridChange")),
            "duplicate modeled history must fail before publishing a partial table"
        );
    }

    #[test]
    fn tracked_table_grid_change_round_trips_after_active_columns() {
        let historical = br#"<w:tblGridChange w:id="4"><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid></w:tblGridChange>"#;
        let table = parse_table(&format!(
            r#"<w:tblGrid><w:gridCol w:w="1200"/><w:gridCol w:w="2400"/>{}</w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
            std::str::from_utf8(historical).unwrap()
        ));

        let output = table_to_xml(&table);
        let first = output.find(r#"<w:gridCol w:w="1200"/>"#).unwrap();
        let second = output.find(r#"<w:gridCol w:w="2400"/>"#).unwrap();
        let change = output
            .find(std::str::from_utf8(historical).unwrap())
            .unwrap();
        assert!(first < second && second < change);

        let reparsed = parse_scoped_table(&output).expect("serialized table reparses");
        assert_eq!(
            reparsed.grid.unwrap().grid_change_xml.as_deref(),
            Some(historical.as_slice())
        );
    }

    #[test]
    fn empty_table_grid_changes_remain_unmodeled() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="100"/><w:tblGridChange w:id="3"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
        );
        let grid = table.grid.expect("table grid parses");

        assert!(grid.grid_change_xml.is_none());
        assert_eq!(grid.extra_xml.len(), 1);
    }

    #[test]
    fn whole_valued_decimal_table_measurements_parse_exactly() {
        let table = parse_table(
            r#"<w:tblPr>
                 <w:tblW w:w="9345.0" w:type="dxa"/>
                 <w:tblInd w:w="-240.000" w:type="dxa"/>
                 <w:tblCellMar>
                   <w:top w:w="120.0" w:type="dxa"/>
                   <w:left w:w="180.00" w:type="dxa"/>
                   <w:bottom w:w="120.000" w:type="dxa"/>
                   <w:right w:w="180" w:type="dxa"/>
                 </w:tblCellMar>
               </w:tblPr>
               <w:tr><w:tc><w:tcPr><w:tcW w:w="4675.00" w:type="dxa"/><w:tcMar><w:top w:w="80.0" w:type="dxa"/></w:tcMar></w:tcPr><w:p/></w:tc></w:tr>"#,
        );

        let properties = table.properties.as_ref().expect("table properties");
        assert_eq!(properties.width.as_ref().map(|width| width.w), Some(9345));
        assert_eq!(properties.indent.as_ref().map(|width| width.w), Some(-240));
        assert_eq!(
            properties.cell_margin,
            Some(CT_TblCellMar {
                top: Some(Twips(120)),
                bottom: Some(Twips(120)),
                left: Some(Twips(180)),
                right: Some(Twips(180)),
            })
        );
        assert_eq!(
            table.rows[0].cells[0]
                .properties
                .as_ref()
                .and_then(|properties| properties.width.as_ref())
                .map(|width| width.w),
            Some(4675)
        );
        let cell_properties = table.rows[0].cells[0]
            .properties
            .as_ref()
            .expect("cell properties");
        assert_eq!(
            cell_properties
                .cell_margin
                .as_ref()
                .and_then(|margins| margins.top),
            Some(Twips(80))
        );
        assert!(cell_properties.extra_xml.is_empty());
    }

    #[test]
    fn fractional_table_measurements_round_to_the_nearest_twip() {
        let table = parse_table(
            r#"<w:tblPr>
                 <w:tblpPr w:tblpX="10.4" w:tblpY="-10.5"/>
                 <w:tblW w:w="8639.999999999999" w:type="dxa"/>
                 <w:tblInd w:w="-240.5" w:type="dxa"/>
               </w:tblPr>
               <w:tblGrid><w:gridCol w:w="2210.0000000000005"/><w:gridCol w:w="4319.5"/></w:tblGrid>
               <w:tr><w:trPr><w:trHeight w:val="535.0000000000182"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4319.999999999999" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr>"#,
        );

        let properties = table.properties.as_ref().expect("table properties");
        let position = properties
            .float_position
            .as_ref()
            .expect("floating position");
        assert_eq!(
            (position.tbl_p_x, position.tbl_p_y),
            (Some(Twips(10)), Some(Twips(-11)))
        );
        assert_eq!(properties.width.as_ref().map(|width| width.w), Some(8640));
        assert_eq!(properties.indent.as_ref().map(|width| width.w), Some(-241));
        let grid = table.grid.as_ref().expect("table grid");
        let widths: Vec<_> = grid.columns.iter().map(|column| column.width).collect();
        assert_eq!(widths, [Twips(2210), Twips(4320)]);
        let row = &table.rows[0];
        assert_eq!(
            row.properties
                .as_ref()
                .and_then(|properties| properties.height),
            Some(Twips(535))
        );
        assert_eq!(
            row.cells[0]
                .properties
                .as_ref()
                .and_then(|properties| properties.width.as_ref())
                .map(|width| width.w),
            Some(4320)
        );
    }

    #[test]
    fn table_measurement_attributes_are_namespace_aware() {
        let word_namespace = crate::namespace::W_NS;
        let table = parse_table(&format!(
            r#"<q:tblPr xmlns:q="{word_namespace}" xmlns:ext="urn:producer">
                 <q:tblW ext:w="777" ext:type="pct" q:w="9345.0" q:type="dxa"/>
                 <q:tblCellMar><q:top ext:w="999" q:w="120.00" q:type="dxa"/></q:tblCellMar>
               </q:tblPr>"#
        ));
        let properties = table.properties.as_ref().expect("table properties");
        let width = properties.width.as_ref().expect("table width");
        assert_eq!((width.w, width.width_type.as_str()), (9345, "dxa"));
        assert_eq!(
            properties
                .cell_margin
                .as_ref()
                .and_then(|margins| margins.top),
            Some(Twips(120))
        );

        let xml = format!(
            r#"<q:tblW xmlns:q="{word_namespace}" xmlns:ext="urn:producer" ext:w="777" q:type="dxa"/>"#
        );
        let mut reader = Reader::from_str(&xml);
        let mut buffer = Vec::new();
        let parsed = loop {
            match reader.read_event_into(&mut buffer) {
                Ok(Event::Empty(element)) => break CT_TblWidth::from_xml_attrs(&element).unwrap(),
                Ok(Event::Eof) => panic!("missing table width"),
                Ok(_) => {}
                Err(error) => panic!("invalid fixture: {error}"),
            }
            buffer.clear();
        };
        assert_eq!(parsed.w, 0, "foreign ext:w must not populate Word width");
    }

    #[test]
    fn unsupported_or_malformed_table_measurements_fail() {
        let cases = [
            (
                "exponent",
                r#"<w:tr><w:tc><w:tcPr><w:tcW w:w="1e3" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr>"#,
            ),
            (
                "empty fraction",
                r#"<w:tblPr><w:tblInd w:w="9345." w:type="dxa"/></w:tblPr>"#,
            ),
            (
                "overflow",
                r#"<w:tblPr><w:tblCellMar><w:top w:w="2147483648.0" w:type="dxa"/></w:tblCellMar></w:tblPr>"#,
            ),
            (
                "percent",
                r#"<w:tblPr><w:tblW w:w="50%" w:type="pct"/></w:tblPr>"#,
            ),
            (
                "unit",
                r#"<w:tr><w:tc><w:tcPr><w:tcW w:w="2px" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr>"#,
            ),
            (
                "malformed",
                r#"<w:tblPr><w:tblCellMar><w:left w:w="--1" w:type="dxa"/></w:tblCellMar></w:tblPr>"#,
            ),
            (
                "empty",
                r#"<w:tblPr><w:tblInd w:w="" w:type="dxa"/></w:tblPr>"#,
            ),
        ];

        for (name, xml) in cases {
            assert!(parse_table_result(xml).is_err(), "{name} must fail");
        }
    }

    #[test]
    fn whole_valued_decimal_table_measurements_serialize_canonically() {
        let table = parse_table(
            r#"<w:tblPr><w:tblW w:w="9345.0" w:type="dxa"/><w:tblInd w:w="-240.00" w:type="dxa"/><w:tblCellMar><w:top w:w="120.000" w:type="dxa"/></w:tblCellMar></w:tblPr><ext:kept xmlns:ext="urn:producer"/><w:tr><w:tc><w:tcPr><w:tcW w:w="4675.0" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr>"#,
        );
        let mut output = Vec::new();
        table
            .to_xml(&mut Writer::new(&mut output))
            .expect("table writes");
        let output = String::from_utf8(output).expect("XML is UTF-8");

        assert!(output.contains(r#"<w:tblW w:w="9345" w:type="dxa"/>"#));
        assert!(output.contains(r#"<w:tblInd w:w="-240" w:type="dxa"/>"#));
        assert!(output.contains(r#"<w:top w:w="120" w:type="dxa"/>"#));
        assert!(output.contains(r#"<w:tcW w:w="4675" w:type="dxa"/>"#));
        assert!(output.contains(r#"<ext:kept xmlns:ext="urn:producer"/>"#));
        let width = output.find("<w:tblW").expect("table width writes");
        let indent = output.find("<w:tblInd").expect("table indent writes");
        let margins = output.find("<w:tblCellMar").expect("cell margins write");
        let properties_end = output.find("</w:tblPr>").expect("table properties close");
        let extension = output.find("<ext:kept").expect("extension writes");
        let row = output.find("<w:tr>").expect("table row writes");
        assert!(width < indent && indent < margins && margins < properties_end);
        assert!(properties_end < extension && extension < row);
    }

    #[test]
    fn aliased_table_cell_paragraph_properties_keep_root_scope() {
        let xml = format!(
            r#"<q:tbl xmlns:q="{}" xmlns:ext="urn:producer"><q:tr><q:tc><ext:p><ext:pPr><ext:jc ext:val="right"/></ext:pPr></ext:p><q:p><q:pPr><ext:jc ext:val="right"/><q:jc q:val="center"/></q:pPr><q:r><q:t>Cell</q:t></q:r></q:p></q:tc></q:tr></q:tbl>"#,
            crate::namespace::W_NS
        );
        let mut reader = Reader::from_str(&xml);
        let mut buf = Vec::new();
        let table = loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref element)) if element.local_name().as_ref() == b"tbl" => {
                    let prefixes = word_prefixes_at(element, &[], None).unwrap();
                    break CT_Tbl::from_xml_with_prefixes(&mut reader, &prefixes).unwrap();
                }
                Ok(Event::Eof) => panic!("missing table"),
                event => {
                    event.unwrap();
                }
            }
            buf.clear();
        };
        let paragraphs = table.rows[0].cells[0].paragraphs();
        assert_eq!(paragraphs.len(), 1);
        assert_eq!(paragraphs[0].text(), "Cell");
        assert_eq!(
            paragraphs[0].properties.as_ref().unwrap().jc,
            Some(ST_Jc::Center)
        );
    }

    #[test]
    fn default_namespace_table_cell_properties_keep_root_scope() {
        let xml = format!(
            r#"<tbl xmlns="{0}" xmlns:w="{0}" xmlns:ext="urn:producer"><tr><tc><ext:p><ext:pPr><ext:jc ext:val="right"/></ext:pPr></ext:p><p><pPr><ext:jc ext:val="right"/><jc w:val="center"/></pPr><r><t>Cell</t></r></p></tc></tr></tbl>"#,
            crate::namespace::W_NS
        );
        let mut reader = Reader::from_str(&xml);
        let mut buf = Vec::new();
        let table = loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref element)) if element.local_name().as_ref() == b"tbl" => {
                    let prefixes = word_prefixes_at(element, &[], None).unwrap();
                    break CT_Tbl::from_xml_with_prefixes(&mut reader, &prefixes).unwrap();
                }
                Ok(Event::Eof) => panic!("missing table"),
                event => {
                    event.unwrap();
                }
            }
            buf.clear();
        };
        let paragraphs = table.rows[0].cells[0].paragraphs();
        assert_eq!(paragraphs.len(), 1);
        assert_eq!(paragraphs[0].text(), "Cell");
        assert_eq!(
            paragraphs[0].properties.as_ref().unwrap().jc,
            Some(ST_Jc::Center)
        );
    }

    #[test]
    fn parse_cell_merge() {
        let tbl = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="2500"/></w:tblGrid>
               <w:tr>
                 <w:tc>
                   <w:tcPr><w:gridSpan w:val="2"/></w:tcPr>
                   <w:p><w:r><w:t>Merged</w:t></w:r></w:p>
                 </w:tc>
               </w:tr>
               <w:tr>
                 <w:tc>
                   <w:tcPr><w:vMerge w:val="restart"/></w:tcPr>
                   <w:p><w:r><w:t>VM Start</w:t></w:r></w:p>
                 </w:tc>
                 <w:tc><w:p/></w:tc>
               </w:tr>
               <w:tr>
                 <w:tc>
                   <w:tcPr><w:vMerge/></w:tcPr>
                   <w:p/>
                 </w:tc>
                 <w:tc><w:p/></w:tc>
               </w:tr>"#,
        );

        // First row: horizontal merge
        assert_eq!(
            tbl.rows[0].cells[0].properties.as_ref().unwrap().grid_span,
            Some(2)
        );

        // Second row: vertical merge start
        assert_eq!(
            tbl.rows[1].cells[0].properties.as_ref().unwrap().v_merge,
            Some(VMerge::Restart)
        );

        // Third row: vertical merge continue
        assert_eq!(
            tbl.rows[2].cells[0].properties.as_ref().unwrap().v_merge,
            Some(VMerge::Continue)
        );
    }

    #[test]
    fn expanded_presentation_cell_properties_are_read() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="72" w:type="dxa"></w:tcW><w:shd w:val="clear" w:fill="FF0000"></w:shd><w:noWrap></w:noWrap><w:vAlign w:val="center"></w:vAlign><w:textDirection w:val="btLr"></w:textDirection><w:cnfStyle w:val="100000000000"></w:cnfStyle></w:tcPr><w:p/></w:tc></w:tr>"#,
        );

        let properties = table.rows[0].cells[0]
            .properties
            .as_ref()
            .expect("cell properties parse");
        assert_eq!(properties.width.as_ref().map(|width| width.w), Some(72));
        assert_eq!(
            properties
                .shading
                .as_ref()
                .and_then(|shading| shading.fill.as_deref()),
            Some("FF0000")
        );
        assert_eq!(properties.no_wrap, Some(true));
        assert_eq!(properties.v_align, Some(ST_VerticalJc::Center));
        assert_eq!(properties.text_direction.as_deref(), Some("btLr"));
        assert_eq!(properties.cnf_style.as_deref(), Some("100000000000"));
    }

    #[test]
    fn explicit_false_table_toggles_remain_false() {
        for false_value in ["0", "false", "off"] {
            let table = parse_table(&format!(
                r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:trPr><w:cantSplit w:val="{false_value}"/><w:tblHeader w:val="{false_value}"/></w:trPr><w:tc><w:tcPr><w:noWrap w:val="{false_value}"/></w:tcPr><w:p/></w:tc></w:tr>"#,
            ));
            let row_properties = table.rows[0]
                .properties
                .as_ref()
                .expect("row properties parse");
            assert_eq!(row_properties.cant_split, Some(false));
            assert_eq!(row_properties.header, Some(false));
            let cell_properties = table.rows[0].cells[0]
                .properties
                .as_ref()
                .expect("cell properties parse");
            assert_eq!(cell_properties.no_wrap, Some(false));

            let mut output = Vec::new();
            table
                .to_xml(&mut Writer::new(&mut output))
                .expect("table writes");
            let output = String::from_utf8(output).expect("XML is UTF-8");
            assert!(output.contains(r#"<w:cantSplit w:val="false"/>"#));
            assert!(output.contains(r#"<w:tblHeader w:val="false"/>"#));
            assert!(output.contains(r#"<w:noWrap w:val="false"/>"#));

            let reopened = parse_table(
                output
                    .strip_prefix("<w:tbl>")
                    .and_then(|xml| xml.strip_suffix("</w:tbl>"))
                    .expect("serialized table wrapper"),
            );
            assert_eq!(
                reopened.rows[0].properties.as_ref().unwrap().cant_split,
                Some(false)
            );
            assert_eq!(
                reopened.rows[0].properties.as_ref().unwrap().header,
                Some(false)
            );
            assert_eq!(
                reopened.rows[0].cells[0]
                    .properties
                    .as_ref()
                    .unwrap()
                    .no_wrap,
                Some(false)
            );
        }
    }

    #[test]
    fn foreign_cell_width_remains_raw_and_unmodelled() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:tcPr><ext:tcW xmlns:ext="urn:producer" ext:w="72" ext:type="dxa"/><w:tcW w:w="90" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr>"#,
        );
        let properties = table.rows[0].cells[0]
            .properties
            .as_ref()
            .expect("cell properties parse");

        assert_eq!(properties.width.as_ref().map(|width| width.w), Some(90));
        assert_eq!(
            properties.extra_xml,
            vec![(
                0,
                br#"<ext:tcW xmlns:ext="urn:producer" ext:w="72" ext:type="dxa"/>"#.to_vec(),
            )]
        );

        let mut output = Vec::new();
        table
            .to_xml(&mut Writer::new(&mut output))
            .expect("table writes");
        let output = String::from_utf8(output).expect("XML is UTF-8");
        let foreign = output
            .find(r#"<ext:tcW xmlns:ext="urn:producer" ext:w="72" ext:type="dxa"/>"#)
            .expect("foreign width writes");
        let typed = output.find("<w:tcW").expect("typed width writes");
        assert!(
            foreign < typed,
            "foreign width stays before typed width: {output}"
        );
    }

    #[test]
    fn aliased_cell_width_uses_in_scope_word_bindings() {
        let word_namespace = crate::namespace::W_NS;
        let xml = format!(
            r#"<q:tbl xmlns:q="{word_namespace}"><q:tblGrid><q:gridCol q:w="100"/></q:tblGrid><q:tr><q:tc><q:tcPr><q:tcW q:w="72" q:type="dxa"/></q:tcPr><q:p/></q:tc></q:tr></q:tbl>"#
        );
        let mut reader = Reader::from_str(&xml);
        let mut buffer = Vec::new();
        let table = loop {
            match reader.read_event_into(&mut buffer) {
                Ok(Event::Start(element))
                    if matches_local_name(element.name().as_ref(), b"tbl") =>
                {
                    let prefixes = word_prefixes_at(&element, &[], None).expect("root bindings");
                    break CT_Tbl::from_xml_with_prefixes(&mut reader, &prefixes)
                        .expect("table parses");
                }
                Ok(Event::Eof) => panic!("missing table"),
                Ok(_) => {}
                Err(error) => panic!("invalid fixture: {error}"),
            }
            buffer.clear();
        };

        assert_eq!(
            table.rows[0].cells[0]
                .properties
                .as_ref()
                .and_then(|properties| properties.width.as_ref())
                .map(|width| width.w),
            Some(72)
        );
    }

    #[test]
    fn cell_property_preserves_child_binding_declared_on_owner() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:tcPr xmlns:ext="urn:producer"><ext:property ext:value="kept"/></w:tcPr><w:p/></w:tc></w:tr>"#,
        );
        let properties = table.rows[0].cells[0]
            .properties
            .as_ref()
            .expect("cell properties parse");

        assert_eq!(
            properties.extra_xml,
            vec![(
                0,
                br#"<ext:property ext:value="kept" xmlns:ext="urn:producer"/>"#.to_vec(),
            )]
        );

        let mut output = Vec::new();
        table
            .to_xml(&mut Writer::new(&mut output))
            .expect("table writes");
        let output = String::from_utf8(output).expect("XML is UTF-8");
        assert!(
            output.contains(r#"<ext:property ext:value="kept" xmlns:ext="urn:producer"/>"#),
            "preserved child keeps its owner-local namespace binding: {output}"
        );
    }

    #[test]
    fn cell_property_preserves_child_binding_declared_on_cell() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc xmlns:ext="urn:producer"><w:tcPr><ext:property ext:value="kept"/></w:tcPr><w:p/></w:tc></w:tr>"#,
        );
        let properties = table.rows[0].cells[0]
            .properties
            .as_ref()
            .expect("cell properties parse");

        assert_eq!(
            properties.extra_xml,
            vec![(
                0,
                br#"<ext:property ext:value="kept" xmlns:ext="urn:producer"/>"#.to_vec(),
            )]
        );

        let mut output = Vec::new();
        table
            .to_xml(&mut Writer::new(&mut output))
            .expect("table writes");
        let output = String::from_utf8(output).expect("XML is UTF-8");
        assert!(
            output.contains(r#"<ext:property ext:value="kept" xmlns:ext="urn:producer"/>"#),
            "preserved child keeps its cell-local namespace binding: {output}"
        );
    }

    #[test]
    fn foreign_same_name_after_later_property_keeps_current_boundary() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:textDirection w:val="btLr"/><ext:tcW xmlns:ext="urn:producer" ext:w="72"/><w:tcFitText/><w:vAlign w:val="center"/></w:tcPr><w:p/></w:tc></w:tr>"#,
        );
        let properties = table.rows[0].cells[0]
            .properties
            .as_ref()
            .expect("cell properties parse");

        assert!(properties.width.is_none());
        assert_eq!(
            properties.extra_xml,
            vec![
                (
                    10,
                    br#"<ext:tcW xmlns:ext="urn:producer" ext:w="72"/>"#.to_vec(),
                ),
                (10, br#"<w:tcFitText/>"#.to_vec()),
            ]
        );

        let mut output = Vec::new();
        table
            .to_xml(&mut Writer::new(&mut output))
            .expect("table writes");
        let output = String::from_utf8(output).expect("XML is UTF-8");
        let direction = output
            .find("<w:textDirection")
            .expect("text direction writes");
        let foreign = output.find("<ext:tcW").expect("foreign width writes");
        let fit = output.find("<w:tcFitText").expect("fit text writes");
        let align = output.find("<w:vAlign").expect("alignment writes");
        assert!(
            direction < foreign && foreign < fit && fit < align,
            "foreign child stays at its later schema boundary: {output}"
        );
    }

    #[test]
    fn self_closing_cell_margins_are_the_same_typed_value_as_expanded_empty_margins() {
        for margins in [
            r#"<w:tcMar/>"#,
            r#"<w:tcMar />"#,
            r#"<w:tcMar></w:tcMar>"#,
            r#"<q:tcMar xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#,
            r#"<tcMar xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#,
        ] {
            let table = parse_table(&format!(
                "<w:tr><w:tc><w:tcPr>{margins}</w:tcPr><w:p/></w:tc></w:tr>"
            ));
            let properties = table.rows[0].cells[0].properties.as_ref().unwrap();
            assert_eq!(
                properties.cell_margin,
                Some(CT_TblCellMar::default()),
                "{margins}"
            );
            assert!(properties.extra_xml.is_empty(), "{margins}");

            let output = table_to_xml(&table);
            let reparsed = parse_scoped_table(&output).unwrap();
            assert_eq!(
                reparsed.rows[0].cells[0].properties,
                table.rows[0].cells[0].properties
            );
        }
    }

    #[test]
    fn foreign_or_attributed_empty_cell_margins_remain_preserved_unmodeled_xml() {
        for margins in [
            r#"<ext:tcMar xmlns:ext="urn:producer"/>"#,
            r#"<w:tcMar xmlns:w="urn:producer"/>"#,
            r#"<w:tcMar w:unknown="retained"/>"#,
            r#"<w:tcMar unknown="retained"/>"#,
            r#"<w:tcMar w:w="0"/>"#,
            r#"<w:tcMar xmlns:ext="urn:producer" ext:unknown="retained"/>"#,
        ] {
            let table = parse_table(&format!(
                "<w:tr><w:tc><w:tcPr>{margins}</w:tcPr><w:p/></w:tc></w:tr>"
            ));
            let properties = table.rows[0].cells[0].properties.as_ref().unwrap();
            assert!(properties.cell_margin.is_none(), "{margins}");
            assert_eq!(properties.extra_xml.len(), 1, "{margins}");
            let raw = std::str::from_utf8(&properties.extra_xml[0].1).unwrap();
            assert_eq!(raw, margins);
            let output = table_to_xml(&table);
            assert!(output.contains(raw), "{margins}");
            let reparsed = parse_scoped_table(&output).unwrap();
            assert_eq!(
                reparsed.rows[0].cells[0]
                    .properties
                    .as_ref()
                    .unwrap()
                    .extra_xml,
                properties.extra_xml,
                "{margins}"
            );
        }
    }

    #[test]
    fn unmodelled_standard_cell_properties_keep_absolute_slots_after_typed_mutation() {
        let mut table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:hMerge/><w:tcMar/><w:hideMark/><w:headers/><w:cellIns/><w:cellDel/><w:cellMerge/><w:tcPrChange/></w:tcPr><w:p/></w:tc></w:tr>"#,
        );
        let properties = table.rows[0].cells[0]
            .properties
            .as_ref()
            .expect("cell properties parse");
        assert_eq!(properties.h_merge.as_deref(), Some(""));
        assert_eq!(properties.cell_margin, Some(CT_TblCellMar::default()));
        assert_eq!(
            properties.extra_xml,
            vec![
                (12, br#"<w:hideMark/>"#.to_vec()),
                (13, br#"<w:headers/>"#.to_vec()),
                (14, br#"<w:cellIns/>"#.to_vec()),
                (15, br#"<w:cellDel/>"#.to_vec()),
                (16, br#"<w:cellMerge/>"#.to_vec()),
                (17, br#"<w:tcPrChange/>"#.to_vec()),
            ]
        );

        let properties = table.rows[0].cells[0]
            .properties
            .as_mut()
            .expect("cell properties parse");
        properties.grid_span = Some(2);
        properties.v_merge = Some(VMerge::Restart);
        properties.no_wrap = Some(true);
        properties.text_direction = Some("btLr".to_owned());
        properties.v_align = Some(ST_VerticalJc::Center);

        let mut output = Vec::new();
        table
            .to_xml(&mut Writer::new(&mut output))
            .expect("table writes");
        let output = String::from_utf8(output).expect("XML is UTF-8");
        let positions = [
            "<w:gridSpan",
            "<w:hMerge",
            "<w:vMerge",
            "<w:noWrap",
            "<w:tcMar",
            "<w:textDirection",
            "<w:vAlign",
            "<w:hideMark",
            "<w:headers",
            "<w:cellIns",
            "<w:cellDel",
            "<w:cellMerge",
            "<w:tcPrChange",
        ]
        .map(|element| output.find(element).expect("cell property writes"));
        assert!(
            positions.windows(2).all(|pair| pair[0] < pair[1]),
            "typed mutations retain the absolute cell-property order: {output}"
        );
    }

    #[test]
    fn invalid_structural_cell_merge_values_fail_to_parse() {
        let zero_span = r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val="0"/></w:tcPr><w:p/></w:tc></w:tr>"#;
        let bad_merge = r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:vMerge w:val="sideways"/></w:tcPr><w:p/></w:tc></w:tr>"#;

        for xml in [zero_span, bad_merge] {
            let table_xml = format!("<w:tbl>{xml}</w:tbl>");
            let mut reader = Reader::from_str(&table_xml);
            let mut buffer = Vec::new();
            loop {
                match reader.read_event_into(&mut buffer) {
                    Ok(Event::Start(element))
                        if matches_local_name(element.name().as_ref(), b"tbl") =>
                    {
                        assert!(CT_Tbl::from_xml(&mut reader).is_err(), "{xml}");
                        break;
                    }
                    Ok(Event::Eof) => panic!("missing table"),
                    Ok(_) => {}
                    Err(error) => panic!("invalid fixture: {error}"),
                }
                buffer.clear();
            }
        }
    }

    #[test]
    fn parse_table_borders() {
        let tbl = parse_table(
            r#"<w:tblPr>
                 <w:tblBorders>
                   <w:top w:val="single" w:sz="4" w:color="000000"/>
                   <w:bottom w:val="single" w:sz="4" w:color="000000"/>
                   <w:left w:val="single" w:sz="4" w:color="000000"/>
                   <w:right w:val="single" w:sz="4" w:color="000000"/>
                   <w:insideH w:val="single" w:sz="4" w:color="000000"/>
                   <w:insideV w:val="single" w:sz="4" w:color="000000"/>
                 </w:tblBorders>
               </w:tblPr>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr><w:tc><w:p/></w:tc></w:tr>"#,
        );

        let borders = tbl.properties.unwrap().borders.unwrap();
        assert_eq!(borders.top.unwrap().val, ST_Border::Single);
        assert_eq!(borders.inside_h.unwrap().val, ST_Border::Single);
        assert_eq!(borders.inside_v.unwrap().val, ST_Border::Single);
    }

    #[test]
    fn parse_cell_shading() {
        let tbl = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr>
                 <w:tc>
                   <w:tcPr><w:shd w:val="clear" w:fill="FFFF00"/></w:tcPr>
                   <w:p/>
                 </w:tc>
               </w:tr>"#,
        );

        let shd = tbl.rows[0].cells[0]
            .properties
            .as_ref()
            .unwrap()
            .shading
            .as_ref()
            .unwrap();
        assert_eq!(shd.fill, Some("FFFF00".to_string()));
    }

    #[test]
    fn parse_row_properties() {
        let tbl = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr>
                 <w:trPr>
                   <w:trHeight w:val="720" w:hRule="exact"/>
                   <w:tblHeader/>
                   <w:gridBefore w:val="1"/>
                   <w:gridAfter w:val="2"/>
                 </w:trPr>
                 <w:tc><w:p/></w:tc>
               </w:tr>"#,
        );

        let tr_pr = tbl.rows[0].properties.as_ref().unwrap();
        assert_eq!(tr_pr.height, Some(Twips(720)));
        assert_eq!(tr_pr.height_rule, Some("exact".to_string()));
        assert_eq!(tr_pr.header, Some(true));
        assert_eq!(tr_pr.grid_before, Some(1));
        assert_eq!(tr_pr.grid_after, Some(2));
    }

    #[test]
    fn row_properties_write_grid_offsets_in_schema_order() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr>
                 <w:trPr>
                   <w:gridBefore w:val="1"/>
                   <w:gridAfter w:val="2"/>
                   <w:cantSplit/>
                   <w:trHeight w:val="720" w:hRule="exact"/>
                   <w:tblHeader/>
                   <w:jc w:val="center"/>
                 </w:trPr>
                 <w:tc><w:p/></w:tc>
               </w:tr>"#,
        );

        let xml = table_to_xml(&table);
        let children = [
            "<w:gridBefore",
            "<w:gridAfter",
            "<w:cantSplit",
            "<w:trHeight",
            "<w:tblHeader",
            "<w:jc",
        ];
        let positions = children.map(|child| xml.find(child).expect("row property writes"));

        assert!(positions.windows(2).all(|pair| pair[0] < pair[1]), "{xml}");
    }

    #[test]
    fn unmodelled_row_properties_keep_schema_slots_around_revision_markers() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr>
                 <w:trPr>
                   <w:divId w:val="7"/>
                   <w:ins w:id="1" w:author="Author"/>
                   <w:del w:id="2" w:author="Author"/>
                   <w:trPrChange w:id="3" w:author="Author"/>
                 </w:trPr>
                 <w:tc><w:p/></w:tc>
               </w:tr>"#,
        );

        let properties = table.rows[0]
            .properties
            .as_ref()
            .expect("row properties parse");
        assert_eq!(
            properties.extra_xml,
            vec![
                (1, br#"<w:divId w:val="7"/>"#.to_vec()),
                (
                    14,
                    br#"<w:trPrChange w:id="3" w:author="Author"/>"#.to_vec(),
                ),
            ]
        );

        let xml = table_to_xml(&table);
        let division = xml.find("<w:divId").expect("division writes");
        let insertion = xml.find("<w:ins").expect("insertion writes");
        let deletion = xml.find("<w:del").expect("deletion writes");
        let change = xml.find("<w:trPrChange").expect("change writes");
        assert!(
            division < insertion && insertion < deletion && deletion < change,
            "row properties retain schema order: {xml}"
        );
    }

    #[test]
    fn row_property_children_keep_bindings_declared_on_the_row_property_owner() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr>
                 <w:trPr xmlns:ext="urn:row-property">
                   <ext:property ext:value="kept"/>
                 </w:trPr>
                 <w:tc><w:p/></w:tc>
               </w:tr>"#,
        );

        let xml = table_to_xml(&table);
        assert!(
            xml.contains(r#"<ext:property ext:value="kept" xmlns:ext="urn:row-property"/>"#),
            "row property child keeps the owner's namespace binding: {xml}"
        );

        let inner = xml
            .strip_prefix("<w:tbl>")
            .and_then(|xml| xml.strip_suffix("</w:tbl>"))
            .expect("serialized table wrapper");
        let reopened = parse_table(inner);
        assert_eq!(
            reopened.rows[0]
                .properties
                .as_ref()
                .expect("row properties reopen")
                .extra_xml,
            vec![(
                0,
                br#"<ext:property ext:value="kept" xmlns:ext="urn:row-property"/>"#.to_vec(),
            )]
        );
    }

    #[test]
    fn malformed_row_revision_markers_keep_their_distinct_schema_slots() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr>
                 <w:trPr>
                   <w:ins w:id="bad-ins" w:author="Author"/>
                   <w:ins w:id="1" w:author="Author"/>
                   <w:del w:id="bad-del" w:author="Author"/>
                   <w:del w:id="2" w:author="Author"/>
                   <w:trPrChange w:id="3" w:author="Author"/>
                 </w:trPr>
                 <w:tc><w:p/></w:tc>
               </w:tr>"#,
        );

        let properties = table.rows[0]
            .properties
            .as_ref()
            .expect("row properties parse");
        assert_eq!(properties.revision_xml_positions, vec![12, 13]);

        let xml = table_to_xml(&table);
        let malformed_insertion = xml.find(r#"w:id="bad-ins""#).expect("raw insertion writes");
        let insertion = xml.find(r#"w:id="1""#).expect("typed insertion writes");
        let malformed_deletion = xml.find(r#"w:id="bad-del""#).expect("raw deletion writes");
        let deletion = xml.find(r#"w:id="2""#).expect("typed deletion writes");
        let change = xml.find("<w:trPrChange").expect("change writes");
        assert!(
            malformed_insertion < insertion
                && insertion < malformed_deletion
                && malformed_deletion < deletion
                && deletion < change,
            "malformed row markers stay in their own schema slots: {xml}"
        );
    }

    #[test]
    fn foreign_grid_offsets_do_not_acquire_word_semantics() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr>
                 <w:trPr>
                   <ext:gridBefore xmlns:ext="urn:producer" ext:val="8"/>
                   <ext:gridAfter xmlns:ext="urn:producer" ext:val="9"/>
                 </w:trPr>
                 <w:tc><w:p/></w:tc>
               </w:tr>"#,
        );

        let properties = table.rows[0]
            .properties
            .as_ref()
            .expect("row properties parse");
        assert_eq!(properties.grid_before, None);
        assert_eq!(properties.grid_after, None);
        assert_eq!(properties.extra_xml.len(), 2);

        let xml = table_to_xml(&table);
        assert!(xml.contains(r#"<ext:gridBefore xmlns:ext="urn:producer" ext:val="8"/>"#));
        assert!(xml.contains(r#"<ext:gridAfter xmlns:ext="urn:producer" ext:val="9"/>"#));
        assert!(!xml.contains("<w:gridBefore"), "{xml}");
        assert!(!xml.contains("<w:gridAfter"), "{xml}");
    }

    #[test]
    fn foreign_row_revision_lookalikes_keep_their_observed_boundaries() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr>
                 <w:trPr>
                   <w:tblHeader/>
                   <ext:ins xmlns:ext="urn:producer"/>
                   <w:jc w:val="center"/>
                   <ext:del xmlns:ext="urn:producer"/>
                 </w:trPr>
                 <w:tc><w:p/></w:tc>
               </w:tr>"#,
        );

        let properties = table.rows[0]
            .properties
            .as_ref()
            .expect("row properties parse");
        assert!(properties.revision_xml.is_empty());
        assert_eq!(properties.extra_xml.len(), 2);

        let xml = table_to_xml(&table);
        let header = xml.find("<w:tblHeader").expect("header writes");
        let insertion = xml.find("<ext:ins").expect("foreign insertion writes");
        let alignment = xml.find("<w:jc").expect("alignment writes");
        let deletion = xml.find("<ext:del").expect("foreign deletion writes");
        assert!(
            header < insertion && insertion < alignment && alignment < deletion,
            "foreign lookalikes keep their observed boundaries: {xml}"
        );
    }

    #[test]
    fn border_children_keep_bindings_declared_on_border_owners() {
        let table = parse_table(
            r#"<w:tblPr>
                 <w:tblBorders xmlns:ext="urn:table-border">
                   <ext:diagonal ext:style="kept"/>
                 </w:tblBorders>
               </w:tblPr>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
               <w:tr>
                 <w:tc>
                   <w:tcPr>
                     <w:tcBorders xmlns:vendor="urn:cell-border">
                       <vendor:diagonal vendor:style="kept"/>
                     </w:tcBorders>
                   </w:tcPr>
                   <w:p/>
                 </w:tc>
               </w:tr>"#,
        );

        let xml = table_to_xml(&table);
        assert!(
            xml.contains(r#"<ext:diagonal ext:style="kept" xmlns:ext="urn:table-border"/>"#),
            "table border child keeps the owner's namespace binding: {xml}"
        );
        assert!(
            xml.contains(
                r#"<vendor:diagonal vendor:style="kept" xmlns:vendor="urn:cell-border"/>"#
            ),
            "cell border child keeps the owner's namespace binding: {xml}"
        );
    }

    #[test]
    fn table_border_children_keep_bindings_declared_only_on_the_table_owner() {
        let table = parse_scoped_table(
            r#"<w:tbl xmlns:ext="urn:table-owner">
                  <w:tblPr>
                    <w:tblBorders>
                      <ext:diagonal ext:style="kept"/>
                    </w:tblBorders>
                  </w:tblPr>
                  <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
                </w:tbl>"#,
        )
        .expect("table parses");

        let xml = table_to_xml(&table);
        assert!(
            xml.contains(r#"<ext:diagonal ext:style="kept" xmlns:ext="urn:table-owner"/>"#),
            "table border child keeps the outer table binding: {xml}"
        );

        let reopened = parse_scoped_table(&xml).expect("serialized table reopens");
        assert_eq!(
            reopened
                .properties
                .as_ref()
                .and_then(|properties| properties.borders.as_ref())
                .expect("table borders reopen")
                .extra_xml,
            vec![br#"<ext:diagonal ext:style="kept" xmlns:ext="urn:table-owner"/>"#.to_vec()]
        );
    }

    #[test]
    fn row_property_children_keep_bindings_declared_only_on_the_row_owner() {
        let table = parse_scoped_table(
            r#"<w:tbl>
                  <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
                  <w:tr xmlns:ext="urn:row-owner">
                    <w:trPr><ext:property ext:value="kept"/></w:trPr>
                    <w:tc><w:p/></w:tc>
                  </w:tr>
                </w:tbl>"#,
        )
        .expect("table parses");

        let xml = table_to_xml(&table);
        assert!(
            xml.contains(r#"<ext:property ext:value="kept" xmlns:ext="urn:row-owner"/>"#),
            "row property child keeps the outer row binding: {xml}"
        );

        let reopened = parse_scoped_table(&xml).expect("serialized table reopens");
        assert_eq!(
            reopened.rows[0]
                .properties
                .as_ref()
                .expect("row properties reopen")
                .extra_xml,
            vec![(
                0,
                br#"<ext:property ext:value="kept" xmlns:ext="urn:row-owner"/>"#.to_vec(),
            )]
        );
    }

    #[test]
    fn owner_bindings_survive_typed_content_controls_at_table_row_and_cell_levels() {
        let cases = [
            (
                "table",
                r#"<w:tbl xmlns:ext="urn:table-control">
                      <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
                      <w:sdt><w:sdtContent>
                        <w:tr>
                          <w:trPr><ext:property ext:value="kept"/></w:trPr>
                          <w:tc><w:p/></w:tc>
                        </w:tr>
                      </w:sdtContent></w:sdt>
                    </w:tbl>"#,
                "urn:table-control",
                "<ext:property",
            ),
            (
                "row",
                r#"<w:tbl>
                      <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
                      <w:tr xmlns:ext="urn:row-control">
                        <w:sdt><w:sdtContent>
                          <w:tc>
                            <w:tcPr><ext:property ext:value="kept"/></w:tcPr>
                            <w:p/>
                          </w:tc>
                        </w:sdtContent></w:sdt>
                      </w:tr>
                    </w:tbl>"#,
                "urn:row-control",
                "<ext:property",
            ),
            (
                "cell",
                r#"<w:tbl>
                      <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
                      <w:tr>
                        <w:tc xmlns:ext="urn:cell-control">
                          <w:sdt><w:sdtContent>
                            <w:tbl>
                              <w:tblPr><w:tblBorders><ext:diagonal/></w:tblBorders></w:tblPr>
                              <w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>
                            </w:tbl>
                          </w:sdtContent></w:sdt>
                        </w:tc>
                      </w:tr>
                    </w:tbl>"#,
                "urn:cell-control",
                "<ext:diagonal",
            ),
        ];

        for (level, source, namespace, retained_child) in cases {
            let table = parse_scoped_table(source).unwrap_or_else(|error| {
                panic!("{level} content control parses: {error}");
            });
            let xml = table_to_xml(&table);
            assert!(xml.contains(retained_child), "{level}: {xml}");
            assert!(
                xml.contains(&format!(r#"xmlns:ext="{namespace}""#)),
                "{level} control carries its outer owner binding: {xml}"
            );

            let reopened = parse_scoped_table(&xml).unwrap_or_else(|error| {
                panic!("{level} content control reopens: {error}");
            });
            let rewritten = table_to_xml(&reopened);
            assert!(rewritten.contains(retained_child), "{level}: {rewritten}");
            assert!(
                rewritten.contains(&format!(r#"xmlns:ext="{namespace}""#)),
                "{level} binding survives a second serialization: {rewritten}"
            );
        }
    }

    #[test]
    fn owner_bindings_survive_direct_raw_children_at_table_row_and_cell_levels() {
        let cases = [
            (
                "table",
                r#"<w:tbl xmlns:ext="urn:table-raw">
                      <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
                      <ext:block ext:value="kept"><ext:nested/></ext:block>
                      <ext:empty ext:value="kept"/>
                      <ext:tblGrid><ext:column/></ext:tblGrid>
                      <ext:tblGrid ext:value="empty"/>
                      <w:tr><w:tc><w:p/></w:tc></w:tr>
                    </w:tbl>"#,
                "urn:table-raw",
                vec!["<ext:block", "<ext:empty", "<ext:tblGrid"],
            ),
            (
                "row",
                r#"<w:tbl>
                      <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
                      <w:tr xmlns:ext="urn:row-raw">
                        <w:tblPrEx><ext:property ext:value="kept"/></w:tblPrEx>
                        <ext:block ext:value="kept"><ext:nested/></ext:block>
                        <ext:empty ext:value="kept"/>
                        <w:tc><w:p/></w:tc>
                      </w:tr>
                    </w:tbl>"#,
                "urn:row-raw",
                vec!["<w:tblPrEx", "<ext:block", "<ext:empty"],
            ),
            (
                "cell",
                r#"<w:tbl>
                      <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
                      <w:tr><w:tc xmlns:ext="urn:cell-raw">
                        <ext:block ext:value="kept"><ext:nested/></ext:block>
                        <ext:empty ext:value="kept"/>
                        <w:p/>
                      </w:tc></w:tr>
                    </w:tbl>"#,
                "urn:cell-raw",
                vec!["<ext:block", "<ext:empty"],
            ),
        ];

        for (level, source, namespace, retained_children) in cases {
            let table = parse_scoped_table(source).unwrap_or_else(|error| {
                panic!("{level} raw children parse: {error}");
            });
            let written = table_to_xml(&table);
            for child in &retained_children {
                assert!(
                    written.contains(child),
                    "{level} retains {child}: {written}"
                );
            }
            assert!(
                written.contains(&format!(r#"xmlns:ext="{namespace}""#)),
                "{level} raw child carries its owner binding: {written}"
            );

            let reopened = parse_scoped_table(&written).unwrap_or_else(|error| {
                panic!("{level} raw children reopen: {error}");
            });
            let rewritten = table_to_xml(&reopened);
            for child in &retained_children {
                assert!(
                    rewritten.contains(child),
                    "{level} retains {child} after a second serialization: {rewritten}"
                );
            }
            assert!(
                rewritten.contains(&format!(r#"xmlns:ext="{namespace}""#)),
                "{level} owner binding survives a second serialization: {rewritten}"
            );
        }
    }

    #[test]
    fn table_property_exception_is_preserved_as_row_formatting() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tblPrEx><w:shd w:val="clear" w:color="auto" w:fill="ced7e7"/></w:tblPrEx><w:trPr><w:trHeight w:val="290" w:hRule="atLeast"/></w:trPr><w:tc><w:p/></w:tc></w:tr>"#,
        );
        let row = &table.rows[0];

        assert_eq!(
            row.table_property_exception.as_deref(),
            Some(
                br#"<w:tblPrEx><w:shd w:val="clear" w:color="auto" w:fill="ced7e7"/></w:tblPrEx>"#
                    .as_slice()
            )
        );

        let xml = table_to_xml(&table);
        let exception = xml.find("<w:tblPrEx>").expect("exception writes");
        let properties = xml.find("<w:trPr>").expect("row properties write");
        assert!(exception < properties, "tblPrEx must precede trPr: {xml}");
    }

    /// Word and Google Docs write revision-save and paragraph identities on
    /// every row. A row used to be written back with a bare start tag, so any
    /// save of an edited model lost them.
    #[test]
    fn fx211_root_namespace_values_and_opaque_children_preserve_authority() {
        let uri = crate::namespace::W_NS;
        let mc = crate::namespace::MC_NS;
        let mut failures = Vec::new();
        for attribute in [
            "mc:Ignorable=\"w\"",
            "mc:ProcessContent=\"w:future\"",
            "xsi:type=\"w:Future\"",
        ] {
            let xml = format!(
                r#"<q:tc xmlns:q="{uri}" xmlns:w="urn:producer" w:keep="retained" xmlns:mc="{mc}" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" {attribute}><q:p/></q:tc>"#
            );
            let cell = CT_Tc::from_xml_fragment_checked(xml.as_bytes()).unwrap();
            let mut output = Vec::new();
            match cell.to_xml(&mut Writer::new(&mut output)) {
                Err(error) if error.to_string().contains("namespace-valued") => {}
                _ => failures.push(format!(
                    "unsupported foreign-w QName value accepted: {attribute}"
                )),
            }
        }
        let xml = format!(
            r#"<q:tc xmlns:q="{uri}" xmlns:w="urn:producer" w:keep="retained" xmlns:mc="{mc}" mc:Ignorable="rdocxProducer" xmlns:rdocxProducer="urn:qname-only" xmlns:x="urn:opaque-attribute" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" x:text="literal w:Future remains unchanged"><q:p><q:r><q:t>visible</q:t><w:opaque w:label="source"><w:child/></w:opaque><x:qnameOnly xsi:type="w:Future"/></q:r></q:p></q:tc>"#
        );
        let cell = CT_Tc::from_xml_fragment_checked(xml.as_bytes()).unwrap();
        let mut output = Vec::new();
        cell.to_xml(&mut Writer::new(&mut output)).unwrap();
        let output = String::from_utf8(output).unwrap();
        if !output.contains("xmlns:rdocxProducer=\"urn:qname-only\"") {
            failures.push(format!("QName-only binding hijacked: {output}"));
        }
        assert!(output.contains("literal w:Future remains unchanged"));
        let wrapped =
            format!(r#"<w:document xmlns:w="{uri}"><w:body>{output}</w:body></w:document>"#);
        let mut reader = quick_xml::NsReader::from_str(&wrapped);
        let mut buffer = Vec::new();
        loop {
            let (namespace, event) = reader.read_resolved_event_into(&mut buffer).unwrap();
            if let Event::Start(ref element) = event
                && element.local_name().as_ref() == b"opaque"
                && !matches!(namespace, quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(bound)) if bound == b"urn:producer")
            {
                failures.push(format!("opaque child lost producer namespace: {output}"));
            }
            if let Event::Empty(ref element) = event
                && element.local_name().as_ref() == b"qnameOnly"
            {
                let (binding, _) = reader
                    .resolver()
                    .resolve_element(quick_xml::name::QName(b"w:Future"));
                if !matches!(binding, quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(bound)) if bound == b"urn:producer")
                {
                    failures.push(format!(
                        "opaque QName-only child lost producer binding: {output}"
                    ));
                }
            }
            if matches!(event, Event::Eof) {
                break;
            }
            buffer.clear();
        }
        assert!(
            failures.is_empty(),
            "namespace-value and opaque-source gaps: {failures:?}"
        );
    }

    #[test]
    fn fx211_table_cell_foreign_w_root_attributes_preserve_expanded_names() {
        let uri = crate::namespace::W_NS;
        let mut failures = Vec::new();
        for local in ["tbl", "tc"] {
            let content = if local == "tbl" {
                "<q:tblGrid><q:gridCol q:w=\"1440\"/></q:tblGrid><q:tr><q:tc><q:p><q:r><q:t>value</q:t></q:r></q:p></q:tc></q:tr>"
            } else {
                "<q:p><q:r><q:t>value</q:t></q:r></q:p>"
            };
            let xml = format!(
                r#"<q:{local} xmlns:q="{uri}" xmlns:w="urn:producer" w:keep="retained" xmlns:rdocxProducer="urn:other" rdocxProducer:keep="other">{content}</q:{local}>"#
            );
            let mut output = Vec::new();
            if local == "tbl" {
                CT_Tbl::from_xml_fragment_checked(xml.as_bytes())
                    .unwrap()
                    .to_xml(&mut Writer::new(&mut output))
                    .unwrap();
            } else {
                CT_Tc::from_xml_fragment_checked(xml.as_bytes())
                    .unwrap()
                    .to_xml(&mut Writer::new(&mut output))
                    .unwrap();
            }
            let output = String::from_utf8(output).unwrap();
            let wrapped =
                format!(r#"<w:document xmlns:w="{uri}"><w:body>{output}</w:body></w:document>"#);
            let mut reader = quick_xml::NsReader::from_str(&wrapped);
            let mut buffer = Vec::new();
            let mut seen = false;
            loop {
                let (namespace, event) = reader.read_resolved_event_into(&mut buffer).unwrap();
                if let Event::Start(ref element) = event
                    && element.local_name().as_ref() == local.as_bytes()
                {
                    seen = true;
                    if !matches!(namespace, quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(bound)) if bound == uri.as_bytes())
                    {
                        failures.push(format!("{local} lost Word namespace: {output}"));
                    }
                    let mut producer = false;
                    let mut other = false;
                    for attribute in element.attributes() {
                        let attribute = attribute.unwrap();
                        let (namespace, name) = reader.resolver().resolve_attribute(attribute.key);
                        if name.as_ref() == b"keep" {
                            producer |= matches!(namespace, quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(bound)) if bound == b"urn:producer")
                                && attribute.value.as_ref() == b"retained";
                            other |= matches!(namespace, quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(bound)) if bound == b"urn:other")
                                && attribute.value.as_ref() == b"other";
                        }
                    }
                    assert!(producer && other, "{output}");
                    break;
                }
                if matches!(event, Event::Eof) {
                    break;
                }
                buffer.clear();
            }
            assert!(seen);
        }
        assert!(failures.is_empty(), "foreign root collision: {failures:?}");
    }

    #[test]
    fn fx211_table_cell_root_attributes_survive_native_reopen() {
        let xml = format!(
            r#"<w:document xmlns:w="{}"><w:body><w:tbl xmlns:x="urn:producer" x:table='retained'><w:tblGrid><w:gridCol w:w="1440"/></w:tblGrid><w:tr><w:tc xmlns:y="urn:cell" y:cell='retained'><w:p><w:r><w:t>value</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>"#,
            crate::namespace::W_NS
        );
        let document = crate::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let saved = String::from_utf8(document.to_xml().unwrap()).unwrap();
        assert!(
            saved.contains("x:table=\"retained\""),
            "table attributes disappeared: {saved}"
        );
        assert!(
            saved.contains("y:cell=\"retained\""),
            "cell attributes disappeared: {saved}"
        );
        let reopened = crate::document::CT_Document::from_xml(saved.as_bytes()).unwrap();
        assert_eq!(reopened.to_xml().unwrap(), saved.as_bytes());
    }

    #[test]
    fn row_root_attributes_survive_serialization_in_source_order() {
        const IDENTITY: &str =
            r#"w:rsidR="00A1B2C3" w:rsidTr="00A1B2C4" w14:paraId="1A2B3C4D" w14:textId="5E6F7A8B""#;
        let cell = r#"<w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc>"#;
        let xml = format!(
            r#"<w:tbl xmlns:w="{}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr {IDENTITY}><w:bookmarkStart w:id="1" w:name="b"/>{cell}</w:tr><w:sdt><w:sdtContent><w:tr {IDENTITY}>{cell}</w:tr><w:tr {IDENTITY}/></w:sdtContent></w:sdt><w:tr {IDENTITY}/></w:tbl>"#,
            crate::namespace::W_NS
        );
        let mut table = parse_scoped_table(&xml).unwrap();
        let direct = &table.rows[0];
        assert_eq!(direct.cells.len(), 1);
        assert!(
            direct
                .extra_xml
                .iter()
                .any(|(position, raw)| CT_Row::raw_is_root_attributes(*position, raw))
        );
        table.rows[0].cells.push(CT_Tc::new());

        let written = table_to_xml(&table);
        assert_eq!(
            written.matches(&format!("<w:tr {IDENTITY}")).count(),
            4,
            "{written}"
        );
        assert!(!written.contains("rdocxRootAttributes"), "{written}");
        assert!(
            written.contains(r#"<w:bookmarkStart w:id="1" w:name="b"/><w:tc>"#),
            "{written}"
        );
        let reparsed = parse_scoped_table(&written.replacen(
            "<w:tbl>",
            &format!(
                r#"<w:tbl xmlns:w="{}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">"#,
                crate::namespace::W_NS
            ),
            1,
        ))
        .unwrap();
        assert_eq!(table_to_xml(&reparsed), written);
    }

    #[test]
    fn unmodelled_table_property_groups_are_retained() {
        let table = parse_table(
            r#"<w:tblPr><ext:span xmlns:ext="urn:producer"/><w:tblBorders><w:diagonalDown/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:trPr><w:divId w:val="1"/></w:trPr><w:tc><w:tcPr><w:fitText/></w:tcPr><w:p/></w:tc></w:tr>"#,
        );

        let table_properties = table.properties.as_ref().expect("table properties parse");
        assert_eq!(table_properties.extra_xml.len(), 1);
        assert_eq!(
            table_properties
                .borders
                .as_ref()
                .expect("table borders parse")
                .extra_xml
                .len(),
            1
        );
        assert_eq!(
            table.rows[0]
                .properties
                .as_ref()
                .expect("row properties parse")
                .extra_xml
                .len(),
            1
        );
        assert_eq!(
            table.rows[0].cells[0]
                .properties
                .as_ref()
                .expect("cell properties parse")
                .extra_xml
                .len(),
            1
        );
    }

    #[test]
    fn unmodelled_table_properties_keep_schema_slots_before_change() {
        let table = parse_table(
            r#"<w:tblPr>
                 <ext:before xmlns:ext="urn:producer"/>
                 <w:tblOverlap w:val="never"/>
                 <w:tblW w:w="5000" w:type="dxa"/>
                 <ext:between xmlns:ext="urn:producer"/>
                 <w:jc w:val="center"/>
                 <w:tblCaption w:val="caption"/>
                 <w:tblPrChange/>
               </w:tblPr>
               <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>"#,
        );

        let properties = table.properties.as_ref().expect("table properties parse");
        assert_eq!(properties.overlap, Some(ST_TblOverlap::Never));
        assert_eq!(properties.caption.as_deref(), Some("caption"));
        assert_eq!(
            properties.extra_xml,
            vec![
                (0, br#"<ext:before xmlns:ext="urn:producer"/>"#.to_vec()),
                (7, br#"<ext:between xmlns:ext="urn:producer"/>"#.to_vec(),),
            ]
        );

        let xml = table_to_xml(&table);
        let leading = xml.find("<ext:before").expect("leading extension writes");
        let overlap = xml.find("<w:tblOverlap").expect("overlap writes");
        let width = xml.find("<w:tblW").expect("width writes");
        let extension = xml.find("<ext:between").expect("extension writes");
        let alignment = xml.find("<w:jc").expect("alignment writes");
        let caption = xml.find("<w:tblCaption").expect("caption writes");
        let change = xml.find("<w:tblPrChange").expect("change writes");

        assert!(
            leading < overlap
                && overlap < width
                && width < extension
                && extension < alignment
                && alignment < caption
                && caption < change,
            "{xml}"
        );
    }

    #[test]
    fn table_layout_reads_the_schema_type_attribute() {
        let table = parse_table(concat!(
            r#"<w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>"#,
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid>"#,
        ));

        assert_eq!(table.properties.unwrap().layout.as_deref(), Some("fixed"));
    }

    #[test]
    fn round_trip_table() {
        let mut tbl = CT_Tbl::new();
        tbl.properties = Some(CT_TblPr {
            width: Some(CT_TblWidth::dxa(9000)),
            borders: Some(CT_TblBorders {
                top: Some(CT_BorderEdge {
                    val: ST_Border::Single,
                    sz: Some(4),
                    space: Some(0),
                    color: Some("000000".to_string()),
                    extra_attributes: Vec::new(),
                    source_xml: None,
                }),
                bottom: Some(CT_BorderEdge {
                    val: ST_Border::Single,
                    sz: Some(4),
                    space: Some(0),
                    color: Some("000000".to_string()),
                    extra_attributes: Vec::new(),
                    source_xml: None,
                }),
                ..Default::default()
            }),
            ..Default::default()
        });
        tbl.grid = Some(CT_TblGrid {
            columns: vec![
                CT_TblGridCol { width: Twips(4500) },
                CT_TblGridCol { width: Twips(4500) },
            ],
            ..Default::default()
        });

        let mut row = CT_Row::new();
        let mut cell1 = CT_Tc::new();
        cell1.paragraphs_mut()[0].add_run("Hello");
        let mut cell2 = CT_Tc::new();
        cell2.paragraphs_mut()[0].add_run("World");
        row.cells.push(cell1);
        row.cells.push(cell2);
        tbl.rows.push(row);

        // Serialize
        let mut output = Vec::new();
        let mut writer = Writer::new(&mut output);
        tbl.to_xml(&mut writer).unwrap();
        let xml = String::from_utf8(output).unwrap();

        // Parse back
        let parsed = parse_table(
            xml.strip_prefix("<w:tbl>")
                .unwrap()
                .strip_suffix("</w:tbl>")
                .unwrap(),
        );

        assert_eq!(parsed.rows.len(), 1);
        assert_eq!(parsed.rows[0].cells.len(), 2);
        assert_eq!(parsed.rows[0].cells[0].text(), "Hello");
        assert_eq!(parsed.rows[0].cells[1].text(), "World");

        let grid = parsed.grid.unwrap();
        assert_eq!(grid.columns.len(), 2);
        assert_eq!(grid.columns[0].width, Twips(4500));

        let borders = parsed.properties.unwrap().borders.unwrap();
        assert!(borders.top.is_some());
        assert!(borders.bottom.is_some());
    }

    #[test]
    fn nested_table_xml_round_trip() {
        use crate::text::CT_P;

        // Build a cell containing a paragraph + a nested table
        let mut outer_cell = CT_Tc::new();
        outer_cell.paragraphs_mut()[0].add_run("Before table");

        let mut nested_tbl = CT_Tbl::new();
        nested_tbl.grid = Some(CT_TblGrid {
            columns: vec![CT_TblGridCol { width: Twips(2000) }],
            ..Default::default()
        });
        let mut nested_row = CT_Row::new();
        let mut nested_cell = CT_Tc::new();
        nested_cell.paragraphs_mut()[0].add_run("Nested content");
        nested_row.cells.push(nested_cell);
        nested_tbl.rows.push(nested_row);

        outer_cell.content.push(CellContent::Table(nested_tbl));

        let mut after = CT_P::new();
        after.add_run("After table");
        outer_cell.content.push(CellContent::Paragraph(after));

        // Serialize
        let mut output = Vec::new();
        let mut writer = Writer::new(&mut output);
        outer_cell.to_xml(&mut writer).unwrap();
        let xml = String::from_utf8(output).unwrap();

        // Should contain nested <w:tbl>
        assert!(xml.contains("<w:tbl>"));
        assert!(xml.contains("Nested content"));

        // Parse back
        let inner_xml = xml
            .strip_prefix("<w:tc>")
            .unwrap()
            .strip_suffix("</w:tc>")
            .unwrap();
        let full_xml = format!(
            "<w:tc xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{inner_xml}</w:tc>"
        );
        let mut reader = Reader::from_str(&full_xml);
        reader.config_mut().trim_text(true);
        // Skip start tag
        loop {
            match reader.read_event() {
                Ok(Event::Start(e)) if e.local_name().as_ref() == b"tc" => break,
                _ => {}
            }
        }
        let parsed = CT_Tc::from_xml(&mut reader).unwrap();

        // Check structure: 2 paragraphs + 1 nested table
        assert_eq!(parsed.paragraphs().len(), 2);
        assert_eq!(parsed.paragraphs()[0].text(), "Before table");
        assert_eq!(parsed.paragraphs()[1].text(), "After table");

        // Check nested table
        let tables: Vec<_> = parsed
            .content
            .iter()
            .filter_map(|c| match c {
                CellContent::Table(t) => Some(t),
                _ => None,
            })
            .collect();
        assert_eq!(tables.len(), 1);
        assert_eq!(tables[0].rows.len(), 1);
        assert_eq!(tables[0].rows[0].cells[0].text(), "Nested content");
    }

    #[test]
    fn paragraphs_method_backward_compat() {
        let mut cell = CT_Tc::new();
        // Cell starts with one empty paragraph
        assert_eq!(cell.paragraphs().len(), 1);

        // Add a run to existing paragraph
        cell.paragraphs_mut()[0].add_run("First");

        // Add a nested table (should not appear in paragraphs())
        let nested = CT_Tbl::new();
        cell.content.push(CellContent::Table(nested));

        // Add another paragraph
        let mut p = CT_P::new();
        p.add_run("Second");
        cell.content.push(CellContent::Paragraph(p));

        // paragraphs() should return only the 2 CT_P items
        assert_eq!(cell.paragraphs().len(), 2);
        assert_eq!(cell.paragraphs()[0].text(), "First");
        assert_eq!(cell.paragraphs()[1].text(), "Second");

        // text() should concat paragraph text with newline separator
        assert_eq!(cell.text(), "First\nSecond");
    }

    #[test]
    fn self_closing_cell_paragraph_is_modeled() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr>"#,
        );
        let cell = &table.rows[0].cells[0];

        assert_eq!(cell.paragraphs().len(), 1);
        assert!(cell.paragraphs()[0].text().is_empty());
        assert!(table_to_xml(&table).contains("<w:p/>"));
    }

    /// Serialize a table and return the XML, for the fidelity tests below.
    fn table_to_xml(tbl: &CT_Tbl) -> String {
        let mut output = Vec::new();
        let mut writer = Writer::new(&mut output);
        tbl.to_xml(&mut writer).unwrap();
        String::from_utf8(output).unwrap()
    }

    /// Table children we do not model must survive a read and write cycle.
    ///
    /// These used to be dropped, which silently deleted whole rows, cells and
    /// paragraphs whenever they were wrapped in a content control, and lost
    /// the bookmarks that cross references and a table of figures rely on.
    #[test]
    fn unknown_table_children_round_trip() {
        const GRID: &str = r#"<w:tblGrid><w:gridCol w:w="4675"/></w:tblGrid>"#;

        for (label, inner) in [
            (
                "row wrapped in a content control",
                format!(
                    r#"{GRID}<w:sdt><w:sdtContent><w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:sdtContent></w:sdt>"#
                ),
            ),
            (
                "cell wrapped in a content control",
                format!(
                    r#"{GRID}<w:tr><w:sdt><w:sdtContent><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:sdtContent></w:sdt></w:tr>"#
                ),
            ),
            (
                "paragraph wrapped in a content control",
                format!(
                    r#"{GRID}<w:tr><w:tc><w:sdt><w:sdtContent><w:p><w:r><w:t>x</w:t></w:r></w:p></w:sdtContent></w:sdt></w:tc></w:tr>"#
                ),
            ),
            (
                "bookmark at table level",
                format!(
                    r#"{GRID}<w:bookmarkStart w:id="1" w:name="b"/><w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>"#
                ),
            ),
            (
                "bookmark at row level",
                format!(
                    r#"{GRID}<w:tr><w:bookmarkStart w:id="1" w:name="b"/><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>"#
                ),
            ),
        ] {
            let tbl = parse_table(&inner);
            let xml = table_to_xml(&tbl);
            assert_eq!(
                xml,
                format!("<w:tbl>{inner}</w:tbl>"),
                "{label} was not preserved"
            );
        }
    }

    /// A styled table must keep the markup that says which conditional parts
    /// of its style apply.
    ///
    /// `w:tblStyle` alone is not enough. `w:tblLook` and `w:cnfStyle` are what
    /// turn on the header row, banding and first column formatting, so losing
    /// them leaves the style name intact and the table drawn with base
    /// formatting only, which reads as the style having been lost.
    #[test]
    fn table_style_conditional_formatting_round_trips() {
        let inner = concat!(
            r#"<w:tblPr><w:tblStyle w:val="GridTable4-Accent1"/>"#,
            r#"<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>"#,
            r#"</w:tblPr><w:tblGrid><w:gridCol w:w="4675"/></w:tblGrid>"#,
            r#"<w:tr><w:trPr><w:cnfStyle w:val="100000000000"/></w:trPr>"#,
            r#"<w:tc><w:tcPr><w:cnfStyle w:val="001000000000"/></w:tcPr><w:p/></w:tc>"#,
            r#"</w:tr>"#,
        );
        let tbl = parse_table(inner);

        let look = tbl
            .properties
            .as_ref()
            .and_then(|p| p.look.as_ref())
            .expect("tblLook should be parsed");
        assert_eq!(look.val.as_deref(), Some("04A0"));
        assert_eq!(look.first_row, Some(true));
        assert_eq!(look.last_row, Some(false));
        assert_eq!(look.first_column, Some(true));
        assert_eq!(look.no_v_band, Some(true));

        assert_eq!(
            tbl.rows[0]
                .properties
                .as_ref()
                .and_then(|p| p.cnf_style.as_deref()),
            Some("100000000000")
        );
        assert_eq!(
            tbl.rows[0].cells[0]
                .properties
                .as_ref()
                .and_then(|p| p.cnf_style.as_deref()),
            Some("001000000000")
        );

        assert_eq!(
            table_to_xml(&tbl),
            format!("<w:tbl>{inner}</w:tbl>"),
            "the whole thing must survive a write"
        );
    }

    /// A row or cell carrying only cnfStyle is not empty.
    ///
    /// Both types skip writing their properties when every field is unset, so
    /// a new field that is not in that check is parsed and then silently
    /// dropped on the way out.
    #[test]
    fn properties_holding_only_cnf_style_are_still_written() {
        let tbl = parse_table(concat!(
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid>"#,
            r#"<w:tr><w:trPr><w:cnfStyle w:val="100000000000"/></w:trPr>"#,
            r#"<w:tc><w:tcPr><w:cnfStyle w:val="001000000000"/></w:tcPr><w:p/></w:tc></w:tr>"#,
        ));
        let xml = table_to_xml(&tbl);
        assert!(
            xml.contains(r#"<w:trPr><w:cnfStyle w:val="100000000000"/></w:trPr>"#),
            "{xml}"
        );
        assert!(
            xml.contains(r#"<w:tcPr><w:cnfStyle w:val="001000000000"/></w:tcPr>"#),
            "{xml}"
        );
    }

    /// OOXML booleans come in both spellings.
    #[test]
    fn tbl_look_accepts_either_boolean_spelling() {
        let tbl = parse_table(concat!(
            r#"<w:tblPr><w:tblLook w:firstRow="true" w:lastRow="false" w:noVBand="1"/></w:tblPr>"#,
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid>"#,
        ));
        let look = tbl
            .properties
            .as_ref()
            .and_then(|p| p.look.as_ref())
            .unwrap();
        assert_eq!(look.first_row, Some(true));
        assert_eq!(look.last_row, Some(false));
        assert_eq!(look.no_v_band, Some(true));
    }

    /// A self-closing tblPr or tblGrid must not be captured as extra XML.
    /// Both have a fixed position ahead of the rows, and extras are written
    /// from the row positions, so capturing them would reorder the children.
    #[test]
    fn self_closing_table_properties_are_not_reordered() {
        let contents =
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr>"#;
        let tbl = parse_table(&format!("<w:tblPr/>{contents}"));
        assert_eq!(tbl.properties, Some(CT_TblPr::default()));
        assert!(tbl.extra_xml.is_empty(), "tblPr must not be captured");
        let xml = table_to_xml(&tbl);
        assert!(
            xml.find("<w:tblPr>").unwrap() < xml.find("<w:tblGrid>").unwrap(),
            "tblPr must precede the grid: {xml}"
        );
        let paired = parse_table(&format!("<w:tblPr></w:tblPr>{contents}"));
        assert_eq!(tbl, paired, "empty spellings have the same properties");
        let reopened = parse_scoped_table(&xml).unwrap();
        assert_eq!(reopened, tbl);
        assert_eq!(table_to_xml(&reopened), xml);

        let uri = crate::namespace::W_NS;
        for property in [
            format!(r#"<q:tblPr xmlns:q="{uri}"/>"#),
            format!(r#"<w:tblPr xmlns:w="{uri}"/>"#),
        ] {
            let aliased = parse_scoped_table(&format!(
                r#"<w:tbl xmlns:w="{uri}">{property}{contents}</w:tbl>"#
            ))
            .unwrap();
            assert_eq!(aliased, tbl);
            assert_eq!(table_to_xml(&aliased), xml);
        }
        let foreign = parse_scoped_table(&format!(
            r#"<w:tbl xmlns:w="{uri}"><w:tblPr xmlns:w="urn:producer" w:keep="yes"/>{contents}</w:tbl>"#
        ))
        .unwrap();
        assert!(foreign.properties.is_none());
        assert_eq!(foreign.extra_xml.len(), 1);
        let foreign_xml = table_to_xml(&foreign);
        assert!(foreign_xml.contains(r#"xmlns:w="urn:producer" w:keep="yes""#));
        let reopened = parse_scoped_table(&foreign_xml).unwrap();
        assert!(reopened.properties.is_none());
        assert_eq!(table_to_xml(&reopened), foreign_xml);

        let absent = parse_table(contents);
        assert!(absent.properties.is_none());
        assert!(!table_to_xml(&absent).contains("<w:tblPr"));
    }

    #[test]
    fn cell_root_attribute_classification_keeps_position_and_writer_contract() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc xmlns:x="urn:F388" x:keep="yes"><w:p/></w:tc></w:tr>"#,
        );
        let cell = &table.rows[0].cells[0];
        let carriers = cell
            .extra_xml
            .iter()
            .filter(|(position, raw)| CT_Tc::raw_is_root_attributes(*position, raw))
            .collect::<Vec<_>>();
        assert_eq!(carriers.len(), 1);
        let (position, raw) = carriers[0];
        assert_eq!(*position, ROOT_ATTRIBUTES_POSITION);
        assert!(is_root_attribute_record(raw));
        assert!(!CT_Tc::raw_is_root_attributes(0, raw));
        assert!(!CT_Tc::raw_is_root_attributes(
            *position,
            b"<x:rdocxRootAttributes/>"
        ));
        assert!(!CT_Tc::raw_is_root_attributes(*position, b"<ordinary/>"));
        for bytes in [b"<rdocxRootAttributesTrailing/>".as_slice(), raw.as_slice()] {
            assert_eq!(
                CT_Tc::raw_is_root_attributes(*position, bytes),
                is_root_attribute_record(bytes),
                "existing prefix predicate is not a strict QName validator"
            );
        }
        let written = table_to_xml(&table);
        assert!(written.contains("x:keep=\"yes\""));
        assert!(written.contains("xmlns:x=\"urn:F388\""));
        assert!(!written.contains("rdocxRootAttributes"));
        let mut reader = Reader::from_str(&written);
        assert!(matches!(reader.read_event().unwrap(), Event::Start(_)));
        let reparsed = CT_Tbl::from_xml(&mut reader).unwrap();
        assert_eq!(reparsed.rows[0].cells[0].text(), cell.text());
    }

    #[test]
    fn fx488_tc_pr_hide_mark_reads_without_mutating_extra_xml() {
        for (xml, expected) in [
            (r#"<w:tcPr><w:hideMark/></w:tcPr>"#, true),
            (r#"<w:tcPr><w:hideMark w:val="1"/></w:tcPr>"#, true),
            (r#"<w:tcPr><w:hideMark w:val="true"/></w:tcPr>"#, true),
            (r#"<w:tcPr><w:hideMark w:val="on"/></w:tcPr>"#, true),
            (r#"<w:tcPr><w:hideMark w:val="0"/></w:tcPr>"#, false),
            (r#"<w:tcPr><w:hideMark w:val="false"/></w:tcPr>"#, false),
            (r#"<w:tcPr><w:hideMark w:val="off"/></w:tcPr>"#, false),
            (r#"<w:tcPr><w:hideMark w:val="&#48;"/></w:tcPr>"#, false),
            (r#"<w:tcPr><w:hideMark val="0"/></w:tcPr>"#, true),
            (r#"<w:tcPr><w:hideMark val="0" w:val="1"/></w:tcPr>"#, true),
            (
                r#"<w:tcPr><w0:hideMark xmlns:w0="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/></w:tcPr>"#,
                true,
            ),
            (
                r#"<w:tcPr><w0:hideMark xmlns:w0="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w0:val="0"/></w:tcPr>"#,
                false,
            ),
            (
                r#"<w:tcPr><w0:hideMark xmlns:w0="http://purl.oclc.org/ooxml/wordprocessingml/main"/></w:tcPr>"#,
                true,
            ),
            (
                r#"<w:tcPr><w0:hideMark xmlns:w0="http://purl.oclc.org/ooxml/wordprocessingml/main" w0:val="0"/></w:tcPr>"#,
                false,
            ),
            (
                r#"<w:tcPr><w:hideMark xmlns:x="urn:example" x:val="0"/></w:tcPr>"#,
                true,
            ),
            (
                r#"<w:tcPr><w:vAlign w:val="center"/><x:hideMark xmlns:x="urn:example"/></w:tcPr>"#,
                false,
            ),
            (r#"<w:tcPr><w:vAlign w:val="center"/></w:tcPr>"#, false),
        ] {
            let full = format!(
                r#"<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc>{xml}<w:p/></w:tc></w:tr>"#
            );
            let table = parse_table(&full);
            let props = table.rows[0].cells[0]
                .properties
                .as_ref()
                .expect("tcPr parses");
            assert_eq!(props.hide_mark(), expected, "for {xml}");
            // Preserved XML bytes stay untouched through save and reopen.
            let written = table_to_xml(&table);
            if xml.contains("hideMark") {
                assert!(written.contains("hideMark"), "lost hideMark in {written}");
            }
            let inner = written
                .strip_prefix("<w:tbl>")
                .and_then(|s| s.strip_suffix("</w:tbl>"))
                .expect("table wrapper");
            let reparsed = parse_table(inner);
            let reparsed_props = reparsed.rows[0].cells[0]
                .properties
                .as_ref()
                .expect("reparsed tcPr");
            assert_eq!(
                reparsed_props.hide_mark(),
                expected,
                "after reopen for {xml}"
            );
            assert_eq!(
                reparsed_props.extra_xml, props.extra_xml,
                "extra_xml mutated for {xml}"
            );
        }
    }

    #[test]
    fn fx510_explicit_end_tag_table_row_border_and_margin_properties_match_empty_forms() {
        let empty_xml = r#"<w:tblPr>
            <w:tblStyle w:val="TableGrid"/>
            <w:tblpPr w:leftFromText="180" w:rightFromText="180" w:horzAnchor="page" w:vertAnchor="text" w:tblpX="720" w:tblpY="360"/>
            <w:tblOverlap w:val="never"/>
            <w:tblW w:w="6000" w:type="dxa"/>
            <w:jc w:val="center"/>
            <w:tblCellSpacing w:w="40" w:type="dxa"/>
            <w:tblInd w:w="500" w:type="pct"/>
            <w:tblBorders>
                <w:top w:val="single" w:sz="4" w:color="112233"/>
                <w:left w:val="single" w:sz="4" w:color="112233"/>
                <w:bottom w:val="single" w:sz="4" w:color="112233"/>
                <w:right w:val="single" w:sz="4" w:color="112233"/>
                <w:insideH w:val="dashed" w:sz="6" w:color="445566"/>
                <w:insideV w:val="dotted" w:sz="6" w:color="445566"/>
            </w:tblBorders>
            <w:shd w:val="clear" w:fill="EEEEEE"/>
            <w:tblLayout w:type="fixed"/>
            <w:tblCellMar>
                <w:top w:w="60" w:type="dxa"/>
                <w:left w:w="120" w:type="dxa"/>
                <w:bottom w:w="60" w:type="dxa"/>
                <w:right w:w="120" w:type="dxa"/>
            </w:tblCellMar>
            <w:tblLook w:val="04A0" w:firstRow="1"/>
        </w:tblPr>
        <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
        <w:tr>
            <w:trPr>
                <w:trHeight w:val="480" w:hRule="exact"/>
                <w:jc w:val="right"/>
                <w:gridBefore w:val="1"/>
                <w:gridAfter w:val="1"/>
                <w:wBefore w:w="200" w:type="dxa"/>
                <w:wAfter w:w="200" w:type="dxa"/>
                <w:tblCellSpacing w:w="20" w:type="dxa"/>
            </w:trPr>
            <w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc>
        </w:tr>"#;

        let start_end_xml = r#"<w:tblPr>
            <w:tblStyle w:val="TableGrid"></w:tblStyle>
            <w:tblpPr w:leftFromText="180" w:rightFromText="180" w:horzAnchor="page" w:vertAnchor="text" w:tblpX="720" w:tblpY="360"></w:tblpPr>
            <w:tblOverlap w:val="never"></w:tblOverlap>
            <w:tblW w:w="6000" w:type="dxa"></w:tblW>
            <w:jc w:val="center"></w:jc>
            <w:tblCellSpacing w:w="40" w:type="dxa"></w:tblCellSpacing>
            <w:tblInd w:w="500" w:type="pct"></w:tblInd>
            <w:tblBorders>
                <w:top w:val="single" w:sz="4" w:color="112233"></w:top>
                <w:left w:val="single" w:sz="4" w:color="112233"></w:left>
                <w:bottom w:val="single" w:sz="4" w:color="112233"></w:bottom>
                <w:right w:val="single" w:sz="4" w:color="112233"></w:right>
                <w:insideH w:val="dashed" w:sz="6" w:color="445566"></w:insideH>
                <w:insideV w:val="dotted" w:sz="6" w:color="445566"></w:insideV>
            </w:tblBorders>
            <w:shd w:val="clear" w:fill="EEEEEE"></w:shd>
            <w:tblLayout w:type="fixed"></w:tblLayout>
            <w:tblCellMar>
                <w:top w:w="60" w:type="dxa"></w:top>
                <w:left w:w="120" w:type="dxa"></w:left>
                <w:bottom w:w="60" w:type="dxa"></w:bottom>
                <w:right w:w="120" w:type="dxa"></w:right>
            </w:tblCellMar>
            <w:tblLook w:val="04A0" w:firstRow="1"></w:tblLook>
        </w:tblPr>
        <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
        <w:tr>
            <w:trPr>
                <w:trHeight w:val="480" w:hRule="exact"></w:trHeight>
                <w:jc w:val="right"></w:jc>
                <w:gridBefore w:val="1"></w:gridBefore>
                <w:gridAfter w:val="1"></w:gridAfter>
                <w:wBefore w:w="200" w:type="dxa"></w:wBefore>
                <w:wAfter w:w="200" w:type="dxa"></w:wAfter>
                <w:tblCellSpacing w:w="20" w:type="dxa"></w:tblCellSpacing>
            </w:trPr>
            <w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc>
        </w:tr>"#;

        let empty_tbl = parse_table(empty_xml);
        let start_tbl = parse_table(start_end_xml);
        assert_eq!(start_tbl.properties, empty_tbl.properties);
        assert_eq!(start_tbl.rows[0].properties, empty_tbl.rows[0].properties);
        let pr = start_tbl.properties.as_ref().unwrap();
        assert_eq!(pr.style_id.as_deref(), Some("TableGrid"));
        assert!(pr.float_position.is_some());
        assert_eq!(pr.overlap, Some(ST_TblOverlap::Never));
        assert_eq!(pr.jc, Some(ST_Jc::Center));
        assert_eq!(pr.layout.as_deref(), Some("fixed"));
        assert!(pr.borders.as_ref().unwrap().top.is_some());
        assert_eq!(pr.cell_margin.as_ref().unwrap().left, Some(Twips(120)));
        assert!(pr.extra_xml.is_empty());
        assert!(
            start_tbl.rows[0]
                .properties
                .as_ref()
                .unwrap()
                .extra_xml
                .is_empty()
        );

        // Unexpected nested child inside paired leaf element is consumed cleanly,
        // and malformed paired leaf properties fall back to extra_xml without failing.
        let nested_and_bad_xml = r#"<w:tblPr>
            <w:tblW w:w="5000" w:type="dxa"><w:unexpected/></w:tblW>
            <w:tblInd w:w="bad" w:type="dxa"></w:tblInd>
            <w:jc w:val="right"></w:jc>
        </w:tblPr>
        <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
        <w:tr>
            <w:trPr>
                <w:trHeight w:val="bad"></w:trHeight>
                <w:tblHeader></w:tblHeader>
            </w:trPr>
            <w:tc><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc>
        </w:tr>"#;
        let nb_tbl = parse_table(nested_and_bad_xml);
        let nb_pr = nb_tbl.properties.as_ref().unwrap();
        assert_eq!(nb_pr.width.as_ref().map(|w| w.w), Some(5000));
        assert_eq!(nb_pr.jc, Some(ST_Jc::Right));
        assert!(nb_pr.indent.is_none());
        assert_eq!(nb_pr.extra_xml.len(), 1);
        let nb_tr = nb_tbl.rows[0].properties.as_ref().unwrap();
        assert_eq!(nb_tr.header, Some(true));
        assert!(nb_tr.height.is_none());
        assert_eq!(nb_tr.extra_xml.len(), 1);

        // styles.xml (StylesLayerObservation) parses explicit end-tag borders and cell margins.
        let styles_xml = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:style w:type="table" w:styleId="EndTagTbl">
            <w:tblPr>
              <w:tblW w:w="4800" w:type="dxa"></w:tblW>
              <w:tblBorders><w:top w:val="single" w:sz="8" w:color="FF0000"></w:top></w:tblBorders>
              <w:tblCellMar><w:left w:w="180" w:type="dxa"></w:left></w:tblCellMar>
            </w:tblPr>
          </w:style>
        </w:styles>"#;
        let styles = crate::styles::CT_Styles::from_xml(styles_xml.as_bytes()).unwrap();
        let style_tbl_pr = styles
            .get_by_id("EndTagTbl")
            .and_then(|s| s.table_properties.as_ref())
            .expect("table style properties");
        assert_eq!(style_tbl_pr.width.as_ref().map(|w| w.w), Some(4800));
        assert!(
            style_tbl_pr
                .borders
                .as_ref()
                .and_then(|b| b.top.as_ref())
                .is_some()
        );
        assert_eq!(
            style_tbl_pr.cell_margin.as_ref().and_then(|m| m.left),
            Some(Twips(180))
        );
    }

    #[test]
    fn fx530_parsed_table_property_exception_reads_all_fields_and_preserves_raw_bytes() {
        let tbl = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
            <w:tr>
                <w:tblPrEx>
                    <w:jc w:val="center"/>
                    <w:tblCellSpacing w:w="60" w:type="dxa"/>
                    <w:tblInd w:w="240" w:type="dxa"/>
                    <w:tblBorders>
                        <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
                        <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
                    </w:tblBorders>
                    <w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/>
                    <w:tblCellMar><w:left w:w="120" w:type="dxa"/></w:tblCellMar>
                    <w:tblLook w:val="0000" w:firstRow="0"/>
                </w:tblPrEx>
                <w:tc><w:p><w:r><w:t>Row</w:t></w:r></w:p></w:tc>
            </w:tr>
            <w:tr>
                <w:tblPrEx/>
                <w:tc><w:p><w:r><w:t>Empty</w:t></w:r></w:p></w:tc>
            </w:tr>"#,
        );
        let raw_before = tbl.rows[0].table_property_exception.clone();
        let ex = tbl.rows[0]
            .parsed_table_property_exception()
            .expect("non-empty tblPrEx parses");
        assert_eq!(tbl.rows[0].table_property_exception, raw_before);
        assert_eq!(ex.jc, Some(ST_Jc::Center));
        assert_eq!(ex.cell_spacing.as_ref().map(|w| w.w), Some(60));
        assert_eq!(ex.indent.as_ref().map(|w| w.w), Some(240));
        assert_eq!(
            ex.borders
                .as_ref()
                .and_then(|b| b.top.as_ref())
                .map(|e| &e.val),
            Some(&ST_Border::None)
        );
        assert_eq!(
            ex.shading.as_ref().and_then(|s| s.fill.as_deref()),
            Some("D9E2F3")
        );
        assert_eq!(
            ex.cell_margin.as_ref().and_then(|m| m.left),
            Some(Twips(120))
        );
        assert_eq!(ex.look.as_ref().and_then(|l| l.first_row), Some(false));
        assert!(
            tbl.rows[1].parsed_table_property_exception().is_none(),
            "self-closing empty <w:tblPrEx/> returns None"
        );

        // Non-`w` bound prefix and default Word namespace both parse cleanly.
        let mut custom_prefix_row = CT_Row::new();
        custom_prefix_row.table_property_exception = Some(
            br#"<w2:tblPrEx xmlns:w2="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w2:jc w2:val="right"/><w2:tblBorders><w2:top w2:val="none"/></w2:tblBorders></w2:tblPrEx>"#.to_vec(),
        );
        let custom_ex = custom_prefix_row
            .parsed_table_property_exception()
            .expect("custom Word prefix parses");
        assert_eq!(custom_ex.jc, Some(ST_Jc::Right));
        assert_eq!(
            custom_ex
                .borders
                .as_ref()
                .and_then(|b| b.top.as_ref())
                .map(|e| &e.val),
            Some(&ST_Border::None)
        );

        let mut default_ns_row = CT_Row::new();
        default_ns_row.table_property_exception = Some(
            br#"<tblPrEx xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><shd w:val="clear" w:fill="ABCDEF"/></tblPrEx>"#.to_vec(),
        );
        let default_ex = default_ns_row
            .parsed_table_property_exception()
            .expect("default Word namespace parses");
        assert_eq!(
            default_ex.shading.as_ref().and_then(|s| s.fill.as_deref()),
            Some("ABCDEF")
        );

        // Negative controls: paired empty element, foreign namespace, and invalid XML return None.
        for raw in [
            b"<w:tblPrEx></w:tblPrEx>".as_slice(),
            br#"<x:tblPrEx xmlns:x="urn:example:other"><x:jc x:val="center"/></x:tblPrEx>"#,
            b"<w:tblPrEx><w:jc",
        ] {
            let mut row = CT_Row::new();
            row.table_property_exception = Some(raw.to_vec());
            assert!(
                row.parsed_table_property_exception().is_none(),
                "expected None for {}",
                String::from_utf8_lossy(raw)
            );
        }
    }

    #[test]
    fn fx553_diagonal_borders_parse_from_extra_xml_and_round_trip() {
        let xml = r#"<w:tcBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:top w:val="single" w:sz="4" w:color="000000"/><w:tl2br w:val="single" w:sz="8" w:color="CC0000"/><w:tr2bl w:val="dashed" w:sz="6" w:color="0066CC"/></w:tcBorders>"#;
        let mut reader = Reader::from_str(xml);
        let mut buf = Vec::new();
        let borders = loop {
            match reader.read_event_into(&mut buf).unwrap() {
                Event::Start(e) if matches_local_name(e.name().as_ref(), b"tcBorders") => {
                    break CT_TblBorders::from_xml(&mut reader).unwrap();
                }
                Event::Eof => panic!("missing tcBorders"),
                _ => {}
            }
            buf.clear();
        };
        let (tl2br, tr2bl) = borders.diagonal_borders();
        let tl2br = tl2br.expect("tl2br parsed");
        assert_eq!(tl2br.val, ST_Border::Single);
        assert_eq!(tl2br.sz, Some(8));
        assert_eq!(tl2br.color.as_deref(), Some("CC0000"));
        let tr2bl = tr2bl.expect("tr2bl parsed");
        assert_eq!(tr2bl.val, ST_Border::Dashed);
        assert_eq!(tr2bl.sz, Some(6));
        assert_eq!(tr2bl.color.as_deref(), Some("0066CC"));

        let mut out = Vec::new();
        borders
            .to_xml(&mut Writer::new(&mut out), "w:tcBorders")
            .unwrap();
        let rt = String::from_utf8(out).unwrap();
        assert!(rt.contains("tl2br") && rt.contains("tr2bl"));
    }

    #[test]
    fn fx556_cell_merge_states_reads_vmerge_and_vmerge_orig_without_perturbing_extra_xml() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
            <w:tr><w:tc><w:tcPr><w:cellMerge w:id="1" w:author="Ed" w:vMerge="cont" w:vMergeOrig="rest"/></w:tcPr><w:p/></w:tc></w:tr>
            <w:tr><w:tc><w:tcPr><w:cellMerge w:id="2" w:author="Ed" w:vMerge="rest"/></w:tcPr><w:p/></w:tc></w:tr>"#,
        );
        let c0 = &table.rows[0].cells[0];
        assert_eq!(
            c0.cell_merge_states(),
            Some((Some(VMerge::Continue), Some(VMerge::Restart)))
        );
        assert!(
            c0.properties
                .as_ref()
                .unwrap()
                .extra_xml
                .iter()
                .any(|(slot, _)| *slot == 16),
            "cellMerge must remain preserved at slot 16 in extra_xml"
        );
        let c1 = &table.rows[1].cells[0];
        assert_eq!(c1.cell_merge_states(), Some((Some(VMerge::Restart), None)));

        // Nested <w:cellMerge> inside an unknown slot-16 wrapper must not be misread,
        // and unprefixed non-OOXML vMerge/vMergeOrig attributes must be ignored.
        let mut wrapped_tcpr = CT_TcPr::default();
        wrapped_tcpr.extra_xml.push((
            16,
            br#"<x:ext xmlns:x="urn:example" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:cellMerge w:vMerge="cont"/></x:ext>"#.to_vec(),
        ));
        assert_eq!(
            wrapped_tcpr.cell_merge_states(),
            None,
            "nested cellMerge inside unknown slot-16 wrapper must not be treated as tcPr/w:cellMerge"
        );
        let mut unprefixed_tcpr = CT_TcPr::default();
        unprefixed_tcpr.extra_xml.push((
            16,
            br#"<w:cellMerge xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" vMerge="cont" vMergeOrig="rest"/>"#.to_vec(),
        ));
        assert_eq!(
            unprefixed_tcpr.cell_merge_states(),
            Some((None, None)),
            "unprefixed vMerge/vMergeOrig attributes must not be accepted as Word attributes"
        );
    }

    #[test]
    fn fx557_tc_fit_text_reads_slot_10_root_only_without_perturbing_extra_xml() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>
            <w:tr><w:tc><w:tcPr><w:tcFitText/></w:tcPr><w:p/></w:tc></w:tr>
            <w:tr><w:tc><w:tcPr><w:tcFitText w:val="0"/></w:tcPr><w:p/></w:tc></w:tr>
            <w:tr><w:tc><w:tcPr><w:tcFitText w:val="true"/></w:tcPr><w:p/></w:tc></w:tr>"#,
        );
        assert!(
            table.rows[0].cells[0]
                .properties
                .as_ref()
                .unwrap()
                .tc_fit_text()
        );
        assert!(
            table.rows[0].cells[0]
                .properties
                .as_ref()
                .unwrap()
                .extra_xml
                .iter()
                .any(|(slot, _)| *slot == 10)
        );
        assert!(
            !table.rows[1].cells[0]
                .properties
                .as_ref()
                .unwrap()
                .tc_fit_text()
        );
        assert!(
            table.rows[2].cells[0]
                .properties
                .as_ref()
                .unwrap()
                .tc_fit_text()
        );

        // Wrapped non-root element at slot 10 must not be misread as tcFitText.
        let mut wrapped = CT_TcPr::default();
        wrapped.extra_xml.push((
            10,
            br#"<x:ext xmlns:x="urn:example" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tcFitText/></x:ext>"#.to_vec(),
        ));
        assert!(!wrapped.tc_fit_text());

        // Unprefixed val="0" attribute is ignored as non-Word, leaving bare tcFitText true.
        let mut unprefixed = CT_TcPr::default();
        unprefixed.extra_xml.push((
            10,
            br#"<w:tcFitText xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" val="0"/>"#.to_vec(),
        ));
        assert!(unprefixed.tc_fit_text());
    }

    #[test]
    fn fx585_row_has_tbl_pr_ex_change_namespaces_and_depth() {
        let make_row = |raw: &[u8]| {
            let mut row = CT_Row::new();
            row.table_property_exception = Some(raw.to_vec());
            row
        };
        // Standard w: prefix (both Start and Empty).
        assert!(make_row(
            br#"<w:tblPrEx xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tblPrExChange w:id="1"><w:tblPrEx/></w:tblPrExChange></w:tblPrEx>"#
        ).has_tbl_pr_ex_change());
        assert!(make_row(
            br#"<w:tblPrEx xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tblPrExChange w:id="1"/></w:tblPrEx>"#
        ).has_tbl_pr_ex_change());
        // Aliased Word namespace with shadowed w prefix.
        assert!(make_row(
            br#"<x:tblPrEx xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w="urn:foreign"><x:tblPrExChange x:id="2"/></x:tblPrEx>"#
        ).has_tbl_pr_ex_change());
        assert!(!make_row(
            br#"<x:tblPrEx xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w="urn:foreign"><w:tblPrExChange w:id="2"/></x:tblPrEx>"#
        ).has_tbl_pr_ex_change());
        // Default Word namespace (no prefix).
        assert!(make_row(
            br#"<tblPrEx xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><tblPrExChange id="3"/></tblPrEx>"#
        ).has_tbl_pr_ex_change());
        // Depth-2 nested element is not a direct child of tblPrEx.
        assert!(!make_row(
            br#"<w:tblPrEx xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tblBorders><w:tblPrExChange w:id="4"/></w:tblBorders></w:tblPrEx>"#
        ).has_tbl_pr_ex_change());
        // Empty tblPrEx and None return false.
        assert!(!make_row(
            br#"<w:tblPrEx xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#
        ).has_tbl_pr_ex_change());
        assert!(!CT_Row::new().has_tbl_pr_ex_change());
    }

    #[test]
    fn fx590_cell_insertion_author() {
        let table = parse_table(
            r#"<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
            <w:tr>
                <w:tc><w:tcPr><w:cellIns w:id="1" w:author="Alice"/></w:tcPr><w:p/></w:tc>
                <w:tc><w:tcPr><w:cellDel w:id="2" w:author="Bob"/></w:tcPr><w:p/></w:tc>
                <w:tc><w:tcPr><w:cellIns w:id="3" w:author=""/></w:tcPr><w:p/></w:tc>
                <w:tc><w:tcPr><w:cellIns w:id="4"/></w:tcPr><w:p/></w:tc>
            </w:tr>"#,
        );
        assert_eq!(
            table.rows[0].cells[0].cell_insertion_author().as_deref(),
            Some("Alice")
        );
        assert_eq!(table.rows[0].cells[1].cell_insertion_author(), None);
        assert_eq!(
            table.rows[0].cells[1].cell_deletion_author().as_deref(),
            Some("Bob")
        );
        assert_eq!(
            table.rows[0].cells[2].cell_insertion_author().as_deref(),
            Some("")
        );
        assert_eq!(table.rows[0].cells[3].cell_insertion_author(), None);
    }
}

#[cfg(test)]
thread_local! {
    pub(crate) static CHECKED_TABLE_READS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}
