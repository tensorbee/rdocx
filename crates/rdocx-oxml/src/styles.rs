//! Style elements: `CT_Styles`, `CT_Style`, `CT_DocDefaults`.

use quick_xml::events::{BytesDecl, BytesEnd, BytesStart, Event};
use quick_xml::{Reader, Writer, XmlVersion};

use crate::error::{OxmlError, Result};
use crate::namespace::{W_NS, matches_local_name};
use crate::numbering::{parse_scoped_ppr, parse_scoped_rpr, word_prefixes_at};
use crate::properties::{CT_PPr, CT_RPr, attribute_text, is_word_attribute, is_word_element};
use crate::raw_xml::{capture_element, capture_empty_element};
use crate::table::{CT_TblPr, CT_TcPr, CT_TrPr};
use crate::text::push_attribute_value;

/// Conservative full-part bytes and private publication observations.
///
/// Only full-part consumers use this plan. Fragment entrypoints retain their
/// existing writer paths.
#[doc(hidden)]
pub struct StylesPublicationPlan {
    xml: Vec<u8>,
    units: Vec<StylesPublishedUnit>,
    roots: Vec<StylesPublishedRoot>,
    pending: Option<StylesPlanFailure>,
}

pub(crate) struct StylesWriteOutput<'a> {
    pub(crate) bytes: Vec<u8>,
    pub(crate) position: &'a std::cell::Cell<usize>,
}

impl std::io::Write for StylesWriteOutput<'_> {
    fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
        let written = std::io::Write::write(&mut self.bytes, bytes)?;
        self.position.set(self.bytes.len());
        Ok(written)
    }

    fn flush(&mut self) -> std::io::Result<()> {
        std::io::Write::flush(&mut self.bytes)
    }
}

pub(crate) struct StylesWriterObservation<'a> {
    pub(crate) position: &'a std::cell::Cell<usize>,
    pub(crate) layer: &'a mut StylesLayerObservation,
}

// One real current numbering leaf, pending until its actual output copy succeeds.
// Namespace operands are borrowed from the genuine emitted numPr frame.
pub(crate) struct StylesNumberingLeafObservation<'a> {
    pub(crate) writer: StylesWriterObservation<'a>,
    pub(crate) slot: u8,
    pub(crate) current: Option<u32>,
    pub(crate) parent_frame: &'a crate::text::EmittedBindingSnapshot,
    pub(crate) completed: Option<std::ops::Range<usize>>,
}

impl StylesNumberingLeafObservation<'_> {
    pub(crate) fn active(&self) -> bool {
        self.writer.layer.pending.is_none() && !self.writer.layer.vetoed
    }

    pub(crate) fn root_matches(
        &self,
        name: &[u8],
        attributes: &[(String, std::borrow::Cow<'_, str>)],
        generated: Option<(&str, bool, &str)>,
    ) -> bool {
        let expected = match self.slot {
            0 => b"ilvl".as_slice(),
            1 => b"numId".as_slice(),
            _ => return false,
        };
        let Some(current) = self.current else {
            return false;
        };
        let generated_binding = generated.map(|(prefix, declare, _)| (prefix, declare));
        if !self.word_name(name, expected, false, attributes, generated_binding) {
            return false;
        }
        let mut actual = None;
        for (name, value) in attributes {
            if self.word_name(name.as_bytes(), b"val", true, attributes, generated_binding) {
                if actual.is_some() {
                    return false;
                }
                let Ok(value) = value.parse::<u32>() else {
                    return false;
                };
                actual = Some(value);
            }
        }
        if let Some((prefix, _, value)) = generated {
            if !self.word_prefix(prefix, attributes, generated_binding) || actual.is_some() {
                return false;
            }
            let Ok(value) = value.parse::<u32>() else {
                return false;
            };
            actual = Some(value);
        }
        actual == Some(current)
    }

    fn word_name(
        &self,
        name: &[u8],
        local: &[u8],
        attribute: bool,
        attributes: &[(String, std::borrow::Cow<'_, str>)],
        generated: Option<(&str, bool)>,
    ) -> bool {
        let Ok(name) = std::str::from_utf8(name) else {
            return false;
        };
        let (prefix, actual) = match name.split_once(':') {
            Some((prefix, actual)) if !prefix.is_empty() && !actual.contains(':') => {
                (prefix, actual)
            }
            Some(_) => return false,
            None if !attribute => ("", name),
            None => return false,
        };
        actual.as_bytes() == local && self.word_prefix(prefix, attributes, generated)
    }

    fn word_prefix(
        &self,
        prefix: &str,
        attributes: &[(String, std::borrow::Cow<'_, str>)],
        generated: Option<(&str, bool)>,
    ) -> bool {
        let mut declared = None;
        for (name, value) in attributes {
            let declaration = if name == "xmlns" {
                Some("")
            } else {
                name.strip_prefix("xmlns:")
            };
            if declaration == Some(prefix) {
                if declared.is_some() {
                    return false;
                }
                declared = Some(value.as_ref());
            }
        }
        if generated == Some((prefix, true)) {
            return declared.is_none();
        }
        if let Some(uri) = declared {
            return crate::namespace::is_word_namespace_str(uri);
        }
        self.parent_frame
            .namespace_for_parts(prefix, "")
            .is_some_and(crate::namespace::is_word_namespace_str)
    }

    pub(crate) fn commit(&mut self, offset: usize, end: usize) {
        let Some(range) = self.completed.take() else {
            return;
        };
        let translated = range
            .start
            .checked_add(offset)
            .zip(range.end.checked_add(offset));
        let Some((start, finish)) =
            translated.filter(|(start, finish)| start < finish && *finish <= end)
        else {
            self.writer.layer.invalid_coordinates();
            return;
        };
        self.writer
            .layer
            .emitted(StylesLayerFamily::Numbering, self.slot, None, start, finish);
    }
}

#[derive(Clone, Copy)]
enum StylesUnitKind {
    Style,
    Defaults,
}

struct StylesPublishedUnit {
    kind: StylesUnitKind,
    span: std::ops::Range<usize>,
    attempted: bool,
    qualified: bool,
}

struct StylesProjectionPiece {
    original: std::ops::Range<usize>,
    projected: std::ops::Range<usize>,
    transformed: bool,
}

struct StylesProjectionScratch {
    pieces: Vec<StylesProjectionPiece>,
    opening: Option<std::ops::Range<usize>>,
    end: Option<usize>,
    pending: Option<StylesPlanFailure>,
}

impl StylesProjectionScratch {
    fn new() -> Self {
        Self {
            pieces: Vec::new(),
            opening: None,
            end: None,
            pending: None,
        }
    }

    fn source_piece(&mut self, original: std::ops::Range<usize>) {
        if self.pending.is_some() {
            return;
        }
        if original.start >= original.end
            || self
                .pieces
                .len()
                .checked_add(1)
                .and_then(|count| count.checked_mul(std::mem::size_of::<StylesProjectionPiece>()))
                .is_none()
        {
            self.pending = Some(StylesPlanFailure::Coordinates);
            return;
        }
        if self.pieces.try_reserve(1).is_err() {
            self.pending = Some(StylesPlanFailure::Allocation);
            return;
        }
        self.pieces.push(StylesProjectionPiece {
            original,
            projected: 0..0,
            transformed: false,
        });
    }

    fn projected_piece(
        &mut self,
        index: usize,
        projected: std::ops::Range<usize>,
        transformed: bool,
    ) {
        if self.pending.is_some() {
            return;
        }
        let Some(piece) = self.pieces.get_mut(index) else {
            self.pending = Some(StylesPlanFailure::Coordinates);
            return;
        };
        if projected.start > projected.end
            || (!transformed && piece.original.len() != projected.len())
        {
            self.pending = Some(StylesPlanFailure::Coordinates);
            return;
        }
        piece.projected = projected;
        piece.transformed = transformed;
    }

    fn coalesce(&mut self) {
        if self.pending.is_some() {
            return;
        }
        let mut written = 0;
        for read in 0..self.pieces.len() {
            if written > 0
                && !self.pieces[written - 1].transformed
                && !self.pieces[read].transformed
                && self.pieces[written - 1].original.end == self.pieces[read].original.start
                && self.pieces[written - 1].projected.end == self.pieces[read].projected.start
            {
                self.pieces[written - 1].original.end = self.pieces[read].original.end;
                self.pieces[written - 1].projected.end = self.pieces[read].projected.end;
            } else {
                if written != read {
                    self.pieces[written] = StylesProjectionPiece {
                        original: self.pieces[read].original.clone(),
                        projected: self.pieces[read].projected.clone(),
                        transformed: self.pieces[read].transformed,
                    };
                }
                written += 1;
            }
        }
        self.pieces.truncate(written);
    }
}

struct StylesPublishedRoot {
    span: std::ops::Range<usize>,
    parent: Option<usize>,
    unit: usize,
    family: StylesLayerFamily,
    slot: u8,
}

#[derive(Clone, Copy)]
enum StylesPlanFailure {
    Allocation,
    Coordinates,
    Phase,
    ReaderIo(std::io::ErrorKind),
}

impl StylesPlanFailure {
    fn error(self) -> OxmlError {
        match self {
            Self::Allocation => OxmlError::Io(std::io::ErrorKind::OutOfMemory.into()),
            Self::Coordinates => {
                OxmlError::InvalidValue("invalid styles publication coordinates".to_owned())
            }
            Self::Phase => OxmlError::Io(std::io::ErrorKind::InvalidInput.into()),
            Self::ReaderIo(kind) => OxmlError::Io(kind.into()),
        }
    }
}

impl StylesPublicationPlan {
    /// Borrow the actual conservative writer output before qualification.
    pub fn conservative_xml(&self) -> &[u8] {
        &self.xml
    }

    /// Select the owned publication and report planning failure separately.
    ///
    /// A Native caller can preserve old root/read/classifier error order by
    /// retaining the selected bytes even when new metadata planning failed.
    pub fn into_namespace_plan(
        self,
        publication: Option<Vec<u8>>,
    ) -> (Vec<u8>, Result<Vec<std::ops::Range<usize>>>) {
        let Self {
            xml,
            mut units,
            roots,
            pending,
        } = self;
        let selected_view = publication.as_deref().unwrap_or(&xml);
        let result = match pending {
            Some(failure) => Err(failure.error()),
            None => (|| {
                if publication.is_none() {
                    let opening =
                        styles_qualify_publication_units(&xml, selected_view, &mut units, &roots)?;
                    let original_end = opening.1.end;
                    return styles_namespace_omissions(
                        selected_view,
                        &opening,
                        original_end,
                        &units,
                        &roots,
                    );
                }
                let original_root = styles_publication_root(&xml)?;
                let Some(selected_root) =
                    styles_selected_publication_root(&xml, selected_view, &original_root)?
                else {
                    return Ok(Vec::new());
                };
                let original_end = original_root.1.end;
                let opening = styles_qualify_publication_units_parsed(
                    &xml,
                    selected_view,
                    &mut units,
                    &roots,
                    original_root,
                    Some(selected_root),
                )?;
                styles_namespace_omissions(selected_view, &opening, original_end, &units, &roots)
            })(),
        };
        (publication.unwrap_or(xml), result)
    }

    fn record_emission(&mut self, mut layer: StylesLayerObservation, start: usize, end: usize) {
        if self.pending.is_none() {
            self.pending = layer.pending;
        }
        #[cfg(test)]
        eprintln!(
            "F357_Q1249_PATH phase=unit_publication vetoed={} pending={} geometry_declined={} rows={} candidates={} selected={} copied={} published={} existing_roots={}",
            layer.vetoed,
            self.pending.is_some(),
            layer.reader_geometry_declined,
            layer.rows.len(),
            layer
                .rows
                .iter()
                .filter(|row| row.emitted.is_none() && !row.source.is_empty())
                .count(),
            layer
                .rows
                .iter()
                .filter(|row| row.selection == StylesSelection::Selected)
                .count(),
            layer.rows.iter().filter(|row| row.copied.is_some()).count(),
            layer
                .rows
                .iter()
                .filter(|row| row.published.is_some())
                .count(),
            self.roots.len(),
        );
        if self.pending.is_some() || layer.vetoed {
            return;
        }
        let unit = self.units.len();
        for index in 0..layer.rows.len() {
            if layer.rows[index].selection != StylesSelection::Selected {
                continue;
            }
            let Some(span) = layer.rows[index].emitted.clone() else {
                continue;
            };
            if span.start < start || span.start >= span.end || span.end > end {
                self.pending = Some(StylesPlanFailure::Coordinates);
                return;
            }
            let parent = if let Some((owner, generation)) = layer.rows[index].parent {
                let Some(row) = layer
                    .rows
                    .get(owner)
                    .filter(|row| row.generation == generation)
                else {
                    self.pending = Some(StylesPlanFailure::Phase);
                    return;
                };
                let Some(parent) = row.published else {
                    self.pending = Some(StylesPlanFailure::Phase);
                    return;
                };
                Some(parent)
            } else {
                None
            };
            if let Some(parent) = parent {
                let parent_span = &self.roots[parent].span;
                if span.start < parent_span.start || span.end > parent_span.end {
                    self.pending = Some(StylesPlanFailure::Coordinates);
                    return;
                }
                if span == *parent_span {
                    layer.rows[index].published = Some(parent);
                    continue;
                }
            }
            if self
                .roots
                .len()
                .checked_add(1)
                .and_then(|count| count.checked_mul(std::mem::size_of::<StylesPublishedRoot>()))
                .is_none()
            {
                self.pending = Some(StylesPlanFailure::Coordinates);
                return;
            }
            if self.roots.try_reserve(1).is_err() {
                self.pending = Some(StylesPlanFailure::Allocation);
                return;
            }
            let published = self.roots.len();
            self.roots.push(StylesPublishedRoot {
                span,
                parent,
                unit,
                family: layer.rows[index].family,
                slot: layer.rows[index].slot,
            });
            layer.rows[index].published = Some(published);
        }
        // No model, assignment certificate or captured buffer survives this
        // unit. The plan retains only real output geometry and concrete roles.
    }

    fn record_unit(&mut self, kind: StylesUnitKind, start: usize, end: usize) {
        if self.pending.is_some() {
            return;
        }
        if end < start
            || self
                .units
                .last()
                .is_some_and(|previous| previous.span.end > start)
            || self
                .units
                .len()
                .checked_add(1)
                .and_then(|count| count.checked_mul(std::mem::size_of::<StylesPublishedUnit>()))
                .is_none()
        {
            self.pending = Some(StylesPlanFailure::Coordinates);
            return;
        }
        if self.units.try_reserve(1).is_err() {
            self.pending = Some(StylesPlanFailure::Allocation);
            return;
        }
        self.units.push(StylesPublishedUnit {
            kind,
            span: start..end,
            attempted: false,
            qualified: false,
        });
    }
}

// Success-only preparation belongs to one immutable actual publication root.
// These are the existing namespace helper/decoder allocations, not a second
// Source role, registry, model cache or owned per-leaf certificate.
#[derive(Default)]
struct StylesUnitRootContext<'root> {
    owner: Option<&'root BytesStart<'static>>,
    word_prefixes: Option<Vec<String>>,
    lexical_bindings: Option<Vec<(String, String)>>,
    #[cfg(test)]
    unit_reads: usize,
}

impl<'root> StylesUnitRootContext<'root> {
    fn prepare(&mut self, header: &'root BytesStart<'static>) -> Result<()> {
        if self.owner.is_some_and(|owner| !std::ptr::eq(owner, header)) {
            return Err(StylesPlanFailure::Phase.error());
        }
        self.owner = Some(header);
        if self.word_prefixes.is_none() {
            self.word_prefixes = Some(word_prefixes_at(header, &[], None)?.into_owned());
        }
        if self.lexical_bindings.is_none() {
            self.lexical_bindings = Some(namespace_bindings_at(header, &[])?);
        }
        Ok(())
    }
}

fn styles_read_style_unit(
    raw: &[u8],
    context: &mut StylesUnitRootContext<'_>,
    styles: &mut StylesLayerObservation,
) -> Result<CT_Style> {
    let mut reader = Reader::from_reader(raw);
    let (root, empty) = match reader.read_event()? {
        Event::Start(root) => (root.into_owned(), false),
        Event::Empty(root) => (root.into_owned(), true),
        _ => return Err(OxmlError::InvalidValue("styles unit root missing".into())),
    };
    let prefixes = word_prefixes_at(&root, context.word_prefixes.as_deref().unwrap_or(&[]), None)?;
    if !is_word_element(root.name().as_ref(), b"style", &prefixes) {
        return Err(OxmlError::InvalidValue(
            "styles unit root is not owned".into(),
        ));
    }
    let bindings =
        namespace_bindings_at(&root, context.lexical_bindings.as_deref().unwrap_or(&[]))?;
    let mut completed = None;
    #[cfg(test)]
    {
        context.unit_reads += 1;
    }
    let model = CT_Style::from_xml_with_prefixes_observed(
        &mut reader,
        &root,
        &prefixes,
        &bindings,
        Some(&mut completed),
        Some(styles),
    )?;
    let end = if empty {
        usize::try_from(reader.buffer_position()).ok()
    } else {
        completed
    };
    if end != Some(raw.len()) || !matches!(reader.read_event()?, Event::Eof) {
        return Err(OxmlError::InvalidValue(
            "styles unit not completely consumed".into(),
        ));
    }
    Ok(model)
}

fn styles_read_defaults_unit(
    raw: &[u8],
    context: &mut StylesUnitRootContext<'_>,
    styles: &mut StylesLayerObservation,
) -> Result<CT_DocDefaults> {
    let mut completed = None;
    #[cfg(test)]
    {
        context.unit_reads += 1;
    }
    let model = CT_DocDefaults::from_source_xml_observed(
        raw,
        context.word_prefixes.as_deref().unwrap_or(&[]),
        Some(&mut completed),
        Some(styles),
    )?;
    if completed != Some(raw.len()) {
        return Err(OxmlError::InvalidValue(
            "styles defaults unit not completely consumed".into(),
        ));
    }
    Ok(model)
}

fn styles_same_bindings(a: &[(String, String)], b: &[(String, String)]) -> bool {
    a.len() == b.len()
        && a.iter().all(|(prefix, uri)| {
            b.iter()
                .any(|(other, value)| prefix == other && uri == value)
        })
}

fn styles_root_role(family: StylesLayerFamily, slot: u8) -> (StylesLayerFamily, u8) {
    match (family, slot) {
        (StylesLayerFamily::StyleProperty, 20) => (StylesLayerFamily::Paragraph, u8::MAX),
        (StylesLayerFamily::StyleProperty, 21) => (StylesLayerFamily::Run, u8::MAX),
        (StylesLayerFamily::StyleProperty, 22) => (StylesLayerFamily::Table, u8::MAX),
        (StylesLayerFamily::Paragraph, 6) => (StylesLayerFamily::Numbering, u8::MAX),
        (StylesLayerFamily::Paragraph, 8) => (StylesLayerFamily::ParagraphBorders, u8::MAX),
        (StylesLayerFamily::Paragraph, 10) => (StylesLayerFamily::Tabs, u8::MAX),
        (StylesLayerFamily::Paragraph, 33) => (StylesLayerFamily::Run, u8::MAX),
        (StylesLayerFamily::Paragraph, 34) => (StylesLayerFamily::Section, u8::MAX),
        (StylesLayerFamily::Table, 10) | (StylesLayerFamily::Cell, 5) => {
            (StylesLayerFamily::TableBorders, u8::MAX)
        }
        (StylesLayerFamily::Table, 13) | (StylesLayerFamily::Cell, 8) => {
            (StylesLayerFamily::Margins, u8::MAX)
        }
        _ => (family, slot),
    }
}

fn styles_reader_owns_roots(
    layer: &StylesLayerObservation,
    roots: &[StylesPublishedRoot],
    unit: usize,
    original_span: &std::ops::Range<usize>,
) -> Result<bool> {
    if let Some(failure) = layer.pending {
        return Err(failure.error());
    }
    if layer.vetoed {
        return Ok(false);
    }
    for root in roots.iter().filter(|root| root.unit == unit) {
        let Some(start) = root.span.start.checked_sub(original_span.start) else {
            return Err(StylesPlanFailure::Coordinates.error());
        };
        let Some(end) = root.span.end.checked_sub(original_span.start) else {
            return Err(StylesPlanFailure::Coordinates.error());
        };
        if start >= end || end > original_span.len() {
            return Err(StylesPlanFailure::Coordinates.error());
        }
        let expected_parent = if let Some(parent) = root.parent {
            let Some(parent) = roots.get(parent).filter(|parent| parent.unit == unit) else {
                return Err(StylesPlanFailure::Phase.error());
            };
            let Some(start) = parent.span.start.checked_sub(original_span.start) else {
                return Err(StylesPlanFailure::Coordinates.error());
            };
            let Some(end) = parent.span.end.checked_sub(original_span.start) else {
                return Err(StylesPlanFailure::Coordinates.error());
            };
            Some((start..end, styles_root_role(parent.family, parent.slot)))
        } else {
            None
        };
        let mut matched = false;
        for row in layer.rows.iter().filter(|row| {
            row.selection == StylesSelection::Selected
                && row.source == (start..end)
                && styles_root_role(row.family, row.slot)
                    == styles_root_role(root.family, root.slot)
        }) {
            let mut parent = row.parent;
            let mut remaining = layer.rows.len();
            let actual_parent = loop {
                let Some((index, generation)) = parent else {
                    break None;
                };
                if remaining == 0 {
                    return Err(StylesPlanFailure::Phase.error());
                }
                remaining -= 1;
                let Some(owner) = layer
                    .rows
                    .get(index)
                    .filter(|owner| owner.generation == generation)
                else {
                    return Err(StylesPlanFailure::Phase.error());
                };
                if owner.source != row.source {
                    break Some((
                        owner.source.clone(),
                        styles_root_role(owner.family, owner.slot),
                    ));
                }
                parent = owner.parent;
            };
            if actual_parent == expected_parent {
                matched = true;
                break;
            }
        }
        if !matched {
            return Ok(false);
        }
    }
    Ok(true)
}

fn styles_style_unit_projection_matches<'root>(
    original: &[u8],
    selected: &[u8],
    headers: (&'root BytesStart<'static>, &'root BytesStart<'static>),
    contexts: (
        &mut StylesUnitRootContext<'root>,
        Option<&mut StylesUnitRootContext<'root>>,
    ),
    roots: &[StylesPublishedRoot],
    unit: (usize, &std::ops::Range<usize>),
) -> Result<bool> {
    let (original_context, selected_context) = contexts;
    if let Err(error) = original_context.prepare(headers.0) {
        return styles_unit_refusal(error);
    }
    let mut original_layer = StylesLayerObservation::new();
    let original_result = styles_read_style_unit(original, original_context, &mut original_layer);
    let original_model = match original_result {
        Ok(model) => model,
        Err(error) => {
            let refusal = styles_unit_refusal(error)?;
            if let Some(failure) = original_layer.pending {
                return Err(failure.error());
            }
            return Ok(refusal);
        }
    };
    let original_owned = styles_reader_owns_roots(&original_layer, roots, unit.0, unit.1)?;
    drop(original_layer);
    let Some(selected_context) = selected_context else {
        if !std::ptr::eq(original, selected) || !std::ptr::eq(headers.0, headers.1) {
            return Err(StylesPlanFailure::Phase.error());
        }
        drop(original_model);
        return Ok(original_owned);
    };
    if let Err(error) = selected_context.prepare(headers.1) {
        return styles_unit_refusal(error);
    }
    if std::ptr::eq(original, selected)
        && styles_same_bindings(
            original_context.lexical_bindings.as_deref().unwrap_or(&[]),
            selected_context.lexical_bindings.as_deref().unwrap_or(&[]),
        )
    {
        drop(original_model);
        return Ok(original_owned);
    }
    let mut selected_layer = StylesLayerObservation::new();
    let selected_result = styles_read_style_unit(selected, selected_context, &mut selected_layer);
    let selected_model = match selected_result {
        Ok(model) => model,
        Err(error) => {
            let refusal = styles_unit_refusal(error)?;
            if let Some(failure) = selected_layer.pending {
                return Err(failure.error());
            }
            return Ok(refusal);
        }
    };
    let selected_owned = styles_reader_owns_roots(&selected_layer, roots, unit.0, unit.1)?;
    let equal = styles_projection_style(&original_model, &selected_model);
    drop(selected_layer);
    drop(selected_model);
    drop(original_model);
    Ok(original_owned && selected_owned && equal)
}

fn styles_defaults_unit_projection_matches<'root>(
    original: &[u8],
    selected: &[u8],
    headers: (&'root BytesStart<'static>, &'root BytesStart<'static>),
    contexts: (
        &mut StylesUnitRootContext<'root>,
        Option<&mut StylesUnitRootContext<'root>>,
    ),
    roots: &[StylesPublishedRoot],
    unit: (usize, &std::ops::Range<usize>),
) -> Result<bool> {
    let (original_context, selected_context) = contexts;
    if let Err(error) = original_context.prepare(headers.0) {
        return styles_unit_refusal(error);
    }
    let mut original_layer = StylesLayerObservation::new();
    let original_result =
        styles_read_defaults_unit(original, original_context, &mut original_layer);
    let original_model = match original_result {
        Ok(model) => model,
        Err(error) => {
            let refusal = styles_unit_refusal(error)?;
            if let Some(failure) = original_layer.pending {
                return Err(failure.error());
            }
            return Ok(refusal);
        }
    };
    let original_owned = styles_reader_owns_roots(&original_layer, roots, unit.0, unit.1)?;
    drop(original_layer);
    let Some(selected_context) = selected_context else {
        if !std::ptr::eq(original, selected) || !std::ptr::eq(headers.0, headers.1) {
            return Err(StylesPlanFailure::Phase.error());
        }
        drop(original_model);
        return Ok(original_owned);
    };
    if let Err(error) = selected_context.prepare(headers.1) {
        return styles_unit_refusal(error);
    }
    if std::ptr::eq(original, selected)
        && styles_same_bindings(
            original_context.lexical_bindings.as_deref().unwrap_or(&[]),
            selected_context.lexical_bindings.as_deref().unwrap_or(&[]),
        )
    {
        drop(original_model);
        return Ok(original_owned);
    }
    let mut selected_layer = StylesLayerObservation::new();
    let selected_result =
        styles_read_defaults_unit(selected, selected_context, &mut selected_layer);
    let selected_model = match selected_result {
        Ok(model) => model,
        Err(error) => {
            let refusal = styles_unit_refusal(error)?;
            if let Some(failure) = selected_layer.pending {
                return Err(failure.error());
            }
            return Ok(refusal);
        }
    };
    let selected_owned = styles_reader_owns_roots(&selected_layer, roots, unit.0, unit.1)?;
    let equal = styles_projection_defaults(&original_model, &selected_model);
    drop(selected_layer);
    drop(selected_model);
    drop(original_model);
    Ok(original_owned && selected_owned && equal)
}

// One actual parsed opening, moved between the public selection classifier
// and strict qualifier. It is never a cached model or ownership certificate.
type StylesRootOpening = (BytesStart<'static>, std::ops::Range<usize>);

fn styles_publication_root_candidate(xml: &[u8]) -> Result<Option<StylesRootOpening>> {
    let mut reader = Reader::from_reader(xml);
    loop {
        let start = usize::try_from(reader.buffer_position())
            .map_err(|_| StylesPlanFailure::Coordinates.error())?;
        match reader.read_event()? {
            Event::Start(root) => {
                let end = usize::try_from(reader.buffer_position())
                    .map_err(|_| StylesPlanFailure::Coordinates.error())?;
                return Ok(Some((root.into_owned(), start..end)));
            }
            Event::Eof | Event::Empty(_) => return Ok(None),
            _ => {}
        }
    }
}

fn styles_publication_root(xml: &[u8]) -> Result<StylesRootOpening> {
    styles_publication_root_candidate(xml)?.ok_or_else(|| StylesPlanFailure::Phase.error())
}

fn styles_same_publication_shape(
    original: &[u8],
    selected: &[u8],
    roots: (&StylesRootOpening, &StylesRootOpening),
) -> bool {
    roots.0.0.name() == roots.1.0.name()
        && original.get(..roots.0.1.start) == selected.get(..roots.1.1.start)
        && original.get(roots.0.1.end..) == selected.get(roots.1.1.end..)
}

fn styles_selected_publication_root(
    original: &[u8],
    selected: &[u8],
    original_root: &StylesRootOpening,
) -> Result<Option<StylesRootOpening>> {
    // Only this optional-input parse can decline syntax. IO and checked
    // coordinates propagate, as do all later strict-unit/internal failures.
    let selected_root = match styles_publication_root_candidate(selected) {
        Ok(Some(root)) => root,
        Ok(None) => return Ok(None),
        Err(OxmlError::Xml(quick_xml::Error::Io(error))) => {
            return Err(OxmlError::Xml(quick_xml::Error::Io(error)));
        }
        Err(OxmlError::Xml(_)) => return Ok(None),
        Err(error) => return Err(error),
    };
    if !styles_same_publication_shape(original, selected, (original_root, &selected_root)) {
        return Ok(None);
    }
    // Namespace ineligibility remains the existing selected-context prepare
    // and actual typed-reader false result, not a catch around strict errors.
    Ok(Some(selected_root))
}

fn styles_qualify_publication_units(
    original: &[u8],
    selected: &[u8],
    units: &mut [StylesPublishedUnit],
    roots: &[StylesPublishedRoot],
) -> Result<StylesRootOpening> {
    let original_root = styles_publication_root(original)?;
    let selected_root = if std::ptr::eq(original, selected) {
        None
    } else {
        let root = styles_publication_root(selected)?;
        if !styles_same_publication_shape(original, selected, (&original_root, &root)) {
            return Err(StylesPlanFailure::Phase.error());
        }
        Some(root)
    };
    styles_qualify_publication_units_parsed(
        original,
        selected,
        units,
        roots,
        original_root,
        selected_root,
    )
}

// Both concrete callers prove the exact opening-only shape before moving
// these same parse results here. No second root read or body comparison.
fn styles_qualify_publication_units_parsed(
    original: &[u8],
    selected: &[u8],
    units: &mut [StylesPublishedUnit],
    roots: &[StylesPublishedRoot],
    original_root: StylesRootOpening,
    selected_root: Option<StylesRootOpening>,
) -> Result<StylesRootOpening> {
    let (original_header, original_root) = original_root;
    let (selected_header, selected_opening) = selected_root
        .as_ref()
        .map_or((&original_header, &original_root), |(header, range)| {
            (header, range)
        });
    let mut original_context = StylesUnitRootContext::default();
    let mut selected_context = selected_root
        .as_ref()
        .map(|_| StylesUnitRootContext::default());
    for (index, unit) in units.iter_mut().enumerate() {
        if unit.attempted {
            return Err(StylesPlanFailure::Phase.error());
        }
        unit.attempted = true;
        unit.qualified = false;
        let selected_span = unit
            .span
            .start
            .checked_sub(original_root.end)
            .zip(unit.span.end.checked_sub(original_root.end))
            .and_then(|(start, end)| {
                Some(
                    selected_opening.end.checked_add(start)?
                        ..selected_opening.end.checked_add(end)?,
                )
            })
            .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
        let original_bytes = original
            .get(unit.span.clone())
            .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
        let selected_bytes = selected
            .get(selected_span)
            .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
        let contexts = (&mut original_context, selected_context.as_mut());
        unit.qualified = match unit.kind {
            StylesUnitKind::Style => styles_style_unit_projection_matches(
                original_bytes,
                selected_bytes,
                (&original_header, selected_header),
                contexts,
                roots,
                (index, &unit.span),
            )?,
            StylesUnitKind::Defaults => styles_defaults_unit_projection_matches(
                original_bytes,
                selected_bytes,
                (&original_header, selected_header),
                contexts,
                roots,
                (index, &unit.span),
            )?,
        };
    }
    drop(original_context);
    drop(selected_context);
    Ok(selected_root.unwrap_or((original_header, original_root)))
}

// Only already-qualified actual publication roots reach this lexical phase.
// Namespace frames are temporary output metadata, never semantic membership.
struct StylesNamespaceScope<'xml> {
    bindings: std::collections::HashMap<&'xml [u8], String>,
    undo: Vec<(&'xml [u8], Option<String>)>,
}

impl<'xml> StylesNamespaceScope<'xml> {
    fn new() -> Result<Self> {
        let mut scope = Self {
            bindings: Default::default(),
            undo: Vec::new(),
        };
        scope.set(b"", std::borrow::Cow::Borrowed(""))?;
        scope.set(
            b"xml",
            std::borrow::Cow::Borrowed("http://www.w3.org/XML/1998/namespace"),
        )?;
        scope.undo.clear();
        Ok(scope)
    }

    fn set(&mut self, prefix: &'xml [u8], value: std::borrow::Cow<'_, str>) -> Result<()> {
        self.bindings
            .len()
            .checked_add(1)
            .and_then(|count| count.checked_mul(std::mem::size_of::<(&[u8], String)>()))
            .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
        self.undo
            .len()
            .checked_add(1)
            .and_then(|count| count.checked_mul(std::mem::size_of::<(&[u8], Option<String>)>()))
            .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
        self.bindings
            .try_reserve(1)
            .map_err(|_| StylesPlanFailure::Allocation.error())?;
        self.undo
            .try_reserve(1)
            .map_err(|_| StylesPlanFailure::Allocation.error())?;
        let value = match value {
            std::borrow::Cow::Owned(value) => value,
            std::borrow::Cow::Borrowed(value) => {
                let mut owned = String::new();
                owned
                    .try_reserve(value.len())
                    .map_err(|_| StylesPlanFailure::Allocation.error())?;
                owned.push_str(value);
                owned
            }
        };
        let previous = self.bindings.insert(prefix, value);
        self.undo.push((prefix, previous));
        Ok(())
    }

    fn restore(&mut self, limit: usize) {
        while self.undo.len() > limit {
            let (prefix, previous) = self.undo.pop().unwrap();
            if let Some(previous) = previous {
                // The replaced slot was already reserved. No new key grows.
                self.bindings.insert(prefix, previous);
            } else {
                self.bindings.remove(prefix);
            }
        }
    }
}

struct StylesNamespaceFrame {
    end: usize,
    undo: usize,
    blocked: bool,
    root: usize,
}

fn styles_namespace_name(name: &[u8]) -> Option<(&[u8], &[u8])> {
    let prefix = oxml_core::xml::validate_xml_qname(name).ok()?;
    let local = match prefix {
        Some(prefix) => name.get(prefix.len().checked_add(1)?..)?,
        None => name,
    };
    Some((prefix.unwrap_or(&name[..0]), local))
}

fn styles_namespace_uri_valid(prefix: &[u8], value: &str) -> bool {
    const XML: &str = "http://www.w3.org/XML/1998/namespace";
    const XMLNS: &str = "http://www.w3.org/2000/xmlns/";
    value.chars().all(oxml_core::xml::is_xml_1_0_character)
        && match prefix {
            b"" => value != XML && value != XMLNS,
            b"xml" => value == XML,
            b"xmlns" => false,
            _ => !value.is_empty() && value != XML && value != XMLNS,
        }
}

fn styles_namespace_key<'xml>(
    xml: &'xml [u8],
    start: usize,
    element: &BytesStart<'_>,
    key: &[u8],
) -> Option<&'xml [u8]> {
    // This is the actual attribute-token offset in the parsed opening. Check
    // it against the output bytes, including when the root opening is owned.
    let offset = (key.as_ptr() as usize).checked_sub(element.as_ref().as_ptr() as usize)?;
    let at = start.checked_add(1)?.checked_add(offset)?;
    let end = at.checked_add(key.len())?;
    (xml.get(at..end)? == key).then_some(&xml[at..end])
}

fn styles_namespace_attribute_range(
    xml: &[u8],
    start: usize,
    element: &BytesStart<'_>,
    key: &[u8],
) -> Option<std::ops::Range<usize>> {
    let offset = (key.as_ptr() as usize).checked_sub(element.as_ref().as_ptr() as usize)?;
    let at = start.checked_add(1)?.checked_add(offset)?;
    let before = at.checked_sub(1)?;
    if !matches!(xml.get(before), Some(b' ' | b'\t' | b'\r' | b'\n'))
        || xml.get(at..at.checked_add(key.len())?)? != key
    {
        return None;
    }
    let mut cursor = at.checked_add(key.len())?;
    while matches!(xml.get(cursor), Some(b' ' | b'\t' | b'\r' | b'\n')) {
        cursor = cursor.checked_add(1)?;
    }
    if xml.get(cursor) != Some(&b'=') {
        return None;
    }
    cursor = cursor.checked_add(1)?;
    while matches!(xml.get(cursor), Some(b' ' | b'\t' | b'\r' | b'\n')) {
        cursor = cursor.checked_add(1)?;
    }
    let quote = *xml.get(cursor)?;
    if !matches!(quote, b'\'' | b'"') {
        return None;
    }
    cursor = cursor.checked_add(1)?;
    while *xml.get(cursor)? != quote {
        cursor = cursor.checked_add(1)?;
    }
    Some(before..cursor.checked_add(1)?)
}

fn styles_namespace_header<'xml>(
    xml: &'xml [u8],
    start: usize,
    element: &BytesStart<'_>,
    scope: &mut StylesNamespaceScope<'xml>,
    mut omissions: Option<&mut Vec<std::ops::Range<usize>>>,
) -> Result<bool> {
    for attribute in element.attributes() {
        let Ok(attribute) = attribute else {
            return Ok(false);
        };
        let key = attribute.key.0;
        let prefix = if key == b"xmlns" {
            &key[5..]
        } else if let Some(prefix) = key.strip_prefix(b"xmlns:") {
            prefix
        } else {
            continue;
        };
        if styles_namespace_name(key).is_none() || attribute.value.contains(&b'<') {
            return Ok(false);
        }
        let value = match attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder())
        {
            Ok(value) => value,
            Err(quick_xml::Error::Io(error)) => {
                return Err(OxmlError::Xml(quick_xml::Error::Io(error)));
            }
            Err(_) => return Ok(false),
        };
        if !styles_namespace_uri_valid(prefix, &value) {
            return Ok(false);
        }
        let Some(actual_key) = styles_namespace_key(xml, start, element, key) else {
            return Ok(false);
        };
        let prefix = if actual_key == b"xmlns" {
            &actual_key[5..]
        } else {
            &actual_key[6..]
        };
        let same = scope
            .bindings
            .get(prefix)
            .is_some_and(|old| old == value.as_ref());
        if same {
            if let Some(omissions) = omissions.as_deref_mut() {
                let Some(range) = styles_namespace_attribute_range(xml, start, element, key) else {
                    return Ok(false);
                };
                omissions
                    .len()
                    .checked_add(1)
                    .and_then(|count| {
                        count.checked_mul(std::mem::size_of::<std::ops::Range<usize>>())
                    })
                    .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
                omissions
                    .try_reserve(1)
                    .map_err(|_| StylesPlanFailure::Allocation.error())?;
                omissions.push(range);
            }
        } else {
            scope.set(prefix, value)?;
        }
    }
    let name = element.name();
    let Some((prefix, _)) = styles_namespace_name(name.0) else {
        return Ok(false);
    };
    if scope.bindings.get(prefix).map(String::as_str) != Some(W_NS) {
        return Ok(false);
    }
    let mut expanded = std::collections::HashSet::new();
    for attribute in element.attributes() {
        let Ok(attribute) = attribute else {
            return Ok(false);
        };
        let key = attribute.key.0;
        let Some((prefix, local)) = styles_namespace_name(key) else {
            return Ok(false);
        };
        if key == b"xmlns" || prefix == b"xmlns" {
            continue;
        }
        if attribute.value.contains(&b'<') {
            return Ok(false);
        }
        let value = match attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder())
        {
            Ok(value) => value,
            Err(quick_xml::Error::Io(error)) => {
                return Err(OxmlError::Xml(quick_xml::Error::Io(error)));
            }
            Err(_) => return Ok(false),
        };
        if !value.chars().all(oxml_core::xml::is_xml_1_0_character) {
            return Ok(false);
        }
        // The default namespace never binds an unprefixed attribute.
        let uri = if prefix.is_empty() {
            ""
        } else {
            let Some(uri) = scope.bindings.get(prefix) else {
                return Ok(false);
            };
            uri.as_str()
        };
        expanded
            .len()
            .checked_add(1)
            .and_then(|count| count.checked_mul(std::mem::size_of::<(&str, &[u8])>()))
            .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
        expanded
            .try_reserve(1)
            .map_err(|_| StylesPlanFailure::Allocation.error())?;
        if !expanded.insert((uri, local)) {
            return Ok(false);
        }
    }
    Ok(true)
}

fn styles_namespace_opening(xml: &[u8], start: usize) -> Result<Option<(BytesStart<'_>, usize)>> {
    let mut reader = Reader::from_reader(
        xml.get(start..)
            .ok_or_else(|| StylesPlanFailure::Coordinates.error())?,
    );
    match reader.read_event() {
        Ok(Event::Start(element) | Event::Empty(element)) => {
            let end = usize::try_from(reader.buffer_position())
                .ok()
                .and_then(|end| start.checked_add(end))
                .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
            Ok(Some((element, end)))
        }
        Err(quick_xml::Error::Io(error)) => Err(OxmlError::Xml(quick_xml::Error::Io(error))),
        _ => Ok(None),
    }
}

fn styles_namespace_omissions(
    xml: &[u8],
    opening: &StylesRootOpening,
    original_opening_end: usize,
    units: &[StylesPublishedUnit],
    roots: &[StylesPublishedRoot],
) -> Result<Vec<std::ops::Range<usize>>> {
    let mut count = 0usize;
    for root in roots {
        let unit = units
            .get(root.unit)
            .ok_or_else(|| StylesPlanFailure::Phase.error())?;
        if unit.qualified {
            if !unit.attempted {
                return Err(StylesPlanFailure::Phase.error());
            }
            count = count
                .checked_add(1)
                .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
        }
    }
    if !units.iter().any(|unit| unit.qualified) {
        return Ok(Vec::new());
    }
    if units.iter().any(|unit| unit.qualified && !unit.attempted) {
        return Err(StylesPlanFailure::Phase.error());
    }
    count
        .checked_mul(std::mem::size_of::<usize>())
        .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
    let mut order = Vec::new();
    order
        .try_reserve(count)
        .map_err(|_| StylesPlanFailure::Allocation.error())?;
    order.extend(
        roots
            .iter()
            .enumerate()
            .filter_map(|(index, root)| units[root.unit].qualified.then_some(index)),
    );
    order.sort_unstable_by_key(|index| {
        (
            roots[*index].unit,
            roots[*index].span.start,
            std::cmp::Reverse(roots[*index].span.end),
        )
    });
    let rebase = |span: &std::ops::Range<usize>| -> Result<std::ops::Range<usize>> {
        let start = span
            .start
            .checked_sub(original_opening_end)
            .and_then(|offset| opening.1.end.checked_add(offset));
        let end = span
            .end
            .checked_sub(original_opening_end)
            .and_then(|offset| opening.1.end.checked_add(offset));
        match start.zip(end) {
            Some((start, end)) if start < end && end <= xml.len() => Ok(start..end),
            _ => Err(StylesPlanFailure::Coordinates.error()),
        }
    };
    let mut scope = StylesNamespaceScope::new()?;
    if !styles_namespace_header(xml, opening.1.start, &opening.0, &mut scope, None)? {
        return Ok(Vec::new());
    }
    scope.undo.clear();
    let mut frames: Vec<StylesNamespaceFrame> = Vec::new();
    let mut omissions = Vec::new();
    let mut cursor = 0;
    for (unit_index, unit) in units.iter().enumerate() {
        if !unit.qualified {
            continue;
        }
        let begin = cursor;
        while cursor < order.len() && roots[order[cursor]].unit == unit_index {
            cursor += 1;
        }
        let unit_span = rebase(&unit.span)?;
        let Some((header, header_end)) = styles_namespace_opening(xml, unit_span.start)? else {
            continue;
        };
        if header_end > unit_span.end {
            return Err(StylesPlanFailure::Coordinates.error());
        }
        let unit_undo = scope.undo.len();
        let unit_deletion_start = omissions.len();
        let unit_valid = styles_namespace_header(
            xml,
            unit_span.start,
            &header,
            &mut scope,
            Some(&mut omissions),
        )?;
        if !unit_valid {
            omissions.truncate(unit_deletion_start);
        }
        if unit_valid {
            for &index in &order[begin..cursor] {
                let root = &roots[index];
                let span = rebase(&root.span)?;
                if span.start < header_end || span.end > unit_span.end {
                    return Err(StylesPlanFailure::Coordinates.error());
                }
                while frames.last().is_some_and(|frame| frame.end <= span.start) {
                    let frame = frames.pop().unwrap();
                    scope.restore(frame.undo);
                }
                if root.parent != frames.last().map(|frame| frame.root)
                    || frames.last().is_some_and(|frame| span.end > frame.end)
                {
                    return Err(StylesPlanFailure::Coordinates.error());
                }
                let undo = scope.undo.len();
                let deletion_start = omissions.len();
                let mut blocked = frames.last().is_some_and(|frame| frame.blocked);
                if !blocked {
                    blocked = match styles_namespace_opening(xml, span.start)? {
                        Some((element, end)) if end <= span.end => !styles_namespace_header(
                            xml,
                            span.start,
                            &element,
                            &mut scope,
                            Some(&mut omissions),
                        )?,
                        _ => true,
                    };
                }
                if blocked {
                    omissions.truncate(deletion_start);
                }
                frames
                    .len()
                    .checked_add(1)
                    .and_then(|n| n.checked_mul(std::mem::size_of::<StylesNamespaceFrame>()))
                    .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
                frames
                    .try_reserve(1)
                    .map_err(|_| StylesPlanFailure::Allocation.error())?;
                frames.push(StylesNamespaceFrame {
                    end: span.end,
                    undo,
                    blocked,
                    root: index,
                });
            }
        }
        scope.restore(unit_undo);
        frames.clear();
    }
    if cursor != order.len() || omissions.windows(2).any(|pair| pair[0].end > pair[1].start) {
        return Err(StylesPlanFailure::Coordinates.error());
    }
    Ok(omissions)
}

fn compact_styles_namespaces(
    xml: &mut Vec<u8>,
    omissions: &[std::ops::Range<usize>],
) -> Result<()> {
    let mut previous = 0;
    for range in omissions {
        if range.start < previous || range.start >= range.end || range.end > xml.len() {
            return Err(StylesPlanFailure::Coordinates.error());
        }
        previous = range.end;
    }
    let mut read = 0;
    let mut write = 0usize;
    for range in omissions {
        let count = range
            .start
            .checked_sub(read)
            .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
        let end = write
            .checked_add(count)
            .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
        xml.copy_within(read..range.start, write);
        write = end;
        read = range.end;
    }
    let tail = xml
        .len()
        .checked_sub(read)
        .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
    let end = write
        .checked_add(tail)
        .ok_or_else(|| StylesPlanFailure::Coordinates.error())?;
    xml.copy_within(read.., write);
    xml.truncate(end);
    Ok(())
}

fn styles_unit_refusal(error: OxmlError) -> Result<bool> {
    match error {
        OxmlError::Io(_) | OxmlError::Xml(quick_xml::Error::Io(_)) => Err(error),
        _ => Ok(false),
    }
}

// A single active typed layer owns these rows. They never carry model or
// source graphs and are released before advancing to the next unit.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum StylesLayerFamily {
    StyleScalar,
    StyleProperty,
    Defaults,
    Run,
    Paragraph,
    Table,
    Row,
    Cell,
    ParagraphBorders,
    TableBorders,
    Margins,
    Tabs,
    Numbering,
    Section,
    Columns,
    PageBorders,
    Notes,
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum StylesSelection {
    Selected,
    Cleared,
    Unproved,
}

pub(crate) struct StylesObservationRow {
    family: StylesLayerFamily,
    slot: u8,
    parent: Option<(usize, usize)>,
    occurrence: usize,
    generation: usize,
    item: Option<usize>,
    source: std::ops::Range<usize>,
    emitted: Option<std::ops::Range<usize>>,
    copied: Option<std::ops::Range<usize>>,
    published: Option<usize>,
    selection: StylesSelection,
}

pub(crate) struct StylesLayerObservation {
    rows: Vec<StylesObservationRow>,
    parent: Option<(usize, usize)>,
    pending: Option<StylesPlanFailure>,
    vetoed: bool,
    displacement: usize,
    // Current producer geometry and its already-required before reader share rows.
    reader_geometry: Option<(usize, usize)>,
    reader_geometry_declined: bool,
    #[cfg(test)]
    cached_table_reads: usize,
    #[cfg(test)]
    cached_table_live_models: usize,
    #[cfg(test)]
    cached_table_peak_models: usize,
}

pub(crate) struct StylesLayerFrame {
    index: Option<usize>,
    previous_parent: Option<(usize, usize)>,
    previous_displacement: usize,
    #[cfg(debug_assertions)]
    kernel_observation: Option<u64>,
    #[cfg(debug_assertions)]
    kernel_start: usize,
}

impl StylesLayerObservation {
    fn new() -> Self {
        Self {
            rows: Vec::new(),
            parent: None,
            pending: None,
            vetoed: false,
            displacement: 0,
            reader_geometry: None,
            reader_geometry_declined: false,
            #[cfg(test)]
            cached_table_reads: 0,
            #[cfg(test)]
            cached_table_live_models: 0,
            #[cfg(test)]
            cached_table_peak_models: 0,
        }
    }

    fn begin_default_generation(
        &mut self,
        slot: u8,
        rank: u8,
    ) -> (StylesLayerFrame, StylesLayerFrame) {
        let wrapper = self.begin_property(StylesLayerFamily::Defaults, slot, 0, 0..1, true);
        let property = self.begin_property(StylesLayerFamily::StyleProperty, rank, 0, 0..1, true);
        (wrapper, property)
    }

    fn finish_default_generation(
        &mut self,
        frames: (StylesLayerFrame, StylesLayerFrame),
        length: usize,
        success: bool,
    ) {
        self.finish_property(frames.1, Some(length), success, true);
        // The wrapper itself is still pending until its real merge body writes it.
        self.parent = frames.0.previous_parent;
        self.displacement = frames.0.previous_displacement;
        #[cfg(debug_assertions)]
        crate::document::leave_body_kernel_work(14, frames.0.kernel_observation, success);
    }

    fn emitted_property_owner(
        &self,
        family: StylesLayerFamily,
        length: usize,
    ) -> Option<(usize, usize)> {
        self.rows.iter().enumerate().find_map(|(index, row)| {
            (row.family == family
                && row.slot == u8::MAX
                && row.item.is_none()
                && row.parent == self.parent
                && row.selection == StylesSelection::Selected
                && row.emitted.as_ref() == Some(&(0..length)))
            .then_some((index, row.generation))
        })
    }

    fn stage_style_property_copy(&mut self, output: std::ops::Range<usize>) {
        let Some((index, generation)) = self.parent else {
            return;
        };
        if self.pending.is_some() || self.vetoed {
            return;
        }
        let row = &mut self.rows[index];
        if row.generation != generation
            || row.family != StylesLayerFamily::StyleProperty
            || !matches!(row.slot, 20 | 21)
        {
            return;
        }
        if output.start >= output.end {
            self.invalid_coordinates();
            return;
        }
        row.selection = StylesSelection::Selected;
        row.copied = Some(output);
    }

    fn finish_style_property_copy(&mut self, frame: StylesLayerFrame, _length: usize) {
        #[cfg(debug_assertions)]
        if frame.kernel_observation.is_some() {
            crate::document::note_body_kernel_unit(39, _length);
        }
        if let Some(index) = frame.index
            && self.rows[index].emitted.is_none()
        {
            self.retire_descendants(index, self.rows[index].generation);
            self.rows[index].selection = StylesSelection::Unproved;
        }
        self.parent = frame.previous_parent;
        self.displacement = frame.previous_displacement;
        #[cfg(debug_assertions)]
        crate::document::leave_body_kernel_work(14, frame.kernel_observation, true);
    }

    // A local generated/read/merge operation owns these zero-based rows.
    // Only its successful physical outer copy may install final coordinates.
    fn finish_local_style_property(
        &mut self,
        mut local: StylesLayerObservation,
        output: Option<(usize, usize, usize)>,
    ) {
        #[cfg(test)]
        {
            let counts = self
                .cached_table_reads
                .checked_add(local.cached_table_reads)
                .zip(
                    self.cached_table_live_models
                        .checked_add(local.cached_table_peak_models),
                );
            if let Some((reads, peak)) = counts {
                self.cached_table_reads = reads;
                self.cached_table_peak_models = self.cached_table_peak_models.max(peak);
            } else {
                self.invalid_coordinates();
            }
        }
        if self.pending.is_none() {
            self.pending = local.pending;
        }
        self.vetoed |= local.vetoed;
        let Some((start, length, end)) = output else {
            // The original writer error wins. Reached observation failure/work
            // remains recorded, but no incomplete rows become publications.
            return;
        };
        if self.pending.is_some() || self.vetoed {
            return;
        }
        if start.checked_add(length) != Some(end) {
            self.invalid_coordinates();
            return;
        }
        if local.parent.is_some() || local.reader_geometry.is_some() || local.displacement != 0 {
            self.pending = Some(StylesPlanFailure::Phase);
            return;
        }
        let base = self.rows.len();
        if base
            .checked_add(local.rows.len())
            .and_then(|count| count.checked_mul(std::mem::size_of::<StylesObservationRow>()))
            .is_none()
        {
            self.invalid_coordinates();
            return;
        }
        if let Some((parent, generation)) = self.parent
            && self
                .rows
                .get(parent)
                .is_none_or(|row| row.generation != generation)
        {
            self.pending = Some(StylesPlanFailure::Phase);
            return;
        }
        // Keep the later publication enclosure proof strict. This does not
        // widen case010's parent or reconstruct a different source owner.
        for (index, row) in local.rows.iter().enumerate() {
            if row.copied.is_some() || row.published.is_some() {
                self.pending = Some(StylesPlanFailure::Phase);
                return;
            }
            // Retired generations stay inert. They need an in-bounds index
            // for relocation, not a renewed active-owner proof.
            if row
                .parent
                .is_some_and(|(parent, _)| parent >= local.rows.len())
            {
                self.pending = Some(StylesPlanFailure::Phase);
                return;
            }
            if row.selection != StylesSelection::Selected {
                continue;
            }
            let Some(span) = &row.emitted else {
                continue;
            };
            if let Some((parent, generation)) = row.parent {
                if parent >= index
                    || local.rows.get(parent).is_none_or(|owner| {
                        owner.generation != generation
                            || owner.selection != StylesSelection::Selected
                    })
                {
                    self.pending = Some(StylesPlanFailure::Phase);
                    return;
                }
            } else if row.family != StylesLayerFamily::StyleProperty || !matches!(row.slot, 20 | 21)
            {
                self.pending = Some(StylesPlanFailure::Phase);
                return;
            }
            if span.start >= span.end || span.end > length {
                self.invalid_coordinates();
                return;
            }
            if let Some((parent, _)) = row.parent {
                let Some(owner) = &local.rows[parent].emitted else {
                    self.pending = Some(StylesPlanFailure::Phase);
                    return;
                };
                if span.start < owner.start || span.end > owner.end {
                    self.invalid_coordinates();
                    return;
                }
            }
            if start
                .checked_add(span.start)
                .zip(start.checked_add(span.end))
                .is_none()
            {
                self.invalid_coordinates();
                return;
            }
        }
        if self.rows.try_reserve(local.rows.len()).is_err() {
            self.pending = Some(StylesPlanFailure::Allocation);
            return;
        }
        for row in &mut local.rows {
            if row.selection == StylesSelection::Selected
                && let Some(span) = row.emitted.as_ref()
            {
                let translated = start + span.start..start + span.end;
                row.source = translated.clone();
                row.emitted = Some(translated);
            }
            row.parent = match row.parent {
                Some((parent, generation)) => Some((base + parent, generation)),
                None => self.parent,
            };
        }
        self.rows.append(&mut local.rows);
    }

    fn source_reader_owner(&mut self, family: StylesLayerFamily) -> Option<(usize, usize)> {
        if self.pending.is_some() || self.vetoed {
            return None;
        }
        // A placeholder in the SAME row Vec is not an emitted owner. Only the
        // actual required reader may complete it, followed by the selected copy.
        let frame = self.enter_layer_in(
            family,
            0,
            Some(0),
            #[cfg(debug_assertions)]
            None,
        );
        self.parent = frame.previous_parent;
        self.displacement = frame.previous_displacement;
        frame
            .index
            .map(|index| (index, self.rows[index].generation))
    }

    fn reader_geometry_candidate(
        &mut self,
        family: StylesLayerFamily,
        slot: u8,
        item: Option<usize>,
        occurrence: usize,
    ) -> Option<usize> {
        if let Some(index) = self.reader_geometry_row(family, slot, item) {
            return Some(index);
        }
        let owner = self.reader_geometry?;
        if self.reader_geometry_declined || self.pending.is_some() || self.vetoed {
            return None;
        }
        if self.parent.is_none_or(|parent| {
            self.rows
                .get(parent.0)
                .is_none_or(|row| row.generation != parent.1)
                || !self.belongs_to(parent.0, owner)
        }) {
            self.reader_geometry_declined = true;
            return None;
        }
        if self
            .rows
            .len()
            .checked_add(1)
            .and_then(|count| count.checked_mul(std::mem::size_of::<StylesObservationRow>()))
            .is_none()
        {
            self.invalid_coordinates();
            return None;
        }
        if self.rows.try_reserve(1).is_err() {
            self.metadata_allocation_failed();
            return None;
        }
        let index = self.rows.len();
        self.rows.push(StylesObservationRow {
            family,
            slot,
            parent: self.parent,
            occurrence,
            generation: 0,
            item,
            source: 0..0,
            emitted: None,
            copied: None,
            published: None,
            selection: StylesSelection::Selected,
        });
        Some(index)
    }

    fn begin_reader_geometry(&mut self, owner: (usize, usize)) -> StylesLayerFrame {
        let frame = StylesLayerFrame {
            index: Some(owner.0),
            previous_parent: self.parent,
            previous_displacement: self.displacement,
            #[cfg(debug_assertions)]
            kernel_observation: None,
            #[cfg(debug_assertions)]
            kernel_start: 0,
        };
        if self.reader_geometry.is_some()
            || self
                .rows
                .get(owner.0)
                .is_none_or(|row| row.generation != owner.1)
        {
            if self.pending.is_none() {
                self.pending = Some(StylesPlanFailure::Phase);
            }
            return frame;
        }
        for index in 0..self.rows.len() {
            if self.belongs_to(index, owner) {
                self.rows[index].source = 0..0;
            }
        }
        self.reader_geometry = Some(owner);
        self.reader_geometry_declined = false;
        self.parent = Some(owner);
        self.displacement = 0;
        frame
    }

    fn finish_reader_geometry(&mut self, frame: StylesLayerFrame, allow_source_only: bool) -> bool {
        let valid = !self.reader_geometry_declined && self.pending.is_none() && !self.vetoed;
        if let Some(owner) = self.reader_geometry {
            for index in 0..self.rows.len() {
                if self.belongs_to(index, owner)
                    && self.rows[index].emitted.is_none()
                    && (!allow_source_only || !valid)
                {
                    self.rows[index].selection = StylesSelection::Unproved;
                    self.rows[index].source = 0..0;
                    self.rows[index].copied = None;
                }
            }
        }
        if allow_source_only
            && valid
            && let Some(owner) = self.reader_geometry
        {
            for index in 0..self.rows.len() {
                let row = &self.rows[index];
                if !self.belongs_to(index, owner)
                    || row.selection != StylesSelection::Selected
                    || row.emitted.is_none()
                    || !row.source.is_empty()
                    || row.copied.is_some()
                    || row.published.is_some()
                {
                    continue;
                }
                let generation = row.generation;
                // Preserve every actual source descendant's physical
                // ancestor. A missing proof remains conservative.
                let required_ancestor = self.rows.iter().enumerate().any(|(child, row)| {
                    child != index
                        && self.belongs_to(child, (index, generation))
                        && (!row.source.is_empty()
                            || row.copied.is_some()
                            || row.published.is_some())
                });
                if !required_ancestor {
                    self.rows[index].selection = StylesSelection::Unproved;
                    self.rows[index].emitted = None;
                }
            }
        }
        self.reader_geometry = None;
        self.reader_geometry_declined = false;
        self.parent = frame.previous_parent;
        self.displacement = frame.previous_displacement;
        valid
    }

    fn reader_geometry_row(
        &self,
        family: StylesLayerFamily,
        slot: u8,
        item: Option<usize>,
    ) -> Option<usize> {
        let owner = self.reader_geometry?;
        if self.reader_geometry_declined {
            return None;
        }
        if self.parent == Some(owner)
            && slot == u8::MAX
            && item.is_none()
            && self.rows[owner.0].family == family
        {
            return Some(owner.0);
        }
        self.rows.iter().enumerate().find_map(|(index, row)| {
            (row.family == family
                && row.slot == slot
                && row.item == item
                && row.parent == self.parent
                && row.selection == StylesSelection::Selected
                && self.belongs_to(index, owner))
            .then_some(index)
        })
    }

    fn clear_reader_descendants(&mut self, owner: (usize, usize)) {
        for index in 0..self.rows.len() {
            if self.belongs_to(index, owner) {
                self.rows[index].source = 0..0;
            }
        }
    }

    pub(crate) fn decline(&mut self) {
        if let Some(owner) = self.reader_geometry {
            self.reader_geometry_declined = true;
            self.clear_reader_descendants(owner);
            return;
        }
        self.vetoed = true;
        for row in &mut self.rows {
            row.selection = StylesSelection::Unproved;
        }
    }

    pub(crate) fn enter_layer(
        &mut self,
        family: StylesLayerFamily,
        start: usize,
        origin: Option<usize>,
    ) -> StylesLayerFrame {
        self.enter_layer_in(
            family,
            start,
            origin,
            #[cfg(debug_assertions)]
            crate::document::enter_body_kernel_work(13),
        )
    }

    fn enter_layer_in(
        &mut self,
        family: StylesLayerFamily,
        start: usize,
        origin: Option<usize>,
        #[cfg(debug_assertions)] kernel_observation: Option<u64>,
    ) -> StylesLayerFrame {
        let mut frame = StylesLayerFrame {
            index: None,
            previous_parent: self.parent,
            previous_displacement: self.displacement,
            #[cfg(debug_assertions)]
            kernel_observation,
            #[cfg(debug_assertions)]
            kernel_start: start,
        };
        let Some(origin) = origin else {
            self.invalid_coordinates();
            return frame;
        };
        self.displacement = origin;
        let Some(start) = start.checked_add(origin) else {
            self.invalid_coordinates();
            return frame;
        };
        if self.pending.is_some() || self.vetoed {
            return frame;
        }
        if self.reader_geometry.is_some() {
            let index = self.reader_geometry_candidate(family, u8::MAX, None, 0);
            if let Some(index) = index {
                self.clear_reader_descendants((index, self.rows[index].generation));
                self.rows[index].source = start..start;
                self.parent = Some((index, self.rows[index].generation));
            } else {
                self.parent = Some((usize::MAX, 0));
            }
            frame.index = index;
            return frame;
        }
        let existing = self.rows.iter().position(|row| {
            row.family == family
                && row.slot == u8::MAX
                && row.parent.map(|parent| parent.0) == self.parent.map(|parent| parent.0)
                && row.item.is_none()
        });
        let index = if let Some(index) = existing {
            let Some(generation) = self.rows[index].generation.checked_add(1) else {
                self.invalid_coordinates();
                return frame;
            };
            self.retire_descendants(index, self.rows[index].generation);
            let row = &mut self.rows[index];
            row.parent = self.parent;
            row.occurrence = generation;
            row.generation = generation;
            row.source = start..start;
            row.emitted = None;
            row.copied = None;
            row.published = None;
            row.selection = StylesSelection::Unproved;
            index
        } else {
            if self
                .rows
                .len()
                .checked_add(1)
                .and_then(|count| count.checked_mul(std::mem::size_of::<StylesObservationRow>()))
                .is_none()
            {
                self.invalid_coordinates();
                return frame;
            }
            if self.rows.try_reserve(1).is_err() {
                self.pending = Some(StylesPlanFailure::Allocation);
                return frame;
            }
            let index = self.rows.len();
            self.rows.push(StylesObservationRow {
                family,
                slot: u8::MAX,
                parent: self.parent,
                occurrence: 0,
                generation: 0,
                item: None,
                source: start..start,
                emitted: None,
                copied: None,
                published: None,
                selection: StylesSelection::Unproved,
            });
            index
        };
        self.parent = Some((index, self.rows[index].generation));
        frame.index = Some(index);
        frame
    }

    pub(crate) fn finish_layer(&mut self, frame: StylesLayerFrame, end: usize, success: bool) {
        #[cfg(debug_assertions)]
        if frame.kernel_observation.is_some()
            && let Some(extent) = end.checked_sub(frame.kernel_start)
        {
            crate::document::note_body_kernel_unit(38, extent);
        }
        if self.reader_geometry.is_some() {
            if let Some(index) = frame.index {
                if self.rows[index].emitted.is_none() {
                    self.rows[index].selection = if success && !self.reader_geometry_declined {
                        StylesSelection::Selected
                    } else {
                        StylesSelection::Unproved
                    };
                }
                self.rows[index].source = if success && !self.reader_geometry_declined {
                    match end.checked_add(self.displacement) {
                        Some(end) if end > self.rows[index].source.start => {
                            self.rows[index].source.start..end
                        }
                        _ => {
                            self.invalid_coordinates();
                            0..0
                        }
                    }
                } else {
                    0..0
                };
            }
            self.parent = frame.previous_parent;
            self.displacement = frame.previous_displacement;
            #[cfg(debug_assertions)]
            crate::document::leave_body_kernel_work(13, frame.kernel_observation, success);
            return;
        }
        if let Some(index) = frame.index {
            if let Some(end) = end.checked_add(self.displacement) {
                if let Some(row) = self
                    .rows
                    .get_mut(index)
                    .filter(|row| row.source.start < end)
                {
                    row.source.end = end;
                    row.selection = if success && !self.vetoed {
                        StylesSelection::Selected
                    } else {
                        StylesSelection::Unproved
                    };
                } else {
                    self.invalid_coordinates();
                }
            } else {
                self.invalid_coordinates();
            }
        }
        self.parent = frame.previous_parent;
        self.displacement = frame.previous_displacement;
        if !success {
            self.decline();
        }
        #[cfg(debug_assertions)]
        crate::document::leave_body_kernel_work(13, frame.kernel_observation, success);
    }

    pub(crate) fn assigned(
        &mut self,
        family: StylesLayerFamily,
        slot: u8,
        occurrence: usize,
        item: Option<usize>,
        span: std::ops::Range<usize>,
        selection: StylesSelection,
    ) {
        if self.pending.is_some() || self.vetoed {
            return;
        }
        let (Some(start), Some(end)) = (
            span.start.checked_add(self.displacement),
            span.end.checked_add(self.displacement),
        ) else {
            self.invalid_coordinates();
            return;
        };
        let span = start..end;
        if self.reader_geometry.is_some() {
            if let Some(index) = self.reader_geometry_candidate(family, slot, item, occurrence) {
                self.clear_reader_descendants((index, self.rows[index].generation));
                self.rows[index].source = if selection == StylesSelection::Cleared {
                    0..0
                } else {
                    span
                };
                self.rows[index].occurrence = occurrence;
            }
            return;
        }
        if span.start >= span.end
            || self.parent.is_some_and(|(index, epoch)| {
                self.rows
                    .get(index)
                    .is_none_or(|row| row.generation != epoch)
            })
        {
            self.pending = Some(StylesPlanFailure::Coordinates);
            return;
        }
        // Scalar/group replacement retains only the last successful actual
        // assignment. An equal value still replaces its earlier occurrence.
        if let Some(index) = self.rows.iter().position(|row| {
            row.family == family
                && row.slot == slot
                && row.parent.map(|parent| parent.0) == self.parent.map(|parent| parent.0)
                && row.item == item
        }) {
            let previous_generation = self.rows[index].generation;
            let Some(generation) = previous_generation.checked_add(1) else {
                self.pending = Some(StylesPlanFailure::Coordinates);
                return;
            };
            self.retire_descendants(index, previous_generation);
            let row = &mut self.rows[index];
            row.generation = generation;
            row.parent = self.parent;
            row.occurrence = occurrence;
            row.source = span;
            row.emitted = None;
            row.copied = None;
            row.published = None;
            row.selection = selection;
            return;
        }
        if self
            .rows
            .len()
            .checked_add(1)
            .and_then(|count| count.checked_mul(std::mem::size_of::<StylesObservationRow>()))
            .is_none()
        {
            self.pending = Some(StylesPlanFailure::Coordinates);
            return;
        }
        if self.rows.try_reserve(1).is_err() {
            self.pending = Some(StylesPlanFailure::Allocation);
            return;
        }
        self.rows.push(StylesObservationRow {
            family,
            slot,
            parent: self.parent,
            occurrence,
            generation: 0,
            item,
            source: span,
            emitted: None,
            copied: None,
            published: None,
            selection,
        });
    }

    fn rebase_projection(
        &mut self,
        scratch: StylesProjectionScratch,
        owner: (usize, usize),
        original_len: usize,
        projected_len: usize,
    ) {
        if let Some(failure) = scratch.pending {
            if self.pending.is_none() {
                self.pending = Some(failure);
            }
            self.decline();
            return;
        }
        if scratch.end != Some(original_len)
            || scratch
                .opening
                .as_ref()
                .is_none_or(|range| range.start != 0 || range.end > original_len)
        {
            self.decline();
            return;
        }
        for index in 0..self.rows.len() {
            if self.rows[index].selection != StylesSelection::Selected {
                continue;
            }
            let mut parent = self.rows[index].parent;
            let mut belongs = false;
            let mut remaining = self.rows.len();
            while let Some(current) = parent {
                if current == owner {
                    belongs = true;
                    break;
                }
                if remaining == 0 {
                    self.pending = Some(StylesPlanFailure::Phase);
                    self.decline();
                    return;
                }
                let Some(row) = self.rows.get(current.0) else {
                    self.invalid_coordinates();
                    self.decline();
                    return;
                };
                if row.generation != current.1 {
                    break;
                }
                parent = row.parent;
                remaining -= 1;
            }
            if !belongs
                && !(self.reader_geometry == Some(owner)
                    && index == owner.0
                    && self.rows[index].generation == owner.1
                    && self.rows[index].source == (0..projected_len))
            {
                continue;
            }
            let span = self.rows[index].source.clone();
            if self.reader_geometry.is_some() && span.is_empty() {
                continue;
            }
            let mapped = if (self.reader_geometry == Some((index, self.rows[index].generation))
                || (self.rows[index].family == StylesLayerFamily::Run
                    && self.rows[index].slot == u8::MAX
                    && self.rows[index].parent == Some(owner)))
                && span == (0..projected_len)
            {
                Some(0..original_len)
            } else {
                scratch.pieces.iter().find_map(|piece| {
                    if piece.transformed {
                        (span == piece.projected).then_some(piece.original.clone())
                    } else if span.start >= piece.projected.start && span.end <= piece.projected.end
                    {
                        let start = span.start.checked_sub(piece.projected.start)?;
                        let end = span.end.checked_sub(piece.projected.start)?;
                        Some(
                            piece.original.start.checked_add(start)?
                                ..piece.original.start.checked_add(end)?,
                        )
                    } else {
                        None
                    }
                })
            };
            if let Some(mapped) =
                mapped.filter(|range| range.start < range.end && range.end <= original_len)
            {
                self.rows[index].source = mapped;
            } else {
                self.decline();
                return;
            }
        }
        // This owned transcript drops here, before any selected output copy.
    }

    pub(crate) fn copied_reader_emission(&mut self, family: StylesLayerFamily, length: usize) {
        if self.pending.is_some() || self.vetoed {
            return;
        }
        let owner = self.rows.iter().position(|row| {
            row.family == family
                && row.slot == u8::MAX
                && row.parent == self.parent
                && row.selection == StylesSelection::Selected
                && row.source == (0..length)
        });
        let Some(index) = owner else {
            // A qualified root with a leading or trailing opaque record does
            // not establish a whole-allocation copy owner.
            self.decline();
            return;
        };
        let owner = (index, self.rows[index].generation);
        for row in 0..self.rows.len() {
            if self.belongs_to(row, owner) && self.rows[row].selection == StylesSelection::Selected
            {
                let span = self.rows[row].source.clone();
                if span.start >= span.end || span.end > length {
                    self.invalid_coordinates();
                    self.decline();
                    return;
                }
                self.rows[row].emitted = Some(span);
            }
        }
    }

    pub(crate) fn emission_replay_owner(
        &mut self,
        family: StylesLayerFamily,
        input_len: usize,
    ) -> Option<(usize, usize)> {
        if self.pending.is_some() || self.vetoed {
            return None;
        }
        let owner = self.rows.iter().position(|row| {
            row.family == family
                && row.slot == u8::MAX
                && row.parent == self.parent
                && row.selection == StylesSelection::Selected
                && row.emitted.as_ref() == Some(&(0..input_len))
        });
        if let Some(owner) = owner {
            Some((owner, self.rows[owner].generation))
        } else {
            self.pending = Some(StylesPlanFailure::Phase);
            self.decline();
            None
        }
    }

    pub(crate) fn resume_emission_parent(
        &mut self,
        owner: Option<(usize, usize)>,
    ) -> StylesLayerFrame {
        let frame = StylesLayerFrame {
            index: None,
            previous_parent: self.parent,
            previous_displacement: self.displacement,
            #[cfg(debug_assertions)]
            kernel_observation: None,
            #[cfg(debug_assertions)]
            kernel_start: 0,
        };
        if let Some((index, generation)) = owner {
            if self.rows.get(index).is_some_and(|row| {
                row.generation == generation && row.selection == StylesSelection::Selected
            }) {
                self.parent = Some((index, generation));
                self.displacement = 0;
            } else {
                if self.pending.is_none() {
                    self.pending = Some(StylesPlanFailure::Phase);
                }
                self.decline();
            }
        }
        frame
    }

    pub(crate) fn stage_emitted_opening_copy(
        &mut self,
        family: StylesLayerFamily,
        field: Option<&StylesLayerFrame>,
        input: &[u8],
        copied: &[u8],
        output: std::ops::Range<usize>,
    ) {
        let owner = self.emission_replay_owner(family, input.len());
        if output.start.checked_add(copied.len()) != Some(output.end) {
            self.invalid_coordinates();
            self.decline();
            return;
        }
        let suffix = styles_captured_opening_end(input).zip(styles_captured_opening_end(copied));
        let Some((before, after)) =
            suffix.filter(|(before, after)| input.get(*before..) == copied.get(*after..))
        else {
            self.decline();
            return;
        };
        self.stage_emitted_piece(owner, 0..input.len(), output.clone(), false);
        let Some(start) = output.start.checked_add(after) else {
            self.invalid_coordinates();
            self.decline();
            return;
        };
        if before < input.len() {
            self.stage_emitted_piece(owner, before..input.len(), start..output.end, true);
        }
        // The enclosing field and the selected child root cover the same
        // physical write. Only the child's completed copy can cover the field.
        if self.pending.is_none()
            && !self.vetoed
            && let (Some(field), Some((root, generation))) = (field, owner)
            && let Some(index) = field.index
            && let Some(row) = self.rows.get(index)
            && self.parent == Some((index, row.generation))
            && row.parent == field.previous_parent
            && row.source.start == output.start
            && field.previous_displacement == self.displacement
            && let Some(child) = self.rows.get(root)
            && child.parent == self.parent
            && child.generation == generation
            && child.copied.as_ref() == Some(&output)
        {
            self.rows[index].copied = Some(output);
        }
    }

    fn belongs_to(&self, index: usize, owner: (usize, usize)) -> bool {
        if index == owner.0 {
            return self.rows[index].generation == owner.1;
        }
        let mut parent = self.rows[index].parent;
        let mut remaining = self.rows.len();
        while let Some(current) = parent {
            if current == owner {
                return true;
            }
            if remaining == 0 {
                return false;
            }
            let Some(row) = self.rows.get(current.0) else {
                return false;
            };
            if row.generation != current.1 {
                return false;
            }
            parent = row.parent;
            remaining -= 1;
        }
        false
    }

    fn rebase_emitted_opening(
        &mut self,
        owner: Option<(usize, usize)>,
        before: &[u8],
        after: &[u8],
    ) {
        let Some(owner) = owner else {
            return;
        };
        if self.pending.is_some() || self.vetoed {
            return;
        }
        let Some((opening, changed)) = styles_captured_opening_end(before)
            .zip(styles_captured_opening_end(after))
            .filter(|(opening, changed)| before.get(*opening..) == after.get(*changed..))
        else {
            self.decline();
            return;
        };
        for index in 0..self.rows.len() {
            if !self.belongs_to(index, owner) {
                continue;
            }
            let Some(span) = self.rows[index].emitted.clone() else {
                continue;
            };
            let mapped = if span == (0..before.len()) {
                Some(0..after.len())
            } else if span.start >= opening && span.end <= before.len() {
                span.start
                    .checked_sub(opening)
                    .zip(span.end.checked_sub(opening))
                    .and_then(|(start, end)| {
                        Some(changed.checked_add(start)?..changed.checked_add(end)?)
                    })
            } else {
                None
            };
            if let Some(range) =
                mapped.filter(|range| range.start < range.end && range.end <= after.len())
            {
                self.rows[index].emitted = Some(range);
            } else {
                self.invalid_coordinates();
                return;
            }
        }
    }

    fn stage_reader_geometry_piece(
        &mut self,
        owner: Option<(usize, usize)>,
        input: std::ops::Range<usize>,
        output: std::ops::Range<usize>,
    ) {
        let Some(owner) = owner else {
            return;
        };
        if self.pending.is_some() || self.vetoed {
            return;
        }
        if input.start >= input.end || input.len() != output.len() {
            self.invalid_coordinates();
            return;
        }
        for index in 0..self.rows.len() {
            let row = &self.rows[index];
            if !self.belongs_to(index, owner)
                || row.selection != StylesSelection::Selected
                || row.copied.is_some()
                || row.source.is_empty()
                || row.source.start < input.start
                || row.source.end > input.end
            {
                continue;
            }
            let translated = row
                .source
                .start
                .checked_sub(input.start)
                .zip(row.source.end.checked_sub(input.start))
                .and_then(|(start, end)| {
                    Some(output.start.checked_add(start)?..output.start.checked_add(end)?)
                });
            if let Some(range) =
                translated.filter(|range| range.start < range.end && range.end <= output.end)
            {
                self.rows[index].copied = Some(range);
            } else {
                self.invalid_coordinates();
                return;
            }
        }
    }

    fn selected_merge_staged(&mut self, owner: Option<(usize, usize)>) -> bool {
        let Some(owner) = owner else {
            return false;
        };
        if self.pending.is_some() || self.vetoed {
            return false;
        }
        if self.rows.iter().enumerate().any(|(index, row)| {
            self.belongs_to(index, owner)
                && row.selection == StylesSelection::Selected
                && row.emitted.is_some()
                && row.copied.is_none()
        }) {
            // Unproved old raw data cannot acquire the current typed producer's
            // authority. Keep this unit conservative without changing old IO.
            self.decline();
            return false;
        }
        true
    }

    fn finish_selected_merge(
        &mut self,
        owner: Option<(usize, usize)>,
        output: std::ops::Range<usize>,
    ) {
        if self.selected_merge_staged(owner) {
            self.complete_copied_bytes(output.start, output.len(), output.end);
        }
    }

    pub(crate) fn stage_emitted_piece(
        &mut self,
        owner: Option<(usize, usize)>,
        input: std::ops::Range<usize>,
        output: std::ops::Range<usize>,
        copied: bool,
    ) {
        let Some(owner) = owner else {
            return;
        };
        if self.pending.is_some() || self.vetoed {
            return;
        }
        if input.start >= input.end
            || output.start >= output.end
            || (copied && input.len() != output.len())
        {
            self.invalid_coordinates();
            self.decline();
            return;
        }
        for index in 0..self.rows.len() {
            if !self.belongs_to(index, owner)
                || self.rows[index].selection != StylesSelection::Selected
                || self.rows[index].copied.is_some()
            {
                continue;
            }
            let Some(span) = self.rows[index].emitted.as_ref() else {
                continue;
            };
            let mapped = if *span == input {
                Some(output.clone())
            } else if copied && span.start >= input.start && span.end <= input.end {
                span.start
                    .checked_sub(input.start)
                    .zip(span.end.checked_sub(input.start))
                    .and_then(|(start, end)| {
                        Some(output.start.checked_add(start)?..output.start.checked_add(end)?)
                    })
            } else {
                None
            };
            if let Some(mapped) = mapped {
                self.rows[index].copied = Some(mapped);
            }
        }
    }

    pub(crate) fn finish_emitted_replay(
        &mut self,
        owner: Option<(usize, usize)>,
        output: std::ops::Range<usize>,
    ) {
        let Some(owner) = owner else {
            return;
        };
        if self.pending.is_some() || self.vetoed {
            return;
        }
        for index in 0..self.rows.len() {
            if self.belongs_to(index, owner)
                && self.rows[index].selection == StylesSelection::Selected
                && self.rows[index].emitted.is_some()
                && self.rows[index].copied.is_none()
            {
                self.pending = Some(StylesPlanFailure::Phase);
                self.decline();
                return;
            }
        }
        self.complete_copied_bytes(output.start, output.len(), output.end);
    }

    fn stage_copied_property(&mut self, owner: usize, source_len: usize, output_start: usize) {
        if self.pending.is_some() || self.vetoed {
            return;
        }
        let generation = self.rows[owner].generation;
        for index in 0..self.rows.len() {
            let mut parent = self.rows[index].parent;
            let mut belongs = index == owner;
            let mut remaining = self.rows.len();
            while !belongs {
                let Some((ancestor, epoch)) = parent else {
                    break;
                };
                if ancestor == owner && epoch == generation {
                    belongs = true;
                    break;
                }
                if remaining == 0 {
                    self.pending = Some(StylesPlanFailure::Phase);
                    return;
                }
                let Some(row) = self.rows.get(ancestor) else {
                    self.invalid_coordinates();
                    return;
                };
                if row.generation != epoch {
                    break;
                }
                parent = row.parent;
                remaining -= 1;
            }
            if !belongs || self.rows[index].selection != StylesSelection::Selected {
                continue;
            }
            let source = self.rows[index].source.clone();
            if source.start >= source.end || source.end > source_len {
                self.invalid_coordinates();
                return;
            }
            let Some(start) = output_start.checked_add(source.start) else {
                self.invalid_coordinates();
                return;
            };
            let Some(end) = output_start.checked_add(source.end) else {
                self.invalid_coordinates();
                return;
            };
            self.rows[index].copied = Some(start..end);
        }
    }

    fn complete_copied_bytes(&mut self, start: usize, length: usize, end: usize) {
        if self.pending.is_some() || self.vetoed {
            return;
        }
        if start.checked_add(length) != Some(end) {
            self.invalid_coordinates();
            return;
        }
        for row in &mut self.rows {
            if let Some(copied) = row.copied.take() {
                if copied.start < start || copied.end > end || copied.start >= copied.end {
                    self.pending = Some(StylesPlanFailure::Coordinates);
                    return;
                }
                // Only a successful actual outer write commits these ranges.
                row.source = copied.clone();
                row.emitted = Some(copied);
            }
        }
    }

    pub(crate) fn emitted(
        &mut self,
        family: StylesLayerFamily,
        slot: u8,
        item: Option<usize>,
        start: usize,
        end: usize,
    ) {
        if self.pending.is_some() || self.vetoed {
            return;
        }
        if start > end {
            self.invalid_coordinates();
            return;
        }
        if start == end {
            if let Some(index) = self.rows.iter().position(|row| {
                row.family == family
                    && row.slot == slot
                    && row.parent == self.parent
                    && row.item == item
            }) {
                let old_generation = self.rows[index].generation;
                let Some(generation) = old_generation.checked_add(1) else {
                    self.invalid_coordinates();
                    return;
                };
                self.retire_descendants(index, old_generation);
                let row = &mut self.rows[index];
                row.generation = generation;
                row.selection = StylesSelection::Cleared;
                row.emitted = None;
                row.copied = None;
                row.published = None;
            }
            return;
        }
        // This runs only after a real selected producer successfully writes
        // its bytes. A parser or a raw QName cannot create emission membership.
        let displacement = self.displacement;
        self.displacement = 0;
        self.assigned(
            family,
            slot,
            0,
            item,
            start..end,
            crate::styles::StylesSelection::Selected,
        );
        self.displacement = displacement;
        if let Some(row) = self.rows.iter_mut().find(|row| {
            row.family == family
                && row.slot == slot
                && row.parent == self.parent
                && row.item == item
        }) {
            row.emitted = Some(start..end);
        }
    }

    pub(crate) fn begin_property(
        &mut self,
        family: StylesLayerFamily,
        slot: u8,
        occurrence: usize,
        span: std::ops::Range<usize>,
        captured: bool,
    ) -> StylesLayerFrame {
        self.begin_property_item(family, slot, (occurrence, None), span, captured)
    }

    fn begin_property_item(
        &mut self,
        family: StylesLayerFamily,
        slot: u8,
        assignment: (usize, Option<usize>),
        span: std::ops::Range<usize>,
        captured: bool,
    ) -> StylesLayerFrame {
        #[cfg(debug_assertions)]
        let kernel_observation = crate::document::enter_body_kernel_work(14);
        #[cfg(debug_assertions)]
        let kernel_start = span.start;
        let (occurrence, item) = assignment;
        let previous_parent = self.parent;
        let previous_displacement = self.displacement;
        self.assigned(
            family,
            slot,
            occurrence,
            item,
            span,
            crate::styles::StylesSelection::Unproved,
        );
        let index = if self.reader_geometry.is_some() {
            self.reader_geometry_row(family, slot, item)
        } else {
            self.rows.iter().position(|row| {
                row.family == family
                    && row.slot == slot
                    && row.parent == previous_parent
                    && row.item == item
            })
        };
        if let Some(index) = index {
            self.parent = Some((index, self.rows[index].generation));
        } else if self.reader_geometry.is_some() {
            self.parent = Some((usize::MAX, 0));
        }
        // The actual nested reader consumes the captured allocation. Its
        // callbacks stay local until the producer proves the copied suffix.
        if captured {
            self.displacement = 0;
        }
        StylesLayerFrame {
            index,
            previous_parent,
            previous_displacement,
            #[cfg(debug_assertions)]
            kernel_observation,
            #[cfg(debug_assertions)]
            kernel_start,
        }
    }

    pub(crate) fn finish_property(
        &mut self,
        frame: StylesLayerFrame,
        end: Option<usize>,
        success: bool,
        written: bool,
    ) {
        #[cfg(debug_assertions)]
        if frame.kernel_observation.is_some()
            && let Some(extent) = end.and_then(|end| end.checked_sub(frame.kernel_start))
        {
            crate::document::note_body_kernel_unit(39, extent);
        }
        if self.reader_geometry.is_some() {
            if let Some(index) = frame.index {
                if self.rows[index].emitted.is_none() {
                    self.rows[index].selection = if success && !self.reader_geometry_declined {
                        StylesSelection::Selected
                    } else {
                        StylesSelection::Unproved
                    };
                }
                self.rows[index].source = if success && !self.reader_geometry_declined {
                    match end.and_then(|end| end.checked_add(frame.previous_displacement)) {
                        Some(end) if end > self.rows[index].source.start => {
                            self.rows[index].source.start..end
                        }
                        _ => {
                            self.invalid_coordinates();
                            0..0
                        }
                    }
                } else {
                    0..0
                };
            }
            self.parent = frame.previous_parent;
            self.displacement = frame.previous_displacement;
            #[cfg(debug_assertions)]
            crate::document::leave_body_kernel_work(14, frame.kernel_observation, success);
            return;
        }
        if let Some(index) = frame.index {
            let end = end.and_then(|end| end.checked_add(frame.previous_displacement));
            if written && success && end == Some(self.rows[index].source.start) {
                let generation = self.rows[index].generation;
                self.retire_descendants(index, generation);
                self.rows[index].selection = StylesSelection::Cleared;
                self.rows[index].emitted = None;
                self.rows[index].copied = None;
                self.rows[index].published = None;
            } else if let Some(end) = end.filter(|end| *end > self.rows[index].source.start) {
                self.rows[index].source.end = end;
                if written && success && !self.vetoed {
                    self.rows[index].emitted = Some(self.rows[index].source.clone());
                }
                self.rows[index].selection = if success && !self.vetoed {
                    StylesSelection::Selected
                } else {
                    StylesSelection::Unproved
                };
            } else {
                self.invalid_coordinates();
            }
        }
        self.parent = frame.previous_parent;
        self.displacement = frame.previous_displacement;
        if !success {
            self.decline();
        }
        #[cfg(debug_assertions)]
        crate::document::leave_body_kernel_work(14, frame.kernel_observation, success);
    }

    pub(crate) fn finish_captured_property(
        &mut self,
        frame: StylesLayerFrame,
        captured: &[u8],
        original_body: &[u8],
        success: bool,
    ) {
        #[cfg(debug_assertions)]
        if frame.kernel_observation.is_some() {
            crate::document::note_body_kernel_unit(39, captured.len());
        }
        if !success {
            if let Some(index) = frame.index {
                let owner = (index, self.rows[index].generation);
                for child in 0..self.rows.len() {
                    if self.belongs_to(child, owner) {
                        let row = &mut self.rows[child];
                        row.selection = StylesSelection::Unproved;
                        row.source = 0..0;
                        row.emitted = None;
                        row.copied = None;
                        row.published = None;
                    }
                }
            }
            // A failed semantic read has no complete geometry to transport.
            // Keep every genuine prior pending failure and the old Result.
            self.parent = frame.previous_parent;
            self.displacement = frame.previous_displacement;
            self.decline();
            #[cfg(debug_assertions)]
            crate::document::leave_body_kernel_work(14, frame.kernel_observation, success);
            return;
        }
        if let Some(index) = frame.index {
            let owner = &self.rows[index];
            let original = owner.source.clone();
            let generation = owner.generation;
            let opening = styles_captured_opening_end(captured);
            let copied = opening.and_then(|opening| {
                let body_start = original.end.checked_sub(original_body.len())?;
                (body_start >= original.start && captured.get(opening..) == Some(original_body))
                    .then_some((opening, body_start))
            });
            if let Some((opening, body_start)) = copied {
                for child in 0..self.rows.len() {
                    if child == index {
                        continue;
                    }
                    let mut parent = self.rows[child].parent;
                    let mut remaining = self.rows.len();
                    let mut belongs = false;
                    while let Some((ancestor, epoch)) = parent {
                        if ancestor == index && epoch == generation {
                            belongs = true;
                            break;
                        }
                        if remaining == 0 {
                            self.pending = Some(StylesPlanFailure::Phase);
                            break;
                        }
                        let Some(row) = self.rows.get(ancestor) else {
                            self.pending = Some(StylesPlanFailure::Coordinates);
                            break;
                        };
                        if row.generation != epoch {
                            break;
                        }
                        parent = row.parent;
                        remaining -= 1;
                    }
                    if !belongs {
                        continue;
                    }
                    let span = self.rows[child].source.clone();
                    if self.reader_geometry.is_some() && span.is_empty() {
                        continue;
                    }
                    let mapped = if span == (0..captured.len()) {
                        Some(original.clone())
                    } else {
                        span.start
                            .checked_sub(opening)
                            .zip(span.end.checked_sub(opening))
                            .and_then(|(start, end)| {
                                Some(body_start.checked_add(start)?..body_start.checked_add(end)?)
                            })
                            .filter(|span| span.start < span.end && span.end <= original.end)
                    };
                    if let Some(mapped) = mapped {
                        self.rows[child].source = mapped;
                    } else {
                        self.invalid_coordinates();
                    }
                }
                if self.reader_geometry.is_none() {
                    self.rows[index].selection = if success && !self.vetoed {
                        StylesSelection::Selected
                    } else {
                        StylesSelection::Unproved
                    };
                }
            } else {
                // A capture that changed inner bytes cannot transport typed
                // ownership. Its old reader result remains untouched.
                self.decline();
            }
        }
        self.parent = frame.previous_parent;
        self.displacement = frame.previous_displacement;
        #[cfg(debug_assertions)]
        crate::document::leave_body_kernel_work(14, frame.kernel_observation, success);
    }

    fn retire_descendants(&mut self, parent: usize, generation: usize) {
        // Reuse actual schema rows, rather than retain a history for every
        // duplicate parent. A later sibling cannot borrow an earlier epoch.
        for index in 0..self.rows.len() {
            let mut ancestor = self.rows[index].parent;
            let mut remaining = self.rows.len();
            while let Some((owner, epoch)) = ancestor {
                if owner == parent && epoch == generation {
                    self.rows[index].selection = StylesSelection::Unproved;
                    break;
                }
                if remaining == 0 {
                    self.pending = Some(StylesPlanFailure::Phase);
                    return;
                }
                let Some(row) = self.rows.get(owner) else {
                    self.pending = Some(StylesPlanFailure::Coordinates);
                    return;
                };
                if row.generation != epoch {
                    self.rows[index].selection = StylesSelection::Unproved;
                    break;
                }
                ancestor = row.parent;
                remaining -= 1;
            }
        }
    }

    pub(crate) fn metadata_allocation_failed(&mut self) {
        if self.pending.is_none() {
            self.pending = Some(StylesPlanFailure::Allocation);
        }
    }

    pub(crate) fn invalid_coordinates(&mut self) {
        if self.pending.is_none() {
            self.pending = Some(StylesPlanFailure::Coordinates);
        }
    }
}

// This inspects only the already captured opening, never admits a child or
// substitutes for a typed reader. The entire suffix must separately be exact.
fn styles_captured_opening_end(raw: &[u8]) -> Option<usize> {
    let mut reader = Reader::from_reader(raw);
    match reader.read_event().ok()? {
        Event::Start(start) | Event::Empty(start) => {
            oxml_core::xml::validate_xml_qname(start.name().as_ref()).ok()?;
            usize::try_from(reader.buffer_position()).ok()
        }
        _ => None,
    }
}

// These borrowed predicates compare modeled values only. Their callers must
// separately prove exact unit/body custody, actual selected assignment maps
// and raw/carrier exclusions before granting namespace omission.

fn styles_projection_r_pr(
    a: Option<&crate::run_properties::CT_RPr>,
    b: Option<&crate::run_properties::CT_RPr>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.style_id == b.style_id
                && a.font_ascii == b.font_ascii
                && a.font_hansi == b.font_hansi
                && a.font_east_asia == b.font_east_asia
                && a.font_cs == b.font_cs
                && a.font_ascii_theme == b.font_ascii_theme
                && a.font_hansi_theme == b.font_hansi_theme
                && a.font_east_asia_theme == b.font_east_asia_theme
                && a.font_cs_theme == b.font_cs_theme
                && a.font_hint == b.font_hint
                && a.bold == b.bold
                && a.bold_cs == b.bold_cs
                && a.italic == b.italic
                && a.italic_cs == b.italic_cs
                && a.underline == b.underline
                && a.strike == b.strike
                && a.dstrike == b.dstrike
                && a.sz == b.sz
                && a.sz_cs == b.sz_cs
                && a.color == b.color
                && a.color_theme == b.color_theme
                && a.color_theme_tint == b.color_theme_tint
                && a.color_theme_shade == b.color_theme_shade
                && a.highlight == b.highlight
                && a.caps == b.caps
                && a.small_caps == b.small_caps
                && a.vert_align == b.vert_align
                && a.spacing == b.spacing
                && a.width_scale == b.width_scale
                && a.position == b.position
                && styles_projection_shd(a.shading.as_deref(), b.shading.as_deref())
                && a.vanish == b.vanish
                && a.outline == b.outline
                && a.shadow == b.shadow
                && a.emboss == b.emboss
                && a.imprint == b.imprint
                && a.no_proof == b.no_proof
                && a.snap_to_grid == b.snap_to_grid
                && a.web_hidden == b.web_hidden
                && a.kern == b.kern
                && a.effect == b.effect
                && styles_projection_border_edge(a.border.as_deref(), b.border.as_deref())
                && styles_projection_fit_text(a.fit_text.as_deref(), b.fit_text.as_deref())
                && a.complex_script == b.complex_script
                && a.emphasis_mark == b.emphasis_mark
                && styles_projection_east_asian_layout(
                    a.east_asian_layout.as_deref(),
                    b.east_asian_layout.as_deref(),
                )
                && a.spec_vanish == b.spec_vanish
                && a.office_math == b.office_math
                && a.rtl == b.rtl
                && a.language == b.language
                && a.language_east_asia == b.language_east_asia
                && a.language_bidi == b.language_bidi
        }
        _ => false,
    }
}

fn styles_projection_p_pr(
    a: Option<&crate::paragraph_properties::CT_PPr>,
    b: Option<&crate::paragraph_properties::CT_PPr>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.style_id == b.style_id
                && a.jc == b.jc
                && a.space_before == b.space_before
                && a.space_after == b.space_after
                && a.line_spacing == b.line_spacing
                && a.line_rule == b.line_rule
                && a.before_autospacing == b.before_autospacing
                && a.after_autospacing == b.after_autospacing
                && a.ind_left == b.ind_left
                && a.ind_right == b.ind_right
                && a.ind_start == b.ind_start
                && a.ind_end == b.ind_end
                && a.ind_first_line == b.ind_first_line
                && a.ind_hanging == b.ind_hanging
                && a.grid_units == b.grid_units
                && a.keep_next == b.keep_next
                && a.keep_lines == b.keep_lines
                && a.page_break_before == b.page_break_before
                && a.widow_control == b.widow_control
                && a.suppress_auto_hyphens == b.suppress_auto_hyphens
                && a.kinsoku == b.kinsoku
                && a.word_wrap == b.word_wrap
                && a.overflow_punct == b.overflow_punct
                && a.top_line_punct == b.top_line_punct
                && a.auto_space_de == b.auto_space_de
                && a.auto_space_dn == b.auto_space_dn
                && a.snap_to_grid == b.snap_to_grid
                && a.bidi == b.bidi
                && styles_projection_frame_pr(a.frame.as_deref(), b.frame.as_deref())
                && a.suppress_line_numbers == b.suppress_line_numbers
                && a.adjust_right_ind == b.adjust_right_ind
                && a.contextual_spacing == b.contextual_spacing
                && a.mirror_indents == b.mirror_indents
                && a.suppress_overlap == b.suppress_overlap
                && a.text_direction == b.text_direction
                && a.text_alignment == b.text_alignment
                && a.textbox_tight_wrap == b.textbox_tight_wrap
                && a.div_id == b.div_id
                && a.cnf_style == b.cnf_style
                && a.outline_lvl == b.outline_lvl
                && styles_projection_p_bdr(a.borders.as_deref(), b.borders.as_deref())
                && styles_projection_tabs(a.tabs.as_ref(), b.tabs.as_ref())
                && styles_projection_shd(a.shading.as_deref(), b.shading.as_deref())
                && styles_projection_r_pr(a.rpr.as_ref(), b.rpr.as_ref())
                && a.num_ilvl == b.num_ilvl
                && a.num_id == b.num_id
                && styles_projection_sect_pr(a.sect_pr.as_ref(), b.sect_pr.as_ref())
        }
        _ => false,
    }
}

fn styles_projection_tbl_pr(
    a: Option<&crate::table::CT_TblPr>,
    b: Option<&crate::table::CT_TblPr>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.style_id == b.style_id
                && styles_projection_tblp_pr(
                    a.float_position.as_deref(),
                    b.float_position.as_deref(),
                )
                && a.overlap == b.overlap
                && a.bidi_visual == b.bidi_visual
                && a.row_band_size == b.row_band_size
                && a.column_band_size == b.column_band_size
                && styles_projection_tbl_width(a.width.as_ref(), b.width.as_ref())
                && a.jc == b.jc
                && styles_projection_tbl_width(a.cell_spacing.as_ref(), b.cell_spacing.as_ref())
                && styles_projection_tbl_borders(a.borders.as_ref(), b.borders.as_ref())
                && styles_projection_tbl_cell_mar(a.cell_margin.as_ref(), b.cell_margin.as_ref())
                && a.layout == b.layout
                && styles_projection_tbl_width(a.indent.as_ref(), b.indent.as_ref())
                && styles_projection_shd(a.shading.as_ref(), b.shading.as_ref())
                && styles_projection_tbl_look(a.look.as_ref(), b.look.as_ref())
                && a.caption == b.caption
                && a.description == b.description
        }
        _ => false,
    }
}

fn styles_projection_tr_pr(
    a: Option<&crate::table::CT_TrPr>,
    b: Option<&crate::table::CT_TrPr>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.height == b.height
                && a.height_rule == b.height_rule
                && a.header == b.header
                && a.jc == b.jc
                && a.grid_before == b.grid_before
                && a.grid_after == b.grid_after
                && styles_projection_tbl_width(a.width_before.as_ref(), b.width_before.as_ref())
                && styles_projection_tbl_width(a.width_after.as_ref(), b.width_after.as_ref())
                && styles_projection_tbl_width(a.cell_spacing.as_ref(), b.cell_spacing.as_ref())
                && a.hidden == b.hidden
                && a.cant_split == b.cant_split
                && a.cnf_style == b.cnf_style
                && a.moved_away == b.moved_away
        }
        _ => false,
    }
}

fn styles_projection_tc_pr(
    a: Option<&crate::table::CT_TcPr>,
    b: Option<&crate::table::CT_TcPr>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            styles_projection_tbl_width(a.width.as_ref(), b.width.as_ref())
                && a.grid_span == b.grid_span
                && a.h_merge == b.h_merge
                && a.v_merge == b.v_merge
                && styles_projection_tbl_borders(a.borders.as_ref(), b.borders.as_ref())
                && styles_projection_shd(a.shading.as_ref(), b.shading.as_ref())
                && a.v_align == b.v_align
                && a.no_wrap == b.no_wrap
                && styles_projection_tbl_cell_mar(a.cell_margin.as_ref(), b.cell_margin.as_ref())
                && a.text_direction == b.text_direction
                && a.cnf_style == b.cnf_style
        }
        _ => false,
    }
}

fn styles_projection_fit_text(
    a: Option<&crate::run_properties::CT_FitText>,
    b: Option<&crate::run_properties::CT_FitText>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => a.val == b.val && a.id == b.id,
        _ => false,
    }
}

fn styles_projection_east_asian_layout(
    a: Option<&crate::run_properties::CT_EastAsianLayout>,
    b: Option<&crate::run_properties::CT_EastAsianLayout>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.id == b.id
                && a.combine == b.combine
                && a.combine_brackets == b.combine_brackets
                && a.vert == b.vert
                && a.vert_compress == b.vert_compress
        }
        _ => false,
    }
}

fn styles_projection_frame_pr(
    a: Option<&crate::paragraph_properties::CT_FramePr>,
    b: Option<&crate::paragraph_properties::CT_FramePr>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.drop_cap == b.drop_cap
                && a.lines == b.lines
                && a.w == b.w
                && a.h == b.h
                && a.v_space == b.v_space
                && a.h_space == b.h_space
                && a.wrap == b.wrap
                && a.h_anchor == b.h_anchor
                && a.v_anchor == b.v_anchor
                && a.x == b.x
                && a.x_align == b.x_align
                && a.y == b.y
                && a.y_align == b.y_align
                && a.h_rule == b.h_rule
                && a.anchor_lock == b.anchor_lock
        }
        _ => false,
    }
}

fn styles_projection_border_edge(
    a: Option<&crate::borders::CT_BorderEdge>,
    b: Option<&crate::borders::CT_BorderEdge>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.val == b.val && a.sz == b.sz && a.space == b.space && a.color == b.color
        }
        _ => false,
    }
}

fn styles_projection_p_bdr(
    a: Option<&crate::borders::CT_PBdr>,
    b: Option<&crate::borders::CT_PBdr>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            styles_projection_border_edge(a.top.as_ref(), b.top.as_ref())
                && styles_projection_border_edge(a.bottom.as_ref(), b.bottom.as_ref())
                && styles_projection_border_edge(a.left.as_ref(), b.left.as_ref())
                && styles_projection_border_edge(a.right.as_ref(), b.right.as_ref())
                && styles_projection_border_edge(a.between.as_ref(), b.between.as_ref())
                && styles_projection_border_edge(a.bar.as_ref(), b.bar.as_ref())
        }
        _ => false,
    }
}

fn styles_projection_tab_stop(
    a: Option<&crate::borders::CT_TabStop>,
    b: Option<&crate::borders::CT_TabStop>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => a.val == b.val && a.pos == b.pos && a.leader == b.leader,
        _ => false,
    }
}

fn styles_projection_tabs(
    a: Option<&crate::borders::CT_Tabs>,
    b: Option<&crate::borders::CT_Tabs>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.tabs.len() == b.tabs.len()
                && a.tabs
                    .iter()
                    .zip(&b.tabs)
                    .all(|(a, b)| styles_projection_tab_stop(Some(a), Some(b)))
        }
        _ => false,
    }
}

fn styles_projection_tblp_pr(
    a: Option<&crate::table::CT_TblPPr>,
    b: Option<&crate::table::CT_TblPPr>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.left_from_text == b.left_from_text
                && a.right_from_text == b.right_from_text
                && a.top_from_text == b.top_from_text
                && a.bottom_from_text == b.bottom_from_text
                && a.horz_anchor == b.horz_anchor
                && a.vert_anchor == b.vert_anchor
                && a.tbl_p_x == b.tbl_p_x
                && a.tbl_p_x_spec == b.tbl_p_x_spec
                && a.tbl_p_y == b.tbl_p_y
                && a.tbl_p_y_spec == b.tbl_p_y_spec
        }
        _ => false,
    }
}

fn styles_projection_tbl_width(
    a: Option<&crate::table::CT_TblWidth>,
    b: Option<&crate::table::CT_TblWidth>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => a.w == b.w && a.width_type == b.width_type,
        _ => false,
    }
}

fn styles_projection_tbl_look(
    a: Option<&crate::table::CT_TblLook>,
    b: Option<&crate::table::CT_TblLook>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.val == b.val
                && a.first_row == b.first_row
                && a.last_row == b.last_row
                && a.first_column == b.first_column
                && a.last_column == b.last_column
                && a.no_h_band == b.no_h_band
                && a.no_v_band == b.no_v_band
        }
        _ => false,
    }
}

fn styles_projection_tbl_borders(
    a: Option<&crate::table::CT_TblBorders>,
    b: Option<&crate::table::CT_TblBorders>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            styles_projection_border_edge(a.top.as_ref(), b.top.as_ref())
                && styles_projection_border_edge(a.bottom.as_ref(), b.bottom.as_ref())
                && styles_projection_border_edge(a.left.as_ref(), b.left.as_ref())
                && styles_projection_border_edge(a.right.as_ref(), b.right.as_ref())
                && styles_projection_border_edge(a.inside_h.as_ref(), b.inside_h.as_ref())
                && styles_projection_border_edge(a.inside_v.as_ref(), b.inside_v.as_ref())
        }
        _ => false,
    }
}

fn styles_projection_tbl_cell_mar(
    a: Option<&crate::table::CT_TblCellMar>,
    b: Option<&crate::table::CT_TblCellMar>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.top == b.top && a.bottom == b.bottom && a.left == b.left && a.right == b.right
        }
        _ => false,
    }
}

fn styles_projection_shd(
    a: Option<&crate::properties::CT_Shd>,
    b: Option<&crate::properties::CT_Shd>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.val == b.val
                && a.color == b.color
                && a.fill == b.fill
                && a.theme_color == b.theme_color
                && a.theme_tint == b.theme_tint
                && a.theme_shade == b.theme_shade
                && a.theme_fill == b.theme_fill
                && a.theme_fill_tint == b.theme_fill_tint
                && a.theme_fill_shade == b.theme_fill_shade
        }
        _ => false,
    }
}

fn styles_projection_sect_pr(
    a: Option<&crate::document::CT_SectPr>,
    b: Option<&crate::document::CT_SectPr>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.page_width == b.page_width
                && a.page_height == b.page_height
                && a.orientation == b.orientation
                && a.margin_top == b.margin_top
                && a.margin_right == b.margin_right
                && a.margin_bottom == b.margin_bottom
                && a.margin_left == b.margin_left
                && a.gutter == b.gutter
                && a.header_distance == b.header_distance
                && a.footer_distance == b.footer_distance
                && a.section_type == b.section_type
                && styles_projection_columns(a.columns.as_ref(), b.columns.as_ref())
                && styles_projection_page_number_type(
                    a.page_number.as_ref(),
                    b.page_number.as_ref(),
                )
                && styles_projection_note_properties(
                    a.footnote_pr.as_deref(),
                    b.footnote_pr.as_deref(),
                )
                && styles_projection_note_properties(
                    a.endnote_pr.as_deref(),
                    b.endnote_pr.as_deref(),
                )
                && styles_projection_paper_source(
                    a.paper_source.as_deref(),
                    b.paper_source.as_deref(),
                )
                && styles_projection_page_borders(
                    a.page_borders.as_deref(),
                    b.page_borders.as_deref(),
                )
                && styles_projection_line_number(
                    a.line_numbers.as_deref(),
                    b.line_numbers.as_deref(),
                )
                && a.vertical_alignment == b.vertical_alignment
                && a.text_direction == b.text_direction
                && styles_projection_doc_grid(a.doc_grid.as_deref(), b.doc_grid.as_deref())
                && a.title_pg == b.title_pg
                && (a.header_refs.len() == b.header_refs.len()
                    && a.header_refs
                        .iter()
                        .zip(&b.header_refs)
                        .all(|(a, b)| styles_projection_hdr_ftr_ref(Some(a), Some(b))))
                && (a.footer_refs.len() == b.footer_refs.len()
                    && a.footer_refs
                        .iter()
                        .zip(&b.footer_refs)
                        .all(|(a, b)| styles_projection_hdr_ftr_ref(Some(a), Some(b))))
        }
        _ => false,
    }
}

fn styles_projection_columns(
    a: Option<&crate::document::CT_Columns>,
    b: Option<&crate::document::CT_Columns>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.num == b.num
                && a.space == b.space
                && a.equal_width == b.equal_width
                && a.sep == b.sep
                && (a.columns.len() == b.columns.len()
                    && a.columns
                        .iter()
                        .zip(&b.columns)
                        .all(|(a, b)| styles_projection_column(Some(a), Some(b))))
        }
        _ => false,
    }
}

fn styles_projection_column(
    a: Option<&crate::document::CT_Column>,
    b: Option<&crate::document::CT_Column>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => a.width == b.width && a.space == b.space,
        _ => false,
    }
}

fn styles_projection_page_number_type(
    a: Option<&crate::document::CT_PageNumberType>,
    b: Option<&crate::document::CT_PageNumberType>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => a.start == b.start,
        _ => false,
    }
}

fn styles_projection_paper_source(
    a: Option<&crate::document::CT_PaperSource>,
    b: Option<&crate::document::CT_PaperSource>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => a.first == b.first && a.other == b.other,
        _ => false,
    }
}

fn styles_projection_page_borders(
    a: Option<&crate::document::CT_PageBorders>,
    b: Option<&crate::document::CT_PageBorders>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.z_order == b.z_order
                && a.display == b.display
                && a.offset_from == b.offset_from
                && styles_projection_border_edge(a.top.as_ref(), b.top.as_ref())
                && styles_projection_border_edge(a.left.as_ref(), b.left.as_ref())
                && styles_projection_border_edge(a.bottom.as_ref(), b.bottom.as_ref())
                && styles_projection_border_edge(a.right.as_ref(), b.right.as_ref())
        }
        _ => false,
    }
}

fn styles_projection_line_number(
    a: Option<&crate::document::CT_LineNumber>,
    b: Option<&crate::document::CT_LineNumber>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.count_by == b.count_by
                && a.start == b.start
                && a.distance == b.distance
                && a.restart == b.restart
        }
        _ => false,
    }
}

fn styles_projection_doc_grid(
    a: Option<&crate::document::CT_DocGrid>,
    b: Option<&crate::document::CT_DocGrid>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.grid_type == b.grid_type
                && a.line_pitch == b.line_pitch
                && a.char_space == b.char_space
        }
        _ => false,
    }
}

fn styles_projection_note_properties(
    a: Option<&crate::document::CT_NoteProperties>,
    b: Option<&crate::document::CT_NoteProperties>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => {
            a.pos == b.pos
                && a.num_fmt == b.num_fmt
                && a.num_start == b.num_start
                && a.num_restart == b.num_restart
                && a.special_references == b.special_references
        }
        _ => false,
    }
}

fn styles_projection_hdr_ftr_ref(
    a: Option<&crate::header_footer::HdrFtrRef>,
    b: Option<&crate::header_footer::HdrFtrRef>,
) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => a.hdr_ftr_type == b.hdr_ftr_type && a.rel_id == b.rel_id,
        _ => false,
    }
}

fn styles_projection_style(a: &CT_Style, b: &CT_Style) -> bool {
    a.style_id == b.style_id
        && a.style_type == b.style_type
        && a.is_default == b.is_default
        && a.name == b.name
        && a.based_on == b.based_on
        && a.next_style == b.next_style
        && a.linked_style == b.linked_style
        && a.auto_redefine == b.auto_redefine
        && a.hidden == b.hidden
        && a.ui_priority == b.ui_priority
        && a.semi_hidden == b.semi_hidden
        && a.unhide_when_used == b.unhide_when_used
        && a.quick_format == b.quick_format
        && a.locked == b.locked
        && styles_projection_p_pr(a.ppr.as_ref(), b.ppr.as_ref())
        && styles_projection_r_pr(a.rpr.as_ref(), b.rpr.as_ref())
        && styles_projection_tbl_pr(a.table_properties.as_ref(), b.table_properties.as_ref())
        && styles_projection_tr_pr(
            a.table_row_properties.as_deref(),
            b.table_row_properties.as_deref(),
        )
        && styles_projection_tc_pr(
            a.table_cell_properties.as_deref(),
            b.table_cell_properties.as_deref(),
        )
        && a.conditional_table_styles.len() == b.conditional_table_styles.len()
        && a.conditional_table_styles
            .iter()
            .zip(&b.conditional_table_styles)
            .all(|(a, b)| {
                a.region == b.region
                    && styles_projection_p_pr(
                        a.paragraph_properties.as_ref(),
                        b.paragraph_properties.as_ref(),
                    )
                    && styles_projection_r_pr(
                        a.run_properties.as_deref(),
                        b.run_properties.as_deref(),
                    )
                    && styles_projection_tbl_pr(
                        a.table_properties.as_ref(),
                        b.table_properties.as_ref(),
                    )
                    && styles_projection_tr_pr(
                        a.row_properties.as_deref(),
                        b.row_properties.as_deref(),
                    )
                    && styles_projection_tc_pr(
                        a.cell_properties.as_ref(),
                        b.cell_properties.as_ref(),
                    )
            })
}

fn styles_projection_defaults(a: &CT_DocDefaults, b: &CT_DocDefaults) -> bool {
    styles_projection_r_pr(a.rpr.as_ref(), b.rpr.as_ref())
        && styles_projection_p_pr(a.ppr.as_ref(), b.ppr.as_ref())
}

/// The type of a style.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum StyleType {
    Paragraph,
    Character,
    Table,
    Numbering,
}

impl StyleType {
    pub fn from_str(s: &str) -> Result<Self> {
        match s {
            "paragraph" => Ok(StyleType::Paragraph),
            "character" => Ok(StyleType::Character),
            "table" => Ok(StyleType::Table),
            "numbering" => Ok(StyleType::Numbering),
            _ => Err(OxmlError::InvalidValue(format!("invalid style type: {s}"))),
        }
    }

    pub fn to_str(self) -> &'static str {
        match self {
            StyleType::Paragraph => "paragraph",
            StyleType::Character => "character",
            StyleType::Table => "table",
            StyleType::Numbering => "numbering",
        }
    }
}

/// `CT_Style` — A single style definition.
#[derive(Debug, Clone, PartialEq)]
#[allow(non_snake_case)]
pub struct CT_Style {
    pub style_id: String,
    pub style_type: StyleType,
    pub name: Option<String>,
    pub based_on: Option<String>,
    pub next_style: Option<String>,
    pub linked_style: Option<String>,
    pub auto_redefine: Option<bool>,
    pub hidden: Option<bool>,
    pub ui_priority: Option<u32>,
    pub semi_hidden: Option<bool>,
    pub unhide_when_used: Option<bool>,
    pub quick_format: Option<bool>,
    pub locked: Option<bool>,
    pub is_default: bool,
    pub ppr: Option<CT_PPr>,
    pub rpr: Option<CT_RPr>,
    /// Typed projection of the style's base table properties.
    pub table_properties: Option<CT_TblPr>,
    #[doc(hidden)]
    pub table_properties_original: Option<CT_TblPr>,
    /// Preserved self-contained bytes for the base table properties.
    pub table_properties_xml: Option<Vec<u8>>,
    /// Typed projection of the style's base table row properties.
    ///
    /// Boxed, like the other composite members added to this family, so a
    /// style stays cheap on the stack. Test threads build whole documents by
    /// value against a 2 MiB ceiling.
    pub table_row_properties: Option<Box<CT_TrPr>>,
    /// Typed projection of the style's base table cell properties.
    ///
    /// Boxed for the same stack-budget reason as `table_row_properties`.
    pub table_cell_properties: Option<Box<CT_TcPr>>,
    /// Preserved conditional table-style regions and typed projections.
    pub conditional_table_styles: Vec<CT_TblStylePr>,
    /// Unmodeled root attributes and namespace declarations.
    #[doc(hidden)]
    pub extra_attributes: Vec<(String, String)>,
    /// Preserved explicit forms of modeled scalar children.
    #[doc(hidden)]
    pub modeled_xml: Vec<(u8, Vec<u8>)>,
    /// Preserved style children keyed to their schema-order rank.
    pub extra_xml: Vec<(u8, Vec<u8>)>,
}

/// One conditional table-style region, in Word's increasing-priority order.
///
/// **The declaration order is the resolution order.** Resolution applies
/// regions in ascending order and a later region overwrites an earlier one, so
/// moving a variant changes what Word-authored tables render as. The order is
/// whole table, vertical bands, horizontal bands, column edges, row edges, then
/// the four corners.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub enum TableStyleRegion {
    WholeTable,
    Band1Vert,
    Band2Vert,
    Band1Horz,
    Band2Horz,
    FirstCol,
    LastCol,
    FirstRow,
    LastRow,
    NwCell,
    NeCell,
    SwCell,
    SeCell,
}

impl TableStyleRegion {
    /// Every region, in increasing-priority order.
    pub const ALL: [TableStyleRegion; 13] = [
        TableStyleRegion::WholeTable,
        TableStyleRegion::Band1Vert,
        TableStyleRegion::Band2Vert,
        TableStyleRegion::Band1Horz,
        TableStyleRegion::Band2Horz,
        TableStyleRegion::FirstCol,
        TableStyleRegion::LastCol,
        TableStyleRegion::FirstRow,
        TableStyleRegion::LastRow,
        TableStyleRegion::NwCell,
        TableStyleRegion::NeCell,
        TableStyleRegion::SwCell,
        TableStyleRegion::SeCell,
    ];

    /// The `w:type` value naming this region.
    pub fn to_str(self) -> &'static str {
        match self {
            TableStyleRegion::WholeTable => "wholeTable",
            TableStyleRegion::Band1Vert => "band1Vert",
            TableStyleRegion::Band2Vert => "band2Vert",
            TableStyleRegion::Band1Horz => "band1Horz",
            TableStyleRegion::Band2Horz => "band2Horz",
            TableStyleRegion::FirstCol => "firstCol",
            TableStyleRegion::LastCol => "lastCol",
            TableStyleRegion::FirstRow => "firstRow",
            TableStyleRegion::LastRow => "lastRow",
            TableStyleRegion::NwCell => "nwCell",
            TableStyleRegion::NeCell => "neCell",
            TableStyleRegion::SwCell => "swCell",
            TableStyleRegion::SeCell => "seCell",
        }
    }

    /// The region a `w:type` value names, or `None` when it names none.
    ///
    /// An unrecognised value is never an error. The region round-trips from
    /// its preserved bytes and takes no part in resolution.
    pub fn from_str(value: &str) -> Option<Self> {
        Self::ALL
            .into_iter()
            .find(|region| region.to_str() == value)
    }
}

/// One conditional table-style region.
#[derive(Debug, Clone, PartialEq)]
pub struct CT_TblStylePr {
    /// The region this layer formats, or `None` when `w:type` names a region
    /// this workspace does not recognise. An unrecognised region serialises
    /// back from [`CT_TblStylePr::raw_xml`] unchanged.
    pub region: Option<TableStyleRegion>,
    pub paragraph_properties: Option<CT_PPr>,
    /// Region run properties (`w:rPr`).
    ///
    /// Boxed so the five-layer region stays cheap on the stack, following the
    /// `CT_PPr::borders` precedent.
    pub run_properties: Option<Box<CT_RPr>>,
    pub table_properties: Option<CT_TblPr>,
    /// Region row properties (`w:trPr`). Modeled and round-tripped here. Its
    /// layout application belongs to F-268a.
    ///
    /// Boxed for the same stack-budget reason as `run_properties`.
    pub row_properties: Option<Box<CT_TrPr>>,
    pub cell_properties: Option<CT_TcPr>,
    /// Unmodeled region attributes and namespace declarations.
    #[doc(hidden)]
    pub extra_attributes: Vec<(String, String)>,
    pub raw_xml: Vec<u8>,
}

#[allow(non_snake_case)]
impl CT_Style {
    fn style_property_bytes(
        &self,
        rank: u8,
        local: &[u8],
        generated: Option<&[u8]>,
        mut styles: Option<&mut StylesWriterObservation<'_>>,
    ) -> Result<Vec<u8>> {
        let sources = self
            .modeled_xml
            .iter()
            .filter(|(owner_rank, _)| *owner_rank == rank)
            .map(|(_, raw)| raw)
            .collect::<Vec<_>>();
        let mut selected = None;
        for (index, source) in sources.iter().enumerate() {
            if defaults_owned_child_name(source, &[])?.as_deref() == Some(local) {
                selected = Some(index);
            }
        }
        let Some(selected) = selected else {
            let mut bytes = sources.into_iter().flatten().copied().collect::<Vec<_>>();
            if let Some(generated) = generated {
                let begin = bytes.len();
                bytes.extend_from_slice(generated);
                if let Some(observer) = styles.as_deref_mut() {
                    let family = if local == b"rPr" {
                        StylesLayerFamily::Run
                    } else {
                        StylesLayerFamily::Paragraph
                    };
                    // Only this actual observed producer can supply the row.
                    // Empty/suppressed output never manufactures a placeholder owner.
                    let observed = observer.layer.rows.iter().any(|row| {
                        row.family == family
                            && row.slot == u8::MAX
                            && row.parent == observer.layer.parent
                            && row.selection == StylesSelection::Selected
                            && row.emitted.as_ref() == Some(&(0..generated.len()))
                    });
                    if observed {
                        if let Some(start) = observer.position.get().checked_add(begin) {
                            if let Some(end) = start.checked_add(generated.len()) {
                                let owner = observer
                                    .layer
                                    .emission_replay_owner(family, generated.len());
                                observer.layer.stage_emitted_piece(
                                    owner,
                                    0..generated.len(),
                                    start..end,
                                    true,
                                );
                                if observer.layer.selected_merge_staged(owner) {
                                    observer.layer.stage_style_property_copy(start..end);
                                }
                            } else {
                                observer.layer.invalid_coordinates();
                            }
                        } else {
                            observer.layer.invalid_coordinates();
                        }
                    }
                }
            }
            return Ok(bytes);
        };
        let family = if local == b"rPr" {
            StylesLayerFamily::Run
        } else {
            StylesLayerFamily::Paragraph
        };
        let owner = styles.as_deref_mut().and_then(|observer| {
            generated.and_then(|bytes| {
                observer
                    .layer
                    .emitted_property_owner(family, bytes.len())
                    .or_else(|| observer.layer.source_reader_owner(family))
            })
        });
        let frame = styles
            .as_deref_mut()
            .zip(owner)
            .map(|(observer, owner)| observer.layer.begin_reader_geometry(owner));
        #[cfg(test)]
        if let Some(observer) = styles.as_ref() {
            eprintln!(
                "F357_Q1249_PATH phase=before_reader rank={rank} owner={} vetoed={} pending={} geometry_declined={} rows={} candidates={} selected={} copied={} published={} frame={}",
                owner.is_some(),
                observer.layer.vetoed,
                observer.layer.pending.is_some(),
                observer.layer.reader_geometry_declined,
                observer.layer.rows.len(),
                observer
                    .layer
                    .rows
                    .iter()
                    .filter(|row| row.emitted.is_none() && !row.source.is_empty())
                    .count(),
                observer
                    .layer
                    .rows
                    .iter()
                    .filter(|row| row.selection == StylesSelection::Selected)
                    .count(),
                observer
                    .layer
                    .rows
                    .iter()
                    .filter(|row| row.copied.is_some())
                    .count(),
                observer
                    .layer
                    .rows
                    .iter()
                    .filter(|row| row.published.is_some())
                    .count(),
                frame.is_some(),
            );
        }
        let before = if generated.is_none() {
            Ok(false)
        } else if local == b"rPr" {
            parse_style_rpr_with_styles(
                sources[selected],
                &[],
                frame
                    .as_ref()
                    .and_then(|_| styles.as_deref_mut().map(|observer| &mut *observer.layer)),
            )
            .map(|parsed| Some(parsed) == self.rpr)
        } else {
            crate::numbering::parse_scoped_ppr_with_styles_observation(
                sources[selected],
                &[],
                None,
                frame
                    .as_ref()
                    .and_then(|_| styles.as_deref_mut().map(|observer| &mut *observer.layer)),
            )
            .map(|parsed| Some(parsed) == self.ppr)
        };
        #[cfg(test)]
        if let Some(observer) = styles.as_ref() {
            eprintln!(
                "F357_Q1249_PATH phase=reader_result rank={rank} owner={} before_ok={} vetoed={} pending={} geometry_declined={} rows={} selected={}",
                owner.is_some(),
                before.is_ok(),
                observer.layer.vetoed,
                observer.layer.pending.is_some(),
                observer.layer.reader_geometry_declined,
                observer.layer.rows.len(),
                observer
                    .layer
                    .rows
                    .iter()
                    .filter(|row| row.selection == StylesSelection::Selected)
                    .count(),
            );
        }
        let source_geometry = if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), frame)
        {
            observer
                .layer
                .finish_reader_geometry(frame, before.as_ref().is_ok_and(|same| *same))
        } else {
            false
        };
        let unchanged = before?;
        #[cfg(test)]
        if let Some(observer) = styles.as_ref() {
            eprintln!(
                "F357_Q1249_PATH phase=after_reader rank={rank} owner={} vetoed={} pending={} geometry_declined={} rows={} candidates={} selected={} copied={} published={} unchanged={unchanged} source_geometry={source_geometry}",
                owner.is_some(),
                observer.layer.vetoed,
                observer.layer.pending.is_some(),
                observer.layer.reader_geometry_declined,
                observer.layer.rows.len(),
                observer
                    .layer
                    .rows
                    .iter()
                    .filter(|row| row.emitted.is_none() && !row.source.is_empty())
                    .count(),
                observer
                    .layer
                    .rows
                    .iter()
                    .filter(|row| row.selection == StylesSelection::Selected)
                    .count(),
                observer
                    .layer
                    .rows
                    .iter()
                    .filter(|row| row.copied.is_some())
                    .count(),
                observer
                    .layer
                    .rows
                    .iter()
                    .filter(|row| row.published.is_some())
                    .count(),
            );
        }

        if unchanged
            && owner.is_some()
            && !source_geometry
            && let Some(observer) = styles.as_deref_mut()
        {
            observer.layer.decline();
        }
        let mut bytes = Vec::new();
        for (index, source) in sources.iter().enumerate() {
            let owned = defaults_owned_child_name(source, &[])?.as_deref() == Some(local);
            if !owned {
                bytes.extend_from_slice(source);
            } else if let Some(generated) = generated {
                if unchanged || index != selected {
                    if unchanged
                        && index == selected
                        && let (Some(observer), Some(owner)) = (styles.as_deref_mut(), owner)
                    {
                        let output_start = observer.position.get().checked_add(bytes.len());
                        if let Some(output_start) = output_start {
                            if let Some(end) = output_start.checked_add(source.len()) {
                                observer.layer.stage_reader_geometry_piece(
                                    Some(owner),
                                    0..source.len(),
                                    output_start..end,
                                );
                                let staged = observer.layer.selected_merge_staged(Some(owner));
                                #[cfg(test)]
                                eprintln!(
                                    "F357_Q1249_PATH phase=selected_copy_stage rank={rank} staged={staged} unchanged={unchanged} source_geometry={source_geometry} vetoed={} pending={} geometry_declined={} rows={} candidates={} selected={} copied={} published={}",
                                    observer.layer.vetoed,
                                    observer.layer.pending.is_some(),
                                    observer.layer.reader_geometry_declined,
                                    observer.layer.rows.len(),
                                    observer
                                        .layer
                                        .rows
                                        .iter()
                                        .filter(
                                            |row| row.emitted.is_none() && !row.source.is_empty()
                                        )
                                        .count(),
                                    observer
                                        .layer
                                        .rows
                                        .iter()
                                        .filter(|row| row.selection == StylesSelection::Selected)
                                        .count(),
                                    observer
                                        .layer
                                        .rows
                                        .iter()
                                        .filter(|row| row.copied.is_some())
                                        .count(),
                                    observer
                                        .layer
                                        .rows
                                        .iter()
                                        .filter(|row| row.published.is_some())
                                        .count(),
                                );
                                if staged {
                                    observer.layer.stage_style_property_copy(output_start..end);
                                }
                            } else {
                                observer.layer.invalid_coordinates();
                            }
                        } else {
                            observer.layer.invalid_coordinates();
                        }
                    }
                    bytes.extend_from_slice(source);
                } else {
                    let merged = merge_defaults_property_root_observed(
                        source,
                        generated,
                        &[],
                        local,
                        styles.as_deref_mut(),
                    )?;
                    let output_start = styles
                        .as_ref()
                        .and_then(|observer| observer.position.get().checked_add(bytes.len()));
                    bytes.extend_from_slice(&merged);
                    if let (Some(observer), Some(owner), Some(start)) =
                        (styles.as_deref_mut(), owner, output_start)
                    {
                        if let Some(end) = start.checked_add(merged.len()) {
                            observer.layer.stage_emitted_piece(
                                Some(owner),
                                0..merged.len(),
                                start..end,
                                true,
                            );
                            if observer.layer.selected_merge_staged(Some(owner)) {
                                observer.layer.stage_style_property_copy(start..end);
                            }
                        } else {
                            observer.layer.invalid_coordinates();
                        }
                    }
                }
            }
        }
        Ok(bytes)
    }

    pub fn from_xml(reader: &mut Reader<&[u8]>, attrs: &BytesStart) -> Result<Self> {
        let prefixes = word_prefixes_at(attrs, &["w".to_string()], None)?.into_owned();
        let namespace_bindings = namespace_bindings_at(attrs, &[])?;
        Self::from_xml_with_prefixes(reader, attrs, &prefixes, &namespace_bindings, None)
    }

    fn from_xml_with_prefixes(
        reader: &mut Reader<&[u8]>,
        attrs: &BytesStart,
        word_prefixes: &[String],
        namespace_bindings: &[(String, String)],
        completed: Option<&mut Option<usize>>,
    ) -> Result<Self> {
        Self::from_xml_with_prefixes_observed(
            reader,
            attrs,
            word_prefixes,
            namespace_bindings,
            completed,
            None,
        )
    }

    fn from_xml_with_prefixes_observed(
        reader: &mut Reader<&[u8]>,
        attrs: &BytesStart,
        word_prefixes: &[String],
        namespace_bindings: &[(String, String)],
        mut completed: Option<&mut Option<usize>>,
        mut styles: Option<&mut StylesLayerObservation>,
    ) -> Result<Self> {
        if let Some(completed) = completed.as_deref_mut() {
            *completed = None;
        }
        reject_conflicting_style_prefixes(attrs)?;
        reject_conflicting_style_bindings(namespace_bindings)?;
        let mut style_id = String::new();
        let mut style_type = StyleType::Paragraph;
        let mut is_default = false;

        for attr in attrs.attributes() {
            let attr = attr?;
            let key = attr.key.as_ref();
            if is_word_attribute(key, b"styleId", word_prefixes) {
                style_id = attribute_text(&attr, attrs.decoder())?;
            } else if is_word_attribute(key, b"type", word_prefixes) {
                style_type = StyleType::from_str(&attribute_text(&attr, attrs.decoder())?)?;
            } else if is_word_attribute(key, b"default", word_prefixes) {
                let value = attribute_text(&attr, attrs.decoder())?;
                is_default = value == "1" || value == "true";
            }
        }

        let mut name = None;
        let mut based_on = None;
        let mut next_style = None;
        let mut linked_style = None;
        let mut auto_redefine = None;
        let mut hidden = None;
        let mut ui_priority = None;
        let mut semi_hidden = None;
        let mut unhide_when_used = None;
        let mut quick_format = None;
        let mut locked = None;
        let mut ppr = None;
        let mut rpr = None;
        let mut table_properties = None;
        let mut table_properties_xml = None;
        let mut table_row_properties = None;
        let mut table_cell_properties = None;
        let mut conditional_table_styles = Vec::new();
        let mut modeled_xml = Vec::new();
        let mut extra_xml = Vec::new();
        let extra_attributes = raw_style_attributes(
            attrs,
            &[b"styleId", b"type", b"default"],
            word_prefixes,
            namespace_bindings,
        )?;
        let mut buf = Vec::new();

        let mut styles_ordinal = 0usize;
        loop {
            let styles_start = styles
                .as_ref()
                .and_then(|_| usize::try_from(reader.buffer_position()).ok());
            let ordinal = styles_ordinal;
            if let Some(observation) = styles.as_deref_mut() {
                if let Some(next) = styles_ordinal.checked_add(1) {
                    styles_ordinal = next;
                } else {
                    observation.invalid_coordinates();
                }
            }
            match reader.read_event_into(&mut buf) {
                Ok(Event::Empty(ref e)) => {
                    let ename = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    let bindings = namespace_bindings_at(e, namespace_bindings)?;
                    if is_word_element(ename.as_ref(), b"pPr", &prefixes)
                        || is_word_element(ename.as_ref(), b"rPr", &prefixes)
                    {
                        let (raw, original_capture) = if styles.is_some() {
                            let captured = capture_empty_element(e)?;
                            (
                                crate::text::raw_with_external_bindings(&captured, &bindings)?,
                                Some(captured),
                            )
                        } else {
                            (
                                crate::text::raw_with_external_bindings(
                                    &capture_empty_element(e)?,
                                    &bindings,
                                )?,
                                None,
                            )
                        };
                        let span = styles_start
                            .zip(usize::try_from(reader.buffer_position()).ok())
                            .map(|(start, end)| start..end);
                        if is_word_element(ename.as_ref(), b"pPr", &prefixes) {
                            ppr = Some(styles_read_captured_ppr(
                                &raw,
                                original_capture.as_deref().unwrap_or(&raw),
                                &prefixes,
                                span,
                                styles.as_deref_mut(),
                            )?);
                            modeled_xml.push((20, raw));
                        } else {
                            rpr = Some(styles_read_captured_rpr(
                                &raw,
                                original_capture.as_deref().unwrap_or(&raw),
                                &prefixes,
                                span,
                                styles.as_deref_mut(),
                            )?);
                            modeled_xml.push((21, raw));
                        }
                    } else if matches!(ename.local_name().as_ref(), b"pPr" | b"rPr") {
                        let rank = if ename.local_name().as_ref() == b"pPr" {
                            20
                        } else {
                            21
                        };
                        modeled_xml.push((
                            rank,
                            crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                &bindings,
                            )?,
                        ));
                    } else if let Some(rank) = style_scalar_rank(ename.as_ref(), &prefixes) {
                        let string_value = matches!(rank, 0 | 2 | 3 | 4)
                            .then(|| get_val_attr(e, &prefixes))
                            .transpose()?
                            .flatten();
                        let toggle_value = matches!(rank, 5 | 6 | 8 | 9 | 10 | 11)
                            .then(|| parse_style_toggle(e, &prefixes))
                            .transpose()?
                            .flatten();
                        let priority_value = (rank == 7)
                            .then(|| parse_style_priority(e, &prefixes))
                            .transpose()?
                            .flatten();
                        let raw = capture_empty_element(e)?;
                        if string_value.is_some()
                            || toggle_value.is_some()
                            || priority_value.is_some()
                        {
                            apply_style_scalar(
                                rank,
                                string_value,
                                toggle_value,
                                priority_value,
                                &mut name,
                                &mut based_on,
                                &mut next_style,
                                &mut linked_style,
                                &mut auto_redefine,
                                &mut hidden,
                                &mut ui_priority,
                                &mut semi_hidden,
                                &mut unhide_when_used,
                                &mut quick_format,
                                &mut locked,
                            );
                            if let (Some(observation), Some(start), Ok(end)) = (
                                styles.as_deref_mut(),
                                styles_start,
                                usize::try_from(reader.buffer_position()),
                            ) {
                                observation.assigned(
                                    StylesLayerFamily::StyleScalar,
                                    rank,
                                    ordinal,
                                    None,
                                    start..end,
                                    StylesSelection::Selected,
                                );
                            }
                            if style_scalar_empty_requires_snapshot(e, rank)? {
                                modeled_xml
                                    .push((rank, make_style_raw_self_contained(&raw, &bindings)?));
                            }
                        } else {
                            extra_xml.push((rank, make_style_raw_self_contained(&raw, &bindings)?));
                        }
                    } else {
                        extra_xml.push((
                            style_child_rank(ename.as_ref(), &prefixes),
                            make_style_raw_self_contained(&capture_empty_element(e)?, &bindings)?,
                        ));
                    }
                }
                Ok(Event::Start(ref e)) => {
                    let ename = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    let bindings = namespace_bindings_at(e, namespace_bindings)?;
                    let scalar_rank = style_scalar_rank(ename.as_ref(), &prefixes);
                    if let Some(rank) = scalar_rank {
                        let string_value = matches!(rank, 0 | 2 | 3 | 4)
                            .then(|| get_val_attr(e, &prefixes))
                            .transpose()?
                            .flatten();
                        let toggle_value = matches!(rank, 5 | 6 | 8 | 9 | 10 | 11)
                            .then(|| parse_style_toggle(e, &prefixes))
                            .transpose()?
                            .flatten();
                        let priority_value = (rank == 7)
                            .then(|| parse_style_priority(e, &prefixes))
                            .transpose()?
                            .flatten();
                        let raw = capture_element(reader, e)?;
                        if explicit_style_element_has_only_trivia(&raw)?
                            && (string_value.is_some()
                                || toggle_value.is_some()
                                || priority_value.is_some())
                        {
                            apply_style_scalar(
                                rank,
                                string_value,
                                toggle_value,
                                priority_value,
                                &mut name,
                                &mut based_on,
                                &mut next_style,
                                &mut linked_style,
                                &mut auto_redefine,
                                &mut hidden,
                                &mut ui_priority,
                                &mut semi_hidden,
                                &mut unhide_when_used,
                                &mut quick_format,
                                &mut locked,
                            );
                            if let (Some(observation), Some(start), Ok(end)) = (
                                styles.as_deref_mut(),
                                styles_start,
                                usize::try_from(reader.buffer_position()),
                            ) {
                                observation.assigned(
                                    StylesLayerFamily::StyleScalar,
                                    rank,
                                    ordinal,
                                    None,
                                    start..end,
                                    StylesSelection::Selected,
                                );
                            }
                            modeled_xml
                                .push((rank, make_style_raw_self_contained(&raw, &bindings)?));
                        } else {
                            extra_xml.push((rank, make_style_raw_self_contained(&raw, &bindings)?));
                        }
                    } else if is_word_element(ename.as_ref(), b"pPr", &prefixes)
                        || is_word_element(ename.as_ref(), b"rPr", &prefixes)
                    {
                        let trim_start = reader.config().trim_text_start;
                        let trim_end = reader.config().trim_text_end;
                        reader.config_mut().trim_text(false);
                        let captured = capture_element(reader, e);
                        reader.config_mut().trim_text_start = trim_start;
                        reader.config_mut().trim_text_end = trim_end;
                        let (raw, original_capture) = if styles.is_some() {
                            let captured = captured?;
                            (
                                crate::text::raw_with_external_bindings(&captured, &bindings)?,
                                Some(captured),
                            )
                        } else {
                            (
                                crate::text::raw_with_external_bindings(&captured?, &bindings)?,
                                None,
                            )
                        };
                        let span = styles_start
                            .zip(usize::try_from(reader.buffer_position()).ok())
                            .map(|(start, end)| start..end);
                        if is_word_element(ename.as_ref(), b"pPr", &prefixes) {
                            ppr = Some(styles_read_captured_ppr(
                                &raw,
                                original_capture.as_deref().unwrap_or(&raw),
                                &prefixes,
                                span,
                                styles.as_deref_mut(),
                            )?);
                            modeled_xml.push((20, raw));
                        } else {
                            rpr = Some(styles_read_captured_rpr(
                                &raw,
                                original_capture.as_deref().unwrap_or(&raw),
                                &prefixes,
                                span,
                                styles.as_deref_mut(),
                            )?);
                            modeled_xml.push((21, raw));
                        }
                    } else if matches!(ename.local_name().as_ref(), b"pPr" | b"rPr") {
                        let trim_start = reader.config().trim_text_start;
                        let trim_end = reader.config().trim_text_end;
                        reader.config_mut().trim_text(false);
                        let captured = capture_element(reader, e);
                        reader.config_mut().trim_text_start = trim_start;
                        reader.config_mut().trim_text_end = trim_end;
                        let rank = if ename.local_name().as_ref() == b"pPr" {
                            20
                        } else {
                            21
                        };
                        modeled_xml.push((
                            rank,
                            crate::text::raw_with_external_bindings(&captured?, &bindings)?,
                        ));
                    } else if is_word_element(ename.as_ref(), b"tblPr", &prefixes) {
                        let raw = capture_element(reader, e)?;
                        let preserved = make_style_raw_self_contained(&raw, &bindings)?;
                        let frame = styles.as_deref_mut().and_then(|observation| {
                            styles_start.map(|start| {
                                observation.begin_property(
                                    StylesLayerFamily::StyleProperty,
                                    22,
                                    ordinal,
                                    start
                                        ..usize::try_from(reader.buffer_position())
                                            .unwrap_or(usize::MAX),
                                    true,
                                )
                            })
                        });
                        let parsed = parse_style_table_properties_observed(
                            &preserved,
                            &prefixes,
                            styles.as_deref_mut(),
                            None,
                        );
                        if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame) {
                            if let Some(opening) = styles_captured_opening_end(&raw) {
                                observation.finish_captured_property(
                                    frame,
                                    &preserved,
                                    &raw[opening..],
                                    parsed.is_ok(),
                                );
                            } else {
                                observation.invalid_coordinates();
                                observation.finish_property(frame, None, false, false);
                            }
                        }
                        table_properties = Some(parsed?);
                        table_properties_xml = Some(preserved);
                    } else if is_word_element(ename.as_ref(), b"trPr", &prefixes) {
                        let frame = styles.as_deref_mut().and_then(|observation| {
                            styles_start.map(|start| {
                                observation.begin_property(
                                    StylesLayerFamily::Row,
                                    u8::MAX,
                                    ordinal,
                                    start..start.saturating_add(1),
                                    false,
                                )
                            })
                        });
                        let parsed = CT_TrPr::from_xml_with_styles_observation(
                            reader,
                            &prefixes,
                            &[],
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
                        table_row_properties = Some(Box::new(parsed?));
                    } else if is_word_element(ename.as_ref(), b"tcPr", &prefixes) {
                        let frame = styles.as_deref_mut().and_then(|observation| {
                            styles_start.map(|start| {
                                observation.begin_property(
                                    StylesLayerFamily::Cell,
                                    u8::MAX,
                                    ordinal,
                                    start..start.saturating_add(1),
                                    false,
                                )
                            })
                        });
                        let parsed = CT_TcPr::from_xml_with_styles_observation(
                            reader,
                            &prefixes,
                            &[],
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
                        table_cell_properties = Some(Box::new(parsed?));
                    } else if is_word_element(ename.as_ref(), b"tblStylePr", &prefixes) {
                        reject_conflicting_style_prefixes(e)?;
                        reject_conflicting_style_bindings(&bindings)?;
                        let region = get_word_attr(e, b"type", &prefixes)?
                            .as_deref()
                            .and_then(TableStyleRegion::from_str);
                        let (raw, original_capture) = if styles.is_some() {
                            let captured = capture_element(reader, e)?;
                            (
                                make_style_raw_self_contained(&captured, &bindings)?,
                                Some(captured),
                            )
                        } else {
                            (
                                make_style_raw_self_contained(
                                    &capture_element(reader, e)?,
                                    &bindings,
                                )?,
                                None,
                            )
                        };
                        let frame = styles.as_deref_mut().and_then(|observation| {
                            styles_start.map(|start| {
                                observation.begin_property_item(
                                    StylesLayerFamily::StyleProperty,
                                    25,
                                    (
                                        conditional_table_styles.len(),
                                        Some(conditional_table_styles.len()),
                                    ),
                                    start
                                        ..usize::try_from(reader.buffer_position())
                                            .unwrap_or(usize::MAX),
                                    true,
                                )
                            })
                        });
                        let parsed = parse_conditional_style_properties_observed(
                            &raw,
                            &prefixes,
                            styles.as_deref_mut(),
                        );
                        if let (Some(observation), Some(frame), Some(captured)) =
                            (styles.as_deref_mut(), frame, original_capture.as_deref())
                        {
                            if let Some(opening) = styles_captured_opening_end(captured) {
                                observation.finish_captured_property(
                                    frame,
                                    &raw,
                                    &captured[opening..],
                                    parsed.is_ok(),
                                );
                            } else {
                                observation.invalid_coordinates();
                                observation.finish_property(frame, None, false, false);
                            }
                        }
                        let layers = parsed?;
                        conditional_table_styles.push(CT_TblStylePr {
                            region,
                            paragraph_properties: layers.paragraph_properties,
                            run_properties: layers.run_properties,
                            table_properties: layers.table_properties,
                            row_properties: layers.row_properties,
                            cell_properties: layers.cell_properties,
                            extra_attributes: raw_style_attributes(
                                e,
                                &[b"type"],
                                &prefixes,
                                &bindings,
                            )?,
                            raw_xml: raw,
                        });
                    } else {
                        extra_xml.push((
                            style_child_rank(ename.as_ref(), &prefixes),
                            make_style_raw_self_contained(&capture_element(reader, e)?, &bindings)?,
                        ));
                    }
                }
                Ok(Event::End(ref e)) if matches_local_name(e.name().as_ref(), b"style") => {
                    if let Some(completed) = completed.as_deref_mut() {
                        *completed = usize::try_from(reader.buffer_position()).ok();
                    }
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        Ok(CT_Style {
            style_id,
            style_type,
            name,
            based_on,
            next_style,
            linked_style,
            auto_redefine,
            hidden,
            ui_priority,
            semi_hidden,
            unhide_when_used,
            quick_format,
            locked,
            is_default,
            ppr,
            rpr,
            table_properties: table_properties.clone(),
            table_properties_original: table_properties.clone(),
            table_properties_xml,
            table_row_properties,
            table_cell_properties,
            conditional_table_styles,
            extra_attributes,
            modeled_xml,
            extra_xml,
        })
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_with_styles(writer, None, None)
    }

    fn write_xml_with_styles<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        mut styles: Option<&mut StylesWriterObservation<'_>>,
        publication_root: Option<&BytesStart<'_>>,
    ) -> Result<()> {
        let mut e = BytesStart::new("w:style");
        e.push_attribute(("w:type", self.style_type.to_str()));
        push_attribute_value(&mut e, "w:styleId", self.style_id.as_str());
        if self.is_default {
            e.push_attribute(("w:default", "1"));
        }
        push_style_attributes(&mut e, &self.extra_attributes);
        let _style_scope = crate::text::emitted_binding_scope(&e, false, false)?;
        let observed_style_header = if styles.is_some() {
            writer.write_event(Event::Start(e.borrow()))?;
            Some(e)
        } else {
            writer.write_event(Event::Start(e))?;
            None
        };

        let mut extras = self.extra_xml.iter().collect::<Vec<_>>();
        extras.sort_by_key(|(rank, _)| *rank);
        let mut extra_index = 0;

        write_style_extras(writer, &extras, &mut extra_index, 0)?;
        write_style_string(
            writer,
            "w:name",
            0,
            self.name.as_deref(),
            &self.modeled_xml,
            styles.as_deref_mut(),
        )?;

        write_style_extras(writer, &extras, &mut extra_index, 2)?;
        write_style_string(
            writer,
            "w:basedOn",
            2,
            self.based_on.as_deref(),
            &self.modeled_xml,
            styles.as_deref_mut(),
        )?;

        write_style_extras(writer, &extras, &mut extra_index, 3)?;
        write_style_string(
            writer,
            "w:next",
            3,
            self.next_style.as_deref(),
            &self.modeled_xml,
            styles.as_deref_mut(),
        )?;

        write_style_extras(writer, &extras, &mut extra_index, 4)?;
        write_style_string(
            writer,
            "w:link",
            4,
            self.linked_style.as_deref(),
            &self.modeled_xml,
            styles.as_deref_mut(),
        )?;
        write_style_extras(writer, &extras, &mut extra_index, 5)?;
        write_style_toggle(
            writer,
            "w:autoRedefine",
            5,
            self.auto_redefine,
            &self.modeled_xml,
            styles.as_deref_mut(),
        )?;
        write_style_extras(writer, &extras, &mut extra_index, 6)?;
        write_style_toggle(
            writer,
            "w:hidden",
            6,
            self.hidden,
            &self.modeled_xml,
            styles.as_deref_mut(),
        )?;
        write_style_extras(writer, &extras, &mut extra_index, 7)?;
        write_style_priority(
            writer,
            self.ui_priority,
            &self.modeled_xml,
            styles.as_deref_mut(),
        )?;
        write_style_extras(writer, &extras, &mut extra_index, 8)?;
        write_style_toggle(
            writer,
            "w:semiHidden",
            8,
            self.semi_hidden,
            &self.modeled_xml,
            styles.as_deref_mut(),
        )?;
        write_style_extras(writer, &extras, &mut extra_index, 9)?;
        write_style_toggle(
            writer,
            "w:unhideWhenUsed",
            9,
            self.unhide_when_used,
            &self.modeled_xml,
            styles.as_deref_mut(),
        )?;
        write_style_extras(writer, &extras, &mut extra_index, 10)?;
        write_style_toggle(
            writer,
            "w:qFormat",
            10,
            self.quick_format,
            &self.modeled_xml,
            styles.as_deref_mut(),
        )?;
        write_style_extras(writer, &extras, &mut extra_index, 11)?;
        write_style_toggle(
            writer,
            "w:locked",
            11,
            self.locked,
            &self.modeled_xml,
            styles.as_deref_mut(),
        )?;
        write_style_extras(writer, &extras, &mut extra_index, 20)?;
        self.write_observed_style_property(
            writer,
            &mut styles,
            20,
            b"pPr",
            b"<w:pPr/>",
            self.ppr.is_some(),
            |layer| {
                if let Some(layer) = layer {
                    let position = std::cell::Cell::new(0);
                    let mut generated = Writer::new(StylesWriteOutput {
                        bytes: Vec::new(),
                        position: &position,
                    });
                    let mut local = StylesWriterObservation {
                        position: &position,
                        layer,
                    };
                    if let Some(properties) = &self.ppr {
                        properties.write_xml_role_core(
                            &mut generated,
                            crate::text::XmlWriteRole::Publication,
                            None,
                            None,
                            true,
                            Some(&mut local),
                        )?;
                    }
                    Ok(generated.into_inner().bytes)
                } else {
                    let mut generated = Writer::new(Vec::new());
                    if let Some(properties) = &self.ppr {
                        properties.to_xml(&mut generated)?;
                    }
                    Ok(generated.into_inner())
                }
            },
        )?;
        write_style_extras(writer, &extras, &mut extra_index, 21)?;
        self.write_observed_style_property(
            writer,
            &mut styles,
            21,
            b"rPr",
            b"<w:rPr/>",
            self.rpr.is_some(),
            |layer| {
                if let Some(layer) = layer {
                    let position = std::cell::Cell::new(0);
                    let mut generated = Writer::new(StylesWriteOutput {
                        bytes: Vec::new(),
                        position: &position,
                    });
                    let mut local = StylesWriterObservation {
                        position: &position,
                        layer,
                    };
                    if let Some(properties) = &self.rpr {
                        properties.write_xml_role_core(
                            &mut generated,
                            &crate::text::PropertyReplayContext {
                                capture: None,
                                role: crate::text::XmlWriteRole::Publication,
                                original: None,
                                foreign_word_namespace: None,
                                emission: None,
                            },
                            crate::run_properties::RPrWriteMode::Run,
                            Some(&mut local),
                            None,
                        )?;
                    }
                    Ok(generated.into_inner().bytes)
                } else {
                    let mut generated = Writer::new(Vec::new());
                    if let Some(properties) = &self.rpr {
                        properties.to_xml(&mut generated)?;
                    }
                    Ok(generated.into_inner())
                }
            },
        )?;
        write_style_extras(writer, &extras, &mut extra_index, 22)?;
        if let Some(ref properties) = self.table_properties {
            let preserved_matches = self.table_properties_original.as_ref() == Some(properties);
            if preserved_matches {
                let raw = self.table_properties_xml.as_deref().unwrap_or_default();
                let start = styles.as_ref().map(|observer| observer.position.get());
                // This required old copy wins before any new observation read.
                writer.get_mut().write_all(raw)?;
                if let (Some(observer), Some(start), Some(publication_root), Some(style_root)) = (
                    styles.as_deref_mut(),
                    start,
                    publication_root,
                    observed_style_header.as_ref(),
                ) {
                    observe_cached_style_table_copy(
                        raw,
                        properties,
                        (publication_root, style_root),
                        (start, observer.position.get()),
                        observer.layer,
                    );
                }
            } else {
                properties.write_xml_role_observed(
                    writer,
                    crate::text::XmlWriteRole::Publication,
                    None,
                    None,
                    styles.as_deref_mut(),
                )?;
            }
        }
        drop(observed_style_header);
        write_style_extras(writer, &extras, &mut extra_index, 23)?;
        if let Some(ref properties) = self.table_row_properties {
            properties.write_xml_role_observed(
                writer,
                crate::text::XmlWriteRole::Publication,
                None,
                None,
                styles.as_deref_mut(),
            )?;
        }
        write_style_extras(writer, &extras, &mut extra_index, 24)?;
        if let Some(ref properties) = self.table_cell_properties {
            properties.write_xml_role_observed(
                writer,
                crate::text::XmlWriteRole::Publication,
                None,
                None,
                styles.as_deref_mut(),
            )?;
        }
        write_style_extras(writer, &extras, &mut extra_index, 25)?;
        for (item, conditional) in self.conditional_table_styles.iter().enumerate() {
            let (bytes, owner) = if let Some(observer) = styles.as_deref_mut() {
                serialize_conditional_table_style_observed(conditional, item, Some(observer))?
            } else {
                (serialize_conditional_table_style(conditional)?, None)
            };
            let start = styles.as_ref().map(|observer| observer.position.get());
            if let (Some(observer), Some(owner), Some(start)) =
                (styles.as_deref_mut(), owner, start)
            {
                observer
                    .layer
                    .stage_copied_property(owner, bytes.len(), start);
            }
            writer.get_mut().write_all(&bytes)?;
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), start) {
                observer
                    .layer
                    .complete_copied_bytes(start, bytes.len(), observer.position.get());
            }
        }
        write_style_extras(writer, &extras, &mut extra_index, u8::MAX)?;

        writer.write_event(Event::End(BytesEnd::new("w:style")))?;
        Ok(())
    }

    #[allow(clippy::too_many_arguments)]
    fn write_observed_style_property<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        styles: &mut Option<&mut StylesWriterObservation<'_>>,
        rank: u8,
        tag: &[u8],
        empty_fallback: &[u8],
        has_property: bool,
        generate: impl FnOnce(Option<&mut StylesLayerObservation>) -> Result<Vec<u8>>,
    ) -> Result<()> {
        let mut local_layer = styles.as_ref().map(|observer| {
            let mut local = StylesLayerObservation::new();
            local.pending = observer.layer.pending;
            local.vetoed = observer.layer.vetoed;
            local
        });
        let frame = if has_property {
            local_layer.as_mut().map(|layer| {
                layer.begin_property(StylesLayerFamily::StyleProperty, rank, 0, 0..1, true)
            })
        } else {
            None
        };
        let property_result = (|| -> Result<(Vec<u8>, Option<usize>)> {
            let generated = generate(local_layer.as_mut())?;
            let bytes = has_property.then_some(if generated.is_empty() {
                empty_fallback
            } else {
                generated.as_slice()
            });
            let start = styles.as_ref().map(|observer| observer.position.get());
            let property = if let Some(layer) = local_layer.as_mut() {
                let position = std::cell::Cell::new(0);
                let mut local = StylesWriterObservation {
                    position: &position,
                    layer,
                };
                self.style_property_bytes(rank, tag, bytes, Some(&mut local))
            } else {
                self.style_property_bytes(rank, tag, bytes, None)
            }?;
            Ok((property, start))
        })();
        let (property, start) = match property_result {
            Ok(prepared) => prepared,
            Err(error) => {
                #[cfg(debug_assertions)]
                if let Some(frame) = &frame {
                    crate::document::leave_body_kernel_work(14, frame.kernel_observation, false);
                }
                if let (Some(observer), Some(layer)) = (styles.as_deref_mut(), local_layer.take()) {
                    observer.layer.finish_local_style_property(layer, None);
                }
                return Err(error);
            }
        };
        if let Err(error) = writer.get_mut().write_all(&property) {
            #[cfg(debug_assertions)]
            if let Some(frame) = &frame {
                crate::document::note_body_kernel_unit(39, property.len());
                crate::document::leave_body_kernel_work(14, frame.kernel_observation, false);
            }
            if let (Some(observer), Some(layer)) = (styles.as_deref_mut(), local_layer.take()) {
                observer.layer.finish_local_style_property(layer, None);
            }
            return Err(error.into());
        }
        if let (Some(observer), Some(mut layer), Some(start)) =
            (styles.as_deref_mut(), local_layer.take(), start)
        {
            layer.complete_copied_bytes(0, property.len(), property.len());
            if let Some(frame) = frame {
                layer.finish_style_property_copy(frame, property.len());
            }
            observer.layer.finish_local_style_property(
                layer,
                Some((start, property.len(), observer.position.get())),
            );
        }
        #[cfg(test)]
        if let Some(observer) = styles.as_ref() {
            eprintln!(
                "F357_Q1249_PATH phase=outer_copy_complete rank={rank} completed=true vetoed={} pending={} rows={} selected={} copied={} published={}",
                observer.layer.vetoed,
                observer.layer.pending.is_some(),
                observer.layer.rows.len(),
                observer
                    .layer
                    .rows
                    .iter()
                    .filter(|row| row.selection == StylesSelection::Selected)
                    .count(),
                observer
                    .layer
                    .rows
                    .iter()
                    .filter(|row| row.copied.is_some())
                    .count(),
                observer
                    .layer
                    .rows
                    .iter()
                    .filter(|row| row.published.is_some())
                    .count(),
            );
        }
        Ok(())
    }
}

/// `CT_DocDefaults` — Document-level default properties.
#[derive(Debug, Clone, Default, PartialEq)]
#[allow(non_snake_case)]
pub struct CT_DocDefaults {
    pub rpr: Option<CT_RPr>,
    pub ppr: Option<CT_PPr>,
    /// Namespace-closed original wrapper, preserving attributes and child slots.
    pub source_xml: Option<Vec<u8>>,
}

#[allow(non_snake_case)]
impl CT_DocDefaults {
    /// The retained paragraph-default wrapper counts even without a child pPr.
    #[doc(hidden)]
    pub fn has_paragraph_default_record(&self) -> bool {
        self.ppr.is_some() || self.has_default_wrapper(b"pPrDefault")
    }

    /// The retained run-default wrapper counts even without a child rPr.
    #[doc(hidden)]
    pub fn has_run_default_record(&self) -> bool {
        self.rpr.is_some() || self.has_default_wrapper(b"rPrDefault")
    }

    fn has_default_wrapper(&self, wrapper: &[u8]) -> bool {
        let Some(raw) = self.source_xml.as_deref() else {
            return false;
        };
        if !raw.windows(wrapper.len()).any(|window| window == wrapper) {
            return false;
        }
        (|| -> Result<bool> {
            let (root, children) = defaults_source_children(raw, None, None)?;
            let scope = word_prefixes_at(&root, &[], None)?;
            for child in children {
                if let Some((start, _)) = defaults_optional_children(&child)? {
                    let child_scope = word_prefixes_at(&start, &scope, None)?;
                    if is_word_element(start.name().as_ref(), wrapper, &child_scope) {
                        return Ok(true);
                    }
                }
            }
            Ok(false)
        })()
        .unwrap_or(true)
    }

    fn from_source_xml(
        raw: &[u8],
        inherited: &[String],
        completed: Option<&mut Option<usize>>,
    ) -> Result<Self> {
        Self::from_source_xml_observed(raw, inherited, completed, None)
    }

    fn from_source_xml_observed(
        raw: &[u8],
        inherited: &[String],
        completed: Option<&mut Option<usize>>,
        mut styles: Option<&mut StylesLayerObservation>,
    ) -> Result<Self> {
        let mut end = 0;
        let mut source_spans = styles.as_ref().map(|_| StylesProjectionScratch::new());
        let (root, children) = defaults_source_children(
            raw,
            completed.as_ref().map(|_| &mut end),
            source_spans.as_mut(),
        )?;
        if let (Some(observation), Some(failure)) = (
            styles.as_deref_mut(),
            source_spans.as_ref().and_then(|scratch| scratch.pending),
        ) {
            if observation.pending.is_none() {
                observation.pending = Some(failure);
            }
            observation.decline();
        }
        let prefixes = word_prefixes_at(&root, inherited, None)?;
        if let Some(completed) = completed {
            *completed =
                is_word_element(root.name().as_ref(), b"docDefaults", &prefixes).then_some(end);
        }
        let mut defaults = Self {
            source_xml: Some(raw.to_vec()),
            ..Self::default()
        };
        for (child_index, child) in children.into_iter().enumerate() {
            let mut child_spans = styles.as_ref().map(|_| StylesProjectionScratch::new());
            let Some((start, nested)) =
                defaults_optional_children_observed(&child, child_spans.as_mut(), None)?
            else {
                continue;
            };
            if let (Some(observation), Some(failure)) = (
                styles.as_deref_mut(),
                child_spans.as_ref().and_then(|scratch| scratch.pending),
            ) {
                if observation.pending.is_none() {
                    observation.pending = Some(failure);
                }
                observation.decline();
            }
            let scope = word_prefixes_at(&start, &prefixes, None)?;
            let run = is_word_element(start.name().as_ref(), b"rPrDefault", &scope);
            let paragraph = is_word_element(start.name().as_ref(), b"pPrDefault", &scope);
            if !run && !paragraph {
                continue;
            }
            // The actual successful outer assignment retires the prior subtree.
            if run {
                defaults.rpr = None;
            }
            if paragraph {
                defaults.ppr = None;
            }
            let wrapper_span = source_spans
                .as_ref()
                .and_then(|scratch| scratch.pieces.get(child_index))
                .map(|piece| piece.original.clone());
            let wrapper_frame = styles.as_deref_mut().and_then(|observation| {
                if let Some(span) = wrapper_span {
                    Some(observation.begin_property(
                        StylesLayerFamily::Defaults,
                        if run { 0 } else { 1 },
                        child_index,
                        span,
                        true,
                    ))
                } else {
                    observation.invalid_coordinates();
                    None
                }
            });
            for (property_index, property) in nested.into_iter().enumerate() {
                let mut property_opening = None;
                let Some((start, _)) = defaults_optional_children_observed(
                    &property,
                    None,
                    styles.as_ref().map(|_| &mut property_opening),
                )?
                else {
                    continue;
                };
                let property_scope = word_prefixes_at(&start, &scope, None)?;
                let actual_run =
                    run && is_word_element(start.name().as_ref(), b"rPr", &property_scope);
                let actual_paragraph =
                    paragraph && is_word_element(start.name().as_ref(), b"pPr", &property_scope);
                if !actual_run && !actual_paragraph {
                    continue;
                }
                let span = child_spans
                    .as_ref()
                    .and_then(|scratch| scratch.pieces.get(property_index))
                    .map(|piece| piece.original.clone());
                let frame = styles.as_deref_mut().and_then(|observation| {
                    if let Some(span) = span {
                        Some(observation.begin_property(
                            StylesLayerFamily::StyleProperty,
                            if actual_run { 21 } else { 20 },
                            property_index,
                            span,
                            true,
                        ))
                    } else {
                        observation.invalid_coordinates();
                        None
                    }
                });
                if actual_run {
                    let parsed =
                        parse_style_rpr_with_styles(&property, &scope, styles.as_deref_mut());
                    if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame) {
                        if let Some(opening) = property_opening {
                            observation.finish_captured_property(
                                frame,
                                &property,
                                &property[opening..],
                                parsed.is_ok(),
                            );
                        } else {
                            observation.invalid_coordinates();
                            observation.finish_property(frame, None, false, false);
                        }
                    }
                    defaults.rpr = Some(parsed?);
                } else {
                    let parsed = crate::numbering::parse_scoped_ppr_with_styles_observation(
                        &property,
                        &scope,
                        None,
                        styles.as_deref_mut(),
                    );
                    if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame) {
                        if let Some(opening) = property_opening {
                            observation.finish_captured_property(
                                frame,
                                &property,
                                &property[opening..],
                                parsed.is_ok(),
                            );
                        } else {
                            observation.invalid_coordinates();
                            observation.finish_property(frame, None, false, false);
                        }
                    }
                    defaults.ppr = Some(parsed?);
                }
            }
            if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), wrapper_frame) {
                if let Some(opening) = child_spans
                    .as_ref()
                    .and_then(|scratch| scratch.opening.as_ref())
                    .map(|span| span.end)
                {
                    observation.finish_captured_property(frame, &child, &child[opening..], true);
                } else {
                    observation.invalid_coordinates();
                    observation.finish_property(frame, None, false, false);
                }
            }
        }
        Ok(defaults)
    }

    pub fn from_xml(reader: &mut Reader<&[u8]>) -> Result<Self> {
        Self::from_xml_with_prefixes(reader, &["w".to_string()])
    }

    fn from_xml_with_prefixes(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
    ) -> Result<Self> {
        let mut defaults = CT_DocDefaults::default();
        let mut buf = Vec::new();

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if matches_local_name(name.as_ref(), b"rPrDefault") {
                        // Read into rPrDefault, expecting rPr child
                        defaults.rpr = Self::parse_pr_default(reader, b"rPrDefault", &prefixes)?;
                    } else if matches_local_name(name.as_ref(), b"pPrDefault") {
                        defaults.ppr = Self::parse_ppr_default(reader, &prefixes)?;
                    } else {
                        reader.read_to_end_into(name, &mut Vec::new())?;
                    }
                }
                Ok(Event::End(ref e)) if matches_local_name(e.name().as_ref(), b"docDefaults") => {
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        Ok(defaults)
    }

    fn parse_pr_default(
        reader: &mut Reader<&[u8]>,
        end_tag: &[u8],
        word_prefixes: &[String],
    ) -> Result<Option<CT_RPr>> {
        let mut rpr = None;
        let mut buf = Vec::new();

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if is_word_element(name.as_ref(), b"rPr", &prefixes) {
                        rpr = Some(CT_RPr::from_xml(reader)?);
                    } else {
                        reader.read_to_end_into(name, &mut Vec::new())?;
                    }
                }
                Ok(Event::Empty(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if is_word_element(name.as_ref(), b"rPr", &prefixes) {
                        rpr = Some(CT_RPr::default());
                    }
                }
                Ok(Event::End(ref e)) if matches_local_name(e.name().as_ref(), end_tag) => {
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        Ok(rpr)
    }

    fn parse_ppr_default(
        reader: &mut Reader<&[u8]>,
        word_prefixes: &[String],
    ) -> Result<Option<CT_PPr>> {
        let mut ppr = None;
        let mut buf = Vec::new();

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if is_word_element(name.as_ref(), b"pPr", &prefixes) {
                        let raw = capture_element(reader, e)?;
                        ppr = Some(parse_scoped_ppr(&raw, word_prefixes)?);
                    } else {
                        reader.read_to_end_into(name, &mut Vec::new())?;
                    }
                }
                Ok(Event::Empty(ref e)) => {
                    let name = e.name();
                    let prefixes = word_prefixes_at(e, word_prefixes, None)?;
                    if is_word_element(name.as_ref(), b"pPr", &prefixes) {
                        ppr = Some(CT_PPr::default());
                    }
                }
                Ok(Event::End(ref e)) if matches_local_name(e.name().as_ref(), b"pPrDefault") => {
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        Ok(ppr)
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_with_styles(writer, None)
    }

    fn write_xml_with_styles<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        mut styles: Option<&mut StylesWriterObservation<'_>>,
    ) -> Result<()> {
        if let Some(raw) = &self.source_xml {
            let _defaults_scope = crate::text::raw_root_binding_scope(raw, false)?;
            let original = Self::from_source_xml_observed(
                raw,
                &[],
                None,
                styles.as_deref_mut().map(|observer| &mut *observer.layer),
            )?;
            if original.rpr == self.rpr && original.ppr == self.ppr {
                let start = styles.as_ref().map(|observer| observer.position.get());
                if let (Some(observer), Some(start)) = (styles.as_deref_mut(), start) {
                    for index in 0..observer.layer.rows.len() {
                        let row = &observer.layer.rows[index];
                        if row.family == StylesLayerFamily::Defaults
                            && row.parent.is_none()
                            && row.selection == StylesSelection::Selected
                        {
                            observer
                                .layer
                                .stage_copied_property(index, raw.len(), start);
                        }
                    }
                }
                writer.get_mut().write_all(raw)?;
                if let (Some(observer), Some(start)) = (styles.as_deref_mut(), start) {
                    observer
                        .layer
                        .complete_copied_bytes(start, raw.len(), observer.position.get());
                }
                return Ok(());
            }
            let run_changed = original.rpr != self.rpr;
            let paragraph_changed = original.ppr != self.ppr;
            if let Some(observer) = styles.as_deref_mut() {
                for (slot, changed) in [(0, run_changed), (1, paragraph_changed)] {
                    if changed
                        && let Some(index) = observer.layer.rows.iter().position(|row| {
                            row.family == StylesLayerFamily::Defaults
                                && row.slot == slot
                                && row.parent.is_none()
                        })
                    {
                        observer
                            .layer
                            .retire_descendants(index, observer.layer.rows[index].generation);
                        observer.layer.rows[index].selection = StylesSelection::Unproved;
                        observer.layer.rows[index].emitted = None;
                    }
                }
            }
            let run = if run_changed
                && let (Some(properties), Some(observer)) = (&self.rpr, styles.as_deref_mut())
            {
                let frames = observer.layer.begin_default_generation(0, 21);
                let position = std::cell::Cell::new(0);
                let mut writer = Writer::new(StylesWriteOutput {
                    bytes: Vec::new(),
                    position: &position,
                });
                let mut local = StylesWriterObservation {
                    position: &position,
                    layer: &mut *observer.layer,
                };
                let result = properties.write_xml_role_core(
                    &mut writer,
                    &crate::text::PropertyReplayContext {
                        role: crate::text::XmlWriteRole::Publication,
                        original: None,
                        foreign_word_namespace: None,
                        emission: None,
                        capture: None,
                    },
                    crate::run_properties::RPrWriteMode::Run,
                    Some(&mut local),
                    None,
                );
                observer
                    .layer
                    .finish_default_generation(frames, position.get(), result.is_ok());
                result?;
                writer.into_inner().bytes
            } else {
                let mut writer = Writer::new(Vec::new());
                if let Some(properties) = &self.rpr {
                    properties.to_xml(&mut writer)?;
                }
                writer.into_inner()
            };
            let paragraph = if paragraph_changed
                && let (Some(properties), Some(observer)) = (&self.ppr, styles.as_deref_mut())
            {
                let frames = observer.layer.begin_default_generation(1, 20);
                let position = std::cell::Cell::new(0);
                let mut writer = Writer::new(StylesWriteOutput {
                    bytes: Vec::new(),
                    position: &position,
                });
                let mut local = StylesWriterObservation {
                    position: &position,
                    layer: &mut *observer.layer,
                };
                let result = properties.write_xml_role_core(
                    &mut writer,
                    crate::text::XmlWriteRole::Publication,
                    None,
                    None,
                    true,
                    Some(&mut local),
                );
                observer
                    .layer
                    .finish_default_generation(frames, position.get(), result.is_ok());
                result?;
                writer.into_inner().bytes
            } else {
                let mut writer = Writer::new(Vec::new());
                if let Some(properties) = &self.ppr {
                    properties.to_xml(&mut writer)?;
                }
                writer.into_inner()
            };
            // An explicitly empty final owner suppresses any earlier duplicate.
            let run = self.rpr.as_ref().map(|_| {
                if run.is_empty() {
                    b"<w:rPr/>".to_vec()
                } else {
                    run
                }
            });
            let paragraph = self.ppr.as_ref().map(|_| {
                if paragraph.is_empty() {
                    b"<w:pPr/>".to_vec()
                } else {
                    paragraph
                }
            });
            let merged = merge_defaults_source_observed(
                raw,
                run.as_deref(),
                paragraph.as_deref(),
                run_changed,
                paragraph_changed,
                styles.as_deref_mut(),
            )?;
            let start = styles.as_ref().map(|observer| observer.position.get());
            writer.get_mut().write_all(&merged)?;
            if let (Some(observer), Some(start)) = (styles.as_deref_mut(), start) {
                for index in 0..observer.layer.rows.len() {
                    let row = &observer.layer.rows[index];
                    if row.family == StylesLayerFamily::Defaults
                        && row.parent.is_none()
                        && row.selection == StylesSelection::Selected
                        && row.emitted.is_some()
                    {
                        observer.layer.stage_emitted_piece(
                            Some((index, row.generation)),
                            0..merged.len(),
                            start..observer.position.get(),
                            true,
                        );
                    }
                }
                observer
                    .layer
                    .complete_copied_bytes(start, merged.len(), observer.position.get());
            }
            return Ok(());
        }
        writer.write_event(Event::Start(BytesStart::new("w:docDefaults")))?;

        if let Some(ref rpr) = self.rpr {
            let frame = styles.as_deref_mut().map(|observer| {
                let start = observer.position.get();
                observer.layer.begin_property(
                    StylesLayerFamily::Defaults,
                    0,
                    0,
                    start..start.saturating_add(1),
                    false,
                )
            });
            writer.write_event(Event::Start(BytesStart::new("w:rPrDefault")))?;
            if let Some(observer) = styles.as_deref_mut() {
                rpr.write_xml_role_core(
                    writer,
                    &crate::text::PropertyReplayContext {
                        role: crate::text::XmlWriteRole::Publication,
                        original: None,
                        foreign_word_namespace: None,
                        emission: None,
                        capture: None,
                    },
                    crate::run_properties::RPrWriteMode::Run,
                    Some(observer),
                    None,
                )?;
            } else {
                rpr.to_xml(writer)?;
            }
            writer.write_event(Event::End(BytesEnd::new("w:rPrDefault")))?;
            if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), frame) {
                observer
                    .layer
                    .finish_property(frame, Some(observer.position.get()), true, true);
            }
        }

        if let Some(ref ppr) = self.ppr {
            let frame = styles.as_deref_mut().map(|observer| {
                let start = observer.position.get();
                observer.layer.begin_property(
                    StylesLayerFamily::Defaults,
                    1,
                    0,
                    start..start.saturating_add(1),
                    false,
                )
            });
            writer.write_event(Event::Start(BytesStart::new("w:pPrDefault")))?;
            if let Some(observer) = styles.as_deref_mut() {
                ppr.write_xml_role_core(
                    writer,
                    crate::text::XmlWriteRole::Publication,
                    None,
                    None,
                    true,
                    Some(observer),
                )?;
            } else {
                ppr.to_xml(writer)?;
            }
            writer.write_event(Event::End(BytesEnd::new("w:pPrDefault")))?;
            if let (Some(observer), Some(frame)) = (styles, frame) {
                observer
                    .layer
                    .finish_property(frame, Some(observer.position.get()), true, true);
            }
        }

        writer.write_event(Event::End(BytesEnd::new("w:docDefaults")))?;
        Ok(())
    }
}

fn styles_read_captured_rpr(
    raw: &[u8],
    captured: &[u8],
    prefixes: &[String],
    span: Option<std::ops::Range<usize>>,
    mut styles: Option<&mut StylesLayerObservation>,
) -> Result<CT_RPr> {
    let frame = styles.as_deref_mut().and_then(|observation| {
        if let Some(span) = span {
            Some(observation.begin_property(StylesLayerFamily::StyleProperty, 21, 0, span, true))
        } else {
            observation.invalid_coordinates();
            None
        }
    });
    let parsed = parse_style_rpr_with_styles(raw, prefixes, styles.as_deref_mut());
    if let (Some(observation), Some(frame)) = (styles, frame) {
        if let Some(opening) = styles_captured_opening_end(captured) {
            observation.finish_captured_property(frame, raw, &captured[opening..], parsed.is_ok());
        } else {
            observation.invalid_coordinates();
            observation.finish_property(frame, None, false, false);
        }
    }
    parsed
}

fn styles_read_captured_ppr(
    raw: &[u8],
    captured: &[u8],
    prefixes: &[String],
    span: Option<std::ops::Range<usize>>,
    mut styles: Option<&mut StylesLayerObservation>,
) -> Result<CT_PPr> {
    let frame = styles.as_deref_mut().and_then(|observation| {
        if let Some(span) = span {
            Some(observation.begin_property(StylesLayerFamily::StyleProperty, 20, 0, span, true))
        } else {
            observation.invalid_coordinates();
            None
        }
    });
    let parsed = crate::numbering::parse_scoped_ppr_with_styles_observation(
        raw,
        prefixes,
        None,
        styles.as_deref_mut(),
    );
    if let (Some(observation), Some(frame)) = (styles, frame) {
        if let Some(opening) = styles_captured_opening_end(captured) {
            observation.finish_captured_property(frame, raw, &captured[opening..], parsed.is_ok());
        } else {
            observation.invalid_coordinates();
            observation.finish_property(frame, None, false, false);
        }
    }
    parsed
}

fn parse_style_rpr_with_styles(
    raw: &[u8],
    inherited: &[String],
    mut styles: Option<&mut StylesLayerObservation>,
) -> Result<CT_RPr> {
    let mut scratch = styles.as_ref().and_then(|observation| {
        observation
            .pending
            .is_none()
            .then(StylesProjectionScratch::new)
    });
    let (root, children) = defaults_source_children(raw, None, scratch.as_mut())?;
    let scope = word_prefixes_at(&root, inherited, None)?;
    let end = std::str::from_utf8(root.name().as_ref())?.to_owned();
    let mut projection = Writer::new(Vec::new());
    projection.write_event(Event::Start(root))?;
    for (index, child) in children.into_iter().enumerate() {
        let projected_start = projection.get_ref().len();
        let mut transformed = false;
        let name = defaults_owned_child_name(&child, &scope)?;
        if name.as_deref().is_some_and(|name| {
            matches!(
                name,
                b"rFonts"
                    | b"sz"
                    | b"szCs"
                    | b"u"
                    | b"b"
                    | b"bCs"
                    | b"i"
                    | b"iCs"
                    | b"caps"
                    | b"smallCaps"
                    | b"strike"
                    | b"dstrike"
                    | b"vanish"
                    | b"rtl"
                    | b"lang"
                    | b"color"
                    | b"spacing"
                    | b"position"
                    | b"vertAlign"
            )
        }) {
            let (leaf, _) = defaults_source_children(&child, None, None)?;
            projection.write_event(Event::Empty(leaf))?;
            transformed = true;
        } else {
            projection.get_mut().extend_from_slice(&child);
        }
        if let Some(scratch) = scratch.as_mut() {
            scratch.projected_piece(
                index,
                projected_start..projection.get_ref().len(),
                transformed,
            );
        }
    }
    projection.write_event(Event::End(BytesEnd::new(end)))?;
    if let (Some(observation), Some(failure)) = (
        styles.as_deref_mut(),
        scratch.as_ref().and_then(|scratch| scratch.pending),
    ) {
        if observation.pending.is_none() {
            observation.pending = Some(failure);
        }
        observation.decline();
    }
    let owner = styles.as_ref().and_then(|observation| observation.parent);
    let result = if styles.is_none() {
        parse_scoped_rpr(projection.get_ref(), inherited)
    } else {
        crate::numbering::parse_scoped_rpr_with_styles_observation(
            projection.get_ref(),
            inherited,
            &[],
            None,
            None,
            styles.as_deref_mut(),
            None,
        )
    };
    if let (Some(observation), Some(mut scratch), Some(owner)) = (styles, scratch, owner) {
        scratch.coalesce();
        observation.rebase_projection(scratch, owner, raw.len(), projection.get_ref().len());
    }
    result
}

// These concrete two-level wrappers retain all unowned bytes in their source slot.
fn defaults_optional_children(raw: &[u8]) -> Result<Option<(BytesStart<'static>, Vec<Vec<u8>>)>> {
    defaults_optional_children_observed(raw, None, None)
}

fn defaults_optional_children_observed(
    raw: &[u8],
    projection: Option<&mut StylesProjectionScratch>,
    opening: Option<&mut Option<usize>>,
) -> Result<Option<(BytesStart<'static>, Vec<Vec<u8>>)>> {
    let mut reader = Reader::from_reader(raw);
    match reader.read_event()? {
        Event::Start(_) | Event::Empty(_) => {
            if let Some(opening) = opening {
                *opening = usize::try_from(reader.buffer_position()).ok();
            }
            defaults_source_children(raw, None, projection).map(Some)
        }
        _ => Ok(None),
    }
}

fn defaults_source_children(
    raw: &[u8],
    completed: Option<&mut usize>,
    mut projection: Option<&mut StylesProjectionScratch>,
) -> Result<(BytesStart<'static>, Vec<Vec<u8>>)> {
    let mut reader = Reader::from_reader(raw);
    reader.config_mut().trim_text(false);
    let (start, empty) = match reader.read_event()? {
        Event::Start(start) => (start.into_owned(), false),
        Event::Empty(start) => (start.into_owned(), true),
        _ => {
            return Err(OxmlError::InvalidValue(
                "default wrapper root missing".to_owned(),
            ));
        }
    };
    if let Some(projection) = projection.as_deref_mut() {
        match usize::try_from(reader.buffer_position()) {
            Ok(end) => projection.opening = Some(0..end),
            Err(_) => projection.pending = Some(StylesPlanFailure::Coordinates),
        }
    }
    let mut children = Vec::new();
    if !empty {
        loop {
            let begin = reader.buffer_position() as usize;
            let projection_begin = projection
                .as_ref()
                .and_then(|_| usize::try_from(reader.buffer_position()).ok());
            match reader.read_event()? {
                Event::Start(ref child) => {
                    capture_element(&mut reader, child)?;
                    children.push(raw[begin..reader.buffer_position() as usize].to_vec());
                    if let Some(projection) = projection.as_deref_mut() {
                        if let (Some(begin), Ok(end)) =
                            (projection_begin, usize::try_from(reader.buffer_position()))
                        {
                            projection.source_piece(begin..end);
                        } else {
                            projection.pending = Some(StylesPlanFailure::Coordinates);
                        }
                    }
                }
                Event::End(_) => break,
                Event::Eof => {
                    return Err(OxmlError::InvalidValue(
                        "default wrapper end missing".to_owned(),
                    ));
                }
                _ => {
                    children.push(raw[begin..reader.buffer_position() as usize].to_vec());
                    if let Some(projection) = projection.as_deref_mut() {
                        if let (Some(begin), Ok(end)) =
                            (projection_begin, usize::try_from(reader.buffer_position()))
                        {
                            projection.source_piece(begin..end);
                        } else {
                            projection.pending = Some(StylesPlanFailure::Coordinates);
                        }
                    }
                }
            }
        }
    }
    if let Some(projection) = projection {
        projection.end = usize::try_from(reader.buffer_position()).ok();
        if projection.end.is_none() {
            projection.pending = Some(StylesPlanFailure::Coordinates);
        }
    }
    if let Some(completed) = completed {
        *completed = usize::try_from(reader.buffer_position()).unwrap_or(usize::MAX);
    }
    Ok((start, children))
}

fn defaults_owned_child_name(raw: &[u8], inherited: &[String]) -> Result<Option<Vec<u8>>> {
    let Some((root, _)) = defaults_optional_children(raw)? else {
        return Ok(None);
    };
    let scope = word_prefixes_at(&root, inherited, None)?;
    let local = root.name().local_name().as_ref().to_vec();
    Ok(is_word_element(root.name().as_ref(), &local, &scope).then_some(local))
}

// Style and defaults setters use this attribute-level merge. All physical
// duplicates lose changed owned attributes, while their opaque bytes survive.
fn defaults_owned_attributes(
    raw: &[u8],
    inherited: &[String],
) -> Result<std::collections::HashMap<Vec<u8>, Vec<u8>>> {
    let mut values = std::collections::HashMap::new();
    if let Some((root, _)) = defaults_optional_children(raw)? {
        let scope = word_prefixes_at(&root, inherited, None)?;
        for attr in root.attributes() {
            let attr = attr?;
            let local = attr.key.local_name().as_ref().to_vec();
            if is_word_attribute(attr.key.as_ref(), &local, &scope) {
                values.insert(local, attr.value.to_vec());
            }
        }
    }
    Ok(values)
}

pub(crate) fn merge_defaults_scalar_attributes(
    raw: &[u8],
    before: Option<&Vec<u8>>,
    after: Option<&Vec<u8>>,
    inherited: &[String],
    selected: bool,
) -> Result<Vec<u8>> {
    merge_defaults_scalar_attributes_in(raw, before, after, inherited, selected, None)
}

pub(crate) fn merge_defaults_scalar_attributes_in(
    raw: &[u8],
    before: Option<&Vec<u8>>,
    after: Option<&Vec<u8>>,
    inherited: &[String],
    selected: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
) -> Result<Vec<u8>> {
    let canonical = vec!["w".to_owned()];
    let old = defaults_owned_attributes(before.map_or(&[], Vec::as_slice), &canonical)?;
    let new = defaults_owned_attributes(after.map_or(&[], Vec::as_slice), &canonical)?;
    let changed = old
        .keys()
        .chain(new.keys())
        .filter(|key| old.get(*key) != new.get(*key))
        .cloned()
        .collect::<std::collections::HashSet<_>>();
    if changed.is_empty() {
        if let Some(emission) = emission {
            emission.reserve_inner_xml(raw.len())?;
        }
        return Ok(raw.to_vec());
    }
    let (root, _) = defaults_source_children(raw, None, None)?;
    let scope = word_prefixes_at(&root, inherited, None)?;
    let bindings = namespace_bindings_at(&root, &[])?;
    // Reuse an existing qualified Word binding. A new binding is needed only
    // when the physical owner has no usable attribute prefix.
    let existing_prefix = scope
        .iter()
        .find(|prefix| !prefix.is_empty() && !prefix.starts_with('\0'))
        .map(String::as_str);
    let mut prefix = existing_prefix
        .map(std::borrow::Cow::Borrowed)
        .unwrap_or_else(|| std::borrow::Cow::Owned("defaultsWord".to_owned()));
    while existing_prefix.is_none()
        && (bindings
            .iter()
            .any(|(name, _)| name.as_str() == prefix.as_ref())
            || inherited.iter().any(|known| known == prefix.as_ref())
            || raw.windows(prefix.len() + 1).any(|bytes| {
                bytes[..prefix.len()] == *prefix.as_bytes() && bytes[prefix.len()] == b':'
            }))
    {
        prefix.to_mut().push('_');
    }
    // The actual lexical walk produces borrowed source spans. No replacement
    // XML buffer or generated attribute name exists until the exact plan is
    // validated and reserved below.
    let mut retained = Vec::new();
    let mut cursor = 1;
    while cursor < raw.len()
        && !raw[cursor].is_ascii_whitespace()
        && raw[cursor] != b'/'
        && raw[cursor] != b'>'
    {
        cursor += 1;
    }
    retained.push(0..cursor);
    loop {
        let begin = cursor;
        while cursor < raw.len() && raw[cursor].is_ascii_whitespace() {
            cursor += 1;
        }
        if matches!(raw.get(cursor), Some(b'/') | Some(b'>')) {
            retained.push(begin..cursor);
            break;
        }
        let key_start = cursor;
        while cursor < raw.len() && !raw[cursor].is_ascii_whitespace() && raw[cursor] != b'=' {
            cursor += 1;
        }
        let key = &raw[key_start..cursor];
        while cursor < raw.len() && raw[cursor].is_ascii_whitespace() {
            cursor += 1;
        }
        if raw.get(cursor) != Some(&b'=') {
            return Err(OxmlError::InvalidValue(
                "default attribute assignment missing".to_owned(),
            ));
        }
        cursor += 1;
        while cursor < raw.len() && raw[cursor].is_ascii_whitespace() {
            cursor += 1;
        }
        let quote = *raw
            .get(cursor)
            .ok_or_else(|| OxmlError::InvalidValue("default attribute quote missing".to_owned()))?;
        if quote != b'\'' && quote != b'"' {
            return Err(OxmlError::InvalidValue(
                "default attribute quote invalid".to_owned(),
            ));
        }
        cursor += 1;
        while cursor < raw.len() && raw[cursor] != quote {
            cursor += 1;
        }
        if cursor == raw.len() {
            return Err(OxmlError::InvalidValue(
                "default attribute end missing".to_owned(),
            ));
        }
        cursor += 1;
        let local = key.rsplit(|byte| *byte == b':').next().unwrap_or(key);
        if !changed.contains(local) || !is_word_attribute(key, local, &scope) {
            retained.push(begin..cursor);
        }
    }
    let append = selected && changed.iter().any(|key| new.contains_key(key));
    let mut attributes = if append {
        let mut keys = changed
            .iter()
            .filter_map(|key| new.get(key).map(|value| (key, value)))
            .collect::<Vec<_>>();
        keys.sort_by_key(|(key, _)| *key);
        keys.into_iter()
            .map(|(key, value)| Ok((std::str::from_utf8(key)?, value.as_slice())))
            .collect::<Result<Vec<_>>>()?
    } else {
        Vec::new()
    };
    retained.push(cursor..raw.len());
    let mut length = retained
        .iter()
        .try_fold(0usize, |sum, range| sum.checked_add(range.len()))
        .ok_or_else(|| OxmlError::InvalidValue("default attribute output overflow".to_owned()))?;
    if append && existing_prefix.is_none() {
        length = length
            .checked_add(10)
            .and_then(|n| n.checked_add(prefix.len()))
            .and_then(|n| n.checked_add(W_NS.len()))
            .ok_or_else(|| {
                OxmlError::InvalidValue("default namespace output overflow".to_owned())
            })?;
    }
    for (key, value) in &attributes {
        length = length
            .checked_add(5)
            .and_then(|n| n.checked_add(prefix.len()))
            .and_then(|n| n.checked_add(key.len()))
            .and_then(|n| n.checked_add(value.len()))
            .ok_or_else(|| {
                OxmlError::InvalidValue("default attribute output overflow".to_owned())
            })?;
    }
    if let Some(emission) = emission {
        emission.reserve_inner_xml(length)?;
    }
    let mut result = Vec::with_capacity(length);
    let tail = retained.pop().expect("the actual source tail was recorded");
    for range in retained {
        result.extend_from_slice(&raw[range]);
    }
    if append && existing_prefix.is_none() {
        result.extend_from_slice(b" xmlns:");
        result.extend_from_slice(prefix.as_bytes());
        result.extend_from_slice(b"=\"");
        result.extend_from_slice(W_NS.as_bytes());
        result.push(b'"');
    }
    for (key, value) in attributes.drain(..) {
        result.push(b' ');
        result.extend_from_slice(prefix.as_bytes());
        result.push(b':');
        result.extend_from_slice(key.as_bytes());
        result.extend_from_slice(b"=\"");
        result.extend_from_slice(value);
        result.push(b'"');
    }
    result.extend_from_slice(&raw[tail]);
    debug_assert_eq!(result.len(), length);
    Ok(result)
}

// The typed paragraph border owner has no raw container slot. Merge only the
// changed owned edge attributes while retaining its physical source payload.
fn style_border_semantic_key(name: Vec<u8>) -> Vec<u8> {
    match name.as_slice() {
        b"start" => b"left".to_vec(),
        b"end" => b"right".to_vec(),
        _ => name,
    }
}

pub(crate) fn merge_style_border_source_observed(
    raw: &[u8],
    before: Option<&Vec<u8>>,
    after: &[u8],
    inherited: &[String],
    selected_owner: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&mut StylesWriterObservation<'_>>,
) -> Result<Vec<u8>> {
    merge_style_border_source_with_opening(
        raw,
        (before, after),
        inherited,
        selected_owner,
        emission,
        styles,
        None,
    )
}

pub(crate) fn merge_style_border_source_with_opening(
    raw: &[u8],
    typed: (Option<&Vec<u8>>, &[u8]),
    inherited: &[String],
    selected_owner: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
    styles: Option<&mut StylesWriterObservation<'_>>,
    opening: Option<&mut crate::paragraph_properties::PropertyOpeningCopy>,
) -> Result<Vec<u8>> {
    let (before, after) = typed;
    if let Some(observer) = styles {
        let position = std::cell::Cell::new(0);
        let mut writer = Writer::new(StylesWriteOutput {
            bytes: Vec::new(),
            position: &position,
        });
        let mut local = StylesWriterObservation {
            position: &position,
            layer: &mut *observer.layer,
        };
        write_style_border_source(
            &mut writer,
            raw,
            (before, after),
            inherited,
            selected_owner,
            (emission, Some(&mut local)),
            opening,
        )?;
        Ok(writer.into_inner().bytes)
    } else if let Some(emission) = emission {
        let (output, _outer) = emission.new_source_record_output();
        let mut writer = Writer::new(output);
        write_style_border_source(
            &mut writer,
            raw,
            (before, after),
            inherited,
            selected_owner,
            (Some(emission), None),
            opening,
        )?;
        Ok(writer.into_inner().into_mapped_parts().0)
    } else {
        let mut writer = Writer::new(Vec::new());
        write_style_border_source(
            &mut writer,
            raw,
            (before, after),
            inherited,
            selected_owner,
            (None, None),
            opening,
        )?;
        Ok(writer.into_inner())
    }
}

fn write_style_border_source<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    typed: (Option<&Vec<u8>>, &[u8]),
    inherited: &[String],
    selected_owner: bool,
    context: (
        Option<&crate::text::FieldXmlEmission>,
        Option<&mut StylesWriterObservation<'_>>,
    ),
    opening: Option<&mut crate::paragraph_properties::PropertyOpeningCopy>,
) -> Result<()> {
    let (before, after) = typed;
    let (emission, mut styles) = context;
    let styles_frame = styles.as_deref_mut().map(|observer| {
        let start = observer.position.get();
        observer.layer.begin_property(
            StylesLayerFamily::ParagraphBorders,
            u8::MAX,
            0,
            start..start.saturating_add(1),
            false,
        )
    });
    let (root, source) = defaults_source_children(raw, None, None)?;
    let scope = word_prefixes_at(&root, inherited, None)?;
    let canonical = vec!["w".to_owned()];
    let mut previous = std::collections::HashMap::new();
    if let Some(before) = before {
        let before = crate::text::raw_with_external_bindings_in(
            before,
            &[("w".to_owned(), W_NS.to_owned())],
            emission,
        )?;
        let (before_root, children) = defaults_source_children(&before, None, None)?;
        let before_scope = word_prefixes_at(&before_root, &canonical, None)?;
        let bindings = namespace_bindings_at(&before_root, &[])?;
        for child in children {
            if let Some(name) = defaults_owned_child_name(&child, &before_scope)? {
                previous.insert(
                    style_border_semantic_key(name),
                    crate::text::raw_with_external_bindings_in(&child, &bindings, emission)?,
                );
            }
        }
    }
    let bindings = [("w".to_owned(), W_NS.to_owned())];
    let after = crate::text::raw_with_external_bindings_in(after, &bindings, emission)?;
    let (generated_root, generated) = defaults_source_children(&after, None, None)?;
    let generated_scope = word_prefixes_at(&generated_root, &[], None)?;
    let mut supplied = std::collections::HashMap::new();
    let mut order = Vec::new();
    for child in generated {
        if let Some(name) = defaults_owned_child_name(&child, &generated_scope)? {
            let name = style_border_semantic_key(name);
            order.push(name.clone());
            supplied.insert(
                name,
                crate::text::raw_with_external_bindings_in(
                    &child,
                    &namespace_bindings_at(&generated_root, &[])?,
                    emission,
                )?,
            );
        }
    }
    let mut selected = std::collections::HashMap::new();
    for (index, child) in source.iter().enumerate() {
        if let Some(name) = defaults_owned_child_name(child, &scope)? {
            let name = style_border_semantic_key(name);
            selected.insert(name, index);
        }
    }
    let generated_bindings = namespace_bindings_at(&generated_root, &[])?;
    let root_name = root.name();
    let end = std::str::from_utf8(root_name.as_ref())?;
    writer.write_event(Event::Start(root.borrow()))?;
    if let Some(opening) = opening {
        // defaults_source_children accepts only a root event at byte zero.
        opening.copied(1..1 + root.as_ref().len(), 1);
    }
    let mut inserted = std::collections::HashSet::new();
    for (source_index, child) in source.iter().enumerate() {
        let mut actual_name =
            defaults_owned_child_name(child, &scope)?.map(style_border_semantic_key);
        if let Some(name) = actual_name.as_ref() {
            if let Some(rank) = order.iter().position(|value| value == name) {
                for new_name in order
                    .iter()
                    .take(rank)
                    .filter(|value| !selected.contains_key(*value))
                {
                    if selected_owner && inserted.insert(new_name.clone()) {
                        let styles_start = styles.as_ref().map(|observer| observer.position.get());
                        writer
                            .get_mut()
                            .write_all(&crate::text::raw_with_external_bindings_in(
                                &supplied[new_name],
                                &generated_bindings,
                                emission,
                            )?)?;
                        observe_written_paragraph_border(
                            styles.as_deref_mut(),
                            new_name,
                            styles_start,
                        );
                    }
                }
            }
            // Explicit deletion removes the owned edge, including every physical
            // alias or duplicate. Opaque siblings and the enclosing owner remain.
            if previous.contains_key(name) && !supplied.contains_key(name) {
                continue;
            }
            if previous.get(name) != supplied.get(name) && supplied.contains_key(name) {
                let styles_start = styles.as_ref().map(|observer| observer.position.get());
                writer
                    .get_mut()
                    .write_all(&merge_defaults_scalar_attributes_in(
                        child,
                        previous.get(name),
                        supplied.get(name),
                        &scope,
                        true,
                        emission,
                    )?)?;
                if selected_owner && selected.get(name) == Some(&source_index) {
                    observe_written_paragraph_border(styles.as_deref_mut(), name, styles_start);
                }
                inserted.extend(actual_name.take());
                continue;
            }
        }
        let styles_start = styles.as_ref().map(|observer| observer.position.get());
        writer.get_mut().write_all(child)?;
        if selected_owner
            && let Some(name) = actual_name.as_ref()
            && supplied.contains_key(name)
            && selected.get(name) == Some(&source_index)
        {
            observe_written_paragraph_border(styles.as_deref_mut(), name, styles_start);
        }
    }
    for name in order
        .iter()
        .filter(|name| selected_owner && !selected.contains_key(*name) && !inserted.contains(*name))
    {
        let styles_start = styles.as_ref().map(|observer| observer.position.get());
        writer
            .get_mut()
            .write_all(&crate::text::raw_with_external_bindings_in(
                &supplied[name],
                &generated_bindings,
                emission,
            )?)?;
        observe_written_paragraph_border(styles.as_deref_mut(), name, styles_start);
    }
    writer.write_event(Event::End(BytesEnd::new(end)))?;
    if let (Some(observer), Some(frame)) = (styles, styles_frame) {
        observer
            .layer
            .finish_property(frame, Some(observer.position.get()), true, true);
    }
    Ok(())
}

fn observe_written_paragraph_border(
    styles: Option<&mut StylesWriterObservation<'_>>,
    key: &[u8],
    start: Option<usize>,
) {
    let slot = match key {
        b"top" => 0,
        b"bottom" => 1,
        b"left" => 2,
        b"right" => 3,
        b"between" => 4,
        b"bar" => 5,
        _ => return,
    };
    if let (Some(observer), Some(start)) = (styles, start) {
        observer.layer.emitted(
            StylesLayerFamily::ParagraphBorders,
            slot,
            None,
            start,
            observer.position.get(),
        );
    }
}

// Numeric transcript of the old supplier loop, with no second semantic key map.
fn styles_merge_generated_range(
    name: &[u8],
    order: &[Vec<u8>],
    indices: Option<&[usize]>,
    ranges: Option<&StylesProjectionScratch>,
) -> Option<std::ops::Range<usize>> {
    let ordinal = order
        .iter()
        .rposition(|candidate| candidate.as_slice() == name)?;
    ranges?
        .pieces
        .get(*indices?.get(ordinal)?)
        .map(|piece| piece.original.clone())
}

// A completed clear is a real publisher even when the positioned generator
// retained an opaque empty border carrier. Both old clear branches share this
// actual output/parent proof after their original writes and staging.
fn styles_stage_selected_border_clear(
    styles: Option<&mut StylesWriterObservation<'_>>,
    owner: Option<(usize, usize)>,
    selected: bool,
    produced: &[u8],
    start: Option<usize>,
) {
    // Only the actual last selected clear publisher owns this
    // surviving enclosure. Earlier peers and opaque children
    // cannot borrow its completed root observation.
    if selected
        && !produced.is_empty()
        && let (Some(observer), Some(parent), Some(start)) = (styles, owner, start)
        && observer.layer.pending.is_none()
        && !observer.layer.vetoed
        && observer.layer.rows.get(parent.0).is_some_and(|row| {
            row.generation == parent.1 && row.selection == StylesSelection::Selected
        })
    {
        let end = observer.position.get();
        if start.checked_add(produced.len()) != Some(end) {
            observer.layer.invalid_coordinates();
        } else {
            let frame = observer.layer.resume_emission_parent(Some(parent));
            observer.layer.emitted(
                StylesLayerFamily::ParagraphBorders,
                u8::MAX,
                None,
                start,
                end,
            );
            let completed = observer
                .layer
                .rows
                .iter()
                .enumerate()
                .find_map(|(index, row)| {
                    (row.family == StylesLayerFamily::ParagraphBorders
                        && row.slot == u8::MAX
                        && row.parent == Some(parent)
                        && row.selection == StylesSelection::Selected
                        && row.emitted.as_ref() == Some(&(start..end)))
                    .then_some((index, row.generation))
                });
            observer
                .layer
                .stage_emitted_piece(completed, start..end, start..end, true);
            observer.layer.parent = frame.previous_parent;
            observer.layer.displacement = frame.previous_displacement;
        }
    }
}

fn styles_stage_generated_merge_piece(
    styles: Option<&mut StylesWriterObservation<'_>>,
    owner: Option<(usize, usize)>,
    input: Option<std::ops::Range<usize>>,
    original: &[u8],
    produced: &[u8],
    start: Option<usize>,
) {
    let (Some(observer), Some(owner)) = (styles, owner) else {
        return;
    };
    if observer.layer.pending.is_some() || observer.layer.vetoed {
        return;
    }
    let (Some(input), Some(start)) = (input, start) else {
        observer.layer.invalid_coordinates();
        return;
    };
    let end = observer.position.get();
    if input.len() != original.len() || start.checked_add(produced.len()) != Some(end) {
        observer.layer.invalid_coordinates();
        return;
    }
    observer
        .layer
        .stage_emitted_piece(Some(owner), input.clone(), start..end, false);
    // Root declarations may change at the old real closure. Only its exact
    // copied suffix can transport descendants, never value-equal XML.
    if let Some((before, after)) = styles_captured_opening_end(original)
        .zip(styles_captured_opening_end(produced))
        .filter(|(before, after)| original.get(*before..) == produced.get(*after..))
        && before < original.len()
    {
        if let Some((input_start, output_start)) = input
            .start
            .checked_add(before)
            .zip(start.checked_add(after))
        {
            observer.layer.stage_emitted_piece(
                Some(owner),
                input_start..input.end,
                output_start..end,
                true,
            );
        } else {
            observer.layer.invalid_coordinates();
        }
    }
}

fn merge_defaults_property_root_observed(
    raw: &[u8],
    generated: &[u8],
    inherited: &[String],
    local: &[u8],
    styles: Option<&mut StylesWriterObservation<'_>>,
) -> Result<Vec<u8>> {
    if let Some(observer) = styles {
        let position = std::cell::Cell::new(0);
        let mut writer = Writer::new(StylesWriteOutput {
            bytes: Vec::new(),
            position: &position,
        });
        let mut local_observer = StylesWriterObservation {
            position: &position,
            layer: &mut *observer.layer,
        };
        write_merged_defaults_property(
            &mut writer,
            raw,
            generated,
            inherited,
            local,
            Some(&mut local_observer),
        )?;
        Ok(writer.into_inner().bytes)
    } else {
        let mut writer = Writer::new(Vec::new());
        write_merged_defaults_property(&mut writer, raw, generated, inherited, local, None)?;
        Ok(writer.into_inner())
    }
}

// Two concrete current consumers share this real old body: Vec and counted Vec.
fn write_merged_defaults_property<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    generated: &[u8],
    inherited: &[String],
    local: &[u8],
    mut styles: Option<&mut StylesWriterObservation<'_>>,
) -> Result<()> {
    let family = if local == b"rPr" {
        StylesLayerFamily::Run
    } else {
        StylesLayerFamily::Paragraph
    };
    let owner = styles.as_ref().and_then(|observer| {
        observer
            .layer
            .emitted_property_owner(family, generated.len())
    });
    let mut source_ranges = owner.map(|_| StylesProjectionScratch::new());
    let (root, source_children) = defaults_source_children(raw, None, source_ranges.as_mut())?;
    if let (Some(observer), Some(failure)) = (
        styles.as_deref_mut(),
        source_ranges.as_ref().and_then(|ranges| ranges.pending),
    ) && observer.layer.pending.is_none()
    {
        observer.layer.pending = Some(failure);
    }
    let scope = word_prefixes_at(&root, inherited, None)?;
    let mut before = Writer::new(Vec::new());
    let frame = styles
        .as_deref_mut()
        .zip(owner)
        .map(|(observer, owner)| observer.layer.begin_reader_geometry(owner));
    let before_result = if local == b"rPr" {
        parse_style_rpr_with_styles(
            raw,
            inherited,
            frame
                .as_ref()
                .and_then(|_| styles.as_deref_mut().map(|observer| &mut *observer.layer)),
        )
        .and_then(|model| model.to_xml(&mut before))
    } else {
        crate::numbering::parse_scoped_ppr_with_styles_observation(
            raw,
            inherited,
            None,
            frame
                .as_ref()
                .and_then(|_| styles.as_deref_mut().map(|observer| &mut *observer.layer)),
        )
        .and_then(|model| model.to_xml(&mut before))
    };
    if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), frame) {
        observer.layer.finish_reader_geometry(frame, false);
    }
    before_result?;
    let bindings = [("w".to_owned(), W_NS.to_owned())];
    let original_generated = generated;
    let generated = crate::text::raw_with_external_bindings(generated, &bindings)?;
    if let Some(observer) = styles.as_deref_mut() {
        observer
            .layer
            .rebase_emitted_opening(owner, original_generated, &generated);
    }
    let mut generated_ranges = owner.map(|_| StylesProjectionScratch::new());
    let (generated_root, children) =
        defaults_source_children(&generated, None, generated_ranges.as_mut())?;
    if let (Some(observer), Some(failure)) = (
        styles.as_deref_mut(),
        generated_ranges.as_ref().and_then(|ranges| ranges.pending),
    ) && observer.layer.pending.is_none()
    {
        observer.layer.pending = Some(failure);
    }
    let generated_scope = word_prefixes_at(&generated_root, &[], None)?;
    let mut previous = std::collections::HashMap::new();
    if !before.get_ref().is_empty() {
        let raw_before = crate::text::raw_with_external_bindings(before.get_ref(), &bindings)?;
        let (before_root, before_children) = defaults_source_children(&raw_before, None, None)?;
        let before_scope = word_prefixes_at(&before_root, &[], None)?;
        for child in before_children {
            if let Some(name) = defaults_owned_child_name(&child, &before_scope)? {
                previous.insert(name, child);
            }
        }
    }
    let mut supplied = std::collections::HashMap::new();
    let mut order = Vec::new();
    let mut generated_indices = owner.map(|_| Vec::new());
    for (index, child) in children.iter().enumerate() {
        if let Some(name) = defaults_owned_child_name(child, &generated_scope)? {
            order.push(name.clone());
            supplied.insert(name, child.clone());
            if let (Some(indices), Some(observer)) =
                (generated_indices.as_mut(), styles.as_deref_mut())
            {
                if indices
                    .len()
                    .checked_add(1)
                    .and_then(|count| count.checked_mul(std::mem::size_of::<usize>()))
                    .is_none()
                {
                    observer.layer.invalid_coordinates();
                } else if indices.try_reserve(1).is_err() {
                    observer.layer.metadata_allocation_failed();
                } else {
                    indices.push(index);
                }
            }
        }
    }
    if let (Some(observer), Some(owner), Some(indices), Some(ranges)) = (
        styles.as_deref_mut(),
        owner,
        generated_indices.as_ref(),
        generated_ranges.as_ref(),
    ) && observer.layer.pending.is_none()
    {
        for row_index in 0..observer.layer.rows.len() {
            if !observer.layer.belongs_to(row_index, owner) {
                continue;
            }
            let Some(span) = observer.layer.rows[row_index].emitted.as_ref() else {
                continue;
            };
            if let Some(child_index) = ranges.pieces.iter().position(|piece| {
                span.start >= piece.original.start && span.end <= piece.original.end
            }) && let Some(ordinal) = indices.iter().position(|index| *index == child_index)
                && order.iter().rposition(|name| name == &order[ordinal]) != Some(ordinal)
            {
                // The old real supplier map selected a later raw peer.
                // Its QName cannot borrow this earlier typed producer.
                observer.layer.rows[row_index].selection = StylesSelection::Unproved;
            }
        }
    }
    let mut changed = previous
        .keys()
        .chain(supplied.keys())
        .filter(|name| previous.get(*name) != supplied.get(*name))
        .cloned()
        .collect::<Vec<_>>();
    changed.sort();
    changed.dedup();
    let mut selected = std::collections::HashMap::new();
    for (index, child) in source_children.iter().enumerate() {
        if let Some(name) = defaults_owned_child_name(child, &scope)? {
            selected.insert(name, index);
        }
    }
    let generated_bindings = namespace_bindings_at(&generated_root, &[])?;
    let end = std::str::from_utf8(root.name().as_ref())?.to_owned();
    let source_bindings =
        namespace_bindings_at(&root, &crate::numbering::namespace_bindings(&scope))?;
    writer.write_event(Event::Start(root))?;
    let mut inserted = std::collections::HashSet::new();
    for (index, child) in source_children.iter().enumerate() {
        let name = defaults_owned_child_name(child, &scope)?;
        if let Some(ref name) = name {
            let rank = order.iter().position(|value| value == name);
            for new_name in order
                .iter()
                .filter(|value| changed.contains(value) && !selected.contains_key(*value))
            {
                if !inserted.contains(new_name)
                    && rank.is_some_and(|rank| {
                        order.iter().position(|value| value == new_name).unwrap() < rank
                    })
                {
                    let produced = crate::text::raw_with_external_bindings(
                        &supplied[new_name],
                        &generated_bindings,
                    )?;
                    let copy_start = styles.as_ref().map(|observer| observer.position.get());
                    writer.get_mut().write_all(&produced)?;
                    styles_stage_generated_merge_piece(
                        styles.as_deref_mut(),
                        owner,
                        styles_merge_generated_range(
                            new_name,
                            &order,
                            generated_indices.as_deref(),
                            generated_ranges.as_ref(),
                        ),
                        &supplied[new_name],
                        &produced,
                        copy_start,
                    );
                    inserted.insert(new_name.clone());
                }
            }
            if local == b"pPr" && name == b"pBdr" && changed.contains(name) {
                if let Some(generated) = supplied.get(name) {
                    let selected_current = selected.get(name) == Some(&index);
                    let generated_border =
                        crate::text::raw_with_external_bindings(generated, &generated_bindings)?;
                    if crate::borders::CT_PBdr::from_source_xml(&generated_border)?
                        == crate::borders::CT_PBdr::default()
                    {
                        let child =
                            crate::text::raw_with_external_bindings(child, &source_bindings)?;
                        let produced =
                            crate::borders::CT_PBdr::merge_source(&child, &child, None, false)?;
                        let start = styles.as_ref().map(|observer| observer.position.get());
                        writer.get_mut().write_all(&produced)?;
                        if selected_current {
                            styles_stage_generated_merge_piece(
                                styles.as_deref_mut(),
                                owner,
                                styles_merge_generated_range(
                                    name,
                                    &order,
                                    generated_indices.as_deref(),
                                    generated_ranges.as_ref(),
                                ),
                                generated,
                                &produced,
                                start,
                            );
                        }
                        // Preserve the existing generated-coordinate staging
                        // before adding this completed merged-coordinate root.
                        styles_stage_selected_border_clear(
                            styles.as_deref_mut(),
                            owner,
                            selected_current,
                            &produced,
                            start,
                        );
                    } else {
                        let group =
                            if selected_current {
                                styles.as_ref().and_then(|observer| {
                                    let parent = owner?;
                                    observer.layer.rows.iter().enumerate().find_map(
                                        |(index, row)| {
                                            (row.family == StylesLayerFamily::Paragraph
                                                && row.slot == 8
                                                && row.parent == Some(parent)
                                                && row.selection == StylesSelection::Selected)
                                                .then_some((index, row.generation))
                                        },
                                    )
                                })
                            } else {
                                None
                            };
                        let frame = styles.as_deref_mut().zip(group).map(|(observer, group)| {
                            observer.layer.resume_emission_parent(Some(group))
                        });
                        let result = merge_style_border_source_observed(
                            child,
                            previous.get(name),
                            generated,
                            &scope,
                            selected_current,
                            None,
                            frame.as_ref().and(styles.as_deref_mut()),
                        );
                        let border = styles.as_ref().zip(result.as_ref().ok()).and_then(
                            |(observer, bytes)| {
                                observer.layer.emitted_property_owner(
                                    StylesLayerFamily::ParagraphBorders,
                                    bytes.len(),
                                )
                            },
                        );
                        if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), frame) {
                            observer.layer.parent = frame.previous_parent;
                            observer.layer.displacement = frame.previous_displacement;
                        }
                        let produced = result?;
                        let start = styles.as_ref().map(|observer| observer.position.get());
                        writer.get_mut().write_all(&produced)?;
                        if let (Some(observer), Some(border), Some(start)) =
                            (styles.as_deref_mut(), border, start)
                        {
                            observer.layer.stage_emitted_piece(
                                Some(border),
                                0..produced.len(),
                                start..observer.position.get(),
                                true,
                            );
                        }
                        if selected_current {
                            styles_stage_generated_merge_piece(
                                styles.as_deref_mut(),
                                owner,
                                styles_merge_generated_range(
                                    name,
                                    &order,
                                    generated_indices.as_deref(),
                                    generated_ranges.as_ref(),
                                ),
                                generated,
                                &produced,
                                start,
                            );
                        }
                    }
                } else {
                    // The real clear keeps only the old opaque source envelope.
                    let child = crate::text::raw_with_external_bindings(child, &source_bindings)?;
                    let produced =
                        crate::borders::CT_PBdr::merge_source(&child, &child, None, false)?;
                    let start = styles.as_ref().map(|observer| observer.position.get());
                    writer.get_mut().write_all(&produced)?;
                    styles_stage_selected_border_clear(
                        styles.as_deref_mut(),
                        owner,
                        selected.get(name) == Some(&index),
                        &produced,
                        start,
                    );
                }
                inserted.insert(name.clone());
                continue;
            }
            if changed.contains(name)
                && matches!(
                    name.as_slice(),
                    b"rFonts"
                        | b"sz"
                        | b"szCs"
                        | b"u"
                        | b"b"
                        | b"bCs"
                        | b"i"
                        | b"iCs"
                        | b"color"
                        | b"lang"
                        | b"spacing"
                        | b"ind"
                        | b"jc"
                        | b"keepNext"
                        | b"keepLines"
                        | b"pageBreakBefore"
                        | b"shd"
                        | b"caps"
                        | b"smallCaps"
                        | b"strike"
                        | b"dstrike"
                        | b"vanish"
                        | b"rtl"
                        | b"position"
                        | b"vertAlign"
                )
            {
                if !supplied.contains_key(name)
                    && !matches!(name.as_slice(), b"rFonts" | b"sz" | b"szCs")
                {
                    inserted.insert(name.clone());
                    continue;
                }
                let selected_current = selected.get(name) == Some(&index);
                let produced = merge_defaults_scalar_attributes(
                    child,
                    previous.get(name),
                    supplied.get(name),
                    &scope,
                    selected_current,
                )?;
                let copy_start = styles.as_ref().map(|observer| observer.position.get());
                writer.get_mut().write_all(&produced)?;
                if selected_current && let Some(generated_child) = supplied.get(name) {
                    styles_stage_generated_merge_piece(
                        styles.as_deref_mut(),
                        owner,
                        styles_merge_generated_range(
                            name,
                            &order,
                            generated_indices.as_deref(),
                            generated_ranges.as_ref(),
                        ),
                        generated_child,
                        &produced,
                        copy_start,
                    );
                }

                inserted.insert(name.clone());
                continue;
            }
            if changed.contains(name) && selected.get(name) == Some(&index) {
                if let Some(generated) = supplied.get(name) {
                    let produced =
                        crate::text::raw_with_external_bindings(generated, &generated_bindings)?;
                    let copy_start = styles.as_ref().map(|observer| observer.position.get());
                    writer.get_mut().write_all(&produced)?;
                    styles_stage_generated_merge_piece(
                        styles.as_deref_mut(),
                        owner,
                        styles_merge_generated_range(
                            name,
                            &order,
                            generated_indices.as_deref(),
                            generated_ranges.as_ref(),
                        ),
                        generated,
                        &produced,
                        copy_start,
                    );
                }
                inserted.insert(name.clone());
                continue;
            }
        }
        let copy_start = styles.as_ref().map(|observer| observer.position.get());
        writer.get_mut().write_all(child)?;
        if let (Some(observer), Some(start), Some(range)) = (
            styles.as_deref_mut(),
            copy_start,
            source_ranges
                .as_ref()
                .and_then(|ranges| ranges.pieces.get(index))
                .map(|piece| piece.original.clone()),
        ) {
            observer.layer.stage_reader_geometry_piece(
                owner,
                range,
                start..observer.position.get(),
            );
        }
    }
    for name in order
        .iter()
        .filter(|name| changed.contains(name) && !inserted.contains(*name))
    {
        let produced =
            crate::text::raw_with_external_bindings(&supplied[name], &generated_bindings)?;
        let copy_start = styles.as_ref().map(|observer| observer.position.get());
        writer.get_mut().write_all(&produced)?;
        styles_stage_generated_merge_piece(
            styles.as_deref_mut(),
            owner,
            styles_merge_generated_range(
                name,
                &order,
                generated_indices.as_deref(),
                generated_ranges.as_ref(),
            ),
            &supplied[name],
            &produced,
            copy_start,
        );
    }
    writer.write_event(Event::End(BytesEnd::new(end)))?;
    if let Some(observer) = styles {
        let end = observer.position.get();
        observer
            .layer
            .stage_emitted_piece(owner, 0..generated.len(), 0..end, false);
        observer.layer.finish_selected_merge(owner, 0..end);
    }
    Ok(())
}

fn merge_defaults_property_wrapper_observed(
    raw: &[u8],
    inherited: &[String],
    local: &[u8],
    generated: Option<&[u8]>,
    styles: Option<&mut StylesWriterObservation<'_>>,
) -> Result<Vec<u8>> {
    if let Some(observer) = styles {
        let position = std::cell::Cell::new(0);
        let mut writer = Writer::new(StylesWriteOutput {
            bytes: Vec::new(),
            position: &position,
        });
        let mut local_observer = StylesWriterObservation {
            position: &position,
            layer: &mut *observer.layer,
        };
        write_merged_defaults_wrapper(
            &mut writer,
            raw,
            inherited,
            local,
            generated,
            Some(&mut local_observer),
        )?;
        Ok(writer.into_inner().bytes)
    } else {
        let mut writer = Writer::new(Vec::new());
        write_merged_defaults_wrapper(&mut writer, raw, inherited, local, generated, None)?;
        Ok(writer.into_inner())
    }
}

// Actual current consumers are Vec<u8> and StylesWriteOutput, its counted Vec.
fn write_merged_defaults_wrapper<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    inherited: &[String],
    local: &[u8],
    generated: Option<&[u8]>,
    mut styles: Option<&mut StylesWriterObservation<'_>>,
) -> Result<()> {
    let (root, children) = defaults_source_children(raw, None, None)?;
    let scope = word_prefixes_at(&root, inherited, None)?;
    let mut selected = None;
    for (index, child) in children.iter().enumerate() {
        if let Some((start, _)) = defaults_optional_children(child)? {
            let scope = word_prefixes_at(&start, &scope, None)?;
            if is_word_element(start.name().as_ref(), local, &scope) {
                selected = Some(index);
            }
        }
    }
    let slot = if local == b"rPr" { 0 } else { 1 };
    let rank = if local == b"rPr" { 21 } else { 20 };
    let wrapper = styles.as_ref().and_then(|observer| {
        generated?;
        observer
            .layer
            .rows
            .iter()
            .enumerate()
            .find_map(|(index, row)| {
                (row.family == StylesLayerFamily::Defaults
                    && row.slot == slot
                    && row.parent.is_none())
                .then_some((index, row.generation))
            })
    });
    let alias = styles.as_ref().and_then(|observer| {
        observer
            .layer
            .rows
            .iter()
            .enumerate()
            .find_map(|(index, row)| {
                (wrapper.is_some()
                    && row.family == StylesLayerFamily::StyleProperty
                    && row.slot == rank
                    && row.parent == wrapper
                    && row.selection == StylesSelection::Selected)
                    .then_some((index, row.generation))
            })
    });
    let previous_parent = styles.as_ref().map(|observer| observer.layer.parent);
    if let Some(observer) = styles.as_deref_mut() {
        observer.layer.parent = alias;
    }
    let end = std::str::from_utf8(root.name().as_ref())?.to_owned();
    writer.write_event(Event::Start(root))?;
    for (index, child) in children.iter().enumerate() {
        if Some(index) == selected {
            if let Some(generated) = generated {
                let produced = merge_defaults_property_root_observed(
                    child,
                    generated,
                    &scope,
                    local,
                    styles.as_deref_mut(),
                )?;
                let start = styles.as_ref().map(|observer| observer.position.get());
                writer.get_mut().write_all(&produced)?;
                styles_complete_default_property(
                    styles.as_deref_mut(),
                    alias,
                    start,
                    produced.len(),
                );
            }
        } else {
            writer.get_mut().write_all(child)?;
        }
    }
    if selected.is_none()
        && let Some(generated) = generated
    {
        let produced = crate::text::raw_with_external_bindings(
            generated,
            &[("w".to_owned(), W_NS.to_owned())],
        )?;
        if let Some(observer) = styles.as_deref_mut() {
            observer
                .layer
                .rebase_emitted_opening(alias, generated, &produced);
        }
        let start = styles.as_ref().map(|observer| observer.position.get());
        writer.get_mut().write_all(&produced)?;
        styles_complete_default_property(styles.as_deref_mut(), alias, start, produced.len());
    }
    writer.write_event(Event::End(BytesEnd::new(end)))?;
    if let Some(observer) = styles {
        if let Some(wrapper) = wrapper {
            observer.layer.rows[wrapper.0].selection = StylesSelection::Selected;
            observer.layer.rows[wrapper.0].emitted = Some(0..observer.position.get());
        }
        observer.layer.parent = previous_parent.flatten();
    }
    Ok(())
}

fn styles_complete_default_property(
    styles: Option<&mut StylesWriterObservation<'_>>,
    alias: Option<(usize, usize)>,
    start: Option<usize>,
    length: usize,
) {
    let (Some(observer), Some(alias), Some(start)) = (styles, alias, start) else {
        return;
    };
    // The alias is the actual selected wrapper property, not an inferred child.
    observer.layer.rows[alias.0].emitted = Some(0..length);
    let end = observer.position.get();
    observer
        .layer
        .stage_emitted_piece(Some(alias), 0..length, start..end, true);
    observer
        .layer
        .finish_selected_merge(Some(alias), start..end);
}

fn merge_defaults_source_observed(
    raw: &[u8],
    run: Option<&[u8]>,
    paragraph: Option<&[u8]>,
    run_changed: bool,
    paragraph_changed: bool,
    styles: Option<&mut StylesWriterObservation<'_>>,
) -> Result<Vec<u8>> {
    if let Some(observer) = styles {
        let position = std::cell::Cell::new(0);
        let mut writer = Writer::new(StylesWriteOutput {
            bytes: Vec::new(),
            position: &position,
        });
        let mut local_observer = StylesWriterObservation {
            position: &position,
            layer: &mut *observer.layer,
        };
        write_merged_defaults_source(
            &mut writer,
            raw,
            run,
            paragraph,
            run_changed,
            paragraph_changed,
            Some(&mut local_observer),
        )?;
        Ok(writer.into_inner().bytes)
    } else {
        let mut writer = Writer::new(Vec::new());
        write_merged_defaults_source(
            &mut writer,
            raw,
            run,
            paragraph,
            run_changed,
            paragraph_changed,
            None,
        )?;
        Ok(writer.into_inner())
    }
}

// Actual current consumers are Vec<u8> and StylesWriteOutput, its counted Vec.
fn write_merged_defaults_source<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    run: Option<&[u8]>,
    paragraph: Option<&[u8]>,
    run_changed: bool,
    paragraph_changed: bool,
    mut styles: Option<&mut StylesWriterObservation<'_>>,
) -> Result<()> {
    let mut ranges = styles.as_ref().map(|_| StylesProjectionScratch::new());
    let (root, children) = defaults_source_children(raw, None, ranges.as_mut())?;
    if let (Some(observer), Some(failure)) = (
        styles.as_deref_mut(),
        ranges.as_ref().and_then(|ranges| ranges.pending),
    ) && observer.layer.pending.is_none()
    {
        observer.layer.pending = Some(failure);
    }
    let scope = word_prefixes_at(&root, &[], None)?;
    let mut run_slot = None;
    let mut paragraph_slot = None;
    for (index, child) in children.iter().enumerate() {
        if let Some((start, _)) = defaults_optional_children(child)? {
            let child_scope = word_prefixes_at(&start, &scope, None)?;
            if is_word_element(start.name().as_ref(), b"rPrDefault", &child_scope) {
                run_slot = Some(index);
            }
            if is_word_element(start.name().as_ref(), b"pPrDefault", &child_scope) {
                paragraph_slot = Some(index);
            }
        }
    }
    let end = std::str::from_utf8(root.name().as_ref())?.to_owned();
    writer.write_event(Event::Start(root))?;
    if run_slot.is_none()
        && let Some(run) = run
    {
        let produced = merge_defaults_property_wrapper_observed(b"<w:rPrDefault xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/>", &scope, b"rPr", Some(run), styles.as_deref_mut())?;
        let start = styles.as_ref().map(|observer| observer.position.get());
        writer.get_mut().write_all(&produced)?;
        styles_complete_default_wrapper(styles.as_deref_mut(), 0, start, produced.len(), None);
    }
    for (index, child) in children.iter().enumerate() {
        let changed_slot = if Some(index) == run_slot && run_changed {
            Some((0, b"rPr".as_slice(), run))
        } else if Some(index) == paragraph_slot && paragraph_changed {
            Some((1, b"pPr".as_slice(), paragraph))
        } else {
            None
        };
        if let Some((slot, local, generated)) = changed_slot {
            let produced = merge_defaults_property_wrapper_observed(
                child,
                &scope,
                local,
                generated,
                styles.as_deref_mut(),
            )?;
            let start = styles.as_ref().map(|observer| observer.position.get());
            writer.get_mut().write_all(&produced)?;
            if generated.is_some() {
                styles_complete_default_wrapper(
                    styles.as_deref_mut(),
                    slot,
                    start,
                    produced.len(),
                    None,
                );
            }
        } else {
            let start = styles.as_ref().map(|observer| observer.position.get());
            writer.get_mut().write_all(child)?;
            let selected_slot = if Some(index) == run_slot && !run_changed {
                Some(0)
            } else if Some(index) == paragraph_slot && !paragraph_changed {
                Some(1)
            } else {
                None
            };
            if let Some(slot) = selected_slot {
                let source = ranges
                    .as_ref()
                    .and_then(|ranges| ranges.pieces.get(index))
                    .map(|piece| piece.original.clone());
                styles_complete_default_wrapper(
                    styles.as_deref_mut(),
                    slot,
                    start,
                    child.len(),
                    source,
                );
            }
        }
    }
    if paragraph_slot.is_none()
        && let Some(paragraph) = paragraph
    {
        let produced = merge_defaults_property_wrapper_observed(b"<w:pPrDefault xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/>", &scope, b"pPr", Some(paragraph), styles.as_deref_mut())?;
        let start = styles.as_ref().map(|observer| observer.position.get());
        writer.get_mut().write_all(&produced)?;
        styles_complete_default_wrapper(styles, 1, start, produced.len(), None);
    }
    writer.write_event(Event::End(BytesEnd::new(end)))?;
    Ok(())
}

fn styles_complete_default_wrapper(
    styles: Option<&mut StylesWriterObservation<'_>>,
    slot: u8,
    start: Option<usize>,
    length: usize,
    source: Option<std::ops::Range<usize>>,
) {
    let (Some(observer), Some(start)) = (styles, start) else {
        return;
    };
    let owner = observer
        .layer
        .rows
        .iter()
        .enumerate()
        .find_map(|(index, row)| {
            (row.family == StylesLayerFamily::Defaults
                && row.slot == slot
                && row.parent.is_none()
                && row.selection == StylesSelection::Selected)
                .then_some((index, row.generation))
        });
    if let Some(input) = source {
        observer
            .layer
            .stage_reader_geometry_piece(owner, input, start..observer.position.get());
    } else {
        observer
            .layer
            .stage_emitted_piece(owner, 0..length, start..observer.position.get(), true);
    }
    observer
        .layer
        .finish_selected_merge(owner, start..observer.position.get());
}

/// `CT_Styles` — The styles part (word/styles.xml).
#[derive(Debug, Clone, PartialEq)]
#[allow(non_snake_case)]
pub struct CT_Styles {
    pub doc_defaults: Option<CT_DocDefaults>,
    pub styles: Vec<CT_Style>,
    /// Root children the model does not read, such as `w:latentStyles`.
    /// They stay in source order and are written after `w:docDefaults` and
    /// before the first `w:style`.
    pub extra_xml: Vec<Vec<u8>>,
}

#[allow(non_snake_case)]
impl CT_Styles {
    pub fn new() -> Self {
        CT_Styles {
            doc_defaults: None,
            styles: Vec::new(),
            extra_xml: Vec::new(),
        }
    }

    /// Parse from XML bytes (the content of word/styles.xml).
    pub fn from_xml(xml: &[u8]) -> Result<Self> {
        #[cfg(debug_assertions)]
        let observation_row = 2;
        #[cfg(debug_assertions)]
        let observation = crate::document::enter_word_part_parse(observation_row, xml.len());
        let result = (|| {
            let mut reader = Reader::from_reader(xml);
            reader.config_mut().trim_text(true);

            let mut doc_defaults = None;
            let mut styles = Vec::new();
            let mut extra_xml = Vec::new();
            let mut buf = Vec::new();
            let mut word_prefixes = Vec::new();
            let mut namespace_bindings = Vec::new();

            loop {
                match reader.read_event_into(&mut buf) {
                    Ok(Event::Start(ref e)) => {
                        let name = e.name();
                        let prefixes = word_prefixes_at(e, &word_prefixes, None)?;
                        if is_word_element(name.as_ref(), b"docDefaults", &prefixes) {
                            let bindings = namespace_bindings_at(e, &namespace_bindings)?;
                            reader.config_mut().trim_text(false);
                            let captured = capture_element(&mut reader, e)?;
                            reader.config_mut().trim_text(true);
                            let raw =
                                crate::text::raw_with_external_bindings(&captured, &bindings)?;
                            doc_defaults =
                                Some(CT_DocDefaults::from_source_xml(&raw, &prefixes, None)?);
                        } else if is_word_element(name.as_ref(), b"style", &prefixes) {
                            let bindings = namespace_bindings_at(e, &namespace_bindings)?;
                            styles.push(CT_Style::from_xml_with_prefixes(
                                &mut reader,
                                e,
                                &prefixes,
                                &bindings,
                                None,
                            )?);
                        } else if is_word_element(name.as_ref(), b"styles", &prefixes) {
                            // Root element, continue
                            word_prefixes = prefixes.into_owned();
                            namespace_bindings = namespace_bindings_at(e, &namespace_bindings)?;
                        } else {
                            let bindings = namespace_bindings_at(e, &namespace_bindings)?;
                            reader.config_mut().trim_text(false);
                            let captured = capture_element(&mut reader, e)?;
                            reader.config_mut().trim_text(true);
                            extra_xml.push(make_style_raw_self_contained(&captured, &bindings)?);
                        }
                    }
                    Ok(Event::Empty(ref e)) => {
                        let prefixes = word_prefixes_at(e, &word_prefixes, None)?;
                        let bindings = namespace_bindings_at(e, &namespace_bindings)?;
                        if is_word_element(e.name().as_ref(), b"docDefaults", &prefixes) {
                            let raw = crate::text::raw_with_external_bindings(
                                &capture_empty_element(e)?,
                                &bindings,
                            )?;
                            doc_defaults =
                                Some(CT_DocDefaults::from_source_xml(&raw, &prefixes, None)?);
                        } else if is_word_element(e.name().as_ref(), b"style", &prefixes) {
                            let owned = e.to_owned();
                            let mut empty = Reader::from_reader(&[] as &[u8]);
                            styles.push(CT_Style::from_xml_with_prefixes(
                                &mut empty, &owned, &prefixes, &bindings, None,
                            )?);
                        } else if !is_word_element(e.name().as_ref(), b"styles", &prefixes) {
                            extra_xml.push(make_style_raw_self_contained(
                                &capture_empty_element(e)?,
                                &bindings,
                            )?);
                        }
                    }
                    Ok(Event::Eof) => break,
                    Err(e) => return Err(e.into()),
                    _ => {}
                }
                buf.clear();
            }

            Ok(CT_Styles {
                doc_defaults,
                styles,
                extra_xml,
            })
        })();
        #[cfg(debug_assertions)]
        crate::document::leave_word_part_parse(observation_row, observation, result.is_ok());
        result
    }

    /// Serialize to XML bytes.
    pub fn to_xml(&self) -> Result<Vec<u8>> {
        let plan = self.full_publication_plan()?;
        let (mut xml, ranges) = plan.into_namespace_plan(None);
        compact_styles_namespaces(&mut xml, &ranges?)?;
        Ok(xml)
    }

    /// Run the conservative writer while recording its actual unit geometry.
    ///
    /// The outer error is exclusively the existing writer result. New
    /// observation failures remain pending until the consuming planning stage.
    pub fn full_publication_plan(&self) -> Result<StylesPublicationPlan> {
        let position = std::cell::Cell::new(0);
        let mut writer = Writer::new(StylesWriteOutput {
            bytes: Vec::new(),
            position: &position,
        });
        let mut plan = StylesPublicationPlan {
            xml: Vec::new(),
            units: Vec::new(),
            roots: Vec::new(),
            pending: None,
        };

        writer.write_event(Event::Decl(BytesDecl::new(
            "1.0",
            Some("UTF-8"),
            Some("yes"),
        )))?;

        let mut styles_start = BytesStart::new("w:styles");
        styles_start.push_attribute(("xmlns:w", W_NS));
        styles_start.push_attribute((
            "xmlns:r",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        ));
        let _binding_scope = crate::text::emitted_root_binding_scope(&styles_start, 0, false)?;
        writer.write_event(Event::Start(styles_start.borrow()))?;

        if let Some(ref defaults) = self.doc_defaults {
            let start = position.get();
            let mut layer = StylesLayerObservation::new();
            let mut observation = StylesWriterObservation {
                position: &position,
                layer: &mut layer,
            };
            defaults.write_xml_with_styles(&mut writer, Some(&mut observation))?;
            plan.record_emission(layer, start, position.get());
            plan.record_unit(StylesUnitKind::Defaults, start, position.get());
        }

        for raw in &self.extra_xml {
            std::io::Write::write_all(writer.get_mut(), raw)?;
        }

        for style in &self.styles {
            let start = position.get();
            let mut layer = StylesLayerObservation::new();
            let mut observation = StylesWriterObservation {
                position: &position,
                layer: &mut layer,
            };
            style.write_xml_with_styles(
                &mut writer,
                Some(&mut observation),
                Some(&styles_start),
            )?;
            plan.record_emission(layer, start, position.get());
            plan.record_unit(StylesUnitKind::Style, start, position.get());
        }

        writer.write_event(Event::End(BytesEnd::new("w:styles")))?;

        plan.xml = writer.into_inner().bytes;
        Ok(plan)
    }

    /// Find a style by its ID.
    pub fn get_by_id(&self, style_id: &str) -> Option<&CT_Style> {
        self.styles.iter().find(|s| s.style_id == style_id)
    }

    /// Find the default style for a given type.
    pub fn get_default(&self, style_type: StyleType) -> Option<&CT_Style> {
        self.styles
            .iter()
            .find(|s| s.style_type == style_type && s.is_default)
    }

    /// Create a minimal default styles part for a new document.
    pub fn new_default() -> Self {
        use crate::units::HalfPoint;

        let normal = CT_Style {
            style_id: "Normal".to_string(),
            style_type: StyleType::Paragraph,
            name: Some("Normal".to_string()),
            based_on: None,
            next_style: None,
            linked_style: None,
            auto_redefine: None,
            hidden: None,
            ui_priority: None,
            semi_hidden: None,
            unhide_when_used: None,
            quick_format: None,
            locked: None,
            is_default: true,
            ppr: None,
            rpr: None,
            table_properties: None,
            table_properties_original: None,
            table_properties_xml: None,
            table_row_properties: None,
            table_cell_properties: None,
            conditional_table_styles: Vec::new(),
            extra_attributes: Vec::new(),
            modeled_xml: Vec::new(),
            extra_xml: Vec::new(),
        };

        let heading1 = CT_Style {
            style_id: "Heading1".to_string(),
            style_type: StyleType::Paragraph,
            name: Some("heading 1".to_string()),
            based_on: Some("Normal".to_string()),
            next_style: Some("Normal".to_string()),
            linked_style: None,
            auto_redefine: None,
            hidden: None,
            ui_priority: None,
            semi_hidden: None,
            unhide_when_used: None,
            quick_format: None,
            locked: None,
            is_default: false,
            ppr: Some(CT_PPr {
                keep_next: Some(true),
                keep_lines: Some(true),
                space_before: Some(crate::units::Twips(240)),
                space_after: Some(crate::units::Twips(0)),
                ..Default::default()
            }),
            rpr: Some(CT_RPr {
                sz: Some(HalfPoint(32)),
                sz_cs: Some(HalfPoint(32)),
                bold: Some(true),
                bold_cs: Some(true),
                color: Some("2F5496".to_string()),
                ..Default::default()
            }),
            table_properties: None,
            table_properties_original: None,
            table_properties_xml: None,
            table_row_properties: None,
            table_cell_properties: None,
            conditional_table_styles: Vec::new(),
            extra_attributes: Vec::new(),
            modeled_xml: Vec::new(),
            extra_xml: Vec::new(),
        };

        let doc_defaults = CT_DocDefaults {
            source_xml: None,
            rpr: Some(CT_RPr {
                font_ascii: Some("Calibri".to_string()),
                font_hansi: Some("Calibri".to_string()),
                font_east_asia: Some("Calibri".to_string()),
                font_cs: Some("Times New Roman".to_string()),
                sz: Some(HalfPoint(22)),
                sz_cs: Some(HalfPoint(22)),
                ..Default::default()
            }),
            ppr: Some(CT_PPr {
                space_after: Some(crate::units::Twips(160)),
                line_spacing: Some(crate::units::Twips(259)),
                line_rule: Some("auto".to_string()),
                ..Default::default()
            }),
        };

        CT_Styles {
            doc_defaults: Some(doc_defaults),
            styles: vec![normal, heading1],
            extra_xml: Vec::new(),
        }
    }
}

impl Default for CT_Styles {
    fn default() -> Self {
        Self::new()
    }
}

fn style_child_rank(name: &[u8], word_prefixes: &[String]) -> u8 {
    let local = name.rsplit(|byte| *byte == b':').next().unwrap_or(name);
    if !is_word_element(name, local, word_prefixes) {
        return 26;
    }
    match local {
        b"name" => 0,
        b"aliases" => 1,
        b"basedOn" => 2,
        b"next" => 3,
        b"link" => 4,
        b"autoRedefine" => 5,
        b"hidden" => 6,
        b"uiPriority" => 7,
        b"semiHidden" => 8,
        b"unhideWhenUsed" => 9,
        b"qFormat" => 10,
        b"locked" => 11,
        b"personal" => 12,
        b"personalCompose" => 13,
        b"personalReply" => 14,
        b"rsid" => 19,
        b"pPr" => 20,
        b"rPr" => 21,
        b"tblPr" => 22,
        b"trPr" => 23,
        b"tcPr" => 24,
        b"tblStylePr" => 25,
        _ => 26,
    }
}

fn style_scalar_rank(name: &[u8], word_prefixes: &[String]) -> Option<u8> {
    let rank = style_child_rank(name, word_prefixes);
    matches!(rank, 0 | 2..=11).then_some(rank)
}

fn style_scalar_empty_requires_snapshot(element: &BytesStart<'_>, rank: u8) -> Result<bool> {
    let canonical_name: &[u8] = match rank {
        0 => b"w:name",
        2 => b"w:basedOn",
        3 => b"w:next",
        4 => b"w:link",
        5 => b"w:autoRedefine",
        6 => b"w:hidden",
        7 => b"w:uiPriority",
        8 => b"w:semiHidden",
        9 => b"w:unhideWhenUsed",
        10 => b"w:qFormat",
        11 => b"w:locked",
        _ => unreachable!("style scalar rank"),
    };
    if element.name().as_ref() != canonical_name {
        return Ok(true);
    }

    for attribute in element.attributes() {
        if attribute?.key.as_ref() != b"w:val" {
            return Ok(true);
        }
    }
    Ok(false)
}

#[allow(clippy::too_many_arguments)]
fn apply_style_scalar(
    rank: u8,
    string_value: Option<String>,
    toggle_value: Option<bool>,
    priority_value: Option<u32>,
    name: &mut Option<String>,
    based_on: &mut Option<String>,
    next_style: &mut Option<String>,
    linked_style: &mut Option<String>,
    auto_redefine: &mut Option<bool>,
    hidden: &mut Option<bool>,
    ui_priority: &mut Option<u32>,
    semi_hidden: &mut Option<bool>,
    unhide_when_used: &mut Option<bool>,
    quick_format: &mut Option<bool>,
    locked: &mut Option<bool>,
) {
    match rank {
        0 => *name = string_value,
        2 => *based_on = string_value,
        3 => *next_style = string_value,
        4 => *linked_style = string_value,
        5 => *auto_redefine = toggle_value,
        6 => *hidden = toggle_value,
        7 => *ui_priority = priority_value,
        8 => *semi_hidden = toggle_value,
        9 => *unhide_when_used = toggle_value,
        10 => *quick_format = toggle_value,
        11 => *locked = toggle_value,
        _ => unreachable!("style scalar rank"),
    }
}

fn write_style_extras<W: std::io::Write>(
    writer: &mut Writer<W>,
    extras: &[&(u8, Vec<u8>)],
    index: &mut usize,
    before_rank: u8,
) -> Result<()> {
    while let Some((rank, raw)) = extras.get(*index).copied() {
        if *rank >= before_rank {
            break;
        }
        writer.get_mut().write_all(raw)?;
        *index += 1;
    }
    Ok(())
}

fn namespace_bindings_at(
    element: &BytesStart,
    inherited: &[(String, String)],
) -> Result<Vec<(String, String)>> {
    let mut bindings = inherited.to_vec();
    for attribute in element.attributes() {
        let attribute = attribute?;
        let key = attribute.key.as_ref();
        let prefix = if key == b"xmlns" {
            Some(String::new())
        } else {
            key.strip_prefix(b"xmlns:")
                .map(|prefix| String::from_utf8_lossy(prefix).into_owned())
        };
        let Some(prefix) = prefix else {
            continue;
        };
        let uri = std::str::from_utf8(&attribute.value)?.to_owned();
        if let Some(binding) = bindings
            .iter_mut()
            .find(|(candidate, _)| candidate == &prefix)
        {
            binding.1 = uri;
        } else {
            bindings.push((prefix, uri));
        }
    }
    Ok(bindings)
}

fn reject_conflicting_style_prefixes(element: &BytesStart<'_>) -> Result<()> {
    for attribute in element.attributes() {
        let attribute = attribute?;
        let expected = match attribute.key.as_ref() {
            b"xmlns:w" => Some(W_NS),
            b"xmlns:r" => {
                Some("http://schemas.openxmlformats.org/officeDocument/2006/relationships")
            }
            _ => None,
        };
        let Some(expected) = expected else {
            continue;
        };
        let value = std::str::from_utf8(&attribute.value)?;
        if !oxml_core::xml::is_same_ooxml_namespace_str(value, expected) {
            return Err(OxmlError::InvalidValue(format!(
                "{} conflicts with the fixed style writer namespace",
                String::from_utf8_lossy(attribute.key.as_ref())
            )));
        }
    }
    Ok(())
}

fn raw_style_attributes(
    element: &BytesStart<'_>,
    modeled: &[&[u8]],
    word_prefixes: &[String],
    namespace_bindings: &[(String, String)],
) -> Result<Vec<(String, String)>> {
    let mut attributes = Vec::new();
    for attribute in element.attributes() {
        let attribute = attribute?;
        let key = attribute.key.as_ref();
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder())?
            .into_owned();
        let canonical_namespace = (key == b"xmlns:w"
            && oxml_core::xml::is_same_ooxml_namespace_str(&value, W_NS))
            || (key == b"xmlns:r"
                && oxml_core::xml::is_same_ooxml_namespace_str(
                    &value,
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                ));
        if !canonical_namespace
            && !modeled
                .iter()
                .any(|local| is_word_attribute(key, local, word_prefixes))
        {
            attributes.push((std::str::from_utf8(key)?.to_owned(), value));
        }
    }
    if !attributes.is_empty() {
        for (prefix, namespace) in namespace_bindings {
            if prefix.is_empty()
                || (prefix == "w" && oxml_core::xml::is_same_ooxml_namespace_str(namespace, W_NS))
                || (prefix == "r"
                    && oxml_core::xml::is_same_ooxml_namespace_str(
                        namespace,
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                    ))
            {
                continue;
            }
            let declaration = format!("xmlns:{prefix}");
            if !attributes.iter().any(|(name, _)| name == &declaration) {
                attributes.push((declaration, namespace.clone()));
            }
        }
    }
    Ok(attributes)
}

fn reject_conflicting_style_bindings(bindings: &[(String, String)]) -> Result<()> {
    for (prefix, namespace) in bindings {
        let expected = match prefix.as_str() {
            "w" => Some(W_NS),
            "r" => Some("http://schemas.openxmlformats.org/officeDocument/2006/relationships"),
            _ => None,
        };
        if expected.is_some_and(|expected| {
            !oxml_core::xml::is_same_ooxml_namespace_str(namespace, expected)
        }) {
            return Err(OxmlError::InvalidValue(format!(
                "xmlns:{prefix} conflicts with the fixed style writer namespace"
            )));
        }
    }
    Ok(())
}

fn push_style_attributes(element: &mut BytesStart<'_>, attributes: &[(String, String)]) {
    for (name, value) in attributes {
        push_attribute_value(element, name.as_str(), value.as_str());
    }
}

fn make_style_raw_self_contained(
    raw: &[u8],
    namespace_bindings: &[(String, String)],
) -> Result<Vec<u8>> {
    let external_bindings = namespace_bindings
        .iter()
        .filter(|(prefix, namespace)| {
            !((prefix == "w" && oxml_core::xml::is_same_ooxml_namespace_str(namespace, W_NS))
                || (prefix == "r"
                    && oxml_core::xml::is_same_ooxml_namespace_str(
                        namespace,
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                    )))
        })
        .cloned()
        .collect::<Vec<_>>();
    crate::text::raw_with_external_bindings(raw, &external_bindings)
}

fn parse_style_table_properties_observed(
    raw: &[u8],
    word_prefixes: &[String],
    mut styles: Option<&mut StylesLayerObservation>,
    mut completed: Option<&mut Option<std::ops::Range<usize>>>,
) -> Result<CT_TblPr> {
    let strict = completed.is_some();
    #[cfg(test)]
    if strict && let Some(styles) = styles.as_deref_mut() {
        styles.cached_table_reads = styles
            .cached_table_reads
            .checked_add(1)
            .expect("cached-table test read count overflow");
    }
    let mut reader = Reader::from_reader(raw);
    let mut buf = Vec::new();
    loop {
        let start_position = (styles.is_some() || strict)
            .then(|| usize::try_from(reader.buffer_position()).ok())
            .flatten();
        match reader.read_event_into(&mut buf)? {
            Event::Start(ref start)
                if strict || is_word_element(start.name().as_ref(), b"tblPr", word_prefixes) =>
            {
                let prefixes = word_prefixes_at(start, word_prefixes, None)?;
                if strict
                    && (oxml_core::xml::validate_xml_qname(start.name().as_ref()).is_err()
                        || !is_word_element(start.name().as_ref(), b"tblPr", &prefixes))
                {
                    return Err(OxmlError::InvalidValue(
                        "cached style table root is not Word tblPr".into(),
                    ));
                }
                let frame = styles.as_deref_mut().and_then(|observation| {
                    start_position.map(|start| {
                        observation.begin_property(
                            StylesLayerFamily::Table,
                            u8::MAX,
                            0,
                            start..start.saturating_add(1),
                            false,
                        )
                    })
                });
                let name = start.name();
                let mut actual_end = None;
                let sink = if strict {
                    Some((name.as_ref(), &mut actual_end))
                } else {
                    None
                };
                let model = CT_TblPr::from_xml_with_styles_observation(
                    &mut reader,
                    &prefixes,
                    &[],
                    styles.as_deref_mut(),
                    sink,
                );
                if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame) {
                    observation.finish_property(
                        frame,
                        usize::try_from(reader.buffer_position()).ok(),
                        model.is_ok(),
                        false,
                    );
                }
                if !strict {
                    return model;
                }
                let model = model?;
                let range = start_position
                    .zip(actual_end)
                    .filter(|(start, end)| start < end)
                    .map(|(start, end)| start..end)
                    .ok_or_else(|| {
                        OxmlError::InvalidValue("cached style table is incomplete".into())
                    })?;
                buf.clear();
                read_cached_table_tail(&mut reader, &mut buf)?;
                if let Some(completed) = completed.as_deref_mut() {
                    *completed = Some(range);
                }
                return Ok(model);
            }
            Event::Empty(ref start) if strict => {
                let prefixes = word_prefixes_at(start, word_prefixes, None)?;
                if oxml_core::xml::validate_xml_qname(start.name().as_ref()).is_err()
                    || !is_word_element(start.name().as_ref(), b"tblPr", &prefixes)
                {
                    return Err(OxmlError::InvalidValue(
                        "cached empty style table root is not Word tblPr".into(),
                    ));
                }
                let end = usize::try_from(reader.buffer_position()).ok();
                let range = start_position
                    .zip(end)
                    .filter(|(start, end)| start < end)
                    .map(|(start, end)| start..end)
                    .ok_or_else(|| {
                        OxmlError::InvalidValue("cached empty table range is invalid".into())
                    })?;
                if let Some(observation) = styles.as_deref_mut() {
                    observation.assigned(
                        StylesLayerFamily::Table,
                        u8::MAX,
                        0,
                        None,
                        range.clone(),
                        StylesSelection::Selected,
                    );
                }
                buf.clear();
                read_cached_table_tail(&mut reader, &mut buf)?;
                if let Some(completed) = completed.as_deref_mut() {
                    *completed = Some(range);
                }
                return Ok(CT_TblPr::default());
            }
            Event::Text(ref text)
                if strict
                    && text
                        .as_ref()
                        .iter()
                        .all(|byte| matches!(*byte, b' ' | b'\t' | b'\r' | b'\n')) => {}
            Event::Comment(_) | Event::PI(_) if strict => {}
            Event::Eof if strict => {
                return Err(OxmlError::InvalidValue(
                    "cached style table root missing".into(),
                ));
            }
            Event::Eof => return Ok(CT_TblPr::default()),
            _ if strict => {
                return Err(OxmlError::InvalidValue(
                    "cached style table has leading payload".into(),
                ));
            }
            _ => {}
        }
        buf.clear();
    }
}

// Both actual cached root forms consume the SAME Reader through their tail.
fn read_cached_table_tail(reader: &mut Reader<&[u8]>, buf: &mut Vec<u8>) -> Result<()> {
    loop {
        match reader.read_event_into(buf)? {
            Event::Text(ref text)
                if text
                    .as_ref()
                    .iter()
                    .all(|byte| matches!(*byte, b' ' | b'\t' | b'\r' | b'\n')) => {}
            Event::Comment(_) | Event::PI(_) => {}
            Event::Eof => return Ok(()),
            _ => {
                return Err(OxmlError::InvalidValue(
                    "cached style table has trailing payload".into(),
                ));
            }
        }
        buf.clear();
    }
}

fn observe_cached_style_table_copy(
    raw: &[u8],
    current: &CT_TblPr,
    headers: (&BytesStart<'_>, &BytesStart<'_>),
    copied: (usize, usize),
    styles: &mut StylesLayerObservation,
) {
    if raw.is_empty() || styles.pending.is_some() || styles.vetoed {
        return;
    }
    if copied.0.checked_add(raw.len()) != Some(copied.1) {
        styles.invalid_coordinates();
        return;
    }
    let frame = styles.begin_property(StylesLayerFamily::StyleProperty, 22, 0, 0..raw.len(), true);
    let owner = frame.index;
    let mut completed = None;
    let qualification = (|| {
        let publication_prefixes = word_prefixes_at(headers.0, &[], None)?;
        let style_prefixes = word_prefixes_at(headers.1, &publication_prefixes, None)?;
        let parsed = parse_style_table_properties_observed(
            raw,
            &style_prefixes,
            Some(&mut *styles),
            Some(&mut completed),
        )?;
        #[cfg(test)]
        {
            styles.cached_table_live_models += 1;
            styles.cached_table_peak_models = styles
                .cached_table_peak_models
                .max(styles.cached_table_live_models);
        }
        let matches = styles_projection_tbl_pr(Some(&parsed), Some(current));
        // No parsed table model or context survives this producer invocation.
        drop(parsed);
        #[cfg(test)]
        {
            styles.cached_table_live_models -= 1;
        }
        Ok::<bool, OxmlError>(matches)
    })();
    let qualified = match qualification {
        Ok(qualified) => qualified && completed.is_some(),
        Err(OxmlError::Io(error)) => {
            if styles.pending.is_none() {
                styles.pending = Some(StylesPlanFailure::ReaderIo(error.kind()));
            }
            false
        }
        Err(_) => false,
    } && styles.pending.is_none()
        && !styles.vetoed;
    if qualified {
        if let (Some(owner), Some(range)) = (owner, completed) {
            styles.rows[owner].source.start = range.start;
            styles.finish_property(frame, Some(range.end), true, false);
            styles.stage_copied_property(owner, raw.len(), copied.0);
            styles.complete_copied_bytes(copied.0, raw.len(), copied.1);
        } else {
            styles.finish_property(frame, Some(raw.len()), false, false);
        }
    } else {
        styles.finish_property(frame, Some(raw.len()), false, false);
        if let Some(owner) = owner {
            styles.retire_descendants(owner, styles.rows[owner].generation);
            styles.rows[owner].selection = StylesSelection::Unproved;
        }
    }
}

fn explicit_style_element_has_only_trivia(raw: &[u8]) -> Result<bool> {
    let mut reader = Reader::from_reader(raw);
    let mut inside = false;
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Start(_) if !inside => inside = true,
            Event::End(_) if inside => return Ok(true),
            Event::Text(text) if inside && text.as_ref().iter().all(u8::is_ascii_whitespace) => {}
            Event::Comment(_) | Event::PI(_) if inside => {}
            Event::Eof => return Ok(false),
            _ if inside => return Ok(false),
            _ => {}
        }
        buf.clear();
    }
}

/// The five typed property layers a `w:tblStylePr` region carries.
#[derive(Default)]
struct ConditionalStyleLayers {
    paragraph_properties: Option<CT_PPr>,
    run_properties: Option<Box<CT_RPr>>,
    table_properties: Option<CT_TblPr>,
    row_properties: Option<Box<CT_TrPr>>,
    cell_properties: Option<CT_TcPr>,
}

fn parse_conditional_style_properties_observed(
    raw: &[u8],
    word_prefixes: &[String],
    mut styles: Option<&mut StylesLayerObservation>,
) -> Result<ConditionalStyleLayers> {
    let mut reader = Reader::from_reader(raw);
    let mut layers = ConditionalStyleLayers::default();
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut ordinal = 0usize;
    loop {
        let event_start = usize::try_from(reader.buffer_position()).ok();
        let current = ordinal;
        if let Some(observation) = styles.as_deref_mut() {
            if let Some(next) = ordinal.checked_add(1) {
                ordinal = next;
            } else {
                observation.invalid_coordinates();
            }
        }
        match reader.read_event_into(&mut buf)? {
            Event::Start(ref start) => {
                depth += 1;
                let prefixes = word_prefixes_at(start, word_prefixes, None)?;
                if depth != 2 {
                    // Only the region's own children are layers. Anything
                    // deeper belongs to a layer or to a preserved subtree.
                } else if is_word_element(start.name().as_ref(), b"pPr", &prefixes) {
                    let captured = capture_element(&mut reader, start)?;
                    let span = event_start
                        .zip(usize::try_from(reader.buffer_position()).ok())
                        .map(|(start, end)| start..end);
                    layers.paragraph_properties = Some(styles_read_captured_ppr(
                        &captured,
                        &captured,
                        &prefixes,
                        span,
                        styles.as_deref_mut(),
                    )?);
                    depth -= 1;
                } else if is_word_element(start.name().as_ref(), b"rPr", &prefixes) {
                    let captured = capture_element(&mut reader, start)?;
                    let span = event_start
                        .zip(usize::try_from(reader.buffer_position()).ok())
                        .map(|(start, end)| start..end);
                    layers.run_properties = Some(Box::new(styles_read_captured_rpr(
                        &captured,
                        &captured,
                        &prefixes,
                        span,
                        styles.as_deref_mut(),
                    )?));
                    depth -= 1;
                } else if is_word_element(start.name().as_ref(), b"tblPr", &prefixes) {
                    let frame = styles.as_deref_mut().and_then(|observation| {
                        event_start.map(|start| {
                            observation.begin_property(
                                StylesLayerFamily::Table,
                                u8::MAX,
                                current,
                                start..start.saturating_add(1),
                                false,
                            )
                        })
                    });
                    let parsed = CT_TblPr::from_xml_with_styles_observation(
                        &mut reader,
                        &prefixes,
                        &[],
                        styles.as_deref_mut(),
                        None,
                    );
                    if let (Some(observation), Some(frame)) = (styles.as_deref_mut(), frame) {
                        observation.finish_property(
                            frame,
                            usize::try_from(reader.buffer_position()).ok(),
                            parsed.is_ok(),
                            false,
                        );
                    }
                    layers.table_properties = Some(parsed?);
                    depth -= 1;
                } else if is_word_element(start.name().as_ref(), b"trPr", &prefixes) {
                    let frame = styles.as_deref_mut().and_then(|observation| {
                        event_start.map(|start| {
                            observation.begin_property(
                                StylesLayerFamily::Row,
                                u8::MAX,
                                current,
                                start..start.saturating_add(1),
                                false,
                            )
                        })
                    });
                    let parsed = CT_TrPr::from_xml_with_styles_observation(
                        &mut reader,
                        &prefixes,
                        &[],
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
                    layers.row_properties = Some(Box::new(parsed?));
                    depth -= 1;
                } else if is_word_element(start.name().as_ref(), b"tcPr", &prefixes) {
                    let frame = styles.as_deref_mut().and_then(|observation| {
                        event_start.map(|start| {
                            observation.begin_property(
                                StylesLayerFamily::Cell,
                                u8::MAX,
                                current,
                                start..start.saturating_add(1),
                                false,
                            )
                        })
                    });
                    let parsed = CT_TcPr::from_xml_with_styles_observation(
                        &mut reader,
                        &prefixes,
                        &[],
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
                    layers.cell_properties = Some(parsed?);
                    depth -= 1;
                }
            }
            Event::End(_) => depth = depth.saturating_sub(1),
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok(layers)
}

fn serialize_conditional_table_style(conditional: &CT_TblStylePr) -> Result<Vec<u8>> {
    serialize_conditional_table_style_observed(conditional, 0, None).map(|(bytes, _)| bytes)
}

fn serialize_conditional_table_style_observed(
    conditional: &CT_TblStylePr,
    item: usize,
    mut styles: Option<&mut StylesWriterObservation<'_>>,
) -> Result<(Vec<u8>, Option<usize>)> {
    let mut reader = Reader::from_reader(conditional.raw_xml.as_slice());
    let mut prefixes = vec!["w".to_owned()];
    let mut original_region = None;
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Start(ref start) => {
                prefixes = word_prefixes_at(start, &prefixes, None)?.into_owned();
                original_region = get_word_attr(start, b"type", &prefixes)?;
                break;
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    let Some(region) = conditional.region else {
        // An unrecognised `w:type` was never projected, so its preserved bytes
        // are the only faithful serialisation of it.
        return Ok((conditional.raw_xml.clone(), None));
    };
    let copied_frame = styles
        .as_deref_mut()
        .filter(|_| !conditional.raw_xml.is_empty())
        .map(|observer| {
            observer.layer.begin_property_item(
                StylesLayerFamily::StyleProperty,
                25,
                (item, Some(item)),
                0..conditional.raw_xml.len(),
                true,
            )
        });
    let parsed = parse_conditional_style_properties_observed(
        &conditional.raw_xml,
        &prefixes,
        styles.as_deref_mut().map(|observer| &mut *observer.layer),
    );
    if let (Some(observer), Some(frame)) = (styles.as_deref_mut(), copied_frame.as_ref()) {
        observer.layer.finish_property(
            StylesLayerFrame {
                index: frame.index,
                previous_parent: frame.previous_parent,
                previous_displacement: frame.previous_displacement,
                #[cfg(debug_assertions)]
                kernel_observation: frame.kernel_observation,
                #[cfg(debug_assertions)]
                kernel_start: frame.kernel_start,
            },
            Some(conditional.raw_xml.len()),
            parsed.is_ok(),
            false,
        );
    }
    let original = parsed?;
    if original_region.as_deref() == Some(region.to_str())
        && original.paragraph_properties == conditional.paragraph_properties
        && original.run_properties == conditional.run_properties
        && original.table_properties == conditional.table_properties
        && original.row_properties == conditional.row_properties
        && original.cell_properties == conditional.cell_properties
    {
        let bytes = conditional.raw_xml.clone();
        let owner = copied_frame.and_then(|frame| frame.index);
        return Ok((bytes, owner));
    }

    if let Some(observer) = styles {
        let previous_parent = observer.layer.parent;
        let previous_displacement = observer.layer.displacement;
        observer.layer.assigned(
            StylesLayerFamily::StyleProperty,
            25,
            item,
            Some(item),
            0..1,
            StylesSelection::Unproved,
        );
        let index = observer.layer.rows.iter().position(|row| {
            row.family == StylesLayerFamily::StyleProperty
                && row.slot == 25
                && row.item == Some(item)
                && row.parent == previous_parent
        });
        if let Some(index) = index {
            observer.layer.parent = Some((index, observer.layer.rows[index].generation));
        }
        observer.layer.displacement = 0;
        let frame = StylesLayerFrame {
            index,
            previous_parent,
            previous_displacement,
            #[cfg(debug_assertions)]
            kernel_observation: None,
            #[cfg(debug_assertions)]
            kernel_start: 0,
        };
        let position = std::cell::Cell::new(0);
        let mut writer = Writer::new(StylesWriteOutput {
            bytes: Vec::new(),
            position: &position,
        });
        let mut local = StylesWriterObservation {
            position: &position,
            layer: &mut *observer.layer,
        };
        write_conditional_table_style(&mut writer, conditional, region, Some(&mut local))?;
        let bytes = writer.into_inner().bytes;
        observer
            .layer
            .finish_property(frame, Some(bytes.len()), true, true);
        Ok((bytes, index))
    } else {
        let mut writer = Writer::new(Vec::new());
        write_conditional_table_style(&mut writer, conditional, region, None)?;
        Ok((writer.into_inner(), None))
    }
}

// This is the existing real writer body. Its two concrete consumers are the
// ordinary Vec buffer and the F357 counted output, without a new writer trait.
fn write_conditional_table_style<W: std::io::Write>(
    writer: &mut Writer<W>,
    conditional: &CT_TblStylePr,
    region: TableStyleRegion,
    mut styles: Option<&mut StylesWriterObservation<'_>>,
) -> Result<()> {
    let mut extras = preserved_conditional_style_children(&conditional.raw_xml)?;
    extras.sort_by_key(|(rank, _)| *rank);
    let extra_refs = extras.iter().collect::<Vec<_>>();
    let mut extra_index = 0;
    let mut start = BytesStart::new("w:tblStylePr");
    start.push_attribute(("w:type", region.to_str()));
    push_style_attributes(&mut start, &conditional.extra_attributes);
    writer.write_event(Event::Start(start))?;
    write_style_extras(writer, &extra_refs, &mut extra_index, 0)?;
    if let Some(properties) = &conditional.paragraph_properties {
        properties.write_xml_role_core(
            writer,
            crate::text::XmlWriteRole::Publication,
            None,
            None,
            true,
            styles.as_deref_mut(),
        )?;
    }
    write_style_extras(writer, &extra_refs, &mut extra_index, 1)?;
    if let Some(properties) = &conditional.run_properties {
        properties.write_xml_role_core(
            writer,
            &crate::text::PropertyReplayContext {
                role: crate::text::XmlWriteRole::Publication,
                original: None,
                foreign_word_namespace: None,
                emission: None,
                capture: None,
            },
            crate::run_properties::RPrWriteMode::Run,
            styles.as_deref_mut(),
            None,
        )?;
    }
    write_style_extras(writer, &extra_refs, &mut extra_index, 2)?;
    if let Some(properties) = &conditional.table_properties {
        properties.write_xml_role_observed(
            writer,
            crate::text::XmlWriteRole::Publication,
            None,
            None,
            styles.as_deref_mut(),
        )?;
    }
    write_style_extras(writer, &extra_refs, &mut extra_index, 3)?;
    if let Some(properties) = &conditional.row_properties {
        properties.write_xml_role_observed(
            writer,
            crate::text::XmlWriteRole::Publication,
            None,
            None,
            styles.as_deref_mut(),
        )?;
    }
    write_style_extras(writer, &extra_refs, &mut extra_index, 4)?;
    if let Some(properties) = &conditional.cell_properties {
        properties.write_xml_role_observed(
            writer,
            crate::text::XmlWriteRole::Publication,
            None,
            None,
            styles,
        )?;
    }
    write_style_extras(writer, &extra_refs, &mut extra_index, u8::MAX)?;
    writer.write_event(Event::End(BytesEnd::new("w:tblStylePr")))?;
    Ok(())
}

fn preserved_conditional_style_children(raw: &[u8]) -> Result<Vec<(u8, Vec<u8>)>> {
    let mut reader = Reader::from_reader(raw);
    let mut inside = false;
    let mut word_prefixes = vec!["w".to_owned()];
    let mut extras = Vec::new();
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Start(ref start) if !inside => {
                word_prefixes = word_prefixes_at(start, &word_prefixes, None)?.into_owned();
                inside = true;
            }
            Event::Start(ref start) => {
                let prefixes = word_prefixes_at(start, &word_prefixes, None)?;
                let local = start.local_name();
                if is_word_element(start.name().as_ref(), local.as_ref(), &prefixes)
                    && matches!(
                        local.as_ref(),
                        b"pPr" | b"rPr" | b"tblPr" | b"trPr" | b"tcPr"
                    )
                {
                    reader.read_to_end_into(start.name(), &mut Vec::new())?;
                } else {
                    extras.push((5, capture_element(&mut reader, start)?));
                }
            }
            Event::Empty(ref empty) => {
                let prefixes = word_prefixes_at(empty, &word_prefixes, None)?;
                let local = empty.local_name();
                if !(is_word_element(empty.name().as_ref(), local.as_ref(), &prefixes)
                    && matches!(
                        local.as_ref(),
                        b"pPr" | b"rPr" | b"tblPr" | b"trPr" | b"tcPr"
                    ))
                {
                    extras.push((5, capture_empty_element(empty)?));
                }
            }
            Event::End(_) | Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok(extras)
}

/// Extract the `w:val` attribute from an element.
fn get_val_attr(e: &BytesStart, word_prefixes: &[String]) -> Result<Option<String>> {
    get_word_attr(e, b"val", word_prefixes)
}

fn get_word_attr(e: &BytesStart, local: &[u8], word_prefixes: &[String]) -> Result<Option<String>> {
    for attr in e.attributes() {
        let attr = attr?;
        if is_word_attribute(attr.key.as_ref(), local, word_prefixes) {
            return attribute_text(&attr, e.decoder()).map(Some);
        }
    }
    Ok(None)
}

fn parse_style_toggle(e: &BytesStart, word_prefixes: &[String]) -> Result<Option<bool>> {
    let value = get_word_attr(e, b"val", word_prefixes)?;
    match value.as_deref() {
        None | Some("1" | "true" | "on") => Ok(Some(true)),
        Some("0" | "false" | "off") => Ok(Some(false)),
        Some(value) => Err(OxmlError::InvalidValue(format!(
            "invalid style toggle value: {value}"
        ))),
    }
}

fn parse_style_priority(e: &BytesStart, word_prefixes: &[String]) -> Result<Option<u32>> {
    get_word_attr(e, b"val", word_prefixes)?
        .map(|value| {
            value
                .parse::<u32>()
                .map_err(|_| OxmlError::InvalidValue(format!("invalid style UI priority: {value}")))
        })
        .transpose()
}

fn preserved_style_attribute(raw: &[u8], local: &[u8]) -> Result<Option<String>> {
    let mut reader = Reader::from_reader(raw);
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Start(ref start) | Event::Empty(ref start) => {
                let prefixes = word_prefixes_at(start, &["w".to_owned()], None)?.into_owned();
                return get_word_attr(start, local, &prefixes);
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
        buf.clear();
    }
}

fn preserved_modeled_xml(modeled_xml: &[(u8, Vec<u8>)], rank: u8) -> Option<&[u8]> {
    modeled_xml
        .iter()
        .find(|(candidate, _)| *candidate == rank)
        .map(|(_, raw)| raw.as_slice())
}

fn rewritten_style_scalar_start(
    element: &BytesStart<'_>,
    value: &str,
) -> Result<BytesStart<'static>> {
    let prefixes = word_prefixes_at(element, &["w".to_owned()], None)?.into_owned();
    let element_name = std::str::from_utf8(element.name().as_ref())?.to_owned();
    let mut rewritten = BytesStart::new(element_name.clone());
    let mut wrote_value = false;
    for attribute in element.attributes() {
        let attribute = attribute?;
        let key = std::str::from_utf8(attribute.key.as_ref())?.to_owned();
        if is_word_attribute(attribute.key.as_ref(), b"val", &prefixes) {
            if !wrote_value {
                push_attribute_value(&mut rewritten, key.as_str(), value);
                wrote_value = true;
            }
        } else {
            let attribute_value = attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder())?
                .into_owned();
            push_attribute_value(&mut rewritten, key.as_str(), attribute_value.as_str());
        }
    }
    if !wrote_value {
        let element_prefix = element_name
            .split_once(':')
            .map(|(prefix, _)| prefix.to_owned());
        let existing_prefix = element_prefix.or_else(|| {
            prefixes
                .iter()
                .find(|prefix| !prefix.is_empty() && !prefix.starts_with('\0'))
                .cloned()
        });
        let prefix = existing_prefix.unwrap_or_else(|| {
            let mut candidate = "rdocxStyle".to_owned();
            let mut suffix = 1usize;
            while element
                .attributes()
                .filter_map(std::result::Result::ok)
                .any(|attribute| attribute.key.as_ref() == format!("xmlns:{candidate}").as_bytes())
            {
                candidate = format!("rdocxStyle{suffix}");
                suffix += 1;
            }
            let declaration = format!("xmlns:{candidate}");
            rewritten.push_attribute((declaration.as_str(), W_NS));
            candidate
        });
        let key = format!("{prefix}:val");
        push_attribute_value(&mut rewritten, key.as_str(), value);
    }
    Ok(rewritten.into_owned())
}

fn write_rewritten_style_scalar<W: std::io::Write>(
    writer: &mut Writer<W>,
    raw: &[u8],
    value: &str,
) -> Result<()> {
    let mut reader = Reader::from_reader(raw);
    let mut root_pending = true;
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Start(element) if root_pending => {
                root_pending = false;
                writer.write_event(Event::Start(rewritten_style_scalar_start(&element, value)?))?;
            }
            Event::Empty(element) if root_pending => {
                writer.write_event(Event::Empty(rewritten_style_scalar_start(&element, value)?))?;
                break;
            }
            Event::Eof => break,
            event => writer.write_event(event.into_owned())?,
        }
        buf.clear();
    }
    Ok(())
}

fn write_style_string<W: std::io::Write>(
    writer: &mut Writer<W>,
    name: &str,
    rank: u8,
    value: Option<&str>,
    modeled_xml: &[(u8, Vec<u8>)],
    styles: Option<&mut StylesWriterObservation<'_>>,
) -> Result<()> {
    let start = styles.as_ref().map(|observer| observer.position.get());
    let result = (|| {
        let Some(value) = value else {
            return Ok(());
        };
        if let Some(raw) = preserved_modeled_xml(modeled_xml, rank)
            && preserved_style_attribute(raw, b"val")?.as_deref() == Some(value)
        {
            writer.get_mut().write_all(raw)?;
            return Ok(());
        }
        if let Some(raw) = preserved_modeled_xml(modeled_xml, rank) {
            return write_rewritten_style_scalar(writer, raw, value);
        }
        let mut element = BytesStart::new(name);
        push_attribute_value(&mut element, "w:val", value);
        writer.write_event(Event::Empty(element))?;
        Ok(())
    })();
    if result.is_ok()
        && let (Some(observer), Some(start)) = (styles, start)
    {
        observer.layer.emitted(
            StylesLayerFamily::StyleScalar,
            rank,
            None,
            start,
            observer.position.get(),
        );
    }
    result
}

fn write_style_toggle<W: std::io::Write>(
    writer: &mut Writer<W>,
    name: &str,
    rank: u8,
    value: Option<bool>,
    modeled_xml: &[(u8, Vec<u8>)],
    styles: Option<&mut StylesWriterObservation<'_>>,
) -> Result<()> {
    let start = styles.as_ref().map(|observer| observer.position.get());
    let result = (|| {
        if let Some(value) = value {
            if let Some(raw) = preserved_modeled_xml(modeled_xml, rank) {
                let prefixes = vec!["w".to_owned()];
                let mut reader = Reader::from_reader(raw);
                let mut buf = Vec::new();
                let preserved = loop {
                    match reader.read_event_into(&mut buf)? {
                        Event::Start(ref start) | Event::Empty(ref start) => {
                            let prefixes = word_prefixes_at(start, &prefixes, None)?;
                            break parse_style_toggle(start, &prefixes)?;
                        }
                        Event::Eof => break None,
                        _ => {}
                    }
                    buf.clear();
                };
                if preserved == Some(value) {
                    writer.get_mut().write_all(raw)?;
                    return Ok(());
                }
                return write_rewritten_style_scalar(writer, raw, if value { "1" } else { "0" });
            }
            let mut element = BytesStart::new(name);
            if !value {
                element.push_attribute(("w:val", "0"));
            }
            writer.write_event(Event::Empty(element))?;
        }
        Ok(())
    })();
    if result.is_ok()
        && let (Some(observer), Some(start)) = (styles, start)
    {
        observer.layer.emitted(
            StylesLayerFamily::StyleScalar,
            rank,
            None,
            start,
            observer.position.get(),
        );
    }
    result
}

fn write_style_priority<W: std::io::Write>(
    writer: &mut Writer<W>,
    priority: Option<u32>,
    modeled_xml: &[(u8, Vec<u8>)],
    styles: Option<&mut StylesWriterObservation<'_>>,
) -> Result<()> {
    let start = styles.as_ref().map(|observer| observer.position.get());
    let result = (|| {
        let Some(priority) = priority else {
            return Ok(());
        };
        if let Some(raw) = preserved_modeled_xml(modeled_xml, 7)
            && preserved_style_attribute(raw, b"val")?
                .as_deref()
                .and_then(|value| value.parse::<u32>().ok())
                == Some(priority)
        {
            writer.get_mut().write_all(raw)?;
            return Ok(());
        }
        let value = priority.to_string();
        if let Some(raw) = preserved_modeled_xml(modeled_xml, 7) {
            return write_rewritten_style_scalar(writer, raw, &value);
        }
        let mut element = BytesStart::new("w:uiPriority");
        push_attribute_value(&mut element, "w:val", value.as_str());
        writer.write_event(Event::Empty(element))?;
        Ok(())
    })();
    if result.is_ok()
        && let (Some(observer), Some(start)) = (styles, start)
    {
        observer.layer.emitted(
            StylesLayerFamily::StyleScalar,
            7,
            None,
            start,
            observer.position.get(),
        );
    }
    result
}

#[cfg(test)]
mod tests {
    #[cfg(debug_assertions)]
    #[test]
    fn fx394_lower_styles_lifecycles() {
        use super::*;
        use crate::document::{
            begin_body_kernel_work_observation, end_body_kernel_work_observation,
        };

        let mut styles = StylesLayerObservation::new();
        assert!(begin_body_kernel_work_observation());
        let placeholder = styles.source_reader_owner(StylesLayerFamily::Paragraph);
        let layer = styles.enter_layer(StylesLayerFamily::Run, 0, Some(0));
        let written = styles.begin_property(StylesLayerFamily::StyleProperty, 0, 0, 1..3, false);
        styles.finish_property(written, Some(3), true, true);
        styles.finish_layer(layer, 5, true);

        let frames = styles.begin_default_generation(1, 1);
        styles.finish_default_generation(frames, 2, true);
        let bad = styles.begin_property(StylesLayerFamily::StyleProperty, 5, 0, 1..3, true);
        let malformed = b"<w:styles><w:style></w:styles>";
        let parsed = CT_Styles::from_xml(malformed);
        styles.finish_captured_property(bad, malformed, b"", parsed.is_ok());
        let (rows, _, invalid) = end_body_kernel_work_observation().unwrap();

        assert!(placeholder.is_some());
        assert!(parsed.is_err());
        assert!(!invalid);
        assert_eq!(rows[13], [1, 1, 0, 0]);
        assert_eq!(rows[14], [4, 3, 1, 0]);
        eprintln!(
            "F394_B4_LOWER_STYLES_LIFECYCLES {:?} {:?}",
            rows[13], rows[14]
        );
    }

    #[test]
    fn q3355_selected_border_clear_is_full_publication_fixed_point_only() {
        for shadow in [false, true] {
            let parent = if shadow { "urn:parent" } else { "urn:foreign" };
            let child = if shadow { " xmlns:f='urn:foreign'" } else { "" };
            let source = format!(
                r#"<w:styles xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="{parent}"><w:style w:type="paragraph" w:styleId="Clear"><w:pPr><q:pBdr f:first='&#65;'><q:top q:val='single'/><f:opaque first='same'/></q:pBdr><f:pBdr f:keep='foreign'/><q:pBdr f:last='&#66;'{child}><q:bottom q:val='double'/><!--last--><f:opaque last='same'/></q:pBdr><w:keepNext/></w:pPr></w:style></w:styles>"#
            );
            let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
            styles.styles[0].ppr.as_mut().unwrap().borders = None;
            let model_before = styles.styles[0].ppr.clone();
            let mut ordinary = Writer::new(Vec::new());
            styles.styles[0].to_xml(&mut ordinary).unwrap();
            let ordinary = ordinary.into_inner();
            let ordinary_text = std::str::from_utf8(&ordinary).unwrap();
            let last_at = ordinary_text.find("<q:pBdr f:last=").unwrap();
            let last_end = last_at + styles_captured_opening_end(&ordinary[last_at..]).unwrap();
            let ordinary_last = &ordinary_text[last_at..last_end];
            assert!(ordinary_last.contains(&format!(r#"xmlns:q="{W_NS}""#)));
            assert!(ordinary_last.contains("xmlns:f="));

            let plan = styles.full_publication_plan().unwrap();
            assert!(plan.pending.is_none());
            let selected = plan
                .roots
                .iter()
                .filter(|root| {
                    root.unit == 0
                        && styles_root_role(root.family, root.slot)
                            == (StylesLayerFamily::ParagraphBorders, u8::MAX)
                })
                .collect::<Vec<_>>();
            assert_eq!(selected.len(), 1, "earlier duplicate acquired a clear root");
            let selected_bytes = &plan.xml[selected[0].span.clone()];
            let selected_text = std::str::from_utf8(selected_bytes).unwrap();
            assert!(selected_text.starts_with("<q:pBdr f:last="));
            assert!(selected_text.contains("<!--last--><f:opaque last='same'/>"));
            assert!(!selected_text.contains("bottom"));
            assert!(
                !plan.roots.iter().any(|root| {
                    root.family == StylesLayerFamily::ParagraphBorders && root.slot != u8::MAX
                }),
                "cleared typed edges acquired publication rows"
            );

            let saved = styles.to_xml().unwrap();
            let text = std::str::from_utf8(&saved).unwrap();
            let first_at = text.find("<q:pBdr f:first=").unwrap();
            let first_end = first_at + styles_captured_opening_end(&saved[first_at..]).unwrap();
            let first = &text[first_at..first_end];
            assert!(first.contains(&format!(r#"xmlns:q="{W_NS}""#)));
            assert!(first.contains(&format!(r#"xmlns:f="{parent}""#)));
            let last_at = text.find("<q:pBdr f:last=").unwrap();
            let last_end = last_at + styles_captured_opening_end(&saved[last_at..]).unwrap();
            let last = &text[last_at..last_end];
            assert!(!last.contains("xmlns:q="), "{last}");
            assert_eq!(last.contains("xmlns:f="), shadow, "{last}");
            if shadow {
                assert!(last.contains("xmlns:f='urn:foreign'"), "{last}");
            }
            for raw in [
                "<f:opaque first='same'/>",
                "<f:pBdr f:keep='foreign'/>",
                "<!--last--><f:opaque last='same'/>",
                "<w:keepNext/>",
            ] {
                assert!(text.contains(raw), "{text}");
            }
            assert!(first_at < text.find("<f:pBdr").unwrap());
            assert!(text.find("<f:pBdr").unwrap() < last_at);
            let reopened = CT_Styles::from_xml(&saved).unwrap();
            assert_eq!(reopened.to_xml().unwrap(), saved);
            assert_eq!(styles.styles[0].ppr, model_before);
            let mut ordinary_again = Writer::new(Vec::new());
            styles.styles[0].to_xml(&mut ordinary_again).unwrap();
            assert_eq!(
                ordinary_again.into_inner(),
                ordinary,
                "full publication changed the standalone fragment policy"
            );
        }
        let source = format!(
            r#"<w:styles xmlns:w="{W_NS}"><w:style w:type="paragraph" w:styleId="NoBorder"><w:pPr><w:keepNext/></w:pPr></w:style></w:styles>"#
        );
        let styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        let plan = styles.full_publication_plan().unwrap();
        assert!(plan.pending.is_none());
        assert!(
            !plan.roots.iter().any(|root| {
                styles_root_role(root.family, root.slot).0 == StylesLayerFamily::ParagraphBorders
            }),
            "absent clear output manufactured a border owner"
        );
    }

    #[test]
    fn q3355_clear_copy_failure_retains_actual_prefix_and_no_completed_root() {
        use std::io::Write;
        struct BoundedOutput<'a> {
            remaining: &'a mut [u8],
            position: &'a std::cell::Cell<usize>,
        }
        impl Write for BoundedOutput<'_> {
            fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
                let count = self.remaining.write(bytes)?;
                self.position.set(
                    self.position
                        .get()
                        .checked_add(count)
                        .ok_or_else(|| std::io::Error::other("test position overflow"))?,
                );
                Ok(count)
            }
            fn flush(&mut self) -> std::io::Result<()> {
                self.remaining.flush()
            }
        }
        let source = format!(
            r#"<w:styles xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:foreign"><w:style w:type="paragraph" w:styleId="FailedClear"><w:pPr><q:pBdr f:first='same'><q:top q:val='single'/><f:opaque first='same'/></q:pBdr><q:pBdr f:last='same'><q:bottom q:val='double'/><!--last--><f:opaque last='same'/></q:pBdr><w:keepNext/></w:pPr></w:style></w:styles>"#
        );
        let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        let style = &mut styles.styles[0];
        style.ppr.as_mut().unwrap().borders = None;
        let raw = style
            .modeled_xml
            .iter()
            .find(|(rank, _)| *rank == 20)
            .unwrap()
            .1
            .clone();
        let model = style.ppr.as_ref().unwrap();
        let mut generated = Writer::new(Vec::new());
        model.to_xml(&mut generated).unwrap();
        let generated = generated.into_inner();
        // The positioned retained carrier is the actual Some(default) route,
        // despite the typed borders member having been cleared.
        let closed = crate::text::raw_with_external_bindings(
            &generated,
            &[("w".to_owned(), W_NS.to_owned())],
        )
        .unwrap();
        let (root, children) = defaults_source_children(&closed, None, None).unwrap();
        let prefixes = word_prefixes_at(&root, &[], None).unwrap();
        let bindings = namespace_bindings_at(&root, &[]).unwrap();
        let supplier = children
            .iter()
            .rfind(|child| {
                defaults_owned_child_name(child, &prefixes)
                    .unwrap()
                    .as_deref()
                    == Some(b"pBdr")
            })
            .expect("actual positioned opaque border supplier");
        let supplier = crate::text::raw_with_external_bindings(supplier, &bindings).unwrap();
        assert_eq!(
            crate::borders::CT_PBdr::from_source_xml(&supplier).unwrap(),
            crate::borders::CT_PBdr::default()
        );
        assert!(std::str::from_utf8(&supplier).unwrap().contains("opaque"));
        let mut reference = Writer::new(Vec::new());
        write_merged_defaults_property(&mut reference, &raw, &generated, &[], b"pPr", None)
            .unwrap();
        let reference = reference.into_inner();
        let text = std::str::from_utf8(&reference).unwrap();
        let start = text.find("<q:pBdr f:last=").unwrap();
        let end = start + text[start..].find("</q:pBdr>").unwrap() + "</q:pBdr>".len();
        let capacity = start + (end - start) / 2;
        assert!(0 < start && start < capacity && capacity < end);
        let mut old_error = None;
        for observed in [false, true] {
            let mut layer = StylesLayerObservation::new();
            let _property =
                layer.begin_property(StylesLayerFamily::StyleProperty, 20, 0, 0..1, true);
            let generated_position = std::cell::Cell::new(0);
            let mut actual = Writer::new(StylesWriteOutput {
                bytes: Vec::new(),
                position: &generated_position,
            });
            model
                .write_xml_role_core(
                    &mut actual,
                    crate::text::XmlWriteRole::Publication,
                    None,
                    None,
                    true,
                    Some(&mut StylesWriterObservation {
                        position: &generated_position,
                        layer: &mut layer,
                    }),
                )
                .unwrap();
            let actual = actual.into_inner().bytes;
            assert_eq!(actual, generated, "same actual property producer");
            assert!(
                layer
                    .emitted_property_owner(StylesLayerFamily::Paragraph, actual.len())
                    .is_some()
            );
            let mut storage = vec![0; capacity];
            let position = std::cell::Cell::new(0);
            let mut output = Writer::new(BoundedOutput {
                remaining: &mut storage,
                position: &position,
            });
            let result = if observed {
                write_merged_defaults_property(
                    &mut output,
                    &raw,
                    &actual,
                    &[],
                    b"pPr",
                    Some(&mut StylesWriterObservation {
                        position: &position,
                        layer: &mut layer,
                    }),
                )
            } else {
                write_merged_defaults_property(&mut output, &raw, &actual, &[], b"pPr", None)
            };
            let error = result.unwrap_err();
            assert!(matches!(&error, OxmlError::Io(error)
                if error.kind() == std::io::ErrorKind::WriteZero));
            if let Some(expected) = &old_error {
                assert_eq!(&error.to_string(), expected);
            } else {
                old_error = Some(error.to_string());
            }
            drop(output);
            assert_eq!(position.get(), capacity);
            assert!(
                position.get() > start,
                "failed before the selected clear copy"
            );
            assert_eq!(storage, reference[..capacity]);
            assert!(
                !layer.rows.iter().any(|row| {
                    row.family == StylesLayerFamily::ParagraphBorders
                        && row.slot == u8::MAX
                        && row.selection == StylesSelection::Selected
                        && row.emitted.is_some()
                }),
                "failed selected clear acquired a completed root"
            );
        }
        for live in [true, false] {
            let mut layer = StylesLayerObservation::new();
            let _property =
                layer.begin_property(StylesLayerFamily::StyleProperty, 20, 0, 0..1, true);
            let generated_position = std::cell::Cell::new(0);
            let mut actual = Writer::new(StylesWriteOutput {
                bytes: Vec::new(),
                position: &generated_position,
            });
            model
                .write_xml_role_core(
                    &mut actual,
                    crate::text::XmlWriteRole::Publication,
                    None,
                    None,
                    true,
                    Some(&mut StylesWriterObservation {
                        position: &generated_position,
                        layer: &mut layer,
                    }),
                )
                .unwrap();
            let actual = actual.into_inner().bytes;
            let owner = layer
                .emitted_property_owner(StylesLayerFamily::Paragraph, actual.len())
                .unwrap();
            if !live {
                layer.rows[owner.0].selection = StylesSelection::Unproved;
            }
            let position = std::cell::Cell::new(0);
            let mut output = Writer::new(StylesWriteOutput {
                bytes: Vec::new(),
                position: &position,
            });
            write_merged_defaults_property(
                &mut output,
                &raw,
                &actual,
                &[],
                b"pPr",
                Some(&mut StylesWriterObservation {
                    position: &position,
                    layer: &mut layer,
                }),
            )
            .unwrap();
            assert_eq!(output.into_inner().bytes, reference);
            let roots = layer
                .rows
                .iter()
                .filter(|row| {
                    row.family == StylesLayerFamily::ParagraphBorders
                        && row.slot == u8::MAX
                        && row.selection == StylesSelection::Selected
                        && row.emitted.is_some()
                        && row.source == *row.emitted.as_ref().unwrap()
                        && row.copied.is_none()
                })
                .collect::<Vec<_>>();
            assert_eq!(roots.len(), usize::from(live));
            if live {
                let root = roots[0];
                assert_eq!(root.parent, Some(owner));
                assert_eq!(root.emitted.as_ref(), Some(&(start..end)));
                assert!(!reference[start..end].windows(6).any(|raw| raw == b"bottom"));
            }
        }
    }

    #[test]
    fn q3365_both_clear_publishers_record_only_the_completed_last_root() {
        let source = format!(
            r#"<w:styles xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:foreign"><w:style w:type="paragraph" w:styleId="BothClears"><w:pPr><q:pBdr f:first='same'><q:top q:val='single'/><f:opaque first='same'/></q:pBdr><f:pBdr f:keep='foreign'/><q:pBdr f:last='same'><q:bottom q:val='double'/><!--last--><f:opaque last='same'/></q:pBdr><w:keepNext/></w:pPr></w:style></w:styles>"#
        );
        let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        let style = &mut styles.styles[0];
        style.ppr.as_mut().unwrap().borders = None;
        let raw = style
            .modeled_xml
            .iter()
            .find(|(rank, _)| *rank == 20)
            .unwrap()
            .1
            .clone();
        let mut expected = None;
        for retained_supplier in [true, false] {
            let mut model = style.ppr.clone().unwrap();
            if !retained_supplier {
                // A distinct, real current model without retained carriers
                // supplies no pBdr through the same existing property writer.
                model.revision_xml.clear();
                model.revision_xml_positions.clear();
            }
            let mut layer = StylesLayerObservation::new();
            let _property =
                layer.begin_property(StylesLayerFamily::StyleProperty, 20, 0, 0..1, true);
            let generated_position = std::cell::Cell::new(0);
            let mut generated = Writer::new(StylesWriteOutput {
                bytes: Vec::new(),
                position: &generated_position,
            });
            model
                .write_xml_role_core(
                    &mut generated,
                    crate::text::XmlWriteRole::Publication,
                    None,
                    None,
                    true,
                    Some(&mut StylesWriterObservation {
                        position: &generated_position,
                        layer: &mut layer,
                    }),
                )
                .unwrap();
            let generated = generated.into_inner().bytes;
            let owner = layer
                .emitted_property_owner(StylesLayerFamily::Paragraph, generated.len())
                .expect("actual current property writer root");
            let closed = crate::text::raw_with_external_bindings(
                &generated,
                &[("w".to_owned(), W_NS.to_owned())],
            )
            .unwrap();
            let (root, children) = defaults_source_children(&closed, None, None).unwrap();
            let prefixes = word_prefixes_at(&root, &[], None).unwrap();
            let bindings = namespace_bindings_at(&root, &[]).unwrap();
            let supplier = children.iter().rfind(|child| {
                defaults_owned_child_name(child, &prefixes)
                    .unwrap()
                    .as_deref()
                    == Some(b"pBdr")
            });
            assert_eq!(supplier.is_some(), retained_supplier);
            if let Some(supplier) = supplier {
                let supplied =
                    crate::text::raw_with_external_bindings(supplier, &bindings).unwrap();
                assert_eq!(
                    crate::borders::CT_PBdr::from_source_xml(&supplied).unwrap(),
                    crate::borders::CT_PBdr::default()
                );
                assert!(std::str::from_utf8(&supplied).unwrap().contains("opaque"));
            }
            let mut ordinary = Writer::new(Vec::new());
            write_merged_defaults_property(&mut ordinary, &raw, &generated, &[], b"pPr", None)
                .unwrap();
            let ordinary = ordinary.into_inner();
            if let Some(expected) = &expected {
                assert_eq!(&ordinary, expected);
            } else {
                expected = Some(ordinary.clone());
            }
            let position = std::cell::Cell::new(0);
            let mut output = Writer::new(StylesWriteOutput {
                bytes: Vec::new(),
                position: &position,
            });
            write_merged_defaults_property(
                &mut output,
                &raw,
                &generated,
                &[],
                b"pPr",
                Some(&mut StylesWriterObservation {
                    position: &position,
                    layer: &mut layer,
                }),
            )
            .unwrap();
            assert_eq!(output.into_inner().bytes, ordinary);
            assert!(layer.pending.is_none() && !layer.vetoed);
            let roots = layer
                .rows
                .iter()
                .filter(|row| {
                    row.family == StylesLayerFamily::ParagraphBorders
                        && row.slot == u8::MAX
                        && row.selection == StylesSelection::Selected
                        && row.emitted.is_some()
                })
                .collect::<Vec<_>>();
            assert_eq!(roots.len(), 1);
            let root = roots[0];
            assert_eq!(root.parent, Some(owner));
            assert!(
                root.copied.is_none(),
                "completed copy ticket was not consumed"
            );
            assert_eq!(root.emitted.as_ref(), Some(&root.source));
            let published = std::str::from_utf8(&ordinary[root.source.clone()]).unwrap();
            assert!(published.starts_with("<q:pBdr f:last="));
            assert!(published.contains("<!--last--><f:opaque last='same'/>"));
            assert!(!published.contains("bottom") && !published.contains("first="));
            assert!(
                !layer.rows.iter().any(|row| {
                    row.family == StylesLayerFamily::ParagraphBorders
                        && row.slot != u8::MAX
                        && row.selection == StylesSelection::Selected
                }),
                "a cleared edge acquired publication membership"
            );
        }
    }

    #[test]
    fn q3333_started_rpr_reader_root_rebases_its_actual_complete_extent() {
        let raw = br#"<q:rPr xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:f="urn:foreign" f:root='&#66;'><q:u q:val='double' f:keep='&#65;'><f:opaque>  keep  </f:opaque><!--inside--></q:u><q:b/></q:rPr>"#;
        let model = parse_style_rpr_with_styles(raw, &[], None).unwrap();
        let mut layer = StylesLayerObservation::new();
        let property = layer.begin_property(StylesLayerFamily::StyleProperty, 21, 0, 0..1, true);
        let position = std::cell::Cell::new(0);
        let mut generated = Writer::new(StylesWriteOutput {
            bytes: Vec::new(),
            position: &position,
        });
        model
            .write_xml_role_core(
                &mut generated,
                &crate::text::PropertyReplayContext {
                    capture: None,
                    role: crate::text::XmlWriteRole::Publication,
                    original: None,
                    foreign_word_namespace: None,
                    emission: None,
                },
                crate::run_properties::RPrWriteMode::Run,
                Some(&mut StylesWriterObservation {
                    position: &position,
                    layer: &mut layer,
                }),
                None,
            )
            .unwrap();
        let generated = generated.into_inner().bytes;
        assert!(
            !generated.is_empty(),
            "actual existing Run writer must complete"
        );
        let owner = layer
            .emitted_property_owner(StylesLayerFamily::Run, generated.len())
            .unwrap();
        let frame = layer.begin_reader_geometry(owner);
        let parsed = parse_style_rpr_with_styles(raw, &[], Some(&mut layer)).unwrap();
        assert_eq!(parsed, model);
        assert_eq!(layer.rows[owner.0].source, 0..raw.len());
        assert!(layer.finish_reader_geometry(frame, true));
        layer.stage_reader_geometry_piece(Some(owner), 0..raw.len(), 0..raw.len());
        assert!(layer.selected_merge_staged(Some(owner)));
        layer.stage_style_property_copy(0..raw.len());
        let mut output = vec![b' '; 100];
        std::io::Write::write_all(&mut output, raw).unwrap();
        layer.complete_copied_bytes(0, raw.len(), raw.len());
        layer.finish_style_property_copy(property, raw.len());
        let mut outer = StylesLayerObservation::new();
        outer.finish_local_style_property(layer, Some((100, raw.len(), output.len())));
        assert!(outer.pending.is_none());
        assert!(!outer.vetoed);
        assert_eq!(outer.rows[owner.0].emitted, Some(100..output.len()));
        let leaf = b"<q:b/>";
        let start = raw
            .windows(leaf.len())
            .position(|piece| piece == leaf)
            .unwrap();
        assert!(
            outer
                .rows
                .iter()
                .any(|row| row.emitted == Some(100 + start..100 + start + leaf.len()))
        );
        for row in &outer.rows {
            if row.selection == StylesSelection::Selected
                && let (Some(span), Some((parent, generation))) = (&row.emitted, row.parent)
            {
                assert_eq!(outer.rows[parent].generation, generation);
                let enclosing = outer.rows[parent].emitted.as_ref().unwrap();
                assert!(enclosing.start <= span.start && span.end <= enclosing.end);
            }
        }
    }

    #[test]
    fn q3333_root_membership_requires_current_reader_selector_and_whole_projection() {
        let raw = br#"<w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:u w:val='single'>retained<!--body--></w:u></w:rPr>"#;
        for label in [
            "exact",
            "inactive",
            "other-index",
            "stale-generation",
            "partial-root",
            "wrong-capture-length",
        ] {
            let mut scratch = StylesProjectionScratch::new();
            let (root, children) = defaults_source_children(raw, None, Some(&mut scratch)).unwrap();
            assert_eq!(children.len(), 1);
            let closing = std::str::from_utf8(root.name().as_ref())
                .unwrap()
                .to_owned();
            let mut projection = Writer::new(Vec::new());
            projection.write_event(Event::Start(root)).unwrap();
            let begin = projection.get_ref().len();
            let (leaf, _) = defaults_source_children(&children[0], None, None).unwrap();
            projection.write_event(Event::Empty(leaf)).unwrap();
            scratch.projected_piece(0, begin..projection.get_ref().len(), true);
            projection
                .write_event(Event::End(BytesEnd::new(closing)))
                .unwrap();
            scratch.coalesce();
            let projected_len = projection.get_ref().len();
            assert!(projected_len < raw.len());
            let mut layer = StylesLayerObservation::new();
            let wrapper = layer.begin_property(StylesLayerFamily::StyleProperty, 21, 0, 0..1, true);
            let wrapper_index = wrapper.index.unwrap();
            let root = layer.enter_layer(StylesLayerFamily::Run, 0, Some(0));
            let index = root.index.unwrap();
            layer.finish_layer(root, projected_len, true);
            let actual = (index, layer.rows[index].generation);
            let _reader = layer.begin_reader_geometry(actual);
            let root = layer.enter_layer(StylesLayerFamily::Run, 0, Some(0));
            assert_eq!(root.index, Some(index));
            layer.finish_layer(root, projected_len, true);
            let mut selected = actual;
            let mut original_len = raw.len();
            match label {
                "inactive" => layer.reader_geometry = None,
                "other-index" => layer.reader_geometry = Some((wrapper_index, 0)),
                "stale-generation" => {
                    selected.1 += 1;
                    layer.reader_geometry = Some(selected);
                }
                "partial-root" => layer.rows[index].source.end -= 1,
                "wrong-capture-length" => original_len += 1,
                _ => {}
            }
            let before = layer.rows[index].source.clone();
            layer.rebase_projection(scratch, selected, original_len, projected_len);
            if label == "exact" {
                assert_eq!(layer.rows[index].source, 0..raw.len());
                assert!(layer.pending.is_none());
            } else if label == "wrong-capture-length" {
                assert!(layer.reader_geometry_declined);
                assert_ne!(layer.rows[index].source, 0..original_len);
            } else {
                assert_eq!(layer.rows[index].source, before, "{label}");
                assert_ne!(layer.rows[index].source, 0..raw.len(), "{label}");
            }
        }
    }

    #[test]
    fn q3324_observed_property_copy_failure_keeps_real_prefix_and_old_error() {
        use std::io::Write;
        struct BoundedOutput<'a> {
            remaining: &'a mut [u8],
            position: &'a std::cell::Cell<usize>,
        }
        impl Write for BoundedOutput<'_> {
            fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
                let actual = self.remaining.write(bytes)?;
                self.position.set(
                    self.position
                        .get()
                        .checked_add(actual)
                        .ok_or_else(|| std::io::Error::other("test output position overflow"))?,
                );
                Ok(actual)
            }
            fn flush(&mut self) -> std::io::Result<()> {
                self.remaining.flush()
            }
        }
        let source = br#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="FailedProperty"><w:name w:val="FailedProperty"/><w:pPr><w:spacing w:before="10"/></w:pPr></w:style></w:styles>"#;
        let mut model = CT_Styles::from_xml(source).unwrap();
        model.styles[0].ppr.as_mut().unwrap().space_before = Some(crate::units::Twips(20));
        let style = &model.styles[0];
        let mut reference = Writer::new(Vec::new());
        style.to_xml(&mut reference).unwrap();
        let reference = reference.into_inner();
        let opening = b"<w:pPr";
        let property_start = reference
            .windows(opening.len())
            .position(|piece| piece == opening)
            .unwrap();
        let close = b"</w:pPr>";
        let property_end = property_start
            + reference[property_start..]
                .windows(close.len())
                .position(|piece| piece == close)
                .unwrap()
            + close.len();
        let capacity = property_start + (property_end - property_start) / 2;
        assert!(0 < property_start && property_start < capacity && capacity < property_end);
        let mut original_error = None;
        for (observed, pending) in [(false, false), (true, false), (true, true)] {
            let mut storage = vec![0u8; capacity];
            let position = std::cell::Cell::new(0);
            let mut layer = StylesLayerObservation::new();
            if pending {
                layer.pending = Some(StylesPlanFailure::ReaderIo(
                    std::io::ErrorKind::PermissionDenied,
                ));
            }
            let mut writer = Writer::new(BoundedOutput {
                remaining: &mut storage,
                position: &position,
            });
            let result = if observed {
                style.write_xml_with_styles(
                    &mut writer,
                    Some(&mut StylesWriterObservation {
                        position: &position,
                        layer: &mut layer,
                    }),
                    None,
                )
            } else {
                style.write_xml_with_styles(&mut writer, None, None)
            };
            let error = result.unwrap_err();
            assert!(matches!(&error, OxmlError::Io(error)
                if error.kind() == std::io::ErrorKind::WriteZero));
            if let Some(old) = &original_error {
                assert_eq!(&error.to_string(), old);
            } else {
                original_error = Some(error.to_string());
            }
            drop(writer);
            assert_eq!(position.get(), capacity);
            assert!(
                position.get() > property_start,
                "failed before prepared property copy"
            );
            assert_eq!(&storage[..position.get()], &reference[..capacity]);
            assert!(
                !layer
                    .rows
                    .iter()
                    .any(|row| row.family == StylesLayerFamily::StyleProperty && row.slot == 20),
                "failed local property acquired outer publication rows"
            );
            if pending {
                assert!(matches!(
                    layer.pending,
                    Some(StylesPlanFailure::ReaderIo(
                        std::io::ErrorKind::PermissionDenied
                    ))
                ));
            } else {
                assert!(layer.pending.is_none());
            }
            println!(
                "Q3324 observed={observed} pending={pending} physical_prefix={} property_entry={property_start} old_write_zero=true no_import=true",
                position.get()
            );
        }
    }

    #[test]
    fn q3298_local_transport_maps_once_and_preserves_future_and_empty_scopes() {
        fn local() -> StylesLayerObservation {
            let bytes = b"<w:pPr><w:spacing/></w:pPr>";
            let child = b"<w:spacing/>";
            let start = bytes
                .windows(child.len())
                .position(|piece| piece == child)
                .unwrap();
            let mut layer = StylesLayerObservation::new();
            let root = layer.begin_property(
                StylesLayerFamily::StyleProperty,
                20,
                0,
                0..bytes.len(),
                true,
            );
            let leaf = layer.begin_property(
                StylesLayerFamily::Paragraph,
                1,
                0,
                start..start + child.len(),
                false,
            );
            let mut output = Vec::new();
            std::io::Write::write_all(&mut output, bytes).unwrap();
            layer.finish_property(leaf, Some(start + child.len()), true, true);
            layer.finish_property(root, Some(output.len()), true, true);
            layer
        }
        let mut outer = StylesLayerObservation::new();
        let future = outer.begin_property(StylesLayerFamily::StyleScalar, 99, 0, 0..6, false);
        let index = future.index.unwrap();
        outer.finish_property(future, Some(6), true, true);
        outer.stage_copied_property(index, 6, 1000);
        let owned = local();
        let length = owned.rows[0].emitted.as_ref().unwrap().end;
        let leaf = owned.rows[1].emitted.clone().unwrap();
        outer.finish_local_style_property(owned, Some((100, length, 100 + length)));
        assert!(outer.pending.is_none());
        assert_eq!(outer.rows[index].source, 0..6);
        assert_eq!(outer.rows[index].emitted, Some(0..6));
        assert_eq!(outer.rows[index].copied, Some(1000..1006));
        assert_eq!(outer.rows[1].emitted, Some(100..100 + length));
        assert_eq!(
            outer.rows[2].emitted,
            Some(100 + leaf.start..100 + leaf.end)
        );
        assert_eq!(outer.rows[2].parent, Some((1, outer.rows[1].generation)));
        let count = outer.rows.len();
        outer.finish_local_style_property(StylesLayerObservation::new(), Some((200, 0, 200)));
        assert_eq!(outer.rows.len(), count);
        assert_eq!(outer.rows[index].copied, Some(1000..1006));

        let mut failed = StylesLayerObservation::new();
        let mut stale = local();
        stale.rows[1].parent.as_mut().unwrap().1 += 1;
        failed.finish_local_style_property(stale, Some((0, length, length)));
        assert!(matches!(failed.pending, Some(StylesPlanFailure::Phase)));
        assert!(failed.rows.is_empty());
        let mut outside = local();
        outside.rows[1].emitted = Some(length..length + 1);
        let mut failed = StylesLayerObservation::new();
        failed.finish_local_style_property(outside, Some((0, length, length)));
        assert!(matches!(
            failed.pending,
            Some(StylesPlanFailure::Coordinates)
        ));
        assert!(failed.rows.is_empty());
        let mut failed = StylesLayerObservation::new();
        failed.finish_local_style_property(local(), Some((usize::MAX, length, 0)));
        assert!(matches!(
            failed.pending,
            Some(StylesPlanFailure::Coordinates)
        ));
        assert!(failed.rows.is_empty());
        let mut inert = local();
        inert.rows[1].selection = StylesSelection::Unproved;
        inert.rows[1].parent.as_mut().unwrap().1 = usize::MAX;
        let mut recipient = StylesLayerObservation::new();
        recipient.finish_local_style_property(inert, Some((0, length, length)));
        assert!(
            recipient.pending.is_none(),
            "retired epoch acquired active proof"
        );
        assert_eq!(recipient.rows[1].parent.unwrap().1, usize::MAX);
        let mut reached = StylesLayerObservation::new();
        reached.cached_table_reads = 2;
        reached.cached_table_peak_models = 1;
        reached.pending = Some(StylesPlanFailure::Coordinates);
        recipient.finish_local_style_property(reached, None);
        assert_eq!(recipient.cached_table_reads, 2);
        assert_eq!(recipient.cached_table_peak_models, 1);
        assert!(matches!(
            recipient.pending,
            Some(StylesPlanFailure::Coordinates)
        ));
    }

    #[test]
    fn q3298_actual_style_property_writer_keeps_none_bytes_and_physical_parent_bounds() {
        let xml = br#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Local"><w:name w:val="Local"/><w:pPr><w:spacing w:before="10"/></w:pPr></w:style></w:styles>"#;
        let mut styles = CT_Styles::from_xml(xml).unwrap();
        styles.styles[0].ppr.as_mut().unwrap().space_before = Some(crate::units::Twips(20));
        let style = &styles.styles[0];
        let mut plain = Writer::new(Vec::new());
        style.to_xml(&mut plain).unwrap();
        let position = std::cell::Cell::new(0);
        let mut writer = Writer::new(StylesWriteOutput {
            bytes: Vec::new(),
            position: &position,
        });
        let mut layer = StylesLayerObservation::new();
        let mut observation = StylesWriterObservation {
            position: &position,
            layer: &mut layer,
        };
        style
            .write_xml_with_styles(&mut writer, Some(&mut observation), None)
            .unwrap();
        let bytes = writer.into_inner().bytes;
        assert_eq!(bytes, plain.into_inner());
        assert!(layer.pending.is_none());
        assert!(!layer.vetoed);
        assert!(
            layer
                .rows
                .iter()
                .any(|row| row.selection == StylesSelection::Selected && row.emitted.is_some())
        );
        for row in &layer.rows {
            if row.selection == StylesSelection::Selected
                && let Some(span) = &row.emitted
            {
                assert!(span.start < span.end && span.end <= bytes.len());
                if let Some((parent, generation)) = row.parent {
                    assert_eq!(layer.rows[parent].generation, generation);
                    let owner = layer.rows[parent].emitted.as_ref().unwrap();
                    assert!(owner.start <= span.start && span.end <= owner.end);
                }
            }
        }
        // Actual old physical writer failure remains an IO error.
        let mut capacity = [];
        let mut writer = Writer::new(&mut capacity[..]);
        let result = style.write_xml_with_styles(&mut writer, None, None);
        assert!(matches!(
            result,
            Err(OxmlError::Io(_)) | Err(OxmlError::Xml(quick_xml::Error::Io(_)))
        ));
    }

    use super::*;

    #[test]
    fn complete_unit_proof_uses_actual_views_and_never_reuses_a_foreign_root() {
        let root_bytes = format!("<w:styles xmlns:w=\"{W_NS}\"></w:styles>");
        let (header, _) = styles_publication_root(root_bytes.as_bytes()).unwrap();
        let same_bytes = root_bytes.as_bytes().to_vec();
        let (other_header, _) = styles_publication_root(&same_bytes).unwrap();
        let unit = b"<w:style w:styleId=\"Probe\"><w:name w:val=\"Probe\"/><w:rPr><w:b/></w:rPr></w:style>";
        let distinct = unit.to_vec();
        let span = 0..unit.len();
        let mut first = StylesUnitRootContext::default();
        assert!(
            styles_style_unit_projection_matches(
                unit,
                unit,
                (&header, &header),
                (&mut first, None),
                &[],
                (0, &span)
            )
            .unwrap()
        );
        assert_eq!(first.unit_reads, 1);
        let mut left = StylesUnitRootContext::default();
        let mut right = StylesUnitRootContext::default();
        assert!(
            styles_style_unit_projection_matches(
                unit,
                &distinct,
                (&header, &other_header),
                (&mut left, Some(&mut right)),
                &[],
                (0, &span)
            )
            .unwrap()
        );
        assert_eq!((left.unit_reads, right.unit_reads), (1, 1));
        let mut left = StylesUnitRootContext::default();
        let mut right = StylesUnitRootContext::default();
        assert!(
            styles_style_unit_projection_matches(
                unit,
                unit,
                (&header, &other_header),
                (&mut left, Some(&mut right)),
                &[],
                (0, &span)
            )
            .unwrap()
        );
        assert_eq!((left.unit_reads, right.unit_reads), (1, 0));
        assert!(first.prepare(&other_header).is_err());
        assert_eq!(first.unit_reads, 1);
        let changed = b"<w:style w:styleId=\"Probe\"><w:name w:val=\"Probe\"/><w:rPr><w:i/></w:rPr></w:style>";
        let mut left = StylesUnitRootContext::default();
        let mut right = StylesUnitRootContext::default();
        assert!(
            !styles_style_unit_projection_matches(
                unit,
                changed,
                (&header, &other_header),
                (&mut left, Some(&mut right)),
                &[],
                (0, &span)
            )
            .unwrap()
        );
        assert_eq!((left.unit_reads, right.unit_reads), (1, 1));
        let foreign = b"<w:styles xmlns:w=\"urn:foreign\"></w:styles>";
        let (foreign_header, _) = styles_publication_root(foreign).unwrap();
        let mut left = StylesUnitRootContext::default();
        let mut right = StylesUnitRootContext::default();
        assert!(
            !styles_style_unit_projection_matches(
                unit,
                unit,
                (&header, &foreign_header),
                (&mut left, Some(&mut right)),
                &[],
                (0, &span)
            )
            .unwrap()
        );
        assert_eq!((left.unit_reads, right.unit_reads), (1, 0));
        let mut left = StylesUnitRootContext::default();
        assert!(
            styles_style_unit_projection_matches(
                unit,
                &distinct,
                (&header, &header),
                (&mut left, None),
                &[],
                (0, &span)
            )
            .is_err()
        );
        println!(
            "F357_UNIT_VIEWS same=1 distinct=2 same_context=1 changed=false foreign=false wrong_view=error"
        );
    }

    #[test]
    fn complete_defaults_unit_proof_keeps_actual_clear_and_view_boundaries() {
        let root_bytes = format!("<w:styles xmlns:w=\"{W_NS}\"></w:styles>");
        let (header, _) = styles_publication_root(root_bytes.as_bytes()).unwrap();
        let second_root = root_bytes.as_bytes().to_vec();
        let (other_header, _) = styles_publication_root(&second_root).unwrap();
        let unit = b"<w:docDefaults><w:rPrDefault><w:rPr><w:b/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:keepNext/></w:pPr></w:pPrDefault></w:docDefaults>";
        let distinct = unit.to_vec();
        let span = 0..unit.len();
        let mut first = StylesUnitRootContext::default();
        assert!(
            styles_defaults_unit_projection_matches(
                unit,
                unit,
                (&header, &header),
                (&mut first, None),
                &[],
                (0, &span)
            )
            .unwrap()
        );
        assert_eq!(first.unit_reads, 1);
        let mut left = StylesUnitRootContext::default();
        let mut right = StylesUnitRootContext::default();
        assert!(
            styles_defaults_unit_projection_matches(
                unit,
                &distinct,
                (&header, &other_header),
                (&mut left, Some(&mut right)),
                &[],
                (0, &span)
            )
            .unwrap()
        );
        assert_eq!((left.unit_reads, right.unit_reads), (1, 1));
        let cleared = b"<w:docDefaults><w:rPrDefault><w:rPr><w:b/></w:rPr></w:rPrDefault><w:rPrDefault/><w:pPrDefault><w:pPr><w:keepNext/></w:pPr></w:pPrDefault></w:docDefaults>";
        let mut left = StylesUnitRootContext::default();
        let mut right = StylesUnitRootContext::default();
        assert!(
            !styles_defaults_unit_projection_matches(
                unit,
                cleared,
                (&header, &other_header),
                (&mut left, Some(&mut right)),
                &[],
                (0, &span)
            )
            .unwrap()
        );
        assert_eq!((left.unit_reads, right.unit_reads), (1, 1));
        assert!(first.prepare(&other_header).is_err());
        println!("F357_DEFAULT_UNIT_VIEWS same=1 distinct=2 clear=false foreign_root=error");
    }

    #[test]
    fn unmodelled_root_children_round_trip_before_the_styles() {
        let xml = format!(
            concat!(
                r#"<w:styles xmlns:w="{}" xmlns:x="urn:x">"#,
                r#"<w:docDefaults/>"#,
                r#"<w:latentStyles w:count="1"><w:lsdException w:name="Normal" x:a="1"/></w:latentStyles>"#,
                r#"<x:empty/>"#,
                r#"<w:style w:type="paragraph" w:styleId="Empty"/>"#,
                r#"<w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>"#,
                r#"</w:styles>"#,
            ),
            W_NS
        );
        let styles = CT_Styles::from_xml(xml.as_bytes()).unwrap();
        assert_eq!(styles.extra_xml.len(), 2);
        assert_eq!(styles.styles.len(), 2);
        assert_eq!(styles.styles[0].style_id, "Empty");
        let written = String::from_utf8(styles.to_xml().unwrap()).unwrap();
        let latent = written
            .find(concat!(
                r#"<w:latentStyles w:count="1" xmlns:x="urn:x">"#,
                r#"<w:lsdException w:name="Normal" x:a="1"/></w:latentStyles>"#,
            ))
            .unwrap_or_else(|| panic!("{written}"));
        let empty = written.find(r#"<x:empty xmlns:x="urn:x"/>"#).unwrap();
        let empty_style = written
            .find(r#"<w:style w:type="paragraph" w:styleId="Empty">"#)
            .unwrap();
        assert!(written.find("<w:docDefaults").unwrap() < latent);
        assert!(latent < empty);
        assert!(empty < empty_style);
        assert_eq!(CT_Styles::from_xml(written.as_bytes()).unwrap(), styles);
    }

    #[test]
    fn round_trip_styles() {
        let styles = CT_Styles::new_default();
        let xml = styles.to_xml().unwrap();
        let parsed = CT_Styles::from_xml(&xml).unwrap();

        // Independently construct the provider-closed conservative form.
        // Full publication removes only its three qualified redundant closures.
        let original = String::from_utf8(xml.clone()).unwrap();
        let (prefix, heading) = original
            .split_once(r#"<w:style w:type="paragraph" w:styleId="Heading1">"#)
            .unwrap();
        assert_eq!(prefix.matches("<w:docDefaults>").count(), 1);
        let prefix = prefix.replace(
            "<w:docDefaults>",
            &format!("<w:docDefaults xmlns:w=\"{W_NS}\">"),
        );
        let mut heading = heading.to_owned();
        for owner in ["pPr", "rPr"] {
            let opening = format!("<w:{owner}>");
            assert_eq!(heading.matches(&opening).count(), 1);
            heading = heading.replace(&opening, &format!("<w:{owner} xmlns:w=\"{W_NS}\">"));
        }
        let expected =
            format!(r#"{prefix}<w:style w:type="paragraph" w:styleId="Heading1">{heading}"#);
        let conservative = parsed.full_publication_plan().unwrap();
        assert_eq!(conservative.conservative_xml(), expected.as_bytes());
        let mut fragments = Writer::new(Vec::new());
        parsed
            .doc_defaults
            .as_ref()
            .unwrap()
            .to_xml(&mut fragments)
            .unwrap();
        for style in &parsed.styles {
            style.to_xml(&mut fragments).unwrap();
        }
        let root_start = expected.find("<w:styles ").unwrap();
        let body_start = root_start + expected[root_start..].find('>').unwrap() + 1;
        let body_end = expected.rfind("</w:styles>").unwrap();
        assert_eq!(
            fragments.into_inner(),
            expected.as_bytes()[body_start..body_end]
        );
        let imported = parsed.to_xml().unwrap();
        assert_eq!(
            imported, xml,
            "only the independently constructed three redundant closures disappear"
        );
        let reopened = CT_Styles::from_xml(&imported).unwrap();
        assert_eq!(reopened.to_xml().unwrap(), imported);
        assert_eq!(reopened, parsed);

        assert_eq!(parsed.styles.len(), 2);
        assert!(parsed.doc_defaults.is_some());

        let normal = parsed.get_by_id("Normal").unwrap();
        assert_eq!(normal.name, Some("Normal".to_string()));
        assert!(normal.is_default);

        let h1 = parsed.get_by_id("Heading1").unwrap();
        assert_eq!(h1.based_on, Some("Normal".to_string()));
    }
    // F-X314 A3. Style ids, names and references decode once on read, are
    // written once, and keep their source spelling until regenerated. A value
    // that cannot be decoded keeps its raw text and reaches a fixed point after
    // its first regeneration.
    #[test]
    fn style_identity_attributes_decode_once_and_write_once() {
        let pieces = [
            r#"<w:style w:type="paragraph" w:styleId="R&amp;D">"#,
            r#"<w:name w:val="R&#38;D"/>"#,
            r#"<w:aliases w:val="A&lt;B"/>"#,
            r#"<w:basedOn w:val="B&amp;C"/>"#,
            r#"<w:next w:val="N&lt;X"/>"#,
            r#"<w:link w:val="L&lt;K"/>"#,
            r#"<w:style w:type="paragraph" w:styleId="B&amp;C">"#,
            "<w:name w:val=\"tab\x09name\"/>",
            r#"<w:style w:type="paragraph" w:styleId="Fallback1">"#,
            r#"<w:name w:val="a&nbsp;b"/>"#,
            r#"<w:style w:type="paragraph" w:styleId="Fallback2">"#,
            r#"<w:name w:val="a&b"/>"#,
            r#"<w:style w:type="paragraph" w:styleId="Fallback3">"#,
            "<w:name w:val=\"a&b\x09c\"/>",
        ];
        let source = format!(
            concat!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
                r#"<w:styles xmlns:w="{w}">"#,
                "{0}{1}{2}{3}{4}{5}</w:style>",
                "{6}{7}</w:style>",
                "{8}{9}</w:style>",
                "{10}{11}</w:style>",
                "{12}{13}</w:style>",
                "</w:styles>"
            ),
            pieces[0],
            pieces[1],
            pieces[2],
            pieces[3],
            pieces[4],
            pieces[5],
            pieces[6],
            pieces[7],
            pieces[8],
            pieces[9],
            pieces[10],
            pieces[11],
            pieces[12],
            pieces[13],
            w = W_NS,
        );
        let parsed = CT_Styles::from_xml(source.as_bytes()).unwrap();
        let main = parsed.get_by_id("R&D").expect("decoded style id");
        assert_eq!(main.name.as_deref(), Some("R&D"));
        assert_eq!(main.based_on.as_deref(), Some("B&C"));
        assert_eq!(main.next_style.as_deref(), Some("N<X"));
        assert_eq!(main.linked_style.as_deref(), Some("L<K"));
        assert_eq!(
            parsed.get_by_id("B&C").unwrap().name.as_deref(),
            Some("tab name")
        );
        // Fallback: the raw text, with a literal tab kept.
        for (id, name) in [
            ("Fallback1", "a&nbsp;b"),
            ("Fallback2", "a&b"),
            ("Fallback3", "a&b\tc"),
        ] {
            assert_eq!(parsed.get_by_id(id).unwrap().name.as_deref(), Some(name));
        }

        // `CT_Styles::to_xml` regenerates every scalar it has no retained
        // source for, so the first write is the canonical form: the decoded
        // model escaped once, with references for tab, LF and CR. A value
        // that could not be decoded is escaped once. The rdocx package keeps
        // an unchanged part's source bytes instead (A11 and A13).
        let first = String::from_utf8(parsed.to_xml().unwrap()).unwrap();
        for expected in [
            r#"<w:style w:type="paragraph" w:styleId="R&amp;D">"#,
            r#"<w:name w:val="R&amp;D"/>"#,
            r#"<w:aliases w:val="A&lt;B"/>"#,
            r#"<w:basedOn w:val="B&amp;C"/>"#,
            r#"<w:next w:val="N&lt;X"/>"#,
            r#"<w:link w:val="L&lt;K"/>"#,
            r#"<w:style w:type="paragraph" w:styleId="B&amp;C"><w:name w:val="tab name"/>"#,
            r#"<w:name w:val="a&amp;nbsp;b"/>"#,
            r#"<w:name w:val="a&amp;b"/>"#,
            r#"<w:name w:val="a&amp;b&#9;c"/>"#,
        ] {
            assert!(first.contains(expected), "{expected} in {first}");
        }
        assert!(!first.contains("&amp;amp;"), "{first}");
        let reread = CT_Styles::from_xml(first.as_bytes()).unwrap();
        assert_eq!(
            reread.get_by_id("R&D").unwrap().name.as_deref(),
            Some("R&D")
        );
        for (id, name) in [
            ("Fallback1", "a&nbsp;b"),
            ("Fallback2", "a&b"),
            ("Fallback3", "a&b\tc"),
        ] {
            assert_eq!(reread.get_by_id(id).unwrap().name.as_deref(), Some(name));
        }
        assert_eq!(reread.to_xml().unwrap(), first.as_bytes());

        // A retained scalar is kept byte for byte while its decoded value is
        // unchanged, because both sides of the comparison decode.
        let retained = source.replace(
            r#"<w:name w:val="R&#38;D"/>"#,
            r#"<w:name xmlns:x="urn:x" w:val="R&#38;D" x:keep="1"/>"#,
        );
        let parsed_retained = CT_Styles::from_xml(retained.as_bytes()).unwrap();
        assert_eq!(
            parsed_retained.get_by_id("R&D").unwrap().name.as_deref(),
            Some("R&D")
        );
        let written = String::from_utf8(parsed_retained.to_xml().unwrap()).unwrap();
        assert!(
            written.contains(r#"<w:name xmlns:x="urn:x" w:val="R&#38;D" x:keep="1"/>"#),
            "{written}"
        );

        // Changing one scalar writes the decoded model once, with references.
        let mut changed = parsed.clone();
        let index = changed
            .styles
            .iter()
            .position(|style| style.style_id == "R&D")
            .unwrap();
        changed.styles[index].linked_style = Some("R&D\tL".to_owned());
        let written = String::from_utf8(changed.to_xml().unwrap()).unwrap();
        assert!(written.contains(r#"w:val="R&amp;D&#9;L""#), "{written}");
        assert!(!written.contains("&amp;amp;"), "{written}");
        let reread = CT_Styles::from_xml(written.as_bytes()).unwrap();
        let main = reread.get_by_id("R&D").expect("decoded style id");
        assert_eq!(main.name.as_deref(), Some("R&D"));
        assert_eq!(main.linked_style.as_deref(), Some("R&D\tL"));
        assert_eq!(reread.to_xml().unwrap(), written.as_bytes());

        // A style id that cannot be decoded is refused today by the strict
        // decode in `raw_style_attributes`, which reads every attribute of
        // the style element before filtering the modelled ones. F-X314 keeps
        // that refusal unchanged.
        let fallback_id = format!(
            concat!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
                r#"<w:styles xmlns:w="{w}">"#,
                r#"<w:style w:type="paragraph" w:styleId="x&nbsp;y"><w:name w:val="xy"/></w:style>"#,
                "</w:styles>"
            ),
            w = W_NS,
        );
        let error = CT_Styles::from_xml(fallback_id.as_bytes()).unwrap_err();
        assert_eq!(
            format!("{error:?}"),
            r#"Xml(Escape(UnrecognizedEntity(2..6, "nbsp")))"#
        );
    }

    #[test]
    fn find_default_style() {
        let styles = CT_Styles::new_default();
        let default_para = styles.get_default(StyleType::Paragraph).unwrap();
        assert_eq!(default_para.style_id, "Normal");
    }

    #[test]
    fn linked_style_and_ui_flags_accept_aliases_and_serialize_in_schema_order() {
        let xml = format!(
            r#"<q:styles xmlns:q="{W_NS}" xmlns:x="urn:producer"><q:style q:type="paragraph" q:styleId="Corpus" x:root="&amp;"><q:name q:val="Corpus"> <!--name-trivia--> </q:name><q:next q:val="Normal"><?next kept?></q:next><q:link q:val="CorpusChar"> <!--link-trivia--> </q:link><q:autoRedefine q:val="0" x:keep="yes"/><q:hidden> </q:hidden><q:uiPriority q:val="17"></q:uiPriority><q:semiHidden q:val="false"></q:semiHidden><q:unhideWhenUsed></q:unhideWhenUsed><q:qFormat q:val="1"></q:qFormat><q:locked q:val="true"></q:locked><q:pPr><q:spacing q:after="0"/></q:pPr></q:style></q:styles>"#
        );
        let mut styles = CT_Styles::from_xml(xml.as_bytes()).unwrap();
        let style = styles.get_by_id("Corpus").unwrap();
        assert_eq!(style.next_style.as_deref(), Some("Normal"));
        assert_eq!(style.linked_style.as_deref(), Some("CorpusChar"));
        assert_eq!(style.auto_redefine, Some(false));
        assert_eq!(style.hidden, Some(true));
        assert_eq!(style.ui_priority, Some(17));
        assert_eq!(style.semi_hidden, Some(false));
        assert_eq!(style.unhide_when_used, Some(true));
        assert_eq!(style.quick_format, Some(true));
        assert_eq!(style.locked, Some(true));

        let serialized = String::from_utf8(styles.to_xml().unwrap()).unwrap();
        let positions = [
            "<q:next",
            "<q:link",
            "<q:autoRedefine",
            "<q:hidden",
            "<q:uiPriority",
            "<q:semiHidden",
            "<q:unhideWhenUsed",
            "<q:qFormat",
            "<q:locked",
            "<q:pPr",
        ]
        .map(|token| serialized.find(token).unwrap());
        assert!(positions.windows(2).all(|pair| pair[0] < pair[1]));
        let expected = r#"<q:pPr><q:spacing q:after="0"/></q:pPr>"#;
        assert_eq!(serialized.matches(expected).count(), 1);
        let mut reader = quick_xml::NsReader::from_str(&serialized);
        let mut path: Vec<(bool, Vec<u8>)> = Vec::new();
        let mut selected_depth = None;
        let mut property_start = None;
        let mut counts = [0, 0, 0];
        loop {
            let before = reader.buffer_position() as usize;
            let (namespace, event) = reader.read_resolved_event().unwrap();
            let word = matches!(namespace, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == W_NS.as_bytes());
            let start = matches!(&event, quick_xml::events::Event::Start(_));
            match event {
                quick_xml::events::Event::Start(element)
                | quick_xml::events::Event::Empty(element) => {
                    let local = element.local_name().as_ref().to_vec();
                    if word && local.as_slice() == b"style" {
                        let corpus = element.attributes().map(|attribute| attribute.unwrap()).any(|attribute| {
                            let (namespace, name) = reader.resolver().resolve_attribute(attribute.key);
                            matches!(namespace, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == W_NS.as_bytes())
                                && name.as_ref() == b"styleId" && attribute.value.as_ref() == b"Corpus"
                        });
                        if corpus {
                            assert!(start);
                            assert_eq!(path, vec![(true, b"styles".to_vec())]);
                            assert_eq!(
                                element
                                    .attributes()
                                    .map(|attribute| attribute.unwrap())
                                    .filter(|attribute| attribute.key.as_ref() == b"xmlns:q"
                                        && attribute.value.as_ref() == W_NS.as_bytes())
                                    .count(),
                                1
                            );
                            selected_depth = Some(path.len());
                            counts[0] += 1;
                        }
                    }
                    if let Some(depth) = selected_depth {
                        if path.len() == depth + 1 && local.as_slice() == b"pPr" {
                            assert!(start && word && element.name().as_ref() == b"q:pPr");
                            property_start = Some(before);
                            counts[1] += 1;
                        }
                        if path.len() == depth + 2
                            && path
                                .last()
                                .is_some_and(|(word, local)| *word && local.as_slice() == b"pPr")
                            && local.as_slice() == b"spacing"
                        {
                            assert!(word && element.name().as_ref() == b"q:spacing");
                            assert_eq!(element.attributes().map(|attribute| attribute.unwrap()).filter(|attribute| {
                                let (namespace, name) = reader.resolver().resolve_attribute(attribute.key);
                                matches!(namespace, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == W_NS.as_bytes())
                                    && name.as_ref() == b"after" && attribute.key.as_ref() == b"q:after" && attribute.value.as_ref() == b"0"
                            }).count(), 1);
                            counts[2] += 1;
                        }
                    }
                    if start {
                        path.push((word, local));
                    }
                }
                quick_xml::events::Event::End(_) => {
                    if let Some(depth) = selected_depth {
                        if path.len() == depth + 2
                            && path
                                .last()
                                .is_some_and(|(word, local)| *word && local.as_slice() == b"pPr")
                        {
                            assert_eq!(
                                &serialized[property_start.take().unwrap()
                                    ..reader.buffer_position() as usize],
                                expected
                            );
                        }
                        if path.len() == depth + 1 {
                            selected_depth = None;
                        }
                    }
                    path.pop().unwrap();
                }
                quick_xml::events::Event::Eof => break,
                _ => {}
            }
        }
        assert_eq!(counts, [1, 1, 1]);
        assert_eq!(serialized.matches("name-trivia").count(), 1);
        assert_eq!(serialized.matches("next kept").count(), 1);
        assert_eq!(serialized.matches("link-trivia").count(), 1);
        assert_eq!(serialized.matches(r#"x:root="&amp;""#).count(), 1);
        assert_eq!(serialized.matches(r#"x:keep="yes""#).count(), 1);
        let reparsed = CT_Styles::from_xml(serialized.as_bytes()).unwrap();
        assert_eq!(reparsed.styles[0], styles.styles[0]);

        styles.styles[0].next_style = Some("Other".to_owned());
        styles.styles[0].auto_redefine = Some(true);
        styles.styles[0].ui_priority = Some(23);
        let changed = String::from_utf8(styles.to_xml().unwrap()).unwrap();
        assert!(changed.contains("<q:next"));
        assert!(changed.contains(r#"q:val="Other""#));
        assert_eq!(changed.matches("next kept").count(), 1);
        assert!(changed.contains("<q:autoRedefine"));
        assert!(changed.contains(r#"q:val="1""#));
        assert_eq!(changed.matches(r#"x:keep="yes""#).count(), 1);
        assert!(changed.contains("<q:uiPriority"));
        assert!(changed.contains(r#"q:val="23""#));
        let reparsed = CT_Styles::from_xml(changed.as_bytes()).unwrap();
        assert_eq!(reparsed.styles[0].next_style.as_deref(), Some("Other"));
        assert_eq!(reparsed.styles[0].auto_redefine, Some(true));
        assert_eq!(reparsed.styles[0].ui_priority, Some(23));
    }

    #[test]
    fn style_parser_rejects_prefixes_that_conflict_with_fixed_writer_bindings() {
        let xml = format!(
            r#"<q:styles xmlns:q="{W_NS}" xmlns:w="urn:not-word"><q:style q:type="paragraph" q:styleId="Corpus"></q:style></q:styles>"#
        );
        let error = CT_Styles::from_xml(xml.as_bytes()).unwrap_err();
        assert!(error.to_string().contains("xmlns:w"));
    }

    #[test]
    fn changed_table_style_properties_keep_one_unknown_child_in_schema_order() {
        let xml = format!(
            r#"<q:styles xmlns:q="{W_NS}" xmlns:x="urn:producer"><q:style q:type="table" q:styleId="Corpus"><q:tblPr><q:tblStyleRowBandSize q:val="2"/><x:producer x:exact="kept"/><q:shd q:val="clear" q:fill="EEEEEE"/></q:tblPr></q:style></q:styles>"#
        );
        let mut styles = CT_Styles::from_xml(xml.as_bytes()).unwrap();
        styles.styles[0]
            .table_properties
            .as_mut()
            .unwrap()
            .shading
            .as_mut()
            .unwrap()
            .fill = Some("D9EAF7".to_owned());

        let serialized = String::from_utf8(styles.to_xml().unwrap()).unwrap();
        assert_eq!(serialized.matches("tblStyleRowBandSize").count(), 1);
        assert_eq!(serialized.matches("x:producer").count(), 1);
        assert!(
            serialized.find("tblStyleRowBandSize").unwrap() < serialized.find("w:shd").unwrap()
        );
        assert_eq!(
            CT_Styles::from_xml(serialized.as_bytes()).unwrap().styles[0]
                .table_properties
                .as_ref()
                .and_then(|properties| properties.shading.as_ref())
                .and_then(|shading| shading.fill.as_deref()),
            Some("D9EAF7")
        );
    }

    #[test]
    fn aliased_style_paragraph_properties_use_ancestor_namespace_scope() {
        let xml = format!(
            r#"<q:styles xmlns:q="{W_NS}" xmlns:ext="urn:producer"><q:style q:type="paragraph" q:styleId="Alias"><q:pPr><ext:jc ext:val="right"/><q:jc q:val="center"/></q:pPr></q:style></q:styles>"#
        );
        let parsed = CT_Styles::from_xml(xml.as_bytes()).unwrap();
        let ppr = parsed.styles[0].ppr.as_ref().unwrap();
        assert_eq!(ppr.jc, Some(crate::shared::ST_Jc::Center));
    }

    #[test]
    fn direct_style_parser_uses_supplied_start_ancestor_scope() {
        let xml = format!(
            r#"<outer xmlns:ext="urn:producer"><q:style xmlns:q="{W_NS}" q:type="paragraph" q:styleId="Direct"><ext:pPr><ext:jc ext:val="right"/></ext:pPr><q:pPr><ext:jc ext:val="right"/><q:jc q:val="center"/></q:pPr></q:style></outer>"#
        );
        let mut reader = Reader::from_str(&xml);
        let mut buf = Vec::new();
        let parsed = loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref element)) if element.local_name().as_ref() == b"style" => {
                    break CT_Style::from_xml(&mut reader, element).unwrap();
                }
                Ok(Event::Eof) => panic!("missing style"),
                event => {
                    event.unwrap();
                }
            }
            buf.clear();
        };
        assert_eq!(
            parsed.ppr.as_ref().unwrap().jc,
            Some(crate::shared::ST_Jc::Center)
        );
    }

    #[test]
    fn direct_style_parser_does_not_promote_foreign_start_prefix() {
        let xml = r#"<outer><ext:style xmlns:ext="urn:producer" ext:type="paragraph" ext:styleId="Foreign"><ext:pPr><ext:jc ext:val="right"/></ext:pPr></ext:style></outer>"#;
        let mut reader = Reader::from_str(xml);
        let mut buf = Vec::new();
        let parsed = loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref element)) if element.local_name().as_ref() == b"style" => {
                    break CT_Style::from_xml(&mut reader, element).unwrap();
                }
                Ok(Event::Eof) => panic!("missing style"),
                event => {
                    event.unwrap();
                }
            }
            buf.clear();
        };
        assert!(parsed.ppr.is_none());
    }

    #[test]
    fn direct_style_parser_accepts_default_word_namespace() {
        let xml = format!(
            r#"<outer xmlns:ext="urn:producer"><style xmlns="{W_NS}" xmlns:w="{W_NS}" w:type="paragraph" w:styleId="Direct"><ext:pPr><ext:jc ext:val="right"/></ext:pPr><pPr><ext:jc ext:val="right"/><jc w:val="center"/></pPr></style></outer>"#
        );
        let mut reader = Reader::from_str(&xml);
        let mut buf = Vec::new();
        let parsed = loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref element)) if element.local_name().as_ref() == b"style" => {
                    break CT_Style::from_xml(&mut reader, element).unwrap();
                }
                Ok(Event::Eof) => panic!("missing style"),
                event => {
                    event.unwrap();
                }
            }
            buf.clear();
        };
        assert_eq!(
            parsed.ppr.as_ref().unwrap().jc,
            Some(crate::shared::ST_Jc::Center)
        );
    }

    #[test]
    fn table_style_properties_are_namespace_aware_schema_ordered_and_preserved() {
        let xml = format!(
            r#"<q:styles xmlns:q="{W_NS}" xmlns:bad="urn:not-word" xmlns:x="urn:region"><q:style q:type="table" q:styleId="Dense"><bad:tblPr><bad:tblBorders><bad:top bad:val="double"/></bad:tblBorders></bad:tblPr><q:pPr><q:spacing q:after="40"/></q:pPr><q:rPr><q:b/></q:rPr><q:tblPr><q:tblBorders><q:top q:val="single" q:sz="8" q:color="112233"/></q:tblBorders><ext:keep xmlns:ext="urn:producer" ext:value="byte-identical"/></q:tblPr><q:tblStylePr q:type="firstRow" x:region="&amp;"><q:pPr><q:spacing q:after="0"/></q:pPr><ext:conditional xmlns:ext="urn:producer" ext:value="preserved"/><q:tcPr><q:shd q:val="clear" q:fill="AABBCC"/></q:tcPr></q:tblStylePr></q:style></q:styles>"#
        );
        let mut styles = CT_Styles::from_xml(xml.as_bytes()).unwrap();
        let style = styles.get_by_id("Dense").unwrap();
        assert_eq!(
            style
                .table_properties
                .as_ref()
                .and_then(|properties| properties.borders.as_ref())
                .and_then(|borders| borders.top.as_ref())
                .and_then(|border| border.sz),
            Some(8)
        );
        assert_eq!(style.conditional_table_styles.len(), 1);
        assert_eq!(
            style.conditional_table_styles[0].region,
            Some(TableStyleRegion::FirstRow)
        );

        let serialized = String::from_utf8(styles.to_xml().unwrap()).unwrap();
        assert_eq!(serialized.matches("<q:tblPr").count(), 1);
        assert!(
            serialized
                .contains(r#"<ext:keep xmlns:ext="urn:producer" ext:value="byte-identical"/>"#)
        );
        let ppr = serialized.find("<q:pPr").unwrap();
        let rpr = serialized.find("<q:rPr").unwrap();
        let table_properties = serialized.find("<q:tblPr").unwrap();
        let conditional = serialized.find("<q:tblStylePr").unwrap();
        assert!(ppr < rpr && rpr < table_properties && table_properties < conditional);
        assert!(serialized.contains(&format!(
            r#"<q:pPr xmlns:q="{W_NS}"><q:spacing q:after="40"/></q:pPr>"#
        )));
        assert!(serialized.contains(&format!(r#"<q:rPr xmlns:q="{W_NS}"><q:b/></q:rPr>"#)));
        assert!(serialized.contains(r#"<bad:tblPr xmlns:bad="urn:not-word">"#));
        CT_Styles::from_xml(serialized.as_bytes()).expect("preserved prefixes remain bound");

        styles.styles[0]
            .table_properties
            .as_mut()
            .unwrap()
            .borders
            .as_mut()
            .unwrap()
            .top
            .as_mut()
            .unwrap()
            .color = Some("445566".to_owned());
        let changed = String::from_utf8(styles.to_xml().unwrap()).unwrap();
        assert_eq!(changed.matches("<w:tblPr>").count(), 1);
        assert_eq!(changed.matches("445566").count(), 1);
        assert!(
            changed.contains(r#"<ext:keep xmlns:ext="urn:producer" ext:value="byte-identical"/>"#)
        );
        styles.styles[0].conditional_table_styles[0]
            .cell_properties
            .as_mut()
            .unwrap()
            .shading
            .as_mut()
            .unwrap()
            .fill = Some("DDEEFF".to_owned());
        styles.styles[0].conditional_table_styles[0].region = Some(TableStyleRegion::LastRow);
        let changed = String::from_utf8(styles.to_xml().unwrap()).unwrap();
        assert_eq!(changed.matches("DDEEFF").count(), 1);
        assert!(!changed.contains("AABBCC"));
        assert!(changed.contains(r#"<w:tblStylePr w:type="lastRow" x:region="&amp;""#));
        assert_eq!(changed.matches(r#"x:region="&amp;""#).count(), 1);
        assert!(!changed.contains(r#"tblStylePr q:type="firstRow""#));
        assert!(
            changed
                .contains(r#"<ext:conditional xmlns:ext="urn:producer" ext:value="preserved"/>"#)
        );
        let reparsed = CT_Styles::from_xml(changed.as_bytes())
            .expect("typed conditional projection remains valid XML");
        assert_eq!(
            reparsed.styles[0].conditional_table_styles[0].region,
            Some(TableStyleRegion::LastRow)
        );
        assert_eq!(
            reparsed.styles[0].conditional_table_styles[0]
                .cell_properties
                .as_ref()
                .and_then(|properties| properties.shading.as_ref())
                .and_then(|shading| shading.fill.as_deref()),
            Some("DDEEFF")
        );
    }
    #[test]
    fn fx200_defaults_source_preserves_unknown_wrappers_and_qualified_owner_after_font_edit() {
        let foreign =
            r#"<f:rPrDefault xmlns:f="urn:foreign" f:flag='&#x41;'><f:rPr/></f:rPrDefault>"#;
        let opaque = r#"<z:keep xmlns:z="urn:opaque" z:value='&#65;'><z:child/></z:keep>"#;
        let source = format!(
            r#"<q:styles xmlns:q="{W_NS}" xmlns:x="urn:attr"><q:docDefaults x:root='&#65;'><!--before-->{foreign}<q:rPrDefault x:wrapper='keep'>  {opaque}<q:rPr x:property='&#65;'><q:rFonts q:ascii="Prior" q:hAnsi="Other"/><q:b q:val='true'/><!--inside-->{opaque}</q:rPr><!--after--></q:rPrDefault><q:pPrDefault x:unchanged='&#x42;'><q:pPr x:property='&#66;'><q:keepNext/></q:pPr>{opaque}</q:pPrDefault></q:docDefaults></q:styles>"#
        );
        let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        let defaults = styles.doc_defaults.as_ref().unwrap();
        assert_eq!(
            defaults.rpr.as_ref().unwrap().font_ascii.as_deref(),
            Some("Prior")
        );
        assert_eq!(defaults.rpr.as_ref().unwrap().bold, Some(true));
        let original_ppr = defaults.ppr.clone();
        let original_source = defaults.source_xml.clone().unwrap();
        let mut untouched = Writer::new(Vec::new());
        defaults.to_xml(&mut untouched).unwrap();
        assert_eq!(untouched.into_inner(), original_source);
        let properties = styles.doc_defaults.as_mut().unwrap().rpr.as_mut().unwrap();
        properties.font_ascii = Some("Selected".to_owned());
        properties.font_hansi = Some("Selected".to_owned());
        let saved = styles.to_xml().unwrap();
        let text = std::str::from_utf8(&saved).unwrap();
        assert!(text.contains(foreign) && text.contains(opaque));
        assert!(text.contains("x:root='&#65;'") && text.contains("x:wrapper='keep'"));
        assert!(text.contains("<!--before-->") && text.contains("<!--after-->"));
        assert!(text.contains("x:property='&#65;'"));
        assert!(text.contains("<q:b q:val='true'/><!--inside-->"));
        let original_text = std::str::from_utf8(&original_source).unwrap();
        let begin = original_text.find("<q:pPrDefault").unwrap();
        let end = original_text.find("</q:pPrDefault>").unwrap() + "</q:pPrDefault>".len();
        assert!(text.contains(&original_text[begin..end]));
        let reopened = CT_Styles::from_xml(&saved).unwrap();
        let defaults = reopened.doc_defaults.as_ref().unwrap();
        assert_eq!(
            defaults.rpr.as_ref().unwrap().font_ascii.as_deref(),
            Some("Selected")
        );
        assert_eq!(defaults.rpr.as_ref().unwrap().bold, Some(true));
        assert_eq!(defaults.ppr, original_ppr);
    }

    #[test]
    fn fx200_empty_default_wrapper_and_duplicate_wrapper_last_owner_are_preserved() {
        let source = format!(
            r#"<w:styles xmlns:w="{W_NS}" xmlns:f="urn:foreign"><w:docDefaults f:keep='yes'/></w:styles>"#
        );
        let styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        let defaults = styles.doc_defaults.as_ref().unwrap();
        assert!(defaults.rpr.is_none() && defaults.ppr.is_none());
        assert!(
            std::str::from_utf8(&styles.to_xml().unwrap())
                .unwrap()
                .contains("f:keep='yes'")
        );
        let source = format!(
            r#"<w:styles xmlns:w="{W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:b/></w:rPr></w:rPrDefault><w:rPrDefault><!--last--></w:rPrDefault></w:docDefaults></w:styles>"#
        );
        let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        assert!(styles.doc_defaults.as_ref().unwrap().rpr.is_none());
        styles.doc_defaults.as_mut().unwrap().rpr = Some(CT_RPr {
            font_ascii: Some("Selected".to_owned()),
            ..Default::default()
        });
        let saved = styles.to_xml().unwrap();
        assert!(std::str::from_utf8(&saved).unwrap().contains("<w:b/>"));
        let reopened = CT_Styles::from_xml(&saved).unwrap();
        let properties = reopened.doc_defaults.unwrap().rpr.unwrap();
        assert_eq!(properties.font_ascii.as_deref(), Some("Selected"));
        assert!(properties.bold.is_none());
    }
    #[test]
    fn fx200_same_wrapper_duplicate_default_properties_do_not_resurface_on_font_clear() {
        let source = format!(
            r#"<w:styles xmlns:w="{W_NS}" xmlns:f="urn:foreign"><w:docDefaults><w:rPrDefault><w:rPr><w:b/></w:rPr><w:rPr f:last='&#65;'><w:rFonts w:ascii="Selected"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>"#
        );
        let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        let properties = styles.doc_defaults.as_mut().unwrap().rpr.as_mut().unwrap();
        assert!(properties.bold.is_none());
        assert_eq!(properties.font_ascii.as_deref(), Some("Selected"));
        properties.font_ascii = None;
        let saved = styles.to_xml().unwrap();
        let text = std::str::from_utf8(&saved).unwrap();
        assert!(text.contains("<w:b/>") && text.contains("f:last='&#65;'"));
        let reopened = CT_Styles::from_xml(&saved).unwrap();
        let properties = reopened.doc_defaults.unwrap().rpr.unwrap();
        assert!(properties.bold.is_none() && properties.font_ascii.is_none());
    }
    #[test]
    fn fx200_duplicate_default_font_children_clear_owned_slots_without_reviving_or_erasing_raw() {
        for replacement in [None, Some("B")] {
            let source = format!(
                r#"<w:styles xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:foreign"><w:docDefaults><w:rPrDefault><w:rPr><q:rFonts q:ascii='A' f:earlier='&#65;'><f:opaque/><!--font-child--></q:rFonts><!--between--><w:rFonts w:hint='cs' f:last='&#66;'/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>"#
            );
            let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
            let properties = styles.doc_defaults.as_mut().unwrap().rpr.as_mut().unwrap();
            assert_eq!(properties.font_ascii.as_deref(), Some("A"));
            assert_eq!(properties.font_hint.as_deref(), Some("cs"));
            properties.font_ascii = replacement.map(str::to_owned);
            let saved = styles.to_xml().unwrap();
            let text = std::str::from_utf8(&saved).unwrap();
            for raw in [
                "f:earlier='&#65;'",
                "<f:opaque/><!--font-child-->",
                "<!--between-->",
                "w:hint='cs'",
                "f:last='&#66;'",
            ] {
                assert!(text.contains(raw), "missing {raw}: {text}");
            }
            assert!(!text.contains("q:ascii='A'"));
            let reopened = CT_Styles::from_xml(&saved).unwrap();
            let properties = reopened.doc_defaults.unwrap().rpr.unwrap();
            assert_eq!(properties.font_ascii.as_deref(), replacement);
            assert_eq!(properties.font_hint.as_deref(), Some("cs"));
        }
    }

    #[test]
    fn fx200_duplicate_default_size_children_clear_all_owned_values_preserving_foreign_payload() {
        let source = format!(
            r#"<w:styles xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:foreign"><w:docDefaults><w:rPrDefault><w:rPr><q:sz q:val='24' f:first='&#65;'/><!--size--><w:sz w:val='28' f:last='&#66;'><f:opaque/></w:sz><q:szCs q:val='20' f:first='CS'/><w:szCs w:val='32' f:last='CS2'/><f:sz f:val='999'/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>"#
        );
        let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        let properties = styles.doc_defaults.as_mut().unwrap().rpr.as_mut().unwrap();
        assert_eq!(properties.sz, Some(crate::units::HalfPoint(28)));
        assert_eq!(properties.sz_cs, Some(crate::units::HalfPoint(32)));
        properties.sz = None;
        properties.sz_cs = None;
        let saved = styles.to_xml().unwrap();
        let text = std::str::from_utf8(&saved).unwrap();
        for raw in [
            "f:first='&#65;'",
            "<!--size-->",
            "f:last='&#66;'",
            "<f:opaque/>",
            "f:first='CS'",
            "f:last='CS2'",
            "<f:sz f:val='999'/>",
        ] {
            assert!(text.contains(raw), "missing {raw}: {text}");
        }
        for value in ["q:val='24'", "w:val='28'", "q:val='20'", "w:val='32'"] {
            assert!(!text.contains(value));
        }
        let reopened = CT_Styles::from_xml(&saved).unwrap();
        let properties = reopened.doc_defaults.unwrap().rpr.unwrap();
        assert!(properties.sz.is_none() && properties.sz_cs.is_none());
    }
    #[test]
    fn fx200_style_property_root_attributes_and_untouched_owner_bytes_survive_updates() {
        let source = format!(
            r#"<w:styles xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:foreign"><w:style w:type="paragraph" w:styleId="Imported"><w:name w:val="Imported"/><q:pPr f:keep='&#65;'><q:keepNext q:val='true'/><!--ppr--><f:opaque/></q:pPr><q:rPr f:keep='&#66;'><q:rFonts q:ascii='A' q:hint='cs'/><!--rpr--><f:opaque/></q:rPr></w:style></w:styles>"#
        );
        let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        let original = styles.styles[0]
            .modeled_xml
            .iter()
            .find(|(rank, _)| *rank == 20)
            .unwrap()
            .1
            .clone();
        styles.styles[0].rpr.as_mut().unwrap().font_ascii = Some("B".to_owned());
        let saved = styles.to_xml().unwrap();
        assert!(
            saved
                .windows(original.len())
                .any(|window| window == original)
        );
        let text = std::str::from_utf8(&saved).unwrap();
        for raw in [
            "f:keep='&#65;'",
            "f:keep='&#66;'",
            "q:hint='cs'",
            "<!--rpr-->",
            "<f:opaque/>",
        ] {
            assert!(text.contains(raw), "{text}");
        }
        let reopened = CT_Styles::from_xml(&saved).unwrap();
        assert_eq!(
            reopened.styles[0]
                .rpr
                .as_ref()
                .unwrap()
                .font_ascii
                .as_deref(),
            Some("B")
        );
        assert_eq!(
            reopened.styles[0].ppr.as_ref().unwrap().keep_next,
            Some(true)
        );
    }

    #[test]
    fn fx200_duplicate_style_property_owners_keep_empty_final_owner_and_foreign_peers() {
        let source = format!(
            r#"<w:styles xmlns:w="{W_NS}" xmlns:f="urn:foreign"><w:style w:type="paragraph" w:styleId="Imported"><w:name w:val="Imported"/><w:pPr><w:keepNext/></w:pPr><w:pPr f:last='&#65;'/><w:rPr><w:b/></w:rPr><f:rPr f:keep='peer'/><w:rPr f:last='&#66;'><w:rFonts w:ascii='A'/></w:rPr></w:style></w:styles>"#
        );
        let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        assert!(styles.styles[0].ppr.as_ref().unwrap().keep_next.is_none());
        assert!(styles.styles[0].rpr.as_ref().unwrap().bold.is_none());
        styles.styles[0].rpr.as_mut().unwrap().font_ascii = None;
        let saved = styles.to_xml().unwrap();
        let text = std::str::from_utf8(&saved).unwrap();
        for raw in [
            "<w:b/>",
            "<w:keepNext/>",
            "f:last='&#65;'",
            "f:last='&#66;'",
            "f:keep='peer'",
        ] {
            assert!(text.contains(raw), "{text}");
        }
        let first = text.find("<w:b/>").unwrap();
        let peer = text.find("f:keep='peer'").unwrap();
        let last = text.find("f:last='&#66;'").unwrap();
        assert!(first < peer && peer < last, "{text}");
        let reopened = CT_Styles::from_xml(&saved).unwrap();
        let style = &reopened.styles[0];
        assert!(
            style.rpr.as_ref().unwrap().bold.is_none()
                && style.rpr.as_ref().unwrap().font_ascii.is_none()
        );
        assert!(style.ppr.as_ref().unwrap().keep_next.is_none());
        styles.styles[0].rpr = None;
        let cleared = styles.to_xml().unwrap();
        let reopened = CT_Styles::from_xml(&cleared).unwrap();
        assert!(reopened.styles[0].rpr.is_none());
        assert!(
            std::str::from_utf8(&cleared)
                .unwrap()
                .contains("f:keep='peer'")
        );
    }
    #[test]
    fn fx200_style_border_container_edit_retains_aliased_root_and_opaque_payload() {
        let source = format!(
            r#"<w:styles xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:foreign"><w:style w:type="paragraph" w:styleId="Imported"><q:pPr f:outer='&#65;'><q:pBdr f:keep='&#66;'><q:bottom q:val='single' f:edge='&#67;'/><!--border--><f:opaque>  keep  </f:opaque><f:bottom f:val='foreign'/></q:pBdr><q:keepNext/></q:pPr></w:style></w:styles>"#
        );
        let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        let edge = styles.styles[0]
            .ppr
            .as_mut()
            .unwrap()
            .borders
            .as_mut()
            .unwrap()
            .bottom
            .as_mut()
            .unwrap();
        edge.val = crate::shared::ST_Border::Double;
        edge.sz = Some(8);
        edge.color = Some("123456".to_owned());
        let saved = styles.to_xml().unwrap();
        let text = std::str::from_utf8(&saved).unwrap();
        for raw in [
            "f:outer='&#65;'",
            "f:keep='&#66;'",
            "f:edge='&#67;'",
            "<!--border-->",
            "<f:opaque>  keep  </f:opaque>",
            "<f:bottom f:val='foreign'/>",
        ] {
            assert!(text.contains(raw), "{text}");
        }
        let reopened = CT_Styles::from_xml(&saved).unwrap();
        let properties = reopened.styles[0].ppr.as_ref().unwrap();
        let border = properties
            .borders
            .as_ref()
            .unwrap()
            .bottom
            .as_ref()
            .unwrap();
        assert_eq!(border.val, crate::shared::ST_Border::Double);
        assert_eq!(border.sz, Some(8));
        assert_eq!(border.color.as_deref(), Some("123456"));
        assert_eq!(properties.keep_next, Some(true));
        assert_eq!(reopened.to_xml().unwrap(), saved);
    }

    #[test]
    fn fx200_duplicate_style_border_clear_keeps_payload_but_suppresses_earlier_edges() {
        let source = format!(
            r#"<w:styles xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:foreign"><w:style w:type="paragraph" w:styleId="Imported"><w:pPr><q:pBdr f:first='&#65;'><q:top q:val='single'/><f:opaque first='same'/></q:pBdr><f:pBdr f:keep='foreign'/><q:pBdr f:last='&#66;'><q:bottom q:val='double'/><!--last--><f:opaque last='same'/></q:pBdr><w:keepNext/></w:pPr></w:style></w:styles>"#
        );
        let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        assert!(
            styles.styles[0]
                .ppr
                .as_ref()
                .unwrap()
                .borders
                .as_ref()
                .unwrap()
                .bottom
                .is_some()
        );
        styles.styles[0].ppr.as_mut().unwrap().borders = None;
        let saved = styles.to_xml().unwrap();
        let text = std::str::from_utf8(&saved).unwrap();
        for raw in [
            "f:first='&#65;'",
            "f:last='&#66;'",
            "<f:opaque first='same'/>",
            "<f:opaque last='same'/>",
            "<!--last-->",
            "<f:pBdr f:keep='foreign'/>",
        ] {
            assert!(text.contains(raw), "{text}");
        }
        assert!(text.find("f:first='&#65;'").unwrap() < text.find("f:keep='foreign'").unwrap());
        assert!(text.find("f:keep='foreign'").unwrap() < text.find("f:last='&#66;'").unwrap());
        let reopened = CT_Styles::from_xml(&saved).unwrap();
        let properties = reopened.styles[0].ppr.as_ref().unwrap();
        let border = properties.borders.as_ref().unwrap();
        assert!(
            border.top.is_none()
                && border.bottom.is_none()
                && border.left.is_none()
                && border.right.is_none()
                && border.between.is_none()
                && border.bar.is_none()
        );
        assert_eq!(properties.keep_next, Some(true));
        assert_eq!(reopened.to_xml().unwrap(), saved);
    }

    #[test]
    fn fx200_direct_style_reader_restores_both_trim_flags_and_opaque_sibling_whitespace() {
        for property in [
            "<w:pPr><w:keepNext/></w:pPr>",
            "<f:pPr><f:payload>  inner  </f:payload></f:pPr>",
            "<w:rPr><w:b/></w:rPr>",
            "<f:rPr><f:payload>  inner  </f:payload></f:rPr>",
        ] {
            for (trim_start, trim_end) in [(false, false), (false, true), (true, false)] {
                let source = format!(
                    r#"<w:style xmlns:w="{W_NS}" xmlns:f="urn:foreign" w:type="paragraph" w:styleId="Direct">{property}<f:opaque>  keep  </f:opaque></w:style>"#
                );
                let mut reader = Reader::from_reader(source.as_bytes());
                reader.config_mut().trim_text_start = trim_start;
                reader.config_mut().trim_text_end = trim_end;
                let Event::Start(start) = reader.read_event().unwrap() else {
                    panic!("style root missing")
                };
                let style = CT_Style::from_xml(&mut reader, &start).unwrap();
                assert_eq!(reader.config().trim_text_start, trim_start);
                assert_eq!(reader.config().trim_text_end, trim_end);
                let expected = match (trim_start, trim_end) {
                    (false, false) => ">  keep  </f:opaque>",
                    (false, true) => ">  keep</f:opaque>",
                    _ => ">keep  </f:opaque>",
                };
                assert!(
                    style
                        .extra_xml
                        .iter()
                        .any(|(_, raw)| std::str::from_utf8(raw).unwrap().contains(expected)),
                    "{style:?}"
                );
            }
            let opening = &property[..property.find('>').unwrap() + 1];
            let malformed = format!(
                r#"<w:style xmlns:w="{W_NS}" xmlns:f="urn:foreign" w:type="paragraph" w:styleId="Direct">{opening}</f:wrong></w:style>"#
            );
            let mut reader = Reader::from_reader(malformed.as_bytes());
            reader.config_mut().trim_text(false);
            let Event::Start(start) = reader.read_event().unwrap() else {
                panic!("style root missing")
            };
            assert!(CT_Style::from_xml(&mut reader, &start).is_err());
            assert!(!reader.config().trim_text_start && !reader.config().trim_text_end);
        }
    }
    #[test]
    fn fx200_started_style_border_edges_match_empty_projection_and_keep_source_on_updates() {
        for prefix in ["w", "q"] {
            let source = format!(
                r#"<w:styles xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:foreign"><w:style w:type="paragraph" w:styleId="Started"><{prefix}:pPr><{prefix}:pBdr><{prefix}:bottom {prefix}:val='single' f:edge='&#65;'><f:opaque>  keep  </f:opaque><!--edge--></{prefix}:bottom></{prefix}:pBdr></{prefix}:pPr></w:style></w:styles>"#
            );
            let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
            let original = styles.to_xml().unwrap();
            let before = styles.styles[0]
                .ppr
                .as_ref()
                .unwrap()
                .borders
                .as_ref()
                .unwrap()
                .bottom
                .as_ref()
                .unwrap();
            assert_eq!(before.val, crate::shared::ST_Border::Single);
            assert!(before.source_xml.is_some());
            assert_eq!(
                CT_Styles::from_xml(&original).unwrap().to_xml().unwrap(),
                original
            );
            let edge = styles.styles[0]
                .ppr
                .as_mut()
                .unwrap()
                .borders
                .as_mut()
                .unwrap()
                .bottom
                .as_mut()
                .unwrap();
            edge.val = crate::shared::ST_Border::Double;
            edge.sz = Some(8);
            edge.color = Some("123456".to_owned());
            let saved = styles.to_xml().unwrap();
            let text = std::str::from_utf8(&saved).unwrap();
            for raw in [
                "f:edge='&#65;'",
                "<f:opaque>  keep  </f:opaque>",
                "<!--edge-->",
            ] {
                assert!(text.contains(raw), "{text}");
            }
            assert!(text.contains(&format!("</{prefix}:bottom>")), "{text}");
            let reopened = CT_Styles::from_xml(&saved).unwrap();
            let actual = reopened.styles[0]
                .ppr
                .as_ref()
                .unwrap()
                .borders
                .as_ref()
                .unwrap()
                .bottom
                .as_ref()
                .unwrap();
            assert_eq!(actual.val, crate::shared::ST_Border::Double);
            assert_eq!(actual.sz, Some(8));
            assert_eq!(actual.color.as_deref(), Some("123456"));
            assert_eq!(reopened.to_xml().unwrap(), saved);
            let empty = format!(
                r#"<w:pPr xmlns:w="{W_NS}"><w:pBdr><w:bottom w:val="double" w:sz="8" w:color="123456"/></w:pBdr></w:pPr>"#
            );
            let canonical =
                crate::numbering::parse_scoped_ppr(empty.as_bytes(), &["w".to_owned()]).unwrap();
            let expected = canonical.borders.as_ref().unwrap().bottom.as_ref().unwrap();
            assert_eq!(
                (actual.val, actual.sz, actual.color.as_deref()),
                (expected.val, expected.sz, expected.color.as_deref())
            );
        }
    }
    #[test]
    fn fx200_style_border_opaque_descendants_keep_bytes_and_never_become_direct_edges() {
        for opaque in [
            r#"<f:opaque><q:bottom q:val='double'></q:bottom></f:opaque>"#,
            r#"<f:opaque xmlns:q='urn:shadow'><q:bottom q:val='double'></q:bottom><w:left w:val='double'/></f:opaque>"#,
        ] {
            let source = format!(
                r#"<w:styles xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:foreign"><w:style w:type="paragraph" w:styleId="Opaque"><q:pPr><q:pBdr>{opaque}<q:right q:val='single' f:edge='&#65;'><f:inside>  real  </f:inside></q:right></q:pBdr></q:pPr></w:style></w:styles>"#
            );
            let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
            let borders = styles.styles[0]
                .ppr
                .as_ref()
                .unwrap()
                .borders
                .as_ref()
                .unwrap();
            assert!(borders.bottom.is_none() && borders.left.is_none());
            assert_eq!(
                borders.right.as_ref().unwrap().val,
                crate::shared::ST_Border::Single
            );
            let noop = styles.to_xml().unwrap();
            assert!(std::str::from_utf8(&noop).unwrap().contains(opaque));
            styles.styles[0]
                .ppr
                .as_mut()
                .unwrap()
                .borders
                .as_mut()
                .unwrap()
                .right
                .as_mut()
                .unwrap()
                .val = crate::shared::ST_Border::Double;
            let saved = styles.to_xml().unwrap();
            let text = std::str::from_utf8(&saved).unwrap();
            assert!(
                text.contains(opaque)
                    && text.contains("<f:inside>  real  </f:inside>")
                    && text.contains("f:edge='&#65;'")
            );
            let reopened = CT_Styles::from_xml(&saved).unwrap();
            let actual = reopened.styles[0]
                .ppr
                .as_ref()
                .unwrap()
                .borders
                .as_ref()
                .unwrap();
            assert!(actual.bottom.is_none() && actual.left.is_none());
            assert_eq!(
                actual.right.as_ref().unwrap().val,
                crate::shared::ST_Border::Double
            );
            assert_eq!(reopened.to_xml().unwrap(), saved);
        }
    }

    #[test]
    fn fx200_started_logical_style_border_edges_update_once_without_payload_duplication() {
        for (physical, logical) in [("start", "left"), ("end", "right")] {
            let source = format!(
                r#"<w:styles xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:foreign"><w:style w:type="paragraph" w:styleId="Logical"><q:pPr><q:pBdr f:container='&#65;'><q:{physical} q:val='single' f:edge='&#66;'><f:payload>  unique  </f:payload><!--unique--></q:{physical}></q:pBdr></q:pPr></w:style></w:styles>"#
            );
            let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
            let initial = styles.to_xml().unwrap();
            assert_eq!(
                CT_Styles::from_xml(&initial).unwrap().to_xml().unwrap(),
                initial
            );
            for (value, size, color) in [
                (crate::shared::ST_Border::Double, 8, "123456"),
                (crate::shared::ST_Border::Single, 12, "654321"),
            ] {
                let borders = styles.styles[0]
                    .ppr
                    .as_mut()
                    .unwrap()
                    .borders
                    .as_mut()
                    .unwrap();
                let edge = if logical == "left" {
                    borders.left.as_mut().unwrap()
                } else {
                    borders.right.as_mut().unwrap()
                };
                edge.val = value;
                edge.sz = Some(size);
                edge.color = Some(color.to_owned());
                let saved = styles.to_xml().unwrap();
                let text = std::str::from_utf8(&saved).unwrap();
                assert_eq!(
                    text.matches(&format!("<q:{physical} ")).count(),
                    1,
                    "{text}"
                );
                assert_eq!(
                    text.matches(&format!("</q:{physical}>")).count(),
                    1,
                    "{text}"
                );
                assert_eq!(
                    text.matches("<f:payload>  unique  </f:payload>").count(),
                    1,
                    "{text}"
                );
                assert_eq!(text.matches("<!--unique-->").count(), 1, "{text}");
                assert!(text.contains("f:edge='&#66;'") && text.contains("f:container='&#65;'"));
                styles = CT_Styles::from_xml(&saved).unwrap();
                let borders = styles.styles[0]
                    .ppr
                    .as_ref()
                    .unwrap()
                    .borders
                    .as_ref()
                    .unwrap();
                let actual = if logical == "left" {
                    borders.left.as_ref().unwrap()
                } else {
                    borders.right.as_ref().unwrap()
                };
                assert_eq!(
                    (actual.val, actual.sz, actual.color.as_deref()),
                    (value, Some(size), Some(color))
                );
                assert_eq!(styles.to_xml().unwrap(), saved);
            }
        }
    }

    #[test]
    fn fx200_style_partial_border_clear_removes_all_aliases_without_touching_siblings() {
        let source = format!(
            r#"<w:styles xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:f"><w:style w:type="paragraph" w:styleId="Partial"><q:pPr><q:pBdr f:root='&#65;'><q:start q:val='single' f:gone='yes'><f:gone>owned</f:gone></q:start><q:left q:val='double'/><!--keep--><q:end q:val='single' f:stay='&#66;'><f:stay>  body  </f:stay></q:end><f:left f:val='foreign'/></q:pBdr></q:pPr></w:style></w:styles>"#
        );
        let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        styles.styles[0]
            .ppr
            .as_mut()
            .unwrap()
            .borders
            .as_mut()
            .unwrap()
            .left = None;
        let saved = styles.to_xml().unwrap();
        let text = std::str::from_utf8(&saved).unwrap();
        assert!(!text.contains("<q:start") && !text.contains("<q:left"));
        for exact in [
            "f:root='&#65;'",
            "<!--keep-->",
            "f:stay='&#66;'",
            "<f:stay>  body  </f:stay>",
            "<f:left f:val='foreign'/>",
        ] {
            assert!(text.contains(exact), "{text}");
        }
        let reopened = CT_Styles::from_xml(&saved).unwrap();
        let borders = reopened.styles[0]
            .ppr
            .as_ref()
            .unwrap()
            .borders
            .as_ref()
            .unwrap();
        assert!(borders.left.is_none());
        assert_eq!(
            borders.right.as_ref().unwrap().val,
            crate::shared::ST_Border::Single
        );
        assert_eq!(reopened.to_xml().unwrap(), saved);
    }
    #[test]
    fn fx200_changed_style_scalar_keeps_physical_foreign_attributes_and_started_payload() {
        for started in [false, true] {
            let leaf = if started {
                "<q:u q:val='single' f:keep='&#65;'><f:opaque>  keep  </f:opaque><!--inside--></q:u>"
            } else {
                "<q:u q:val='single' f:keep='&#65;'/>"
            };
            let source = format!(
                r#"<w:styles xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:f="urn:foreign"><w:style w:type="paragraph" w:styleId="Scalar"><q:rPr f:root='&#66;'>{leaf}<q:b/></q:rPr></w:style></w:styles>"#
            );
            let mut styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
            styles.styles[0].rpr.as_mut().unwrap().underline =
                Some(crate::shared::ST_Underline::Double);
            let saved = styles.to_xml().unwrap();
            let text = std::str::from_utf8(&saved).unwrap();
            assert!(
                text.contains("f:keep='&#65;'")
                    && text.contains("f:root='&#66;'")
                    && text.contains("<q:b/>"),
                "{text}"
            );
            if started {
                assert!(
                    text.contains("<f:opaque>  keep  </f:opaque><!--inside-->"),
                    "{text}"
                );
            }
            let reopened = CT_Styles::from_xml(&saved).unwrap();
            assert_eq!(
                reopened.styles[0].rpr.as_ref().unwrap().underline,
                Some(crate::shared::ST_Underline::Double)
            );
            assert_eq!(reopened.to_xml().unwrap(), saved);
        }
    }

    #[test]
    fn full_styles_omit_only_selected_declarations_across_all_five_layers() {
        let cases = [
            ("run", "rPr", "<w:b/>"),
            ("paragraph", "pPr", "<w:keepNext/>"),
            ("table", "tblPr", "<w:tblW w:w=\"120\" w:type=\"dxa\"/>"),
            (
                "row",
                "trPr",
                "<w:trHeight w:val=\"120\" w:hRule=\"atLeast\"/>",
            ),
            ("cell", "tcPr", "<w:tcW w:w=\"120\" w:type=\"dxa\"/>"),
        ];
        let mut failures = Vec::new();
        let mut visited = 0;
        for (name, owner, children) in cases {
            for conditional in [false, true] {
                let property = format!("<w:{owner} xmlns:w=\"{W_NS}\">{children}</w:{owner}>");
                let body = if conditional {
                    format!("<w:tblStylePr w:type=\"firstRow\">{property}</w:tblStylePr>")
                } else {
                    property.clone()
                };
                let source = format!(
                    "<w:styles xmlns:w=\"{W_NS}\"><w:style w:type=\"table\" w:styleId=\"Probe\">{body}</w:style></w:styles>"
                );
                let styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
                assert_eq!(styles.styles.len(), 1);
                assert_eq!(
                    styles.styles[0].conditional_table_styles.len(),
                    usize::from(conditional)
                );
                let mut fragment = Writer::new(Vec::new());
                styles.styles[0].to_xml(&mut fragment).unwrap();
                let fragment = String::from_utf8(fragment.into_inner()).unwrap();
                let saved = String::from_utf8(styles.to_xml().unwrap()).unwrap();
                let key = format!("xmlns:w=\"{W_NS}\"");
                let conservative = fragment.contains(&key);
                let canonical = !conditional && matches!(name, "row" | "cell");
                let expected_body = if canonical {
                    format!("<w:{owner}>{children}</w:{owner}>")
                } else {
                    let retained = if conditional {
                        styles.styles[0].conditional_table_styles[0]
                            .raw_xml
                            .as_slice()
                    } else if name == "table" {
                        styles.styles[0].table_properties_xml.as_deref().unwrap()
                    } else {
                        let rank = if name == "run" { 21 } else { 20 };
                        &styles.styles[0]
                            .modeled_xml
                            .iter()
                            .find(|(slot, _)| *slot == rank)
                            .unwrap()
                            .1
                    };
                    assert!(
                        retained
                            .windows(property.len())
                            .any(|bytes| bytes == property.as_bytes()),
                        "retained input property: {name} conditional={conditional}"
                    );
                    std::str::from_utf8(retained).unwrap().to_owned()
                };
                let expected_fragment = format!(
                    "<w:style w:type=\"table\" w:styleId=\"Probe\">{expected_body}</w:style>"
                );
                assert_eq!(
                    fragment, expected_fragment,
                    "{name} conditional={conditional}"
                );
                assert_eq!(
                    conservative, !canonical,
                    "{name} conditional={conditional}: {fragment}"
                );
                let declarations = saved.matches(&key).count();
                let reopened = CT_Styles::from_xml(saved.as_bytes()).unwrap();
                let stable = reopened.to_xml().unwrap() == saved.as_bytes();
                println!(
                    "F357_FIVE_LAYER name={name} conditional={conditional} conservative={conservative} declarations={declarations} stable={stable}"
                );
                if declarations != 1 || !stable {
                    failures.push((name, conditional, conservative, declarations, stable));
                }
                visited += 1;
            }
        }
        assert_eq!(visited, 10);
        assert!(failures.is_empty(), "{failures:?}");
    }

    #[test]
    fn full_styles_keep_earlier_property_and_default_owners_exact() {
        let w = format!("xmlns:w=\"{W_NS}\"");
        let earlier = format!("<w:pPr {w}><w:spacing w:before=\"11\"/></w:pPr>");
        let selected = format!("<w:pPr {w}><w:spacing w:before=\"22\"/></w:pPr>");
        let source = format!(
            "<w:styles {w}><w:docDefaults><w:pPrDefault>{earlier}{selected}</w:pPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:styleId=\"Probe\">{earlier}{selected}</w:style></w:styles>"
        );
        let styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        assert_eq!(
            styles.styles[0].ppr.as_ref().unwrap().space_before,
            Some(crate::units::Twips(22))
        );
        assert_eq!(
            styles
                .doc_defaults
                .as_ref()
                .unwrap()
                .ppr
                .as_ref()
                .unwrap()
                .space_before,
            Some(crate::units::Twips(22))
        );
        let saved = String::from_utf8(styles.to_xml().unwrap()).unwrap();
        let old_count = saved.matches(&earlier).count();
        let selected_count = saved.matches(&selected).count();
        let normalized = "<w:pPr><w:spacing w:before=\"22\"/></w:pPr>";
        let normalized_count = saved.matches(normalized).count();
        println!(
            "F357_LAST_OWNER earlier={old_count} selected={selected_count} normalized={normalized_count}"
        );
        assert_eq!(
            (old_count, selected_count, normalized_count),
            (2, 0, 2),
            "{saved}"
        );
    }

    #[test]
    fn full_styles_qualify_nested_typed_owners_without_touching_opaque_peers() {
        let cases = [
            ("nested-run", "<w:pPr><w:rPr><w:b/></w:rPr></w:pPr>"),
            (
                "tabs",
                "<w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"120\"/><w:tab w:val=\"right\" w:pos=\"240\"/></w:tabs></w:pPr>",
            ),
            (
                "section",
                "<w:pPr><w:sectPr><w:cols w:num=\"2\"><w:col w:w=\"120\"/><w:col w:w=\"240\"/></w:cols></w:sectPr></w:pPr>",
            ),
            (
                "borders",
                "<w:tblPr><w:tblBorders><w:top w:val=\"single\"/><w:bottom w:val=\"double\"/></w:tblBorders></w:tblPr>",
            ),
        ];
        let mut failures = Vec::new();
        for (name, body) in cases {
            let source = format!(
                "<w:styles xmlns:w=\"{W_NS}\" xmlns:f=\"urn:opaque\"><w:style w:type=\"table\" w:styleId=\"Probe\">{body}<f:opaque xmlns:w=\"{W_NS}\" f:keep='&#65;'><w:pPr><w:keepNext/></w:pPr></f:opaque></w:style></w:styles>"
            );
            let styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
            let saved = String::from_utf8(styles.to_xml().unwrap()).unwrap();
            let opaque = format!("<f:opaque xmlns:w=\"{W_NS}\" f:keep='&#65;'");
            let preserved = saved.contains(&opaque)
                && saved.contains("<w:pPr><w:keepNext/></w:pPr></f:opaque>");
            let declarations = saved.matches(&format!("xmlns:w=\"{W_NS}\"")).count();
            println!("F357_NESTED name={name} opaque={preserved} declarations={declarations}");
            if !preserved || declarations != 2 {
                failures.push((name, preserved, declarations));
            }
        }
        assert!(failures.is_empty(), "{failures:?}");
    }

    #[test]
    fn full_styles_scalar_first_owner_differs_from_grouped_property_last_owner() {
        let source = format!(
            "<w:styles xmlns:w=\"{W_NS}\" xmlns:f=\"urn:owners\"><w:style w:type=\"paragraph\" w:styleId=\"Probe\"><w:name xmlns:w=\"{W_NS}\" f:owner='first' w:val='First'/><w:name xmlns:w=\"{W_NS}\" f:owner='second' w:val='Last'/><w:rPr><w:rFonts xmlns:w=\"{W_NS}\" w:ascii='Earlier'/><w:rFonts xmlns:w=\"{W_NS}\" w:hAnsi='Later'/></w:rPr></w:style></w:styles>"
        );
        let styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        let properties = styles.styles[0].rpr.as_ref().unwrap();
        assert_eq!(properties.font_ascii.as_deref(), Some("Earlier"));
        assert_eq!(properties.font_hansi.as_deref(), Some("Later"));
        let saved = String::from_utf8(styles.to_xml().unwrap()).unwrap();
        let first_start = saved.find("<w:name").unwrap();
        let first_end = saved[first_start..].find('>').unwrap() + first_start;
        let selected = &saved[first_start..=first_end];
        assert!(
            selected.contains("f:owner=\"first\"") || selected.contains("f:owner='first'"),
            "{saved}"
        );
        let earlier = format!("<w:rFonts xmlns:w=\"{W_NS}\" w:ascii='Earlier'/>");
        let later = "<w:rFonts w:hAnsi='Later'/>";
        let first_qualified = !selected.contains("xmlns:w=");
        let earlier_preserved = saved.contains(&earlier);
        let later_qualified = saved.contains(later);
        println!(
            "F357_GROUPED first={first_qualified} earlier={earlier_preserved} later={later_qualified}"
        );
        assert!(
            first_qualified && earlier_preserved && later_qualified,
            "{saved}"
        );
    }
    #[test]
    fn fx469_later_omitted_underline_clears_the_reader_selection() {
        let first = r#"<w:u w:val="single"/>"#;
        for last in [
            r#"<w:u w:color="0000FF"/>"#,
            r#"<w:u w:val="unknownValue"/>"#,
        ] {
            let xml = format!(r#"<w:rPr xmlns:w="{W_NS}">{first}{last}</w:rPr>"#);
            let mut reader = Reader::from_reader(xml.as_bytes());
            assert!(matches!(reader.read_event().unwrap(), Event::Start(_)));
            let mut layer = StylesLayerObservation::new();
            let run = CT_RPr::from_xml_with_styles_observation(
                &mut reader,
                &["w".to_owned()],
                &[],
                None,
                None,
                Some(&mut layer),
                None,
            )
            .unwrap();
            assert_eq!(run.underline, None);
            assert!(layer.pending.is_none());
            assert_eq!(layer.rows.len(), 1);
            let row = &layer.rows[0];
            assert!(row.family == StylesLayerFamily::Run);
            assert!(row.selection == StylesSelection::Cleared);
            assert_eq!(row.occurrence, 1);
            assert_eq!(&xml.as_bytes()[row.source.clone()], last.as_bytes());
        }
    }

    #[test]
    fn active_run_assignment_rows_keep_successful_groups_and_original_reader_facts() {
        let source = format!(
            "<w:rPr xmlns:w=\"{W_NS}\"><w:rFonts w:ascii='Earlier'/><w:rFonts/><w:rFonts w:hAnsi='Later'/><w:rFonts/><w:lang w:val='en'/><w:lang/><w:color w:val='AABBCC'/><w:color/><w:spacing w:val='12'/><w:spacing/><w:b w:val='1'/><w:b w:val='1'/><f:rFonts xmlns:f='urn:foreign' f:ascii='Foreign'/></w:rPr>"
        );
        let mut observed_reader = Reader::from_reader(source.as_bytes());
        assert!(matches!(
            observed_reader.read_event().unwrap(),
            Event::Start(_)
        ));
        let mut observation = StylesLayerObservation::new();
        let observed = CT_RPr::from_xml_with_styles_observation(
            &mut observed_reader,
            &["w".to_owned()],
            &[],
            None,
            None,
            Some(&mut observation),
            None,
        )
        .unwrap();
        let mut plain_reader = Reader::from_reader(source.as_bytes());
        assert!(matches!(
            plain_reader.read_event().unwrap(),
            Event::Start(_)
        ));
        let plain = CT_RPr::from_xml(&mut plain_reader).unwrap();
        assert_eq!(observed, plain);
        assert_eq!(observed.font_ascii.as_deref(), Some("Earlier"));
        assert_eq!(observed.font_hansi.as_deref(), Some("Later"));
        assert_eq!(observed.language.as_deref(), Some("en"));
        assert_eq!(observed.color.as_deref(), Some("AABBCC"));
        assert_eq!(observed.bold, Some(true));
        assert_eq!(observed.spacing, Some(crate::units::Twips(12)));
        assert!(observation.pending.is_none());
        assert_eq!(observation.rows.len(), 5);
        for expected in [
            "<w:rFonts w:hAnsi='Later'/>",
            "<w:lang w:val='en'/>",
            "<w:color w:val='AABBCC'/>",
            "<w:b w:val='1'/>",
            "<w:spacing w:val='12'/>",
        ] {
            let start = source.rfind(expected).unwrap();
            let range = start..start + expected.len();
            assert!(
                observation.rows.iter().any(|row| {
                    row.family == StylesLayerFamily::Run
                        && matches!(row.selection, StylesSelection::Selected)
                        && row.source == range
                        && row.item.is_none()
                }),
                "missing actual last assignment {expected}"
            );
        }
        let mut observed_xml = Writer::new(Vec::new());
        observed.to_xml(&mut observed_xml).unwrap();
        let mut plain_xml = Writer::new(Vec::new());
        plain.to_xml(&mut plain_xml).unwrap();
        assert_eq!(observed_xml.into_inner(), plain_xml.into_inner());
        println!("F357_ACTIVE_RUN actual_rows=5 old_model=true old_fragment=true");
    }

    #[test]
    fn captured_paragraph_children_keep_actual_parent_epochs_and_source_spans() {
        let source = concat!(
            "<w:pPr xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:x='urn:opaque'>",
            "<w:pBdr><w:top w:val='single'/></w:pBdr>",
            "<w:pBdr><w:bottom w:val='double'/></w:pBdr>",
            "<w:tabs><w:tab w:val='left' w:pos='120'/>",
            "<x:opaque><w:tab w:val='right' w:pos='999'/></x:opaque>",
            "<w:tab w:val='center' w:pos='240'/></w:tabs></w:pPr>"
        );
        let mut observation = StylesLayerObservation::new();
        let observed = crate::numbering::parse_scoped_ppr_with_styles_observation(
            source.as_bytes(),
            &[],
            None,
            Some(&mut observation),
        )
        .unwrap();
        let plain = parse_scoped_ppr(source.as_bytes(), &[]).unwrap();
        assert_eq!(observed, plain);
        assert!(observation.pending.is_none());
        assert!(!observation.vetoed);
        for expected in [
            "<w:bottom w:val='double'/>",
            "<w:tab w:val='left' w:pos='120'/>",
            "<w:tab w:val='center' w:pos='240'/>",
        ] {
            let start = source.find(expected).unwrap();
            assert!(
                observation.rows.iter().any(|row| {
                    matches!(row.selection, StylesSelection::Selected)
                        && row.source == (start..start + expected.len())
                }),
                "missing transported actual child {expected}"
            );
        }
        for excluded in [
            "<w:top w:val='single'/>",
            "<w:tab w:val='right' w:pos='999'/>",
        ] {
            let start = source.find(excluded).unwrap();
            assert!(
                !observation.rows.iter().any(|row| {
                    matches!(row.selection, StylesSelection::Selected)
                        && row.source == (start..start + excluded.len())
                }),
                "retired or opaque child gained ownership {excluded}"
            );
        }
        let vector_items = observation
            .rows
            .iter()
            .filter(|row| {
                row.family == StylesLayerFamily::Tabs
                    && row.slot != u8::MAX
                    && matches!(row.selection, StylesSelection::Selected)
            })
            .map(|row| row.item)
            .collect::<Vec<_>>();
        assert_eq!(vector_items, vec![Some(0), Some(1)]);
        let mut observed_xml = Writer::new(Vec::new());
        observed.to_xml(&mut observed_xml).unwrap();
        let mut plain_xml = Writer::new(Vec::new());
        plain.to_xml(&mut plain_xml).unwrap();
        assert_eq!(observed_xml.into_inner(), plain_xml.into_inner());
        println!(
            "F357_CAPTURED_CHILDREN actual=3 retired=1 opaque=1 old_model=true old_fragment=true"
        );
    }

    #[test]
    fn scalar_emission_tracks_real_first_snapshot_and_excludes_extra_xml() {
        let source = concat!(
            "<w:styles xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:x='urn:opaque'>",
            "<w:style w:type='paragraph' w:styleId='Observed'>",
            "<w:name xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' ",
            "xmlns:x='urn:opaque' w:val='Same' x:owner='first'/>",
            "<w:name w:val='Same' x:owner='second'/>",
            "<w:basedOn w:val='Base'/><w:next w:val='Next'/><w:link w:val='Linked'/>",
            "<w:autoRedefine/><w:hidden/><w:uiPriority w:val='4'/>",
            "<w:semiHidden/><w:unhideWhenUsed/><w:qFormat/><w:locked/>",
            "<x:opaque><w:name w:val='Opaque'/></x:opaque>",
            "</w:style></w:styles>"
        );
        let styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        let style = styles.get_by_id("Observed").unwrap();
        let mut ordinary = Writer::new(Vec::new());
        style.to_xml(&mut ordinary).unwrap();
        let position = std::cell::Cell::new(0);
        let mut observed = Writer::new(StylesWriteOutput {
            bytes: Vec::new(),
            position: &position,
        });
        let mut layer = StylesLayerObservation::new();
        let mut observer = StylesWriterObservation {
            position: &position,
            layer: &mut layer,
        };
        style
            .write_xml_with_styles(&mut observed, Some(&mut observer), None)
            .unwrap();
        let emitted = observed.into_inner().bytes;
        assert_eq!(emitted, ordinary.into_inner());
        assert_eq!(position.get(), emitted.len());
        assert!(layer.pending.is_none());
        assert!(!layer.vetoed);
        assert_eq!(layer.rows.len(), 11);
        for (slot, local) in [
            (0, "name"),
            (2, "basedOn"),
            (3, "next"),
            (4, "link"),
            (5, "autoRedefine"),
            (6, "hidden"),
            (7, "uiPriority"),
            (8, "semiHidden"),
            (9, "unhideWhenUsed"),
            (10, "qFormat"),
            (11, "locked"),
        ] {
            let owners = layer
                .rows
                .iter()
                .filter(|row| {
                    row.family == StylesLayerFamily::StyleScalar
                        && row.slot == slot
                        && matches!(row.selection, StylesSelection::Selected)
                })
                .collect::<Vec<_>>();
            assert_eq!(owners.len(), 1, "missing real producer {local}");
            let span = owners[0].emitted.clone().unwrap();
            assert!(emitted[span].starts_with(format!("<w:{local}").as_bytes()));
        }
        let name = layer
            .rows
            .iter()
            .find(|row| row.slot == 0)
            .unwrap()
            .emitted
            .clone()
            .unwrap();
        let actual_name = std::str::from_utf8(&emitted[name]).unwrap();
        assert!(actual_name.contains("x:owner='first'"));
        assert!(!actual_name.contains("second"));
        assert!(std::str::from_utf8(&emitted).unwrap().contains("Opaque"));
        assert!(!layer.rows.iter().any(|row| {
            row.emitted.as_ref().is_some_and(|span| {
                emitted[span.clone()]
                    .windows(6)
                    .any(|bytes| bytes == b"Opaque")
            })
        }));
        let plan = styles.full_publication_plan().unwrap();
        assert!(plan.pending.is_none());
        assert_eq!(plan.units.len(), 1);
        assert_eq!(plan.roots.len(), 11);
        for root in &plan.roots {
            assert_eq!(root.unit, 0);
            assert!(root.parent.is_none());
            assert!(root.family == StylesLayerFamily::StyleScalar);
            assert!([0, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11].contains(&root.slot));
            assert!(root.span.start >= plan.units[0].span.start);
            assert!(root.span.end <= plan.units[0].span.end);
            assert!(plan.xml[root.span.clone()].starts_with(b"<w:"));
        }
        println!("F357_SCALAR_EMISSION producers=11 first=true extras=false old_fragment=true");
    }
    #[test]
    fn selected_paragraph_replay_transports_only_actual_last_group_rows() {
        let source = concat!(
            "<w:styles xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'>",
            "<w:style w:type='paragraph' w:styleId='Copies'><w:name w:val='Copies'/>",
            "<w:pPr><w:spacing w:before='999'/></w:pPr>",
            "<w:pPr><w:spacing w:before='10'/><w:spacing w:after='20'/>",
            "<w:pBdr><w:bottom w:val='single'/></w:pBdr>",
            "<x:opaque xmlns:x='urn:opaque'><w:spacing w:before='777'/></x:opaque>",
            "</w:pPr></w:style></w:styles>"
        );
        let styles = CT_Styles::from_xml(source.as_bytes()).unwrap();
        let style = styles.get_by_id("Copies").unwrap();
        let mut ordinary = Writer::new(Vec::new());
        style.to_xml(&mut ordinary).unwrap();
        let plan = styles.full_publication_plan().unwrap();
        assert!(plan.pending.is_none());
        assert_eq!(plan.units.len(), 1);
        assert_eq!(
            &plan.xml[plan.units[0].span.clone()],
            ordinary.get_ref().as_slice()
        );
        for expected in ["<w:spacing w:after='20'/>", "<w:bottom w:val='single'/>"] {
            let bytes = expected.as_bytes();
            let start = plan
                .xml
                .windows(bytes.len())
                .position(|part| part == bytes)
                .unwrap();
            assert!(
                plan.roots
                    .iter()
                    .any(|root| root.span == (start..start + bytes.len())),
                "expected_xml={expected} expected_range={:?} actual_owned_ranges={:?}",
                start..start + bytes.len(),
                plan.roots.iter().map(|root| &root.span).collect::<Vec<_>>()
            );
        }
        for excluded in [
            "<w:spacing w:before='999'/>",
            "<w:spacing w:before='10'/>",
            "<w:spacing w:before='777'/>",
        ] {
            let bytes = excluded.as_bytes();
            let start = plan
                .xml
                .windows(bytes.len())
                .position(|part| part == bytes)
                .unwrap();
            assert!(
                !plan
                    .roots
                    .iter()
                    .any(|root| root.span == (start..start + bytes.len()))
            );
        }
        let property = plan
            .roots
            .iter()
            .filter(|root| root.family == StylesLayerFamily::StyleProperty && root.slot == 20)
            .collect::<Vec<_>>();
        assert_eq!(property.len(), 1);
        let selected = &plan.xml[property[0].span.clone()];
        assert!(
            selected
                .windows(b"<w:spacing w:before='10'/>".len())
                .any(|part| part == b"<w:spacing w:before='10'/>")
        );
        assert!(
            !selected
                .windows(b"<w:spacing w:before='999'/>".len())
                .any(|part| part == b"<w:spacing w:before='999'/>")
        );
        for root in &plan.roots {
            if let Some(parent) = root.parent {
                assert!(plan.roots[parent].span.start <= root.span.start);
                assert!(plan.roots[parent].span.end >= root.span.end);
                assert_ne!(plan.roots[parent].span, root.span);
            }
        }
        let run_source = concat!(
            "<w:styles xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:x='urn:opaque'>",
            "<w:style w:type='paragraph' w:styleId='RunCopies'><w:rPr>",
            "<w:rFonts w:ascii='Earlier'></w:rFonts>",
            "<w:rFonts w:hAnsi='Later'></w:rFonts><w:rFonts/>",
            "<x:rFonts w:ascii='Foreign'/>",
            "<w:fitText w:val='10' w:id='2'/>",
            "<w:spacing w:val='12'/><w:spacing/>",
            "</w:rPr></w:style></w:styles>"
        );
        let runs = CT_Styles::from_xml(run_source.as_bytes()).unwrap();
        let run_style = runs.get_by_id("RunCopies").unwrap();
        let run = run_style.rpr.as_ref().unwrap();
        assert_eq!(run.font_ascii.as_deref(), Some("Earlier"));
        assert_eq!(run.font_hansi.as_deref(), Some("Later"));
        assert_eq!(run.spacing, Some(crate::units::Twips(12)));
        let mut ordinary = Writer::new(Vec::new());
        run_style.to_xml(&mut ordinary).unwrap();
        let plan = runs.full_publication_plan().unwrap();
        assert!(plan.pending.is_none());
        assert_eq!(
            &plan.xml[plan.units[0].span.clone()],
            ordinary.get_ref().as_slice()
        );
        for expected in [
            "<w:rFonts w:hAnsi='Later'></w:rFonts>",
            "<w:fitText w:val='10' w:id='2'/>",
            "<w:spacing w:val='12'/>",
        ] {
            let bytes = expected.as_bytes();
            let start = plan
                .xml
                .windows(bytes.len())
                .position(|part| part == bytes)
                .unwrap();
            assert!(
                plan.roots
                    .iter()
                    .any(|root| root.span == (start..start + bytes.len())),
                "actual projection/copy winner was not transported: {expected}"
            );
        }
        for excluded in [
            "<w:rFonts w:ascii='Earlier'></w:rFonts>",
            "<w:rFonts/>",
            "<x:rFonts w:ascii='Foreign'/>",
            "<w:spacing/>",
        ] {
            let bytes = excluded.as_bytes();
            let start = plan
                .xml
                .windows(bytes.len())
                .position(|part| part == bytes)
                .unwrap();
            assert!(
                !plan
                    .roots
                    .iter()
                    .any(|root| root.span == (start..start + bytes.len())),
                "nonwinner or foreign root gained transport: {excluded}"
            );
        }
        println!(
            "F357_SELECTED_COPY selected_group=1 actual_children=2 earlier=false opaque=false old_fragment=true"
        );
    }
    #[test]
    fn generated_default_wrappers_keep_actual_property_parent_geometry() {
        let styles = CT_Styles::new_default();
        let defaults = styles.doc_defaults.as_ref().unwrap();
        assert!(defaults.source_xml.is_none());
        let mut ordinary = Writer::new(Vec::new());
        defaults.to_xml(&mut ordinary).unwrap();
        let plan = styles.full_publication_plan().unwrap();
        assert!(plan.pending.is_none());
        assert!(matches!(plan.units[0].kind, StylesUnitKind::Defaults));
        assert_eq!(
            &plan.xml[plan.units[0].span.clone()],
            ordinary.get_ref().as_slice()
        );
        let roots = plan
            .roots
            .iter()
            .enumerate()
            .filter(|(_, root)| root.unit == 0)
            .collect::<Vec<_>>();
        let structural_roots = roots
            .iter()
            .copied()
            .filter(|(_, root)| {
                root.family == StylesLayerFamily::Defaults
                    || (root.slot == u8::MAX
                        && matches!(
                            root.family,
                            StylesLayerFamily::Run | StylesLayerFamily::Paragraph
                        ))
            })
            .collect::<Vec<_>>();
        assert_eq!(structural_roots.len(), 4);
        for (family, wrapper_slot, wrapper, property) in [
            (
                StylesLayerFamily::Run,
                0,
                b"<w:rPrDefault>".as_slice(),
                b"<w:rPr".as_slice(),
            ),
            (
                StylesLayerFamily::Paragraph,
                1,
                b"<w:pPrDefault>".as_slice(),
                b"<w:pPr".as_slice(),
            ),
        ] {
            let (parent, wrapper_root) = roots
                .iter()
                .copied()
                .find(|(_, root)| {
                    root.family == StylesLayerFamily::Defaults && root.slot == wrapper_slot
                })
                .unwrap();
            assert!(wrapper_root.parent.is_none());
            assert!(plan.xml[wrapper_root.span.clone()].starts_with(wrapper));
            let children = roots
                .iter()
                .copied()
                .filter(|(_, root)| root.parent == Some(parent) && root.family == family)
                .collect::<Vec<_>>();
            assert_eq!(children.len(), 1);
            let child = children[0].1;
            assert!(child.span.start > wrapper_root.span.start);
            assert!(child.span.end < wrapper_root.span.end);
            assert!(plan.xml[child.span.clone()].starts_with(property));
        }
        let run_root = roots
            .iter()
            .copied()
            .find(|(_, root)| root.family == StylesLayerFamily::Run && root.slot == u8::MAX)
            .unwrap()
            .0;
        let run_leaves = roots
            .iter()
            .copied()
            .filter(|(_, root)| {
                root.family == StylesLayerFamily::Run
                    && root.slot != u8::MAX
                    && root.parent == Some(run_root)
            })
            .collect::<Vec<_>>();
        assert_eq!(run_leaves.len(), 3);
        for (slot, local) in [(1, "rFonts"), (23, "sz"), (24, "szCs")] {
            let selected = run_leaves
                .iter()
                .find(|(_, root)| root.slot == slot)
                .unwrap()
                .1;
            assert!(plan.xml[selected.span.clone()].starts_with(format!("<w:{local}").as_bytes()));
        }
        let mut replay = CT_Styles::from_xml(
            concat!(
                "<w:styles xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'>",
                "<w:docDefaults><w:rPrDefault><w:rPr>",
                "<w:b xmlns:x='urn:opaque' x:note='keep' w:val='1'/>",
                "<x:opaque xmlns:x='urn:opaque'>OPAQUE</x:opaque>",
                "</w:rPr></w:rPrDefault></w:docDefaults></w:styles>"
            )
            .as_bytes(),
        )
        .unwrap();
        let defaults = replay.doc_defaults.as_mut().unwrap();
        assert!(defaults.source_xml.is_some());
        assert!(!defaults.rpr.as_ref().unwrap().revision_xml.is_empty());
        // A real public model operation selects the ordinary generated path.
        // The actual parsed inner property/carrier facts remain intact.
        defaults.source_xml = None;
        let mut ordinary = Writer::new(Vec::new());
        defaults.to_xml(&mut ordinary).unwrap();
        let plan = replay.full_publication_plan().unwrap();
        assert!(plan.pending.is_none());
        assert_eq!(
            &plan.xml[plan.units[0].span.clone()],
            ordinary.get_ref().as_slice()
        );
        let bold = plan
            .roots
            .iter()
            .filter(|root| {
                root.unit == 0 && root.family == StylesLayerFamily::Run && root.slot == 2
            })
            .collect::<Vec<_>>();
        assert_eq!(bold.len(), 1);
        let actual = std::str::from_utf8(&plan.xml[bold[0].span.clone()]).unwrap();
        assert!(actual.starts_with("<w:b"));
        assert!(actual.contains("note=") && actual.contains("keep"));
        assert!(std::str::from_utf8(&plan.xml).unwrap().contains("OPAQUE"));
        assert!(
            !plan
                .roots
                .iter()
                .any(|root| { plan.xml[root.span.clone()].starts_with(b"<x:opaque") })
        );
        let parent = bold[0].parent.unwrap();
        assert!(plan.roots[parent].family == StylesLayerFamily::Run);
        assert_eq!(plan.roots[parent].slot, u8::MAX);
        assert!(plan.roots[parent].span.start < bold[0].span.start);
        assert!(plan.roots[parent].span.end > bold[0].span.end);
        println!(
            "F357_GENERATED_DEFAULTS wrappers=2 properties=2 real_parents=true old_fragment=true"
        );
    }
    #[test]
    fn generated_paragraph_nested_writers_keep_actual_owner_geometry() {
        use crate::borders::{CT_BorderEdge, CT_PBdr, CT_TabStop, CT_Tabs};
        use crate::shared::{ST_Border, ST_TabJc};
        let mut styles = CT_Styles::new_default();
        let defaults = styles.doc_defaults.as_mut().unwrap();
        let ppr = defaults.ppr.as_mut().unwrap();
        assert!(ppr.revision_xml.is_empty());
        ppr.num_ilvl = Some(2);
        ppr.num_id = Some(11);
        ppr.borders = Some(Box::new(CT_PBdr {
            top: Some(CT_BorderEdge {
                val: ST_Border::Single,
                sz: Some(8),
                space: None,
                color: None,
                extra_attributes: Vec::new(),
                source_xml: None,
            }),
            ..Default::default()
        }));
        ppr.tabs = Some(CT_Tabs {
            tabs: vec![CT_TabStop {
                val: ST_TabJc::Left,
                pos: crate::units::Twips(720),
                leader: None,
                source_occurrence: None,
            }],
        });
        let mut ordinary = Writer::new(Vec::new());
        defaults.to_xml(&mut ordinary).unwrap();
        let plan = styles.full_publication_plan().unwrap();
        assert!(plan.pending.is_none());
        assert_eq!(
            &plan.xml[plan.units[0].span.clone()],
            ordinary.get_ref().as_slice()
        );
        for (family, slot, local) in [
            (StylesLayerFamily::Paragraph, 6, "numPr"),
            (StylesLayerFamily::Numbering, 0, "ilvl"),
            (StylesLayerFamily::Numbering, 1, "numId"),
            (StylesLayerFamily::ParagraphBorders, 0, "top"),
            (StylesLayerFamily::Tabs, 0, "tab"),
        ] {
            let found = plan
                .roots
                .iter()
                .filter(|root| root.unit == 0 && root.family == family && root.slot == slot)
                .collect::<Vec<_>>();
            assert_eq!(found.len(), 1, "{local}");
            let root = found[0];
            assert!(plan.xml[root.span.clone()].starts_with(format!("<w:{local}").as_bytes()));
            let parent = &plan.roots[root.parent.expect("actual nested owner")];
            assert!(parent.span.start < root.span.start && root.span.end < parent.span.end);
        }
        for (family, parent_slot) in [
            (StylesLayerFamily::Tabs, 10),
            (StylesLayerFamily::ParagraphBorders, 8),
        ] {
            let leaf = plan
                .roots
                .iter()
                .find(|root| root.unit == 0 && root.family == family && root.slot == 0)
                .unwrap();
            let parent = &plan.roots[leaf.parent.unwrap()];
            // One physical root aliases the PPr field and nested typed frame.
            assert!(parent.family == StylesLayerFamily::Paragraph && parent.slot == parent_slot);
        }
        println!("F357_GENERATED_PARAGRAPH nested=5 old_fragment=true actual_parents=true");
    }
    #[test]
    fn generated_table_layers_keep_real_nested_writers_and_opaque_boundaries() {
        let mut styles = CT_Styles::from_xml(concat!(
            "<w:styles xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:x='urn:opaque'>",
            "<w:style w:type='table' w:styleId='Generated'>",
            "<w:tblPr><w:tblW w:w='4200' w:type='dxa'/>",
            "<w:tblBorders><w:top w:val='single'/><x:opaque>KEEP</x:opaque></w:tblBorders>",
            "<w:tblCellMar><w:top w:w='80' w:type='dxa'/><w:left w:w='90' w:type='dxa'/></w:tblCellMar>",
            "</w:tblPr><w:trPr><w:gridBefore w:val='2'/><w:hidden/></w:trPr>",
            "<w:tcPr><w:tcW w:w='2100' w:type='dxa'/><w:tcBorders><w:bottom w:val='double'/></w:tcBorders>",
            "<w:tcMar><w:right w:w='100' w:type='dxa'/></w:tcMar></w:tcPr>",
            "</w:style></w:styles>"
        ).as_bytes()).unwrap();
        let style = &mut styles.styles[0];
        assert!(style.table_properties_xml.is_some());
        // The existing public original-state fields choose the real canonical writer.
        style.table_properties_original = None;
        style.table_properties_xml = None;
        let mut ordinary = Writer::new(Vec::new());
        style.to_xml(&mut ordinary).unwrap();
        let plan = styles.full_publication_plan().unwrap();
        assert!(plan.pending.is_none());
        assert_eq!(
            &plan.xml[plan.units[0].span.clone()],
            ordinary.get_ref().as_slice()
        );
        for (family, slot, local) in [
            (StylesLayerFamily::Table, u8::MAX, "tblPr"),
            (StylesLayerFamily::Row, u8::MAX, "trPr"),
            (StylesLayerFamily::Cell, u8::MAX, "tcPr"),
            (StylesLayerFamily::Table, 6, "tblW"),
            (StylesLayerFamily::Row, 2, "gridBefore"),
            (StylesLayerFamily::Cell, 1, "tcW"),
        ] {
            let roots = plan
                .roots
                .iter()
                .filter(|root| root.unit == 0 && root.family == family && root.slot == slot)
                .collect::<Vec<_>>();
            assert_eq!(roots.len(), 1, "{local}");
            assert!(plan.xml[roots[0].span.clone()].starts_with(format!("<w:{local}").as_bytes()));
        }
        let nested = plan
            .roots
            .iter()
            .filter(|root| {
                root.unit == 0
                    && matches!(
                        root.family,
                        StylesLayerFamily::TableBorders | StylesLayerFamily::Margins
                    )
            })
            .collect::<Vec<_>>();
        assert_eq!(nested.len(), 5);
        for child in nested {
            let parent = &plan.roots[child.parent.expect("real table property parent")];
            assert!(matches!(
                parent.family,
                StylesLayerFamily::Table | StylesLayerFamily::Cell
            ));
            assert!(parent.span.start < child.span.start && child.span.end < parent.span.end);
            assert!(
                !plan.xml[child.span.clone()]
                    .windows(4)
                    .any(|part| part == b"KEEP")
            );
        }
        assert!(std::str::from_utf8(&plan.xml).unwrap().contains("KEEP"));
        println!("F357_GENERATED_TABLE layers=3 nested=5 opaque=false old_fragment=true");
    }
    #[test]
    fn retained_paragraph_tabs_keep_real_copy_merge_and_alias_geometry() {
        let mut visited = Vec::new();
        for (label, change, count) in [
            ("copy", 0, 1),
            ("edit", 1, 1),
            ("grow", 2, 2),
            ("clear", 3, 0),
        ] {
            let mut styles = CT_Styles::from_xml(concat!(
                "<w:styles xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:z='http://schemas.openxmlformats.org/wordprocessingml/2006/main'>",
                "<w:docDefaults><w:pPrDefault><w:pPr>",
                "<z:tabs xmlns:x='urn:opaque' x:owner='keep'><z:tab z:val='left' z:pos='720'/><x:opaque>KEEP</x:opaque></z:tabs>",
                "</w:pPr></w:pPrDefault></w:docDefaults></w:styles>"
            ).as_bytes()).unwrap();
            let defaults = styles.doc_defaults.as_mut().unwrap();
            assert!(defaults.source_xml.is_some());
            defaults.source_xml = None;
            let ppr = defaults.ppr.as_mut().unwrap();
            assert_eq!(ppr.tabs.as_ref().unwrap().tabs.len(), 1);
            assert!(ppr.tab_source().is_some());
            match change {
                0 => {}
                1 => ppr.tabs.as_mut().unwrap().tabs[0].pos = crate::units::Twips(900),
                2 => ppr
                    .tabs
                    .as_mut()
                    .unwrap()
                    .tabs
                    .push(crate::borders::CT_TabStop {
                        val: crate::shared::ST_TabJc::Right,
                        pos: crate::units::Twips(1440),
                        leader: None,
                        source_occurrence: None,
                    }),
                3 => ppr.tabs = None,
                _ => unreachable!(),
            }
            let mut ordinary = Writer::new(Vec::new());
            defaults.to_xml(&mut ordinary).unwrap();
            let plan = styles.full_publication_plan().unwrap();
            assert!(plan.pending.is_none(), "{label}");
            assert_eq!(
                &plan.xml[plan.units[0].span.clone()],
                ordinary.get_ref().as_slice(),
                "{label}"
            );
            assert!(std::str::from_utf8(&plan.xml).unwrap().contains("KEEP"));
            let leaves = plan
                .roots
                .iter()
                .filter(|root| {
                    root.unit == 0 && root.family == StylesLayerFamily::Tabs && root.slot == 0
                })
                .collect::<Vec<_>>();
            assert_eq!(leaves.len(), count, "{label}");
            let roots = plan
                .roots
                .iter()
                .filter(|root| {
                    root.unit == 0 && root.family == StylesLayerFamily::Tabs && root.slot == u8::MAX
                })
                .collect::<Vec<_>>();
            assert_eq!(roots.len(), usize::from(count > 0), "{label}");
            for leaf in leaves {
                assert!(plan.xml[leaf.span.clone()].starts_with(b"<z:tab"));
                let parent = &plan.roots[leaf.parent.expect("real retained tabs parent")];
                assert!(parent.family == StylesLayerFamily::Tabs && parent.slot == u8::MAX);
                assert!(parent.span.start < leaf.span.start && leaf.span.end < parent.span.end);
                assert!(
                    !plan.xml[leaf.span.clone()]
                        .windows(4)
                        .any(|bytes| bytes == b"KEEP")
                );
            }
            visited.push(label);
        }
        assert_eq!(visited, ["copy", "edit", "grow", "clear"]);
        println!(
            "F357_RETAINED_TABS cases=4 actual_copy_merge=true alias=true opaque=false clear=true old_fragment=true"
        );
    }
    #[test]
    fn retained_paragraph_borders_keep_only_the_real_selected_alias_owner() {
        let mut visited = Vec::new();
        for (label, change, count) in [
            ("copy", 0, 2),
            ("edit", 1, 2),
            ("grow", 2, 3),
            ("clear", 3, 0),
        ] {
            let mut styles = CT_Styles::from_xml(concat!(
                "<w:styles xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:z='http://schemas.openxmlformats.org/wordprocessingml/2006/main'>",
                "<w:docDefaults><w:pPrDefault><w:pPr>",
                "<z:pBdr xmlns:x='urn:opaque'><z:top z:val='single'/><z:start z:val='single' x:owner='early'/><x:opaque>KEEP</x:opaque><z:left z:val='double' x:owner='last'/></z:pBdr>",
                "</w:pPr></w:pPrDefault></w:docDefaults></w:styles>"
            ).as_bytes()).unwrap();
            let defaults = styles.doc_defaults.as_mut().unwrap();
            assert!(defaults.source_xml.is_some());
            defaults.source_xml = None;
            let ppr = defaults.ppr.as_mut().unwrap();
            assert!(ppr.borders.as_ref().unwrap().left.is_some());
            match change {
                0 => {}
                1 => {
                    ppr.borders.as_mut().unwrap().left.as_mut().unwrap().val =
                        crate::shared::ST_Border::Single
                }
                2 => {
                    ppr.borders.as_mut().unwrap().bottom = Some(crate::borders::CT_BorderEdge {
                        val: crate::shared::ST_Border::Single,
                        sz: Some(8),
                        space: None,
                        color: None,
                        extra_attributes: Vec::new(),
                        source_xml: None,
                    })
                }
                3 => ppr.borders = None,
                _ => unreachable!(),
            }
            let mut ordinary = Writer::new(Vec::new());
            defaults.to_xml(&mut ordinary).unwrap();
            let plan = styles.full_publication_plan().unwrap();
            assert!(plan.pending.is_none(), "{label}");
            assert_eq!(
                &plan.xml[plan.units[0].span.clone()],
                ordinary.get_ref().as_slice(),
                "{label}"
            );
            assert!(std::str::from_utf8(&plan.xml).unwrap().contains("KEEP"));
            let leaves = plan
                .roots
                .iter()
                .filter(|root| {
                    root.unit == 0
                        && root.family == StylesLayerFamily::ParagraphBorders
                        && root.slot != u8::MAX
                })
                .collect::<Vec<_>>();
            assert_eq!(leaves.len(), count, "{label}");
            for leaf in leaves {
                let xml = std::str::from_utf8(&plan.xml[leaf.span.clone()]).unwrap();
                assert!(!xml.contains("early"), "{label}");
                assert!(!xml.contains("KEEP"), "{label}");
                if leaf.slot == 2 {
                    assert!(xml.contains("last"), "{label}");
                }
                let parent = &plan.roots[leaf.parent.expect("actual selected pBdr")];
                assert_eq!(parent.unit, leaf.unit, "{label}");
                assert!(
                    styles_root_role(parent.family, parent.slot)
                        == (StylesLayerFamily::ParagraphBorders, u8::MAX),
                    "{label}"
                );
                assert!(parent.span.start < leaf.span.start && leaf.span.end < parent.span.end);
                let physical = &plan.xml[parent.span.clone()];
                let mut completed = 0;
                let (root, direct) =
                    defaults_source_children(physical, Some(&mut completed), None).unwrap();
                assert_eq!(completed, physical.len(), "{label}");
                assert_eq!(root.name().as_ref(), b"z:pBdr", "{label}");
                assert!(
                    namespace_bindings_at(&root, &[])
                        .unwrap()
                        .iter()
                        .any(|(prefix, uri)| prefix == "z" && uri == W_NS),
                    "{label}: the actual retained border owner must bind its Word alias"
                );
                assert!(
                    direct.iter().any(|raw| raw.as_slice() == xml.as_bytes()),
                    "{label}: the leaf must be a direct physical child of the chosen border"
                );
            }
            visited.push(label);
        }
        assert_eq!(visited, ["copy", "edit", "grow", "clear"]);
        println!(
            "F357_RETAINED_BORDERS cases=4 actual_copy_merge=true last_alias=true opaque=false clear=true old_fragment=true"
        );
    }
    #[test]
    fn f408_pgmar_styles_interval_tracks_actual_retained_or_generated_bytes() {
        let margin = "<w:pgMar w:top='11' w:right='22' w:bottom='33' w:left='44' w:header='55' w:footer='66' w:gutter='0'/>";
        let input = format!(
            r#"<w:styles xmlns:w="{W_NS}"><w:docDefaults><w:pPrDefault><w:pPr><w:sectPr>{margin}</w:sectPr></w:pPr></w:pPrDefault></w:docDefaults></w:styles>"#
        );
        let mut styles = CT_Styles::from_xml(input.as_bytes()).unwrap();
        styles.doc_defaults.as_mut().unwrap().source_xml = None;
        let interval = |styles: &CT_Styles| {
            let plan = styles.full_publication_plan().unwrap();
            assert!(plan.pending.is_none());
            let roots = plan
                .roots
                .iter()
                .filter(|root| {
                    root.unit == 0 && root.family == StylesLayerFamily::Section && root.slot == 6
                })
                .collect::<Vec<_>>();
            assert!(roots.len() <= 1);
            roots.first().map(|root| {
                let parent = &plan.roots[root.parent.expect("actual section owner")];
                assert!(parent.span.start < root.span.start && root.span.end < parent.span.end);
                std::str::from_utf8(&plan.xml[root.span.clone()])
                    .unwrap()
                    .to_owned()
            })
        };
        assert_eq!(interval(&styles).as_deref(), Some(margin));
        styles
            .doc_defaults
            .as_mut()
            .unwrap()
            .ppr
            .as_mut()
            .unwrap()
            .sect_pr
            .as_mut()
            .unwrap()
            .gutter = Some(crate::units::Twips(9));
        assert_eq!(
            interval(&styles).as_deref(),
            Some(
                r#"<w:pgMar w:top="11" w:right="22" w:bottom="33" w:left="44" w:gutter="9" w:header="55" w:footer="66"/>"#
            )
        );
        let section = styles
            .doc_defaults
            .as_mut()
            .unwrap()
            .ppr
            .as_mut()
            .unwrap()
            .sect_pr
            .as_mut()
            .unwrap();
        section.margin_top = None;
        section.margin_right = None;
        section.margin_bottom = None;
        section.margin_left = None;
        section.header_distance = None;
        section.footer_distance = None;
        section.gutter = None;
        assert_eq!(interval(&styles), None);
    }

    #[test]
    fn generated_style_properties_and_section_children_keep_real_geometry() {
        let mut styles = CT_Styles::from_xml(concat!(
            "<w:styles xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'>",
            "<w:docDefaults><w:pPrDefault><w:pPr><w:sectPr xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'>",
            "<w:headerReference w:type='default' r:id='rId1'/><w:footerReference w:type='default' r:id='rId2'/>",
            "<w:footnotePr><w:numStart w:val='3'/><w:footnote w:id='2'/></w:footnotePr>",
            "<w:endnotePr><w:numFmt w:val='decimal'/></w:endnotePr>",
            "<w:type w:val='continuous'/><w:pgSz w:w='12240' w:h='15840'/>",
            "<w:pgBorders><w:top w:val='single'/><w:bottom w:val='double'/></w:pgBorders>",
            "<w:cols w:num='2'><w:col w:w='1200' w:space='80'/><w:col w:w='1300'/></w:cols>",
            "</w:sectPr></w:pPr></w:pPrDefault></w:docDefaults></w:styles>"
        ).as_bytes()).unwrap();
        let defaults = styles.doc_defaults.as_mut().unwrap();
        defaults.source_xml = None;
        let section = defaults.ppr.as_mut().unwrap().sect_pr.as_mut().unwrap();
        // Imported reader facts are asserted before the separate authored producer.
        assert_eq!(section.header_refs.len(), 1);
        assert_eq!(section.header_refs[0].rel_id, "rId1");
        assert_eq!(
            section.header_refs[0].hdr_ftr_type,
            crate::header_footer::HdrFtrType::Default
        );
        assert_eq!(section.footer_refs.len(), 1);
        assert_eq!(section.footer_refs[0].rel_id, "rId2");
        assert_eq!(
            section.footer_refs[0].hdr_ftr_type,
            crate::header_footer::HdrFtrType::Default
        );
        section.header_refs.clear();
        section.footer_refs.clear();
        section.header_refs.push(crate::header_footer::HdrFtrRef {
            hdr_ftr_type: crate::header_footer::HdrFtrType::Default,
            rel_id: "rId1".into(),
        });
        section.footer_refs.push(crate::header_footer::HdrFtrRef {
            hdr_ftr_type: crate::header_footer::HdrFtrType::Default,
            rel_id: "rId2".into(),
        });
        section.title_pg = Some(true);
        section.text_direction = Some("tbRl".into());
        section.doc_grid = Some(Box::new(crate::document::CT_DocGrid {
            line_pitch: Some(crate::units::Twips(360)),
            ..Default::default()
        }));
        assert_eq!(section.header_refs.len(), 1);
        assert_eq!(section.footer_refs.len(), 1);
        assert_eq!(section.columns.as_ref().unwrap().columns.len(), 2);
        let mut detached = Writer::new(Vec::new());
        defaults.to_xml(&mut detached).unwrap();
        let detached = String::from_utf8(detached.into_inner()).unwrap();
        assert!(detached.contains(
            r#"<w:sectPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#
        ));
        assert_eq!(detached.matches(r#" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#).count(), 2);

        let plan = styles.full_publication_plan().unwrap();
        assert!(plan.pending.is_none());
        let mut reader = Reader::from_reader(plan.xml.as_slice());
        assert!(matches!(reader.read_event().unwrap(), Event::Decl(_)));
        let Event::Start(root) = reader.read_event().unwrap() else {
            panic!("generated styles publication root");
        };
        assert_eq!(root.name().as_ref(), b"w:styles");
        let ordinary = {
            let _scope = crate::text::emitted_binding_scope(&root, false, false).unwrap();
            let mut ordinary = Writer::new(Vec::new());
            styles
                .doc_defaults
                .as_ref()
                .unwrap()
                .to_xml(&mut ordinary)
                .unwrap();
            ordinary.into_inner()
        };
        let ordinary_xml = std::str::from_utf8(&ordinary).unwrap();
        assert!(ordinary_xml.contains("<w:sectPr>"));
        assert!(!ordinary_xml.contains(" xmlns:r="));
        assert_eq!(&plan.xml[plan.units[0].span.clone()], ordinary.as_slice());
        for (family, slot, expected) in [
            (StylesLayerFamily::Section, 0, 1),
            (StylesLayerFamily::Section, 1, 1),
            (StylesLayerFamily::Section, 2, 1),
            (StylesLayerFamily::Section, 3, 1),
            (StylesLayerFamily::Columns, 0, 2),
            (StylesLayerFamily::PageBorders, 0, 1),
            (StylesLayerFamily::PageBorders, 2, 1),
            (StylesLayerFamily::Notes, 3, 1),
            (StylesLayerFamily::Notes, 5, 1),
        ] {
            let roots = plan
                .roots
                .iter()
                .filter(|root| root.unit == 0 && root.family == family && root.slot == slot)
                .collect::<Vec<_>>();
            assert_eq!(roots.len(), expected);
            for root in roots {
                let parent = &plan.roots[root.parent.expect("actual section owner")];
                assert!(parent.span.start < root.span.start && root.span.end < parent.span.end);
            }
        }
        // Semantic reader slots are independent of serialization order.
        for (slot, expected_name) in [(15, "titlePg"), (13, "textDirection"), (14, "docGrid")] {
            let roots = plan
                .roots
                .iter()
                .filter(|root| {
                    root.unit == 0 && root.family == StylesLayerFamily::Section && root.slot == slot
                })
                .collect::<Vec<_>>();
            assert_eq!(roots.len(), 1, "{expected_name}");
            let mut reader = Reader::from_reader(&plan.xml[roots[0].span.clone()]);
            let event = reader.read_event().unwrap();
            let (Event::Start(root) | Event::Empty(root)) = event else {
                panic!("actual generated section element required")
            };
            assert_eq!(
                root.name().as_ref(),
                format!("w:{expected_name}").as_bytes()
            );
        }
        let mut generated = CT_Styles::new_default();
        generated.doc_defaults = None;
        generated.styles.truncate(1);
        let style = &mut generated.styles[0];
        assert!(style.modeled_xml.is_empty());
        style.ppr = Some(CT_PPr {
            keep_next: Some(true),
            ..Default::default()
        });
        style.rpr = Some(CT_RPr {
            bold: Some(true),
            ..Default::default()
        });
        let mut ordinary = Writer::new(Vec::new());
        style.to_xml(&mut ordinary).unwrap();
        let plan = generated.full_publication_plan().unwrap();
        assert!(plan.pending.is_none());
        assert_eq!(
            &plan.xml[plan.units[0].span.clone()],
            ordinary.get_ref().as_slice()
        );
        for (family, slot, outer_slot, parent_name, child_name) in [
            (StylesLayerFamily::Paragraph, 1, 20, "w:pPr", "w:keepNext"),
            (StylesLayerFamily::Run, 2, 21, "w:rPr", "w:b"),
        ] {
            let leaves = plan
                .roots
                .iter()
                .filter(|root| root.unit == 0 && root.family == family && root.slot == slot)
                .collect::<Vec<_>>();
            assert_eq!(leaves.len(), 1);
            let parent = &plan.roots[leaves[0].parent.expect("generated main property")];
            assert!(parent.family == StylesLayerFamily::StyleProperty);
            assert_eq!(parent.slot, outer_slot);
            assert_eq!(parent.unit, 0);
            assert_eq!(leaves[0].unit, parent.unit);
            assert!(
                plan.units[0].span.start <= parent.span.start
                    && parent.span.end <= plan.units[0].span.end
            );
            assert!(
                parent.span.start < leaves[0].span.start && leaves[0].span.end < parent.span.end
            );
            for (span, expected_name) in
                [(&parent.span, parent_name), (&leaves[0].span, child_name)]
            {
                let wrapped = format!(
                    "<root xmlns:w='{W_NS}'>{}</root>",
                    std::str::from_utf8(&plan.xml[span.clone()]).unwrap()
                );
                let mut reader = quick_xml::NsReader::from_reader(wrapped.as_bytes());
                reader.read_resolved_event().unwrap();
                let (namespace, event) = reader.read_resolved_event().unwrap();
                assert!(
                    matches!(namespace, quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(uri)) if uri == W_NS.as_bytes()),
                    "{expected_name}: Word QName"
                );
                let (Event::Start(root) | Event::Empty(root)) = event else {
                    panic!("{expected_name}: actual property root required")
                };
                assert_eq!(root.name().as_ref(), expected_name.as_bytes());
            }
        }
        println!(
            "F357_GENERATED_SECTION references=2 columns=2 borders=2 notes=2 main_properties=2 old_fragment=true"
        );
    }
    #[test]
    fn generated_conditional_items_keep_distinct_five_layer_parents() {
        let mut styles = CT_Styles::from_xml(concat!(
            "<w:styles xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:x='urn:opaque'>",
            "<w:style w:type='table' w:styleId='Conditional'>",
            "<w:tblStylePr w:type='firstRow'><w:pPr><w:keepLines/></w:pPr><w:rPr><w:b/></w:rPr>",
            "<w:tblPr><w:tblW w:w='4000' w:type='dxa'/></w:tblPr><w:trPr><w:tblHeader/></w:trPr><w:tcPr><w:gridSpan w:val='2'/></w:tcPr><x:opaque>FIRST</x:opaque></w:tblStylePr>",
            "<w:tblStylePr w:type='lastRow'><w:pPr><w:keepLines/></w:pPr><w:rPr><w:i/></w:rPr>",
            "<w:tblPr><w:tblW w:w='4100' w:type='dxa'/></w:tblPr><w:trPr><w:tblHeader/></w:trPr><w:tcPr><w:gridSpan w:val='3'/></w:tcPr><x:opaque>LAST</x:opaque></w:tblStylePr>",
            "</w:style></w:styles>"
        ).as_bytes()).unwrap();
        assert_eq!(styles.styles[0].conditional_table_styles.len(), 2);
        for conditional in &mut styles.styles[0].conditional_table_styles {
            assert!(conditional.region.is_some());
            conditional.paragraph_properties.as_mut().unwrap().keep_next = Some(true);
        }
        let mut ordinary = Writer::new(Vec::new());
        styles.styles[0].to_xml(&mut ordinary).unwrap();
        let plan = styles.full_publication_plan().unwrap();
        assert!(plan.pending.is_none());
        assert_eq!(
            &plan.xml[plan.units[0].span.clone()],
            ordinary.get_ref().as_slice()
        );
        let regions = plan
            .roots
            .iter()
            .enumerate()
            .filter(|(_, root)| {
                root.unit == 0 && root.family == StylesLayerFamily::StyleProperty && root.slot == 25
            })
            .collect::<Vec<_>>();
        assert_eq!(regions.len(), 2);
        for (index, (parent, region)) in regions.iter().enumerate() {
            assert!(region.parent.is_none());
            assert!(plan.xml[region.span.clone()].starts_with(b"<w:tblStylePr"));
            for family in [
                StylesLayerFamily::Paragraph,
                StylesLayerFamily::Run,
                StylesLayerFamily::Table,
                StylesLayerFamily::Row,
                StylesLayerFamily::Cell,
            ] {
                let children = plan
                    .roots
                    .iter()
                    .filter(|root| {
                        root.unit == 0
                            && root.parent == Some(*parent)
                            && root.family == family
                            && root.slot == u8::MAX
                    })
                    .collect::<Vec<_>>();
                assert_eq!(children.len(), 1, "region {index}");
                assert!(
                    region.span.start < children[0].span.start
                        && children[0].span.end < region.span.end
                );
            }
        }
        let xml = std::str::from_utf8(&plan.xml).unwrap();
        assert!(xml.contains("FIRST") && xml.contains("LAST"));
        assert!(
            !plan
                .roots
                .iter()
                .any(|root| plan.xml[root.span.clone()].starts_with(b"<x:opaque"))
        );
        println!(
            "F357_GENERATED_CONDITIONAL items=2 layers=10 actual_parents=true opaque=false old_fragment=true"
        );
    }
    #[test]
    fn retained_conditional_copy_keeps_real_five_layer_reader_owners() {
        let known = |region: &str| {
            format!(
                "<w:tblStylePr w:type='{region}'><w:pPr><w:keepNext/></w:pPr><w:rPr><w:b/></w:rPr><w:tblPr><w:tblW w:w='42' w:type='dxa'/></w:tblPr><w:trPr><w:tblHeader/></w:trPr><w:tcPr><w:gridSpan w:val='2'/></w:tcPr><x:opaque>KEEP</x:opaque></w:tblStylePr>"
            )
        };
        let unknown = "<w:tblStylePr w:type='unknown'><w:rPr><w:i/></w:rPr></w:tblStylePr>";
        let cases = [
            (
                "known-unknown",
                format!("{}{unknown}", known("firstRow")),
                vec![0],
            ),
            (
                "unknown-known",
                format!("{unknown}{}", known("firstRow")),
                vec![1],
            ),
            (
                "multiple-known",
                format!("{}{}", known("firstRow"), known("lastRow")),
                vec![0, 1],
            ),
        ];
        let mut visited = Vec::new();
        for (label, body, expected_items) in cases {
            let input = format!(
                "<w:styles xmlns:w='{W_NS}' xmlns:x='urn:opaque'><w:style w:type='table' w:styleId='Retained'>{body}</w:style></w:styles>"
            );
            let styles = CT_Styles::from_xml(input.as_bytes()).unwrap();
            let conditional = &styles.styles[0].conditional_table_styles;
            assert_eq!(conditional.len(), 2);
            assert_eq!(
                conditional
                    .iter()
                    .enumerate()
                    .filter_map(|(item, region)| region.region.is_some().then_some(item))
                    .collect::<Vec<_>>(),
                expected_items,
                "{label}"
            );
            let mut ordinary = Writer::new(Vec::new());
            styles.styles[0].to_xml(&mut ordinary).unwrap();
            let plan = styles.full_publication_plan().unwrap();
            assert!(plan.pending.is_none(), "{label}");
            assert_eq!(
                &plan.xml[plan.units[0].span.clone()],
                ordinary.get_ref(),
                "{label}"
            );
            let regions = plan
                .roots
                .iter()
                .enumerate()
                .filter(|(_, root)| {
                    root.family == StylesLayerFamily::StyleProperty && root.slot == 25
                })
                .collect::<Vec<_>>();
            assert_eq!(regions.len(), expected_items.len(), "{label}");
            for ((owner, region), item) in regions.iter().zip(&expected_items) {
                assert_eq!(
                    &plan.xml[region.span.clone()],
                    conditional[*item].raw_xml.as_slice(),
                    "{label} item {item}"
                );
                assert!(region.parent.is_none());
                for family in [
                    StylesLayerFamily::Paragraph,
                    StylesLayerFamily::Run,
                    StylesLayerFamily::Table,
                    StylesLayerFamily::Row,
                    StylesLayerFamily::Cell,
                ] {
                    let children = plan
                        .roots
                        .iter()
                        .filter(|root| {
                            root.parent == Some(*owner)
                                && styles_root_role(root.family, root.slot) == (family, u8::MAX)
                        })
                        .collect::<Vec<_>>();
                    assert_eq!(children.len(), 1, "one actual conditional child per family");
                    assert!(
                        region.span.start < children[0].span.start
                            && children[0].span.end < region.span.end
                    );
                }
            }
            assert!(std::str::from_utf8(&plan.xml).unwrap().contains("KEEP"));
            assert!(
                !plan
                    .roots
                    .iter()
                    .any(|root| plan.xml[root.span.clone()].starts_with(b"<x:opaque"))
            );
            let (header, _) = styles_publication_root(&plan.xml).unwrap();
            let mut context = StylesUnitRootContext::default();
            context.prepare(&header).unwrap();
            let mut layer = StylesLayerObservation::new();
            let unit_model = styles_read_style_unit(
                &plan.xml[plan.units[0].span.clone()],
                &mut context,
                &mut layer,
            )
            .unwrap();
            assert_eq!(unit_model.conditional_table_styles.len(), 2);
            let vector_rows = layer
                .rows
                .iter()
                .filter(|row| {
                    row.family == StylesLayerFamily::StyleProperty
                        && row.slot == 25
                        && row.selection == StylesSelection::Selected
                })
                .collect::<Vec<_>>();
            assert_eq!(vector_rows.len(), 2, "{label}");
            assert_eq!(
                vector_rows.iter().map(|row| row.item).collect::<Vec<_>>(),
                [Some(0), Some(1)],
                "{label}"
            );
            assert!(vector_rows.iter().all(|row| row.parent.is_none()));
            for ((_, root), item) in regions.iter().zip(&expected_items) {
                let actual = vector_rows
                    .iter()
                    .find(|row| row.item == Some(*item))
                    .unwrap();
                assert_eq!(
                    actual.source,
                    (root.span.start - plan.units[0].span.start)
                        ..(root.span.end - plan.units[0].span.start),
                    "{label} item {item}"
                );
            }
            drop(layer);
            drop(unit_model);
            let mut units = plan.units;
            styles_qualify_publication_units(&plan.xml, &plan.xml, &mut units, &plan.roots)
                .unwrap();
            assert!(
                units.iter().all(|unit| unit.attempted && unit.qualified),
                "{label}"
            );
            assert!(
                styles_qualify_publication_units(&plan.xml, &plan.xml, &mut units, &plan.roots)
                    .is_err()
            );
            visited.push(label);
        }
        assert_eq!(
            visited,
            ["known-unknown", "unknown-known", "multiple-known"]
        );
        println!(
            "F357_RETAINED_CONDITIONAL cases=3 known_items=4 layers=20 actual_items=true unknown=false opaque=false copied=true unit=true retry=error"
        );
    }

    #[test]
    fn typed_numbering_leaf_rows_follow_actual_scope_values_completion_and_copy() {
        let cases = [
            ("plain-empty", "<w:ilvl w:val='2'/>", Some(2), true),
            ("plain-start", "<w:ilvl w:val='2'></w:ilvl>", Some(2), true),
            (
                "nonplain-copy",
                "<w:ilvl w:val='2' x:keep='&#65;'><x:opaque>KEEP</x:opaque></w:ilvl>",
                Some(2),
                true,
            ),
            (
                "nonplain-edit",
                "<w:ilvl w:val='2' x:keep='&#65;'><x:opaque>KEEP</x:opaque></w:ilvl>",
                Some(3),
                true,
            ),
            (
                "local-alias",
                "<a:ilvl xmlns:a='http://schemas.openxmlformats.org/wordprocessingml/2006/main' a:val='2' x:keep='1'/>",
                Some(2),
                true,
            ),
            (
                "inherited-alias",
                "<a:ilvl a:val='2' x:keep='1'/>",
                Some(2),
                true,
            ),
            (
                "numeric-lexical-copy",
                "<w:ilvl w:val='0002' x:keep='1'/>",
                Some(2),
                true,
            ),
            ("clear-plain", "<w:ilvl w:val='2'/>", None, false),
            (
                "clear-nonplain",
                "<w:ilvl w:val='2' x:keep='1'/>",
                None,
                false,
            ),
        ];
        let mut visited = Vec::new();
        for (label, leaf, current, expected_owned) in cases {
            let source = format!(
                "<w:styles xmlns:w='{W_NS}' xmlns:x='urn:opaque'><w:style w:type='paragraph' w:styleId='Provider'><w:pPr><w:numPr xmlns:a='{W_NS}' xmlns:x='urn:opaque'>{leaf}<w:numId w:val='77'/></w:numPr></w:pPr></w:style></w:styles>"
            );
            let mut provider = CT_Styles::from_xml(source.as_bytes()).unwrap();
            let mut paragraph = provider.styles[0].ppr.take().unwrap();
            assert_eq!(paragraph.num_ilvl, Some(2), "{label}");
            assert_eq!(paragraph.num_id, Some(77), "{label}");
            assert!(paragraph.num_ilvl_raw.is_some() && paragraph.num_id_raw.is_some());
            paragraph.num_ilvl = current;
            // Author the real parsed public PPr on an actual source-free style.
            // The mandatory leaf reader/writer remains the production provider.
            let empty = format!(
                "<w:styles xmlns:w='{W_NS}'><w:style w:type='paragraph' w:styleId='Authored'/></w:styles>"
            );
            let mut styles = CT_Styles::from_xml(empty.as_bytes()).unwrap();
            assert!(styles.styles[0].modeled_xml.is_empty());
            styles.styles[0].ppr = Some(paragraph);
            let mut ordinary = Writer::new(Vec::new());
            styles.styles[0].to_xml(&mut ordinary).unwrap();
            let plan = styles.full_publication_plan().unwrap();
            assert!(plan.pending.is_none(), "{label}");
            assert_eq!(
                &plan.xml[plan.units[0].span.clone()],
                ordinary.get_ref(),
                "{label}"
            );
            let leaves = plan
                .roots
                .iter()
                .filter(|root| root.family == StylesLayerFamily::Numbering && root.slot != u8::MAX)
                .collect::<Vec<_>>();
            assert_eq!(
                leaves.iter().filter(|root| root.slot == 0).count(),
                usize::from(expected_owned),
                "{label}"
            );
            assert_eq!(
                leaves.iter().filter(|root| root.slot == 1).count(),
                1,
                "{label}"
            );
            for leaf in leaves {
                let parent = &plan.roots[leaf.parent.expect("actual numPr parent")];
                assert!(
                    styles_root_role(parent.family, parent.slot)
                        == (StylesLayerFamily::Numbering, u8::MAX)
                );
                assert!(
                    parent.span.start < leaf.span.start && leaf.span.end < parent.span.end,
                    "{label}"
                );
                let bytes = &plan.xml[leaf.span.clone()];
                let mut reader = Reader::from_reader(bytes);
                let root = match reader.read_event().unwrap() {
                    Event::Start(root) | Event::Empty(root) => root,
                    _ => panic!("real leaf start"),
                };
                let expected_local = if leaf.slot == 0 {
                    b"ilvl".as_slice()
                } else {
                    b"numId".as_slice()
                };
                assert_eq!(root.local_name().as_ref(), expected_local, "{label}");
                let value = root
                    .attributes()
                    .map(|attribute| attribute.unwrap())
                    .find(|attribute| attribute.key.local_name().as_ref() == b"val")
                    .unwrap();
                let actual = value
                    .decoded_and_normalized_value(XmlVersion::Implicit1_0, root.decoder())
                    .unwrap()
                    .parse::<u32>()
                    .unwrap();
                assert_eq!(
                    Some(actual),
                    if leaf.slot == 0 { current } else { Some(77) },
                    "{label}"
                );
            }
            let text = std::str::from_utf8(&plan.xml).unwrap();
            if label == "nonplain-copy" {
                assert!(text.contains("&#65;") && text.contains("KEEP"));
            }
            if label == "numeric-lexical-copy" {
                assert!(text.contains("0002"));
            }
            if label == "clear-nonplain" {
                assert!(text.contains("x:keep"));
            }
            assert!(
                !plan
                    .roots
                    .iter()
                    .any(|root| plan.xml[root.span.clone()].starts_with(b"<x:opaque"))
            );
            let mut units = plan.units;
            styles_qualify_publication_units(&plan.xml, &plan.xml, &mut units, &plan.roots)
                .unwrap();
            assert!(units.iter().all(|unit| unit.qualified), "{label}");
            visited.push(label);
        }
        assert_eq!(visited.len(), 9);
        println!(
            "F357_TYPED_NUMBERING cases=9 actual_slot_value_scope=true start_empty=true copy_edit_clear=true aliases=true opaque=false unit=true"
        );
    }

    #[test]
    fn typed_numbering_completion_is_confined_and_old_errors_dominate_metadata() {
        let mut parent = BytesStart::new("w:numPr");
        parent.push_attribute(("xmlns:w", W_NS));
        let _parent_scope = crate::text::emitted_binding_scope(&parent, true, false).unwrap();
        let parent_frame = crate::text::emitted_bindings();
        let prefixes = vec![
            "w".to_owned(),
            crate::numbering::namespace_binding("w", W_NS),
        ];
        let cases = [
            ("empty", "<w:ilvl w:val='2'/>", Some("2"), Some(2), true),
            (
                "start",
                "<w:ilvl w:val='2'></w:ilvl>",
                Some("2"),
                Some(2),
                true,
            ),
            (
                "trivia",
                "<!--before--><w:ilvl w:val='2'></w:ilvl><!--after-->",
                Some("2"),
                Some(2),
                true,
            ),
            (
                "extra-root",
                "<w:ilvl w:val='2'></w:ilvl><w:other/>",
                Some("2"),
                Some(2),
                false,
            ),
            ("unclosed", "<w:ilvl w:val='2'>", Some("2"), Some(2), false),
            (
                "wrong-local",
                "<w:numId w:val='2'/>",
                Some("2"),
                Some(2),
                false,
            ),
            (
                "foreign",
                "<w:ilvl xmlns:w='urn:foreign' w:val='2'/>",
                Some("2"),
                Some(2),
                false,
            ),
            ("cleared", "<w:ilvl w:val='2'/>", None, None, false),
            (
                "wrong-value",
                "<w:ilvl w:val='2'/>",
                Some("2"),
                Some(3),
                false,
            ),
            (
                "unprefixed-attribute",
                "<w:ilvl val='2'/>",
                None,
                Some(2),
                false,
            ),
            ("unbound", "<u:ilvl u:val='2'/>", Some("2"), Some(2), false),
        ];
        let mut visited = Vec::new();
        for (label, raw, value, current, expected) in cases {
            let mut ordinary = Writer::new(Vec::new());
            let old = crate::numbering::write_typed_leaf_raw_in(
                &mut ordinary,
                raw.as_bytes(),
                &prefixes,
                value,
                "w",
                None,
            );
            let position = std::cell::Cell::new(0);
            let mut writer = Writer::new(StylesWriteOutput {
                bytes: Vec::new(),
                position: &position,
            });
            let mut layer = StylesLayerObservation::new();
            let mut observer = StylesNumberingLeafObservation {
                writer: StylesWriterObservation {
                    position: &position,
                    layer: &mut layer,
                },
                slot: 0,
                current,
                parent_frame: &parent_frame,
                completed: None,
            };
            let actual = crate::numbering::write_typed_leaf_raw_observed_in(
                &mut writer,
                raw.as_bytes(),
                &prefixes,
                value,
                "w",
                None,
                Some(&mut observer),
            );
            let expected_ok = label != "unbound";
            assert_eq!(
                old.is_ok(),
                expected_ok,
                "ordinary Result premise for {label}: {old:?}"
            );
            assert_eq!(
                actual.is_ok(),
                expected_ok,
                "observed Result premise for {label}: {actual:?}"
            );
            if label == "unbound" {
                assert!(matches!(&old, Err(OxmlError::InvalidValue(message))
                    if message == "typed numbering metadata uses undeclared prefix `u`"));
                assert!(matches!(&actual, Err(OxmlError::InvalidValue(message))
                    if message == "typed numbering metadata uses undeclared prefix `u`"));
            }
            assert_eq!(
                old.as_ref().map_err(ToString::to_string),
                actual.as_ref().map_err(ToString::to_string),
                "{label}"
            );
            assert_eq!(ordinary.get_ref(), &writer.get_ref().bytes, "{label}");
            assert_eq!(observer.completed.is_some(), expected, "{label}");
            if let Some(range) = observer.completed.as_ref() {
                if label == "trivia" {
                    assert_eq!(
                        range.clone(),
                        "<!--before-->".len()..writer.get_ref().bytes.len() - "<!--after-->".len()
                    );
                } else {
                    assert_eq!(range.clone(), 0..writer.get_ref().bytes.len());
                }
            }
            // Completion alone has no publication authority or installed row.
            assert!(observer.writer.layer.rows.is_empty());
            if label == "unbound" {
                assert!(old.is_err());
            }
            visited.push(label);
        }
        assert_eq!(visited.len(), 11);
        let mut ordinary_storage = [0u8; 0];
        let mut ordinary = Writer::new(ordinary_storage.as_mut_slice());
        let old = crate::numbering::write_typed_leaf_raw_in(
            &mut ordinary,
            b"<w:ilvl w:val='2'/>",
            &prefixes,
            Some("2"),
            "w",
            None,
        )
        .unwrap_err();
        let mut storage = [0u8; 0];
        let mut writer = Writer::new(storage.as_mut_slice());
        let position = std::cell::Cell::new(0);
        let mut layer = StylesLayerObservation::new();
        layer.metadata_allocation_failed();
        let mut observer = StylesNumberingLeafObservation {
            writer: StylesWriterObservation {
                position: &position,
                layer: &mut layer,
            },
            slot: 0,
            current: Some(2),
            parent_frame: &parent_frame,
            completed: None,
        };
        let actual = crate::numbering::write_typed_leaf_raw_observed_in(
            &mut writer,
            b"<w:ilvl w:val='2'/>",
            &prefixes,
            Some("2"),
            "w",
            None,
            Some(&mut observer),
        )
        .unwrap_err();
        assert!(matches!(
            &old,
            OxmlError::Io(_) | OxmlError::Xml(quick_xml::Error::Io(_))
        ));
        assert_eq!(old.to_string(), actual.to_string());
        assert!(matches!(
            actual,
            OxmlError::Io(_) | OxmlError::Xml(quick_xml::Error::Io(_))
        ));
        assert!(observer.completed.is_none() && observer.writer.layer.rows.is_empty());
        assert!(matches!(
            observer.writer.layer.pending,
            Some(StylesPlanFailure::Allocation)
        ));
        println!(
            "F357_TYPED_NUMBERING_BOUNDARIES cases=11 old_results_bytes=true trivia=true unbound=false namespace_attribute=false pending_only=true io_dominates=true"
        );
    }

    #[test]
    fn raw_numbering_copy_probe_keeps_old_result_and_rejects_unproved_envelopes() {
        let cases = [
            ("complete", "<w:ilvl w:val='2' x:keep='1'></w:ilvl>", true),
            (
                "trivia",
                "<!--before--><w:ilvl w:val='2' x:keep='1'></w:ilvl><!--after-->",
                true,
            ),
            ("unclosed", "<w:ilvl w:val='2' x:keep='1'>", false),
            (
                "extra-root",
                "<w:ilvl w:val='2' x:keep='1'></w:ilvl><w:other/>",
                false,
            ),
            (
                "tail-text",
                "<w:ilvl w:val='2' x:keep='1'></w:ilvl>NOT-TRIVIA",
                false,
            ),
            ("wrong-local", "<w:numId w:val='2' x:keep='1'/>", false),
            ("wrong-value", "<w:ilvl w:val='3' x:keep='1'/>", false),
            (
                "foreign",
                "<w:ilvl xmlns:w='urn:foreign' w:val='2' x:keep='1'/>",
                false,
            ),
            (
                "unprefixed-attribute",
                "<w:ilvl xmlns='http://schemas.openxmlformats.org/wordprocessingml/2006/main' val='2' x:keep='1'/>",
                false,
            ),
            (
                "duplicate-word-val",
                "<w:ilvl xmlns:a='http://schemas.openxmlformats.org/wordprocessingml/2006/main' w:val='2' a:val='2' x:keep='1'/>",
                false,
            ),
            (
                "metadata-value-decode",
                "<w:ilvl w:val='&unknown;' x:keep='1'/>",
                false,
            ),
        ];
        let provider = format!(
            "<w:styles xmlns:w='{W_NS}'><w:style w:type='paragraph' w:styleId='Provider'><w:pPr><w:numPr xmlns:x='urn:opaque'><w:ilvl w:val='2' x:keep='1'/><w:numId w:val='77'/></w:numPr></w:pPr></w:style></w:styles>"
        );
        let mut parsed = CT_Styles::from_xml(provider.as_bytes()).unwrap();
        let base = parsed.styles[0].ppr.take().unwrap();
        assert_eq!((base.num_ilvl, base.num_id), (Some(2), Some(77)));
        let mut visited = Vec::new();
        for (label, raw, expected) in cases {
            let mut paragraph = base.clone();
            let (original, bytes, _) = paragraph.num_ilvl_raw.as_mut().unwrap();
            assert_eq!(*original, Some(2));
            *bytes = raw.as_bytes().to_vec();
            let empty = format!(
                "<w:styles xmlns:w='{W_NS}'><w:style w:type='paragraph' w:styleId='Authored'/></w:styles>"
            );
            let mut styles = CT_Styles::from_xml(empty.as_bytes()).unwrap();
            styles.styles[0].ppr = Some(paragraph);
            let mut ordinary = Writer::new(Vec::new());
            let old = styles.styles[0].to_xml(&mut ordinary);
            let actual = styles.full_publication_plan();
            println!(
                "F357_RAW_COPY_CASE {label} old_ok={} actual_ok={}",
                old.is_ok(),
                actual.is_ok()
            );
            match (old, actual) {
                (Ok(()), Ok(plan)) => {
                    assert!(plan.pending.is_none(), "{label}");
                    assert_eq!(
                        &plan.xml[plan.units[0].span.clone()],
                        ordinary.get_ref(),
                        "{label}"
                    );
                    let owned = plan
                        .roots
                        .iter()
                        .filter(|root| {
                            root.family == StylesLayerFamily::Numbering && root.slot == 0
                        })
                        .collect::<Vec<_>>();
                    assert_eq!(owned.len(), usize::from(expected), "{label}");
                    assert!(
                        plan.xml
                            .windows(raw.len())
                            .any(|slice| slice == raw.as_bytes()),
                        "{label}"
                    );
                    if let Some(root) = owned.first() {
                        let parent = &plan.roots[root.parent.unwrap()];
                        assert!(
                            parent.span.start < root.span.start && root.span.end < parent.span.end
                        );
                        let expected_root = raw
                            .trim_start_matches("<!--before-->")
                            .trim_end_matches("<!--after-->");
                        assert_eq!(
                            &plan.xml[root.span.clone()],
                            expected_root.as_bytes(),
                            "{label}"
                        );
                    }
                }
                (Err(old), Err(actual)) => {
                    assert_eq!(old.to_string(), actual.to_string(), "{label}");
                    assert!(!expected, "{label}");
                }
                _ => panic!("old writer result changed for {label}"),
            }
            visited.push(label);
        }
        assert_eq!(visited.len(), 11);
        println!(
            "F357_RAW_NUMBERING_COPY cases=11 old_results_bytes=true complete_range=true trivia=true invalid_unowned=true default_attribute=false no_publisher_authority=true"
        );
    }

    #[test]
    fn retained_defaults_keep_actual_last_wrappers_properties_and_opaque_peers() {
        let cases = [
            (
                "partial",
                "<w:rPrDefault><w:rPr><w:b/></w:rPr></w:rPrDefault><w:rPrDefault><w:rPr><w:rFonts w:ascii='Newest'/><w:i/></w:rPr></w:rPrDefault>",
                vec![1, 4],
            ),
            (
                "empty",
                "<w:rPrDefault><w:rPr><w:b/></w:rPr></w:rPrDefault><w:rPrDefault/>",
                vec![],
            ),
            (
                "foreign",
                "<w:rPrDefault><w:rPr><w:i/></w:rPr></w:rPrDefault><x:rPrDefault xmlns:x='urn:opaque'><w:rPr><w:b/></w:rPr></x:rPrDefault>",
                vec![4],
            ),
            (
                "property",
                "<w:rPrDefault><w:rPr><w:rFonts w:ascii='Earlier'/></w:rPr><w:rPr><w:i/></w:rPr></w:rPrDefault>",
                vec![4],
            ),
        ];
        let mut visited = Vec::new();
        for (label, body, expected_slots) in cases {
            let input = format!(
                "<w:styles xmlns:w='{W_NS}'><w:docDefaults xmlns:w='{W_NS}'>{body}</w:docDefaults></w:styles>"
            );
            let styles = CT_Styles::from_xml(input.as_bytes()).unwrap();
            let defaults = styles.doc_defaults.as_ref().unwrap();
            assert!(defaults.source_xml.is_some());
            if label == "empty" {
                assert!(defaults.rpr.is_none());
            } else {
                assert_eq!(defaults.rpr.as_ref().unwrap().italic, Some(true));
                assert!(defaults.rpr.as_ref().unwrap().bold.is_none());
            }
            let mut ordinary = Writer::new(Vec::new());
            defaults.to_xml(&mut ordinary).unwrap();
            assert_eq!(
                ordinary.get_ref().as_slice(),
                defaults.source_xml.as_ref().unwrap().as_slice()
            );
            let plan = styles.full_publication_plan().unwrap();
            assert!(plan.pending.is_none(), "{label}");
            assert_eq!(
                &plan.xml[plan.units[0].span.clone()],
                ordinary.get_ref().as_slice(),
                "{label}"
            );
            let mut actual_slots = plan
                .roots
                .iter()
                .filter(|root| {
                    root.unit == 0 && root.family == StylesLayerFamily::Run && root.slot != u8::MAX
                })
                .map(|root| root.slot)
                .collect::<Vec<_>>();
            actual_slots.sort_unstable();
            assert_eq!(actual_slots, expected_slots, "{label}");
            for root in plan.roots.iter().filter(|root| {
                root.unit == 0 && root.family == StylesLayerFamily::Run && root.slot != u8::MAX
            }) {
                let parent = &plan.roots[root.parent.expect("actual retained property")];
                assert!(parent.span.start < root.span.start && root.span.end < parent.span.end);
            }
            if label == "foreign" {
                assert!(
                    std::str::from_utf8(&plan.xml)
                        .unwrap()
                        .contains("x:rPrDefault")
                );
            }
            if label == "property" {
                assert!(std::str::from_utf8(&plan.xml).unwrap().contains("Earlier"));
            }
            visited.push(label);
        }
        assert_eq!(visited, ["partial", "empty", "foreign", "property"]);
        println!("F357_RETAINED_DEFAULTS cases=4 actual_last=true opaque=false old_fragment=true");
    }
    #[test]
    fn retained_main_properties_transport_only_actual_selected_copy_and_merge_ranges() {
        let mut visited = Vec::new();
        for label in [
            "unchanged",
            "run-change",
            "paragraph-change",
            "both-change",
            "run-clear",
            "paragraph-clear",
        ] {
            let input = format!(
                "<w:styles xmlns:w='{W_NS}' xmlns:x='urn:opaque'><w:style w:type='paragraph' w:styleId='Merged'><w:rPr><w:b/></w:rPr><w:pPr><w:keepNext/></w:pPr><w:pPr><w:spacing w:before='10'/><w:spacing w:after='20'/><w:keepLines/><x:peer x:keep='&#65;'/></w:pPr><w:rPr><w:rFonts w:ascii='Earlier'/><w:rFonts w:hAnsi='Other'/><w:i/><x:peer x:keep='&#66;'/></w:rPr></w:style></w:styles>"
            );
            let mut model = CT_Styles::from_xml(input.as_bytes()).unwrap();
            let style = &mut model.styles[0];
            assert_eq!(
                style.rpr.as_ref().unwrap().font_ascii.as_deref(),
                Some("Earlier")
            );
            assert_eq!(
                style.rpr.as_ref().unwrap().font_hansi.as_deref(),
                Some("Other")
            );
            assert_eq!(
                style.ppr.as_ref().unwrap().space_before,
                Some(crate::units::Twips(10))
            );
            assert_eq!(
                style.ppr.as_ref().unwrap().space_after,
                Some(crate::units::Twips(20))
            );
            match label {
                "run-change" => style.rpr.as_mut().unwrap().font_ascii = Some("New".to_owned()),
                "paragraph-change" => {
                    style.ppr.as_mut().unwrap().space_after = Some(crate::units::Twips(30))
                }
                "both-change" => {
                    style.rpr.as_mut().unwrap().font_ascii = Some("New".to_owned());
                    style.ppr.as_mut().unwrap().space_after = Some(crate::units::Twips(30));
                }
                "run-clear" => style.rpr = None,
                "paragraph-clear" => style.ppr = None,
                _ => {}
            }
            let mut ordinary = Writer::new(Vec::new());
            style.to_xml(&mut ordinary).unwrap();
            let plan = model.full_publication_plan().unwrap();
            assert!(plan.pending.is_none(), "{label}: pending merge observation");
            assert_eq!(plan.units.len(), 1, "{label}");
            assert_eq!(
                &plan.xml[plan.units[0].span.clone()],
                ordinary.get_ref().as_slice(),
                "{label}"
            );
            let text = std::str::from_utf8(&plan.xml).unwrap();
            assert!(
                text.contains("x:keep='&#65;'") || label == "paragraph-clear",
                "{label}"
            );
            assert!(
                text.contains("x:keep='&#66;'") || label == "run-clear",
                "{label}"
            );
            let reopened = CT_Styles::from_xml(&plan.xml).unwrap();
            assert_eq!(reopened.styles[0].rpr, model.styles[0].rpr, "{label}");
            assert_eq!(reopened.styles[0].ppr, model.styles[0].ppr, "{label}");
            for family in [StylesLayerFamily::Run, StylesLayerFamily::Paragraph] {
                let cleared = (family == StylesLayerFamily::Run && label == "run-clear")
                    || (family == StylesLayerFamily::Paragraph && label == "paragraph-clear");
                let roots = plan
                    .roots
                    .iter()
                    .filter(|root| root.family == family)
                    .collect::<Vec<_>>();
                assert_eq!(
                    roots.is_empty(),
                    cleared,
                    "{label}: expected actual selected property ownership"
                );
                for root in roots {
                    let bytes = &plan.xml[root.span.clone()];
                    assert!(!bytes.starts_with(b"<x:"), "{label}");
                    if let Some(parent) = root.parent {
                        assert!(
                            plan.roots[parent].span.start <= root.span.start
                                && root.span.end <= plan.roots[parent].span.end,
                            "{label}"
                        );
                    }
                }
            }
            for excluded in [b"<w:b/>".as_slice(), b"<w:keepNext/>".as_slice()] {
                if let Some(start) = plan
                    .xml
                    .windows(excluded.len())
                    .position(|bytes| bytes == excluded)
                {
                    assert!(
                        !plan
                            .roots
                            .iter()
                            .any(|root| root.span == (start..start + excluded.len())),
                        "{label}: earlier property became selected"
                    );
                }
            }
            println!("F357_MAIN_MERGE_CASE {label} ordinary=true reopened=true ranges=true");
            visited.push(label);
        }
        assert_eq!(
            visited,
            [
                "unchanged",
                "run-change",
                "paragraph-change",
                "both-change",
                "run-clear",
                "paragraph-clear"
            ]
        );
        println!(
            "F357_MAIN_MERGE cases=6 copy=true changed=true clear=true partial=true opaque=false"
        );
    }

    #[test]
    fn changed_defaults_transport_actual_wrappers_and_unchanged_sibling_ranges() {
        let mut visited = Vec::new();
        for label in [
            "run-change",
            "paragraph-change",
            "both-change",
            "run-clear",
            "paragraph-clear",
            "add-run",
            "add-paragraph",
        ] {
            let run = if label == "add-run" {
                ""
            } else {
                "<w:rPrDefault><w:rPr><w:b/></w:rPr></w:rPrDefault><w:rPrDefault><w:rPr><w:rFonts w:ascii='Before'/><w:i/><x:peer x:keep='&#65;'/></w:rPr></w:rPrDefault>"
            };
            let paragraph = if label == "add-paragraph" {
                ""
            } else {
                "<w:pPrDefault><w:pPr><w:spacing w:after='20'/><w:keepLines/><x:peer x:keep='&#66;'/></w:pPr></w:pPrDefault>"
            };
            let input = format!(
                "<w:styles xmlns:w='{W_NS}' xmlns:x='urn:opaque'><w:docDefaults>{run}{paragraph}<x:outside x:keep='&#67;'/></w:docDefaults></w:styles>"
            );
            let mut model = CT_Styles::from_xml(input.as_bytes()).unwrap();
            let defaults = model.doc_defaults.as_mut().unwrap();
            let old_run = defaults.rpr.clone();
            let old_paragraph = defaults.ppr.clone();
            match label {
                "run-change" => {
                    defaults.rpr.as_mut().unwrap().font_ascii = Some("After".to_owned())
                }
                "paragraph-change" => {
                    defaults.ppr.as_mut().unwrap().space_after = Some(crate::units::Twips(30))
                }
                "both-change" => {
                    defaults.rpr.as_mut().unwrap().font_ascii = Some("After".to_owned());
                    defaults.ppr.as_mut().unwrap().space_after = Some(crate::units::Twips(30));
                }
                "run-clear" => defaults.rpr = None,
                "paragraph-clear" => defaults.ppr = None,
                "add-run" => {
                    defaults.rpr = Some(CT_RPr {
                        bold: Some(true),
                        ..CT_RPr::default()
                    });
                }
                "add-paragraph" => {
                    defaults.ppr = Some(CT_PPr {
                        keep_next: Some(true),
                        ..CT_PPr::default()
                    });
                }
                _ => unreachable!(),
            }
            assert!(
                old_run != defaults.rpr || old_paragraph != defaults.ppr,
                "{label}"
            );
            let mut ordinary = Writer::new(Vec::new());
            defaults.to_xml(&mut ordinary).unwrap();
            let plan = model.full_publication_plan().unwrap();
            assert!(plan.pending.is_none(), "{label}: pending merge observation");
            assert_eq!(plan.units.len(), 1, "{label}");
            assert_eq!(
                &plan.xml[plan.units[0].span.clone()],
                ordinary.get_ref().as_slice(),
                "{label}"
            );
            let text = std::str::from_utf8(&plan.xml).unwrap();
            assert!(text.contains("x:keep='&#67;'"), "{label}");
            let reopened = CT_Styles::from_xml(&plan.xml).unwrap();
            assert_eq!(
                reopened.doc_defaults.as_ref().unwrap().rpr,
                model.doc_defaults.as_ref().unwrap().rpr,
                "{label}"
            );
            assert_eq!(
                reopened.doc_defaults.as_ref().unwrap().ppr,
                model.doc_defaults.as_ref().unwrap().ppr,
                "{label}"
            );
            for (family, slot, present) in [
                (
                    StylesLayerFamily::Run,
                    0,
                    model.doc_defaults.as_ref().unwrap().rpr.is_some(),
                ),
                (
                    StylesLayerFamily::Paragraph,
                    1,
                    model.doc_defaults.as_ref().unwrap().ppr.is_some(),
                ),
            ] {
                let wrappers = plan
                    .roots
                    .iter()
                    .filter(|root| root.family == StylesLayerFamily::Defaults && root.slot == slot)
                    .collect::<Vec<_>>();
                assert_eq!(
                    wrappers.len(),
                    usize::from(present),
                    "{label}: actual wrapper count"
                );
                let roots = plan
                    .roots
                    .iter()
                    .filter(|root| root.family == family)
                    .collect::<Vec<_>>();
                assert_eq!(roots.is_empty(), !present, "{label}: actual property count");
                for root in roots {
                    let wrapper = wrappers[0];
                    assert!(
                        wrapper.span.start < root.span.start && root.span.end < wrapper.span.end,
                        "{label}"
                    );
                    assert!(!plan.xml[root.span.clone()].starts_with(b"<x:"), "{label}");
                }
            }
            if label != "add-run" {
                let excluded = b"<w:b/>";
                let start = plan
                    .xml
                    .windows(excluded.len())
                    .position(|bytes| bytes == excluded)
                    .unwrap();
                assert!(
                    !plan
                        .roots
                        .iter()
                        .any(|root| root.span == (start..start + excluded.len())),
                    "{label}: earlier wrapper became selected"
                );
            }
            println!("F357_CHANGED_DEFAULT_CASE {label} ordinary=true reopened=true wrappers=true");
            visited.push(label);
        }
        assert_eq!(
            visited,
            [
                "run-change",
                "paragraph-change",
                "both-change",
                "run-clear",
                "paragraph-clear",
                "add-run",
                "add-paragraph"
            ]
        );
        println!(
            "F357_CHANGED_DEFAULTS cases=7 changed=true sibling=true add=true clear=true last=true opaque=false"
        );
    }
    #[test]
    fn source_reader_only_rows_require_correspondence_and_successful_copy() {
        use std::io::Write;
        let input = format!(
            "<w:styles xmlns:w='{W_NS}'><w:style w:type='paragraph' w:styleId='Source'><w:pPr><w:spacing w:before='10'/><w:spacing w:after='20'/><w:pBdr><w:bottom w:val='single'/></w:pBdr><x:opaque xmlns:x='urn:opaque'><w:spacing w:before='777'/></x:opaque></w:pPr></w:style></w:styles>"
        );
        let model = CT_Styles::from_xml(input.as_bytes()).unwrap();
        let style = &model.styles[0];
        let source = &style
            .modeled_xml
            .iter()
            .find(|(rank, _)| *rank == 20)
            .unwrap()
            .1;
        let mut visited = Vec::new();
        for label in ["matched-copy", "changed-model", "failed-copy"] {
            let mut current = style.ppr.clone().unwrap();
            if label == "changed-model" {
                current.space_after = Some(crate::units::Twips(30));
            }
            let mut layer = StylesLayerObservation::new();
            let owner = layer
                .source_reader_owner(StylesLayerFamily::Paragraph)
                .unwrap();
            assert!(layer.rows.iter().all(|row| row.emitted.is_none()
                && row.copied.is_none()
                && row.published.is_none()));
            let frame = layer.begin_reader_geometry(owner);
            let parsed = crate::numbering::parse_scoped_ppr_with_styles_observation(
                source,
                &[],
                None,
                Some(&mut layer),
            )
            .unwrap();
            assert_eq!(parsed.space_after, Some(crate::units::Twips(20)));
            assert_eq!(parsed.space_before, Some(crate::units::Twips(10)));
            assert!(parsed.borders.as_ref().unwrap().bottom.is_some());
            assert!(layer.rows.iter().all(|row| row.emitted.is_none()
                && row.copied.is_none()
                && row.published.is_none()));
            let corresponds = parsed == current;
            assert_eq!(corresponds, label != "changed-model");
            assert!(layer.finish_reader_geometry(frame, corresponds));
            if corresponds {
                layer.stage_reader_geometry_piece(Some(owner), 0..source.len(), 0..source.len());
                assert!(
                    layer
                        .rows
                        .iter()
                        .all(|row| row.emitted.is_none() && row.published.is_none())
                );
                if label == "failed-copy" {
                    let mut no_capacity = [];
                    let mut output = &mut no_capacity[..];
                    let result = output.write_all(source);
                    assert_eq!(result.unwrap_err().kind(), std::io::ErrorKind::WriteZero);
                    // The failed actual copy cannot call the successful commit.
                    assert!(
                        layer
                            .rows
                            .iter()
                            .all(|row| row.emitted.is_none() && row.published.is_none())
                    );
                } else {
                    let mut output = Vec::new();
                    output.write_all(source).unwrap();
                    layer.complete_copied_bytes(0, source.len(), output.len());
                    assert_eq!(output.as_slice(), source.as_slice());
                    let expected = b"<w:spacing w:after='20'/>";
                    let start = source
                        .windows(expected.len())
                        .position(|bytes| bytes == expected)
                        .unwrap();
                    assert!(
                        layer
                            .rows
                            .iter()
                            .any(|row| row.selection == StylesSelection::Selected
                                && row.emitted == Some(start..start + expected.len()))
                    );
                    for row in layer.rows.iter().filter(|row| row.emitted.is_some()) {
                        assert!(!source[row.emitted.clone().unwrap()].starts_with(b"<x:"));
                    }
                }
            } else {
                assert!(
                    layer
                        .rows
                        .iter()
                        .all(|row| row.selection != StylesSelection::Selected
                            && row.emitted.is_none()
                            && row.copied.is_none())
                );
            }
            assert!(layer.pending.is_none());
            println!(
                "F357_SOURCE_READER_CASE {label} actual_reader=true quarantine=true copy_gate=true"
            );
            visited.push(label);
        }
        assert_eq!(visited, ["matched-copy", "changed-model", "failed-copy"]);
        println!(
            "F357_SOURCE_READER_ONLY cases=3 changed_unowned=true failed_copy_uncommitted=true opaque=false"
        );
    }
    #[test]
    fn mixed_generated_and_source_rows_preserve_only_the_actual_copy_branch() {
        use std::io::Write;
        let input = format!(
            "<w:styles xmlns:w='{W_NS}'><w:style w:type='paragraph' w:styleId='Mixed'><w:pPr><w:spacing w:before='10'/><w:spacing w:after='20'/><w:pBdr><w:bottom w:val='single'/></w:pBdr><w:tabs><w:tab w:val='left' w:pos='720'/></w:tabs><x:opaque xmlns:x='urn:opaque'><w:spacing w:before='777'/></x:opaque></w:pPr></w:style></w:styles>"
        );
        let model = CT_Styles::from_xml(input.as_bytes()).unwrap();
        let source = &model.styles[0]
            .modeled_xml
            .iter()
            .find(|(rank, _)| *rank == 20)
            .unwrap()
            .1;
        let mut actual_parent = BytesStart::new("w:style");
        actual_parent.push_attribute(("xmlns:w", W_NS));
        let _scope = crate::text::emitted_binding_scope(&actual_parent, false, false).unwrap();
        let mut visited = Vec::new();
        for label in ["unchanged-copy", "changed-model", "failed-copy"] {
            let mut current = model.styles[0].ppr.clone().unwrap();
            if label == "changed-model" {
                current.space_after = Some(crate::units::Twips(30));
            }
            let position = std::cell::Cell::new(0);
            let mut layer = StylesLayerObservation::new();
            // Two real unrelated producer generations leave both current and
            // retired rows outside the selected PPr owner.
            for italic in [false, true] {
                let mut unrelated = CT_RPr::default();
                if italic {
                    unrelated.italic = Some(true);
                } else {
                    unrelated.bold = Some(true);
                }
                let mut writer = Writer::new(StylesWriteOutput {
                    bytes: Vec::new(),
                    position: &position,
                });
                position.set(0);
                unrelated
                    .write_xml_role_core(
                        &mut writer,
                        &crate::text::PropertyReplayContext {
                            role: crate::text::XmlWriteRole::Publication,
                            original: None,
                            foreign_word_namespace: None,
                            emission: None,
                            capture: None,
                        },
                        crate::run_properties::RPrWriteMode::Run,
                        Some(&mut StylesWriterObservation {
                            position: &position,
                            layer: &mut layer,
                        }),
                        None,
                    )
                    .unwrap();
            }
            let unrelated = layer
                .rows
                .iter()
                .map(|row| {
                    (
                        row.family,
                        row.slot,
                        row.parent,
                        row.generation,
                        row.source.clone(),
                        row.emitted.clone(),
                        row.copied.clone(),
                        row.published,
                        row.selection,
                    )
                })
                .collect::<Vec<_>>();
            let property =
                layer.begin_property(StylesLayerFamily::StyleProperty, 20, 0, 0..1, true);
            let mut generated = Writer::new(StylesWriteOutput {
                bytes: Vec::new(),
                position: &position,
            });
            position.set(0);
            current
                .write_xml_role_core(
                    &mut generated,
                    crate::text::XmlWriteRole::Publication,
                    None,
                    None,
                    true,
                    Some(&mut StylesWriterObservation {
                        position: &position,
                        layer: &mut layer,
                    }),
                )
                .unwrap();
            let owner = layer
                .emitted_property_owner(
                    StylesLayerFamily::Paragraph,
                    generated.get_ref().bytes.len(),
                )
                .unwrap();
            assert!(!layer.vetoed && layer.pending.is_none());
            let generated_rows = layer.rows.len();
            let generated_facts = layer
                .rows
                .iter()
                .map(|row| (row.generation, row.parent, row.emitted.clone()))
                .collect::<Vec<_>>();
            let reader = layer.begin_reader_geometry(owner);
            let parsed = crate::numbering::parse_scoped_ppr_with_styles_observation(
                source,
                &[],
                None,
                Some(&mut layer),
            )
            .unwrap();
            assert_eq!(parsed.space_before, Some(crate::units::Twips(10)));
            assert_eq!(parsed.space_after, Some(crate::units::Twips(20)));
            assert!(
                layer.rows[generated_rows..].iter().any(|row| {
                    row.family == StylesLayerFamily::Tabs
                        && row.slot == u8::MAX
                        && source.get(row.source.clone()).is_some_and(|raw| {
                            raw.starts_with(b"<w:tabs>") && raw.ends_with(b"</w:tabs>")
                        })
                }),
                "the retained tab group must supply a genuine source-only counterpart"
            );
            let unmatched = (0..generated_rows)
                .filter(|index| {
                    layer.belongs_to(*index, owner)
                        && layer.rows[*index].emitted.is_some()
                        && layer.rows[*index].source.is_empty()
                })
                .collect::<Vec<_>>();
            assert!(
                unmatched.iter().any(|index| {
                    let row = &layer.rows[*index];
                    row.family == StylesLayerFamily::Tabs && row.slot == u8::MAX
                }),
                "the actual generated tabs root must also lack its original parent match"
            );
            let matched = (0..generated_rows)
                .filter(|index| {
                    layer.belongs_to(*index, owner)
                        && layer.rows[*index].emitted.is_some()
                        && !layer.rows[*index].source.is_empty()
                })
                .collect::<Vec<_>>();
            assert!(
                !matched.is_empty(),
                "matched generated authority must also be present"
            );
            let corresponds = parsed == current;
            assert_eq!(corresponds, label != "changed-model");
            assert!(layer.finish_reader_geometry(reader, corresponds));
            for (index, facts) in generated_facts.iter().enumerate() {
                assert_eq!(layer.rows[index].generation, facts.0);
                assert!(layer.rows[index].parent == facts.1);
            }
            let after_unrelated = layer.rows[..unrelated.len()]
                .iter()
                .map(|row| {
                    (
                        row.family,
                        row.slot,
                        row.parent,
                        row.generation,
                        row.source.clone(),
                        row.emitted.clone(),
                        row.copied.clone(),
                        row.published,
                        row.selection,
                    )
                })
                .collect::<Vec<_>>();
            assert!(
                unrelated == after_unrelated,
                "other owner/current and retired generations changed"
            );
            if corresponds {
                assert!(unmatched.iter().all(|index| layer.rows[*index].selection
                    == StylesSelection::Unproved
                    && layer.rows[*index].emitted.is_none()));
                assert!(matched.iter().all(|index| layer.rows[*index].selection
                    == StylesSelection::Selected
                    && layer.rows[*index].emitted == generated_facts[*index].2));
                layer.stage_reader_geometry_piece(Some(owner), 0..source.len(), 0..source.len());
                assert!(layer.selected_merge_staged(Some(owner)));
                assert!(
                    layer.rows[generated_rows..]
                        .iter()
                        .all(|row| row.emitted.is_none() && row.published.is_none())
                );
                if label == "failed-copy" {
                    let mut no_capacity = [];
                    let mut output = &mut no_capacity[..];
                    assert_eq!(
                        output.write_all(source).unwrap_err().kind(),
                        std::io::ErrorKind::WriteZero
                    );
                    assert!(
                        layer.rows[generated_rows..]
                            .iter()
                            .all(|row| row.emitted.is_none() && row.published.is_none())
                    );
                } else {
                    let mut output = Vec::new();
                    output.write_all(source).unwrap();
                    layer.complete_copied_bytes(0, source.len(), output.len());
                    for needle in [
                        b"<w:spacing w:after='20'/>".as_slice(),
                        b"<w:bottom w:val='single'/>".as_slice(),
                        b"<w:tab w:val='left' w:pos='720'/>".as_slice(),
                    ] {
                        let start = source
                            .windows(needle.len())
                            .position(|bytes| bytes == needle)
                            .unwrap();
                        assert!(
                            layer
                                .rows
                                .iter()
                                .any(|row| row.selection == StylesSelection::Selected
                                    && row.emitted == Some(start..start + needle.len()))
                        );
                    }
                    for needle in [
                        b"<w:spacing w:before='10'/>".as_slice(),
                        b"<w:spacing w:before='777'/>".as_slice(),
                    ] {
                        let start = source
                            .windows(needle.len())
                            .position(|bytes| bytes == needle)
                            .unwrap();
                        assert!(
                            !layer
                                .rows
                                .iter()
                                .any(|row| row.selection == StylesSelection::Selected
                                    && row.emitted == Some(start..start + needle.len()))
                        );
                    }
                }
            } else {
                assert!(unmatched.iter().all(|index| layer.rows[*index].selection
                    == StylesSelection::Selected
                    && layer.rows[*index].emitted == generated_facts[*index].2));
                assert!(
                    layer.rows[generated_rows..]
                        .iter()
                        .all(|row| row.selection == StylesSelection::Unproved
                            && row.emitted.is_none()
                            && row.copied.is_none())
                );
            }
            assert!(!layer.vetoed && layer.pending.is_none());
            // Actual production restores this physical parent after outer IO.
            layer.parent = property.previous_parent;
            layer.displacement = property.previous_displacement;
            println!(
                "F357_MIXED_SOURCE_CASE {label} actual_generators=true matched=true source_only=true other_owner=true"
            );
            visited.push(label);
        }
        assert_eq!(visited, ["unchanged-copy", "changed-model", "failed-copy"]);
        println!(
            "F357_MIXED_SOURCE cases=3 retired_only_auxiliary=true changed_preserved=true copy_commit=true last_group=true opaque=false"
        );
    }
    #[test]
    fn retained_table_cache_keeps_actual_typed_nested_and_selected_source_owners() {
        let body = concat!(
            "<w:tblStyle w:val='TableStyle'/><w:tblpPr w:leftFromText='1' w:rightFromText='2' w:tblpX='3' w:tblpY='4'/>",
            "<w:tblOverlap w:val='never'/><w:bidiVisual/><w:tblStyleRowBandSize w:val='2'/><w:tblStyleRowBandSize/>",
            "<w:tblStyleColBandSize w:val='3'/><w:tblW w:w='4000' w:type='dxa'/><w:tblW w:w='5000' w:type='dxa'/>",
            "<w:jc w:val='center'/><w:tblCellSpacing w:w='4' w:type='dxa'/><w:tblInd w:w='5' w:type='dxa'/>",
            "<w:tblBorders><w:top w:val='single'/><w:start w:val='single'/><w:left w:val='double'/></w:tblBorders>",
            "<w:shd w:val='clear' w:fill='ABCDEF'/><w:tblLayout w:type='fixed'/>",
            "<w:tblCellMar><w:top w:w='100'/><w:start w:w='10'/><w:left w:w='20'/></w:tblCellMar>",
            "<w:tblLook w:val='04A0' w:firstRow='1'/><w:tblCaption w:val='Caption'/><w:tblDescription w:val='Description'/>",
            "<x:opaque xmlns:x='urn:opaque' x:keep='&#65;'><w:tblW w:w='777' w:type='dxa'/></x:opaque>"
        );
        let mut visited = Vec::new();
        for label in [
            "canonical",
            "alias",
            "default",
            "replacement",
            "changed",
            "no-cache",
        ] {
            let property = if label == "alias" {
                format!(
                    "<q:tblPr xmlns:q='{W_NS}'>{}</q:tblPr>",
                    body.replace("w:", "q:")
                )
            } else if label == "default" {
                format!(
                    "<tblPr xmlns='{W_NS}'>{}</tblPr>",
                    body.replace("<w:", "<").replace("</w:", "</")
                )
            } else {
                format!("<w:tblPr>{body}</w:tblPr>")
            };
            let input = format!(
                "<w:styles xmlns:w='{W_NS}'><w:style w:type='table' w:styleId='Retained'>{property}</w:style></w:styles>"
            );
            let mut model = CT_Styles::from_xml(input.as_bytes()).unwrap();
            let style = &mut model.styles[0];
            let current = style.table_properties.as_ref().unwrap();
            assert!(style.table_properties_original.as_ref() == Some(current));
            assert_eq!(current.style_id.as_deref(), Some("TableStyle"));
            assert_eq!(current.row_band_size, Some(2));
            assert_eq!(current.column_band_size, Some(3));
            assert!(current.overlap.is_some());
            assert_eq!(current.bidi_visual, Some(true));
            assert!(current.jc.is_some());
            assert_eq!(current.cell_spacing.as_ref().unwrap().w, 4);
            assert_eq!(current.indent.as_ref().unwrap().w, 5);
            assert_eq!(current.layout.as_deref(), Some("fixed"));
            assert_eq!(
                current.shading.as_ref().unwrap().fill.as_deref(),
                Some("ABCDEF")
            );
            assert_eq!(current.width.as_ref().unwrap().w, 5000);
            assert_eq!(
                current.float_position.as_ref().unwrap().tbl_p_x,
                Some(crate::units::Twips(3))
            );
            assert!(current.borders.as_ref().unwrap().top.is_some());
            assert_eq!(
                current.cell_margin.as_ref().unwrap().left,
                Some(crate::units::Twips(20))
            );
            assert_eq!(current.look.as_ref().unwrap().first_row, Some(true));
            assert_eq!(current.caption.as_deref(), Some("Caption"));
            assert_eq!(current.description.as_deref(), Some("Description"));
            match label {
                "replacement" => {
                    let raw = style.table_properties_xml.as_ref().unwrap();
                    let text = std::str::from_utf8(raw).unwrap();
                    style.table_properties_xml = Some(text.replace("</w:tblPr>", "<w:tblStyleRowBandSize xmlns:x='urn:new' w:val='2' x:source='new'/></w:tblPr>").into_bytes());
                }
                "changed" => {
                    style
                        .table_properties
                        .as_mut()
                        .unwrap()
                        .width
                        .as_mut()
                        .unwrap()
                        .w = 6000
                }
                "no-cache" => {
                    style.table_properties_original = None;
                    style.table_properties_xml = None;
                }
                _ => {}
            }
            let mut ordinary = Writer::new(Vec::new());
            style.to_xml(&mut ordinary).unwrap();
            let plan = model.full_publication_plan().unwrap();
            assert!(plan.pending.is_none(), "{label}");
            assert_eq!(
                &plan.xml[plan.units[0].span.clone()],
                ordinary.get_ref().as_slice(),
                "{label}"
            );
            let reopened = CT_Styles::from_xml(&plan.xml).unwrap();
            assert!(
                styles_projection_tbl_pr(
                    reopened.styles[0].table_properties.as_ref(),
                    model.styles[0].table_properties.as_ref()
                ),
                "{label}"
            );
            let roots = plan
                .roots
                .iter()
                .filter(|root| root.family == StylesLayerFamily::Table)
                .collect::<Vec<_>>();
            assert!(
                !roots.is_empty(),
                "{label}: real retained/typed producer must own the table"
            );
            for slot in 0..=16 {
                assert!(
                    roots.iter().any(|root| root.slot == slot),
                    "{label}: actual table slot {slot}"
                );
            }
            for family in [StylesLayerFamily::TableBorders, StylesLayerFamily::Margins] {
                assert!(
                    plan.roots
                        .iter()
                        .any(|root| root.family == family && root.slot != u8::MAX),
                    "{label}: actual nested producer"
                );
            }
            let text = std::str::from_utf8(&plan.xml).unwrap();
            assert!(text.contains("&#65;"), "{label}: opaque bytes changed");
            for root in &plan.roots {
                assert!(
                    !plan.xml[root.span.clone()].starts_with(b"<x:opaque"),
                    "{label}"
                );
                if let Some(parent) = root.parent {
                    assert!(
                        plan.roots[parent].span.start <= root.span.start
                            && root.span.end <= plan.roots[parent].span.end,
                        "{label}"
                    );
                }
            }
            if label == "replacement" {
                let needle = b"<w:tblStyleRowBandSize xmlns:x='urn:new' w:val='2' x:source='new'/>";
                let start = plan
                    .xml
                    .windows(needle.len())
                    .position(|bytes| bytes == needle)
                    .unwrap();
                assert!(
                    plan.roots
                        .iter()
                        .any(|root| root.family == StylesLayerFamily::Table
                            && root.slot == 4
                            && root.span == (start..start + needle.len()))
                );
            }
            println!(
                "F357_RETAINED_TABLE_CASE {label} actual_model=true ordinary=true reopened=true selected=true opaque=false"
            );
            visited.push(label);
        }
        assert_eq!(
            visited,
            [
                "canonical",
                "alias",
                "default",
                "replacement",
                "changed",
                "no-cache"
            ]
        );
        println!(
            "F357_RETAINED_TABLE cases=6 cached_and_typed=true nested=true partial=true last=true opaque=false"
        );
    }

    #[test]
    fn untrusted_table_cache_preserves_old_serialization_without_borrowed_ownership() {
        let input = format!(
            "<w:styles xmlns:w='{W_NS}'><w:style w:type='table' w:styleId='Untrusted'><w:tblPr><w:tblW w:w='5000' w:type='dxa'/></w:tblPr></w:style></w:styles>"
        );
        let mut visited = Vec::new();
        for label in [
            "typed-mismatch",
            "foreign-root",
            "wrong-root",
            "multiple",
            "unclosed",
            "empty",
            "missing",
            "cleared",
        ] {
            let mut model = CT_Styles::from_xml(input.as_bytes()).unwrap();
            let style = &mut model.styles[0];
            assert!(style.table_properties_original == style.table_properties);
            let raw = match label {
                "typed-mismatch" => {
                    Some(b"<w:tblPr><w:tblW w:w='999' w:type='dxa'/></w:tblPr>".to_vec())
                }
                "foreign-root" => Some(
                    b"<x:tblPr xmlns:x='urn:foreign'><w:tblW w:w='5000' w:type='dxa'/></x:tblPr>"
                        .to_vec(),
                ),
                "wrong-root" => {
                    Some(b"<w:notTable><w:tblW w:w='5000' w:type='dxa'/></w:notTable>".to_vec())
                }
                "multiple" => {
                    Some(b"<w:tblPr><w:tblW w:w='5000' w:type='dxa'/></w:tblPr><w:tblPr/>".to_vec())
                }
                "unclosed" => Some(b"<w:tblPr><w:tblW w:w='5000' w:type='dxa'/>".to_vec()),
                "empty" => Some(Vec::new()),
                "missing" => None,
                "cleared" => {
                    style.table_properties = None;
                    style.table_properties_xml.clone()
                }
                _ => unreachable!(),
            };
            style.table_properties_xml = raw;
            let mut ordinary = Writer::new(Vec::new());
            style.to_xml(&mut ordinary).unwrap();
            let plan = model.full_publication_plan().unwrap();
            assert!(plan.pending.is_none(), "{label}");
            assert_eq!(
                &plan.xml[plan.units[0].span.clone()],
                ordinary.get_ref().as_slice(),
                "{label}"
            );
            assert!(
                !plan
                    .roots
                    .iter()
                    .any(|root| root.family == StylesLayerFamily::Table
                        || root.family == StylesLayerFamily::TableBorders
                        || root.family == StylesLayerFamily::Margins),
                "{label}: unproved public cache acquired ownership"
            );
            println!("F357_UNTRUSTED_TABLE_CASE {label} ordinary=true unowned=true");
            visited.push(label);
        }
        assert_eq!(
            visited,
            [
                "typed-mismatch",
                "foreign-root",
                "wrong-root",
                "multiple",
                "unclosed",
                "empty",
                "missing",
                "cleared"
            ]
        );
        println!("F357_UNTRUSTED_TABLE cases=8 old_bytes=true public_cache_not_authority=true");
    }
    #[test]
    fn cached_table_reader_runs_after_copy_and_releases_models_before_old_errors() {
        use std::io::Write;
        struct BoundedOutput<'a> {
            remaining: &'a mut [u8],
            position: &'a std::cell::Cell<usize>,
        }
        impl Write for BoundedOutput<'_> {
            fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
                let actual = self.remaining.write(bytes)?;
                self.position.set(
                    self.position
                        .get()
                        .checked_add(actual)
                        .ok_or_else(|| std::io::Error::other("test output position overflow"))?,
                );
                Ok(actual)
            }
            fn flush(&mut self) -> std::io::Result<()> {
                self.remaining.flush()
            }
        }
        let input = format!(
            "<w:styles xmlns:w='{W_NS}'><w:style w:type='table' w:styleId='Ordered'><w:tblPr><w:tblW w:w='5000' w:type='dxa'/></w:tblPr></w:style></w:styles>"
        );
        let model = CT_Styles::from_xml(input.as_bytes()).unwrap();
        let source = model.styles[0].table_properties_xml.as_ref().unwrap();
        let mut publication = BytesStart::new("w:styles");
        publication.push_attribute(("xmlns:w", W_NS));
        let _scope = crate::text::emitted_root_binding_scope(&publication, 0, false).unwrap();
        let mut ordinary = Writer::new(Vec::new());
        ordinary
            .write_event(Event::Start(publication.borrow()))
            .unwrap();
        model.styles[0].to_xml(&mut ordinary).unwrap();
        let ordinary = ordinary.into_inner();
        let raw_start = ordinary
            .windows(source.len())
            .position(|bytes| bytes == source)
            .unwrap();
        let raw_end = raw_start + source.len();
        let mut visited = Vec::new();
        for label in [
            "complete-copy",
            "missing-context",
            "changed-typed",
            "raw-write-fails",
            "later-write-fails",
            "pending-channel-later-write",
        ] {
            let mut style = model.styles[0].clone();
            if label == "changed-typed" {
                style
                    .table_properties
                    .as_mut()
                    .unwrap()
                    .width
                    .as_mut()
                    .unwrap()
                    .w = 6000;
            }
            let capacity = match label {
                "raw-write-fails" => raw_start + source.len() / 2,
                "later-write-fails" | "pending-channel-later-write" => raw_end,
                _ => ordinary.len() + 128,
            };
            let mut bytes = vec![0u8; capacity];
            let position = std::cell::Cell::new(0);
            let mut writer = Writer::new(BoundedOutput {
                remaining: &mut bytes,
                position: &position,
            });
            writer
                .write_event(Event::Start(publication.borrow()))
                .unwrap();
            let mut layer = StylesLayerObservation::new();
            if label == "pending-channel-later-write" {
                // Test only the existing separate pending-error channel. This
                // does not pretend the memory-backed reader performed IO.
                layer.pending = Some(StylesPlanFailure::ReaderIo(
                    std::io::ErrorKind::PermissionDenied,
                ));
            }
            let parent = (label != "missing-context").then_some(&publication);
            let result = style.write_xml_with_styles(
                &mut writer,
                Some(&mut StylesWriterObservation {
                    position: &position,
                    layer: &mut layer,
                }),
                parent,
            );
            let failed = matches!(
                label,
                "raw-write-fails" | "later-write-fails" | "pending-channel-later-write"
            );
            if failed {
                assert!(
                    matches!(result, Err(OxmlError::Io(ref error)) if error.kind() == std::io::ErrorKind::WriteZero),
                    "{label}: actual old write error must dominate"
                );
            } else {
                assert!(result.is_ok(), "{label}");
            }
            let expected_reads =
                usize::from(matches!(label, "complete-copy" | "later-write-fails"));
            assert_eq!(layer.cached_table_reads, expected_reads, "{label}");
            assert_eq!(
                layer.cached_table_live_models, 0,
                "{label}: parsed model survived producer"
            );
            assert_eq!(layer.cached_table_peak_models, expected_reads, "{label}");
            assert!(
                layer.rows.iter().all(|row| row.published.is_none()),
                "{label}: incomplete unit published"
            );
            if label == "raw-write-fails" {
                assert!(position.get() > raw_start && position.get() < raw_end);
                assert!(
                    layer
                        .rows
                        .iter()
                        .all(|row| row.emitted.is_none() && row.copied.is_none())
                );
            }
            if label == "pending-channel-later-write" {
                assert!(matches!(
                    layer.pending,
                    Some(StylesPlanFailure::ReaderIo(
                        std::io::ErrorKind::PermissionDenied
                    ))
                ));
            } else {
                assert!(layer.pending.is_none(), "{label}");
            }
            if expected_reads == 1 {
                assert!(
                    layer
                        .rows
                        .iter()
                        .any(|row| row.family == StylesLayerFamily::Table
                            && row.slot == 6
                            && row.emitted.is_some())
                );
            }
            drop(writer);
            if matches!(label, "complete-copy" | "missing-context") {
                assert_eq!(
                    &bytes[..position.get()],
                    ordinary.as_slice(),
                    "{label}: ordinary None and observed bytes differ"
                );
            }
            println!(
                "F357_CACHED_TABLE_ORDER_CASE {label} reads={} live_models={} old_error=true",
                layer.cached_table_reads, layer.cached_table_live_models
            );
            visited.push(label);
        }
        assert_eq!(
            visited,
            [
                "complete-copy",
                "missing-context",
                "changed-typed",
                "raw-write-fails",
                "later-write-fails",
                "pending-channel-later-write"
            ]
        );
        println!(
            "F357_CACHED_TABLE_ORDER cases=6 read_after_write=true model_dropped=true missing_context=false changed_reads=0 io_priority=true"
        );
    }
    #[test]
    fn cached_table_source_completion_uses_real_headers_and_one_complete_root() {
        let input = format!(
            "<w:styles xmlns:w='{W_NS}'><w:style w:type='table' w:styleId='Contexts'><w:tblPr><w:tblW w:w='5000' w:type='dxa'/></w:tblPr></w:style></w:styles>"
        );
        let word = "<w:tblPr><w:tblW w:w='5000' w:type='dxa'/></w:tblPr>";
        let alias = "<q:tblPr><q:tblW q:w='5000' q:type='dxa'/></q:tblPr>";
        let mut visited = Vec::new();
        for label in [
            "empty-root",
            "start-empty",
            "trivia",
            "alias-root",
            "inherited-alias",
            "shadow",
            "local-reset",
            "payload-tail",
            "declaration",
            "doctype",
            "wrong-end",
            "before-ff",
            "after-ff",
            "xml-s",
        ] {
            let mut model = CT_Styles::from_xml(input.as_bytes()).unwrap();
            let style = &mut model.styles[0];
            let (raw, root, eligible) = match label {
                "empty-root" => ("<w:tblPr/>".to_owned(), "<w:tblPr/>".to_owned(), true),
                "start-empty" => (
                    "<w:tblPr></w:tblPr>".to_owned(),
                    "<w:tblPr></w:tblPr>".to_owned(),
                    true,
                ),
                "trivia" => (
                    format!("<!--before-->{word}<?after value?>"),
                    word.to_owned(),
                    true,
                ),
                "alias-root" => {
                    let raw = format!(
                        "<q:tblPr xmlns:q='{W_NS}'><q:tblW q:w='5000' q:type='dxa'/></q:tblPr>"
                    );
                    (raw.clone(), raw, true)
                }
                "inherited-alias" => {
                    style
                        .extra_attributes
                        .push(("xmlns:q".to_owned(), W_NS.to_owned()));
                    (alias.to_owned(), alias.to_owned(), true)
                }
                "shadow" => {
                    style
                        .extra_attributes
                        .push(("xmlns:q".to_owned(), "urn:foreign".to_owned()));
                    (alias.to_owned(), alias.to_owned(), false)
                }
                "local-reset" => {
                    style
                        .extra_attributes
                        .push(("xmlns:q".to_owned(), W_NS.to_owned()));
                    let raw = "<q:tblPr xmlns:q='urn:foreign'><q:tblW q:w='5000' q:type='dxa'/></q:tblPr>".to_owned();
                    (raw.clone(), raw, false)
                }
                "payload-tail" => (format!("{word}payload"), word.to_owned(), false),
                "declaration" => (
                    format!("<?xml version='1.0'?>{word}"),
                    word.to_owned(),
                    false,
                ),
                "doctype" => (format!("<!DOCTYPE tblPr>{word}"), word.to_owned(), false),
                "wrong-end" => (
                    word.replace("</w:tblPr>", "</q:tblPr>"),
                    word.to_owned(),
                    false,
                ),
                "before-ff" => (format!("\u{c}{word}"), word.to_owned(), false),
                "after-ff" => (format!("{word}\u{c}"), word.to_owned(), false),
                "xml-s" => (format!(" \t\r\n{word} \t\r\n"), word.to_owned(), true),
                _ => unreachable!(),
            };
            if matches!(label, "empty-root" | "start-empty") {
                style.table_properties = Some(CT_TblPr::default());
                style.table_properties_original = Some(CT_TblPr::default());
            }
            assert!(style.table_properties_original == style.table_properties);
            style.table_properties_xml = Some(raw.into_bytes());
            let mut ordinary = Writer::new(Vec::new());
            style.to_xml(&mut ordinary).unwrap();
            let plan = model.full_publication_plan().unwrap();
            assert!(plan.pending.is_none(), "{label}");
            assert_eq!(
                &plan.xml[plan.units[0].span.clone()],
                ordinary.get_ref().as_slice(),
                "{label}"
            );
            if matches!(label, "before-ff" | "after-ff") {
                assert!(
                    plan.xml.contains(&0x0c),
                    "{label}: old literal FF was removed"
                );
            }
            if label == "xml-s" {
                assert!(
                    plan.xml.windows(4).any(|bytes| bytes == b" \t\r\n"),
                    "actual four-character XML S premise"
                );
            }
            let actual = plan
                .roots
                .iter()
                .filter(|root| {
                    styles_root_role(root.family, root.slot) == (StylesLayerFamily::Table, u8::MAX)
                })
                .collect::<Vec<_>>();
            assert_eq!(
                actual.len(),
                usize::from(eligible),
                "{label}: actual complete Word root"
            );
            if eligible {
                assert_eq!(
                    &plan.xml[actual[0].span.clone()],
                    root.as_bytes(),
                    "{label}: trivia cannot enter root geometry"
                );
            }
            println!(
                "F357_CACHED_TABLE_CONTEXT_CASE {label} ordinary=true eligible={eligible} root_range=true"
            );
            visited.push(label);
        }
        assert_eq!(
            visited,
            [
                "empty-root",
                "start-empty",
                "trivia",
                "alias-root",
                "inherited-alias",
                "shadow",
                "local-reset",
                "payload-tail",
                "declaration",
                "doctype",
                "wrong-end",
                "before-ff",
                "after-ff",
                "xml-s"
            ]
        );
        println!(
            "F357_CACHED_TABLE_CONTEXT cases=14 real_headers=true empty=true complete=true trivia_excluded=true shadow=false malformed=false ff_unowned=true xml_s=true"
        );
    }
    // Literal test inputs and actual typed premises, never shipping certificates.
    struct FullStylesFieldCase {
        field: &'static str,
        xml: &'static str,
        owner_local: &'static str,
        premise: fn(&CT_Style) -> bool,
        canonical_owner: bool,
        selected_owner: bool,
    }

    fn full_styles_forbidden_subtrees(xml: &[u8]) -> Vec<std::ops::Range<usize>> {
        use quick_xml::name::ResolveResult;
        use quick_xml::reader::NsReader;
        let mut reader = NsReader::from_reader(xml);
        let mut stack = Vec::new();
        let mut forbidden = Vec::new();
        loop {
            let start = usize::try_from(reader.buffer_position()).unwrap();
            let (namespace, event) = reader.read_resolved_event().unwrap();
            match event {
                Event::Start(element) | Event::Empty(element) => {
                    let word = match namespace {
                        ResolveResult::Bound(namespace) => namespace.as_ref() == W_NS.as_bytes(),
                        ResolveResult::Unbound => {
                            panic!("test element must have an actual bound namespace")
                        }
                        ResolveResult::Unknown(_) => panic!("test element has an unknown prefix"),
                    };
                    let revision = word
                        && matches!(
                            element.local_name().as_ref(),
                            b"rPrChange"
                                | b"pPrChange"
                                | b"tblPrChange"
                                | b"trPrChange"
                                | b"tcPrChange"
                                | b"ins"
                                | b"del"
                                | b"moveFrom"
                                | b"moveTo"
                                | b"cellIns"
                                | b"cellDel"
                                | b"cellMerge"
                        );
                    let unowned = !word || revision;
                    let end = usize::try_from(reader.buffer_position()).unwrap();
                    // The resolved element's actual lexical ending distinguishes
                    // Empty from Start without another reader or namespace pass.
                    if xml[start..end].ends_with(b"/>") {
                        if unowned {
                            forbidden.push(start..end);
                        }
                    } else {
                        stack.push((start, unowned));
                    }
                }
                Event::End(_) => {
                    let (start, unowned) = stack.pop().unwrap();
                    if unowned {
                        forbidden.push(start..usize::try_from(reader.buffer_position()).unwrap());
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
        assert!(stack.is_empty());
        forbidden
    }

    fn full_styles_raw_descendants_unowned(
        input: &[u8],
        ordinary: &[u8],
        plan: &StylesPublicationPlan,
    ) -> (bool, usize, usize) {
        // This independent test oracle uses actual input/ordinary namespaces
        // and physical XML offsets, never ownership rows to discover regions.
        let input_forbidden = full_styles_forbidden_subtrees(input);
        let prefix = format!("<w:styles xmlns:w='{W_NS}'>");
        let mut ordinary_view = prefix.as_bytes().to_vec();
        ordinary_view.extend_from_slice(ordinary);
        ordinary_view.extend_from_slice(b"</w:styles>");
        let ordinary_forbidden = full_styles_forbidden_subtrees(&ordinary_view);
        if !input_forbidden.is_empty() {
            assert!(
                !ordinary_forbidden.is_empty(),
                "actual raw/revision custody"
            );
        }
        let starts = plan
            .xml
            .windows(ordinary.len())
            .enumerate()
            .filter_map(|(start, bytes)| (bytes == ordinary).then_some(start))
            .collect::<Vec<_>>();
        assert_eq!(starts.len(), 1, "unique actual ordinary XML unit");
        let mut unowned = true;
        for raw in &ordinary_forbidden {
            assert!(raw.start >= prefix.len());
            assert!(raw.end <= prefix.len() + ordinary.len());
            let start = starts[0] + raw.start - prefix.len();
            let end = starts[0] + raw.end - prefix.len();
            assert_eq!(&plan.xml[start..end], &ordinary_view[raw.clone()]);
            for root in &plan.roots {
                // Only roots wholly contained inside this actual subtree are
                // forbidden. A legitimate enclosing property remains allowed.
                if start <= root.span.start && root.span.end <= end {
                    unowned = false;
                }
            }
        }
        (unowned, input_forbidden.len(), ordinary_forbidden.len())
    }

    fn full_styles_has_qualified_carrier_value(plan: &StylesPublicationPlan, local: &str) -> bool {
        use quick_xml::name::ResolveResult;
        use quick_xml::reader::NsReader;
        let mut reader = NsReader::from_reader(plan.xml.as_slice());
        loop {
            let start = usize::try_from(reader.buffer_position()).unwrap();
            let (namespace, event) = reader.read_resolved_event().unwrap();
            match event {
                Event::Start(element) | Event::Empty(element) => {
                    let word = matches!(namespace, ResolveResult::Bound(namespace) if namespace.as_ref() == W_NS.as_bytes());
                    if !word || element.local_name().as_ref() != local.as_bytes() {
                        continue;
                    }
                    let mut carrier = false;
                    for attr in element.attributes() {
                        let attr = attr.unwrap();
                        let (namespace, name) = reader.resolver().resolve_attribute(attr.key);
                        if matches!(namespace, ResolveResult::Bound(namespace) if namespace.as_ref() == b"urn:raw")
                            && name.as_ref() == b"keep"
                        {
                            let value = attr
                                .decoded_and_normalized_value(
                                    quick_xml::XmlVersion::Implicit1_0,
                                    element.decoder(),
                                )
                                .unwrap();
                            carrier = value.as_ref() == "A";
                        }
                    }
                    let end = usize::try_from(reader.buffer_position()).unwrap();
                    if carrier
                        && plan
                            .roots
                            .iter()
                            .any(|root| root.span.start == start && end <= root.span.end)
                    {
                        return true;
                    }
                }
                Event::Eof => return false,
                _ => {}
            }
        }
    }

    fn full_styles_field_case(
        family: StylesLayerFamily,
        case: &FullStylesFieldCase,
    ) -> Vec<(&'static str, &'static str)> {
        let (tag, style_type, modes) = match family {
            StylesLayerFamily::Run => ("rPr", "paragraph", &["selected", "canonical"][..]),
            StylesLayerFamily::Paragraph => ("pPr", "paragraph", &["selected", "canonical"][..]),
            StylesLayerFamily::Table => ("tblPr", "table", &["selected", "canonical"][..]),
            StylesLayerFamily::Row => ("trPr", "table", &["canonical"][..]),
            StylesLayerFamily::Cell => ("tcPr", "table", &["canonical"][..]),
            _ => panic!("full-field cases require one of the five actual property families"),
        };
        let mut failures = Vec::new();
        for &mode in modes {
            let input = format!(
                "<w:styles xmlns:w='{W_NS}'><w:style w:type='{style_type}' w:styleId='Field'><w:{tag}>{}</w:{tag}></w:style></w:styles>",
                case.xml
            );
            let mut model = CT_Styles::from_xml(input.as_bytes()).unwrap();
            assert!(
                (case.premise)(&model.styles[0]),
                "field={} mode={mode}: actual old typed premise",
                case.field
            );
            if mode == "canonical" {
                // A real public caller selects the existing canonical path.
                // No temporary semantic-proof model is erased or normalized.
                match family {
                    StylesLayerFamily::Run => {
                        model.styles[0].modeled_xml.retain(|(rank, _)| *rank != 21)
                    }
                    StylesLayerFamily::Paragraph => {
                        model.styles[0].modeled_xml.retain(|(rank, _)| *rank != 20)
                    }
                    StylesLayerFamily::Table => {
                        model.styles[0].table_properties_original = None;
                        model.styles[0].table_properties_xml = None;
                    }
                    _ => {}
                }
            }
            let mut detached = Writer::new(Vec::new());
            model.styles[0].to_xml(&mut detached).unwrap();
            let mut plan = model.full_publication_plan().unwrap();
            assert!(
                plan.pending.is_none(),
                "field={} mode={mode}: planning error is not missing ownership",
                case.field
            );
            assert_eq!(plan.units.len(), 1);
            let mut reader = Reader::from_reader(plan.xml.as_slice());
            assert!(matches!(reader.read_event().unwrap(), Event::Decl(_)));
            let Event::Start(root) = reader.read_event().unwrap() else {
                panic!("full field styles publication root");
            };
            assert_eq!(root.name().as_ref(), b"w:styles");
            let ordinary = {
                let _scope = crate::text::emitted_binding_scope(&root, false, false).unwrap();
                let mut ordinary = Writer::new(Vec::new());
                model.styles[0].to_xml(&mut ordinary).unwrap();
                ordinary
            };
            if case.field == "sect_pr" && mode == "canonical" {
                let scoped = std::str::from_utf8(ordinary.get_ref()).unwrap();
                let section = "<w:sectPr>";
                assert_eq!(scoped.matches(section).count(), 1);
                let closed_section = format!("<w:sectPr xmlns:w=\"{W_NS}\">");
                let detached_xml = std::str::from_utf8(detached.get_ref()).unwrap();
                assert_eq!(detached_xml.matches(&closed_section).count(), 1);
                assert_eq!(
                    detached_xml,
                    scoped.replacen(section, &closed_section, 1),
                    "detached section requires only its actual local Word binding"
                );
            }
            assert_eq!(
                &plan.xml[plan.units[0].span.clone()],
                ordinary.get_ref().as_slice(),
                "field={} mode={mode}: ordinary bytes",
                case.field
            );
            let owned = plan.roots.iter().any(|root| {
                let bytes = &plan.xml[root.span.clone()];
                let Some(rest) = bytes.strip_prefix(b"<") else {
                    return false;
                };
                let end = rest
                    .iter()
                    .position(|byte| matches!(*byte, b' ' | b'\t' | b'\r' | b'\n' | b'/' | b'>'))
                    .unwrap();
                let name = &rest[..end];
                let local = name
                    .iter()
                    .position(|byte| *byte == b':')
                    .map_or(name, |colon| &name[colon + 1..]);
                local == case.owner_local.as_bytes()
            });
            let expected = if mode == "selected" {
                case.selected_owner
            } else {
                case.canonical_owner
            };
            if owned != expected {
                failures.push((case.field, mode));
            }

            let (raw_unowned, input_raw, ordinary_raw) =
                full_styles_raw_descendants_unowned(input.as_bytes(), ordinary.get_ref(), &plan);
            if !raw_unowned {
                failures.push((case.field, "raw-descendant"));
            }
            println!(
                "F357_RAW_EXCLUSION field={} mode={mode} input={input_raw} ordinary={ordinary_raw} descendants_unowned={raw_unowned}",
                case.field
            );
            for root in &plan.roots {
                if let Some(parent) = root.parent {
                    assert!(
                        plan.roots[parent].span.start <= root.span.start
                            && root.span.end <= plan.roots[parent].span.end,
                        "field={} mode={mode}: actual physical parent",
                        case.field
                    );
                }
            }
            styles_qualify_publication_units(&plan.xml, &plan.xml, &mut plan.units, &plan.roots)
                .unwrap();
            let unit = plan.units[0].qualified;
            if expected && !unit {
                failures.push((case.field, "unit"));
            }
            if case.xml.contains("&#65;") {
                if mode == "canonical" && expected {
                    assert!(
                        full_styles_has_qualified_carrier_value(&plan, case.owner_local),
                        "field={} mode={mode}: actual qualified owner and expanded attribute value",
                        case.field
                    );
                } else {
                    assert!(
                        std::str::from_utf8(&plan.xml).unwrap().contains("&#65;"),
                        "field={} mode={mode}: raw literal custody",
                        case.field
                    );
                }
            }
            println!(
                "F357_FULL_FIELD field={} mode={mode} premise=true expected_owner={expected} actual_owner={owned} unit={unit} ordinary=true",
                case.field
            );
        }
        failures
    }

    #[test]
    fn full_field_run_roster_keeps_actual_producer_dispositions() {
        let cases: [FullStylesFieldCase; 59] = [
            FullStylesFieldCase {
                field: "style_id",
                xml: "<w:rStyle w:val='Char'/>",
                owner_local: "rStyle",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.style_id.as_deref() == Some("Char")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "font_ascii",
                xml: "<w:rFonts w:ascii='Named'/>",
                owner_local: "rFonts",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.font_ascii.as_deref() == Some("Named")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "font_hansi",
                xml: "<w:rFonts w:hAnsi='Named'/>",
                owner_local: "rFonts",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.font_hansi.as_deref() == Some("Named")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "font_east_asia",
                xml: "<w:rFonts w:eastAsia='Named'/>",
                owner_local: "rFonts",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.font_east_asia.as_deref() == Some("Named")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "font_cs",
                xml: "<w:rFonts w:cs='Named'/>",
                owner_local: "rFonts",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.font_cs.as_deref() == Some("Named")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "font_ascii_theme",
                xml: "<w:rFonts w:asciiTheme='Named'/>",
                owner_local: "rFonts",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.font_ascii_theme.as_deref() == Some("Named")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "font_hansi_theme",
                xml: "<w:rFonts w:hAnsiTheme='Named'/>",
                owner_local: "rFonts",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.font_hansi_theme.as_deref() == Some("Named")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "font_east_asia_theme",
                xml: "<w:rFonts w:eastAsiaTheme='Named'/>",
                owner_local: "rFonts",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.font_east_asia_theme.as_deref() == Some("Named")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "font_cs_theme",
                xml: "<w:rFonts w:cstheme='Named'/>",
                owner_local: "rFonts",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.font_cs_theme.as_deref() == Some("Named")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "font_hint",
                xml: "<w:rFonts w:hint='Named'/>",
                owner_local: "rFonts",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.font_hint.as_deref() == Some("Named")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "font_extra_attributes",
                xml: "<w:rFonts xmlns:x='urn:raw' w:ascii='Named' x:keep='&#65;'/>",
                owner_local: "rFonts",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.font_extra_attributes
                        .iter()
                        .any(|(name, _)| name == "x:keep")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "bold",
                xml: "<w:b w:val='true'/>",
                owner_local: "b",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.bold == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "bold_cs",
                xml: "<w:bCs w:val='true'/>",
                owner_local: "bCs",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.bold_cs == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "italic",
                xml: "<w:i w:val='true'/>",
                owner_local: "i",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.italic == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "italic_cs",
                xml: "<w:iCs w:val='true'/>",
                owner_local: "iCs",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.italic_cs == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "underline",
                xml: "<w:u w:val='double'/>",
                owner_local: "u",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.underline.is_some_and(|value| value.to_str() == "double")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "strike",
                xml: "<w:strike w:val='true'/>",
                owner_local: "strike",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.strike == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "dstrike",
                xml: "<w:dstrike w:val='true'/>",
                owner_local: "dstrike",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.dstrike == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "sz",
                xml: "<w:sz w:val='24'/>",
                owner_local: "sz",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.sz == Some(crate::units::HalfPoint(24))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "sz_cs",
                xml: "<w:szCs w:val='26'/>",
                owner_local: "szCs",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.sz_cs == Some(crate::units::HalfPoint(26))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "color",
                xml: "<w:color w:val='123456'/>",
                owner_local: "color",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.color.as_deref() == Some("123456")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "color_theme",
                xml: "<w:color w:themeColor='accent1'/>",
                owner_local: "color",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.color_theme.as_deref() == Some("accent1")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "color_theme_tint",
                xml: "<w:color w:themeTint='40'/>",
                owner_local: "color",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.color_theme_tint == Some(0x40)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "color_theme_shade",
                xml: "<w:color w:themeShade='80'/>",
                owner_local: "color",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.color_theme_shade == Some(0x80)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "color_extra_attributes",
                xml: "<w:color xmlns:x='urn:raw' w:val='123456' x:keep='&#65;'/>",
                owner_local: "color",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.color_extra_attributes
                        .iter()
                        .any(|(name, _)| name == "x:keep")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "highlight",
                xml: "<w:highlight w:val='yellow'/>",
                owner_local: "highlight",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.highlight.is_some_and(|value| value.to_str() == "yellow")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "caps",
                xml: "<w:caps w:val='true'/>",
                owner_local: "caps",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.caps == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "small_caps",
                xml: "<w:smallCaps w:val='true'/>",
                owner_local: "smallCaps",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.small_caps == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "vert_align",
                xml: "<w:vertAlign w:val='superscript'/>",
                owner_local: "vertAlign",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.vert_align.as_deref() == Some("superscript")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "spacing",
                xml: "<w:spacing w:val='41'/>",
                owner_local: "spacing",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.spacing == Some(crate::units::Twips(41))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "width_scale",
                xml: "<w:w w:val='80'/>",
                owner_local: "w",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.width_scale == Some(80)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "position",
                xml: "<w:position w:val='3'/>",
                owner_local: "position",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.position == Some(3)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "shading",
                xml: "<w:shd w:val='clear' w:fill='ABCDEF'/>",
                owner_local: "shd",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.shading
                        .as_ref()
                        .is_some_and(|value| value.fill.as_deref() == Some("ABCDEF"))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "vanish",
                xml: "<w:vanish w:val='true'/>",
                owner_local: "vanish",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.vanish == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "outline",
                xml: "<w:outline w:val='true'/>",
                owner_local: "outline",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.outline == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "shadow",
                xml: "<w:shadow w:val='true'/>",
                owner_local: "shadow",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.shadow == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "emboss",
                xml: "<w:emboss w:val='true'/>",
                owner_local: "emboss",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.emboss == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "imprint",
                xml: "<w:imprint w:val='true'/>",
                owner_local: "imprint",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.imprint == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "no_proof",
                xml: "<w:noProof w:val='true'/>",
                owner_local: "noProof",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.no_proof == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "snap_to_grid",
                xml: "<w:snapToGrid w:val='true'/>",
                owner_local: "snapToGrid",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.snap_to_grid == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "web_hidden",
                xml: "<w:webHidden w:val='true'/>",
                owner_local: "webHidden",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.web_hidden == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "kern",
                xml: "<w:kern w:val='12'/>",
                owner_local: "kern",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.kern == Some(crate::units::HalfPoint(12))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "effect",
                xml: "<w:effect w:val='shimmer'/>",
                owner_local: "effect",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.effect
                        .as_ref()
                        .is_some_and(|value| value.as_str() == "shimmer")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "border",
                xml: "<w:bdr w:val='single' w:sz='8'/>",
                owner_local: "bdr",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.border.as_ref().is_some_and(|value| value.sz == Some(8))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "fit_text",
                xml: "<w:fitText w:val='240' w:id='7'/>",
                owner_local: "fitText",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.fit_text.as_ref().is_some_and(|value| {
                        value.val == crate::units::Twips(240) && value.id == Some(7)
                    })
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "complex_script",
                xml: "<w:cs w:val='true'/>",
                owner_local: "cs",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.complex_script == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "emphasis_mark",
                xml: "<w:em w:val='dot'/>",
                owner_local: "em",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.emphasis_mark
                        .as_ref()
                        .is_some_and(|value| value.as_str() == "dot")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "east_asian_layout",
                xml: "<w:eastAsianLayout w:id='7' w:combine='true' w:vert='true'/>",
                owner_local: "eastAsianLayout",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.east_asian_layout
                        .as_ref()
                        .is_some_and(|value| value.id == Some(7) && value.combine == Some(true))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "spec_vanish",
                xml: "<w:specVanish w:val='true'/>",
                owner_local: "specVanish",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.spec_vanish == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "office_math",
                xml: "<w:oMath w:val='true'/>",
                owner_local: "oMath",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.office_math == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "rtl",
                xml: "<w:rtl w:val='true'/>",
                owner_local: "rtl",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.rtl == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "language",
                xml: "<w:lang w:val='en-US'/>",
                owner_local: "lang",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.language.as_deref() == Some("en-US")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "language_east_asia",
                xml: "<w:lang w:eastAsia='ja-JP'/>",
                owner_local: "lang",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.language_east_asia.as_deref() == Some("ja-JP")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "language_bidi",
                xml: "<w:lang w:bidi='ar-SA'/>",
                owner_local: "lang",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.language_bidi.as_deref() == Some("ar-SA")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "language_extra_attributes",
                xml: "<w:lang xmlns:x='urn:raw' w:val='en-US' x:keep='&#65;'/>",
                owner_local: "lang",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.language_extra_attributes
                        .iter()
                        .any(|(name, _)| name == "x:keep")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "revision_markers",
                xml: "<w:ins w:id='3' w:author='Author'/>",
                owner_local: "ins",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.revision_markers
                        .first()
                        .is_some_and(|value| value.id() == 3)
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "change",
                xml: "<w:rPrChange w:id='3' w:author='Author'><w:rPr><w:b/></w:rPr></w:rPrChange>",
                owner_local: "rPrChange",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    p.change.as_ref().is_some_and(|value| value.id() == 3)
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "revision_xml",
                xml: "<x:opaque xmlns:x='urn:raw' x:keep='&#65;'><w:b/></x:opaque>",
                owner_local: "opaque",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    !p.revision_xml.is_empty()
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "revision_xml_positions",
                xml: "<x:opaque xmlns:x='urn:raw' x:keep='&#65;'><w:b/></x:opaque>",
                owner_local: "opaque",
                premise: |style| {
                    let p = style.rpr.as_ref().unwrap();
                    !p.revision_xml_positions.is_empty()
                },
                canonical_owner: false,
                selected_owner: false,
            },
        ];
        let mut seen = std::collections::BTreeSet::new();
        let mut failures = Vec::new();
        for case in &cases {
            assert!(seen.insert(case.field), "duplicate literal field case");
            failures.extend(full_styles_field_case(StylesLayerFamily::Run, case));
        }
        assert_eq!(seen.len(), 59);
        println!(
            "F357_FULL_FAMILY family=run fields=59 complete=true failures={}",
            failures.len()
        );
        assert!(
            failures.is_empty(),
            "actual field ownership/unit failures: {failures:?}"
        );
    }

    #[test]
    fn full_field_paragraph_roster_keeps_actual_producer_dispositions() {
        let cases: [FullStylesFieldCase; 57] = [
            FullStylesFieldCase {
                field: "style_id",
                xml: "<w:pStyle w:val='Para'/>",
                owner_local: "pStyle",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.style_id.as_deref() == Some("Para")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "jc",
                xml: "<w:jc w:val='center'/>",
                owner_local: "jc",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.jc.is_some_and(|value| value.to_str() == "center")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "space_before",
                xml: "<w:spacing w:before='71'/>",
                owner_local: "spacing",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.space_before == Some(crate::units::Twips(71))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "space_after",
                xml: "<w:spacing w:after='72'/>",
                owner_local: "spacing",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.space_after == Some(crate::units::Twips(72))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "line_spacing",
                xml: "<w:spacing w:line='240'/>",
                owner_local: "spacing",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.line_spacing == Some(crate::units::Twips(240))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "line_rule",
                xml: "<w:spacing w:line='240' w:lineRule='exact'/>",
                owner_local: "spacing",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.line_rule.as_deref() == Some("exact")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "before_autospacing",
                xml: "<w:spacing w:beforeAutospacing='true'/>",
                owner_local: "spacing",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.before_autospacing == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "after_autospacing",
                xml: "<w:spacing w:afterAutospacing='true'/>",
                owner_local: "spacing",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.after_autospacing == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "ind_left",
                xml: "<w:ind w:left='101'/>",
                owner_local: "ind",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.ind_left == Some(crate::units::Twips(101))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "ind_right",
                xml: "<w:ind w:right='102'/>",
                owner_local: "ind",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.ind_right == Some(crate::units::Twips(102))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "ind_start",
                xml: "<w:ind w:start='103'/>",
                owner_local: "ind",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.ind_start == Some(crate::units::Twips(103))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "ind_end",
                xml: "<w:ind w:end='104'/>",
                owner_local: "ind",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.ind_end == Some(crate::units::Twips(104))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "ind_first_line",
                xml: "<w:ind w:firstLine='105'/>",
                owner_local: "ind",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.ind_first_line == Some(crate::units::Twips(105))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "ind_hanging",
                xml: "<w:ind w:hanging='106'/>",
                owner_local: "ind",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.ind_hanging == Some(crate::units::Twips(106))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "keep_next",
                xml: "<w:keepNext w:val='true'/>",
                owner_local: "keepNext",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.keep_next == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "keep_lines",
                xml: "<w:keepLines w:val='true'/>",
                owner_local: "keepLines",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.keep_lines == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "page_break_before",
                xml: "<w:pageBreakBefore w:val='true'/>",
                owner_local: "pageBreakBefore",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.page_break_before == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "widow_control",
                xml: "<w:widowControl w:val='true'/>",
                owner_local: "widowControl",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.widow_control == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "suppress_auto_hyphens",
                xml: "<w:suppressAutoHyphens w:val='true'/>",
                owner_local: "suppressAutoHyphens",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.suppress_auto_hyphens == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "kinsoku",
                xml: "<w:kinsoku w:val='true'/>",
                owner_local: "kinsoku",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.kinsoku == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "word_wrap",
                xml: "<w:wordWrap w:val='true'/>",
                owner_local: "wordWrap",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.word_wrap == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "overflow_punct",
                xml: "<w:overflowPunct w:val='true'/>",
                owner_local: "overflowPunct",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.overflow_punct == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "top_line_punct",
                xml: "<w:topLinePunct w:val='true'/>",
                owner_local: "topLinePunct",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.top_line_punct == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "auto_space_de",
                xml: "<w:autoSpaceDE w:val='true'/>",
                owner_local: "autoSpaceDE",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.auto_space_de == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "auto_space_dn",
                xml: "<w:autoSpaceDN w:val='true'/>",
                owner_local: "autoSpaceDN",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.auto_space_dn == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "snap_to_grid",
                xml: "<w:snapToGrid w:val='true'/>",
                owner_local: "snapToGrid",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.snap_to_grid == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "bidi",
                xml: "<w:bidi w:val='true'/>",
                owner_local: "bidi",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.bidi == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "frame",
                xml: "<w:framePr w:lines='2' w:w='360'/>",
                owner_local: "framePr",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.frame.as_ref().is_some_and(|value| {
                        value.lines == Some(2) && value.w == Some(crate::units::Twips(360))
                    })
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "suppress_line_numbers",
                xml: "<w:suppressLineNumbers w:val='true'/>",
                owner_local: "suppressLineNumbers",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.suppress_line_numbers == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "adjust_right_ind",
                xml: "<w:adjustRightInd w:val='true'/>",
                owner_local: "adjustRightInd",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.adjust_right_ind == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "contextual_spacing",
                xml: "<w:contextualSpacing w:val='true'/>",
                owner_local: "contextualSpacing",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.contextual_spacing == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "mirror_indents",
                xml: "<w:mirrorIndents w:val='true'/>",
                owner_local: "mirrorIndents",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.mirror_indents == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "suppress_overlap",
                xml: "<w:suppressOverlap w:val='true'/>",
                owner_local: "suppressOverlap",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.suppress_overlap == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "text_direction",
                xml: "<w:textDirection w:val='tbRl'/>",
                owner_local: "textDirection",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.text_direction.as_deref() == Some("tbRl")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "text_alignment",
                xml: "<w:textAlignment w:val='center'/>",
                owner_local: "textAlignment",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.text_alignment.as_deref() == Some("center")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "textbox_tight_wrap",
                xml: "<w:textboxTightWrap w:val='all'/>",
                owner_local: "textboxTightWrap",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.textbox_tight_wrap.as_deref() == Some("all")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "div_id",
                xml: "<w:divId w:val='7'/>",
                owner_local: "divId",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.div_id == Some(7)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "cnf_style",
                xml: "<w:cnfStyle w:val='100000000000'/>",
                owner_local: "cnfStyle",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.cnf_style.as_deref() == Some("100000000000")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "outline_lvl",
                xml: "<w:outlineLvl w:val='2'/>",
                owner_local: "outlineLvl",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.outline_lvl == Some(2)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "borders",
                xml: "<w:pBdr><w:top w:val='single' w:sz='8'/></w:pBdr>",
                owner_local: "pBdr",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.borders
                        .as_ref()
                        .and_then(|value| value.top.as_ref())
                        .is_some_and(|value| value.sz == Some(8))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "tabs",
                xml: "<w:tabs><w:tab w:val='left' w:pos='720'/></w:tabs>",
                owner_local: "tabs",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.tabs.as_ref().is_some_and(|value| {
                        value.tabs.len() == 1 && value.tabs[0].pos == crate::units::Twips(720)
                    })
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "shading",
                xml: "<w:shd w:val='clear' w:fill='ABCDEF'/>",
                owner_local: "shd",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.shading
                        .as_ref()
                        .is_some_and(|value| value.fill.as_deref() == Some("ABCDEF"))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "rpr",
                xml: "<w:rPr><w:b/></w:rPr>",
                owner_local: "rPr",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.rpr.as_ref().is_some_and(|value| value.bold == Some(true))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "num_ilvl",
                xml: "<w:numPr><w:ilvl w:val='2'/></w:numPr>",
                owner_local: "ilvl",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.num_ilvl == Some(2)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "num_ilvl_raw",
                xml: "<w:numPr><w:ilvl w:val='2'/></w:numPr>",
                owner_local: "ilvl",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.num_ilvl_raw
                        .as_ref()
                        .is_some_and(|(value, bytes, _)| *value == Some(2) && !bytes.is_empty())
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "num_id",
                xml: "<w:numPr><w:numId w:val='7'/></w:numPr>",
                owner_local: "numId",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.num_id == Some(7)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "num_id_raw",
                xml: "<w:numPr><w:numId w:val='7'/></w:numPr>",
                owner_local: "numId",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.num_id_raw
                        .as_ref()
                        .is_some_and(|(value, bytes, _)| *value == Some(7) && !bytes.is_empty())
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "num_pr_extra_attributes",
                xml: "<w:numPr xmlns:x='urn:raw' x:keep='&#65;'/>",
                owner_local: "numPr",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.num_pr_extra_attributes
                        .iter()
                        .any(|(name, _)| name == "x:keep")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "num_pr_extra_xml",
                xml: "<w:numPr><x:opaque xmlns:x='urn:raw'/></w:numPr>",
                owner_local: "numPr",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    !p.num_pr_extra_xml.is_empty()
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "sect_pr",
                xml: "<w:sectPr><w:pgSz w:w='11906' w:h='16838'/></w:sectPr>",
                owner_local: "sectPr",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.sect_pr
                        .as_ref()
                        .is_some_and(|value| value.page_width == Some(crate::units::Twips(11906)))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "numbering_revision",
                xml: "<w:numPr><w:ins w:id='3' w:author='Author'/></w:numPr>",
                owner_local: "ins",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.numbering_revision
                        .as_ref()
                        .is_some_and(|value| value.id() == 3)
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "numbering_revision_xml",
                xml: "<w:numPr><w:ins/></w:numPr>",
                owner_local: "ins",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    !p.numbering_revision_xml.is_empty()
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "numbering_revision_xml_positions",
                xml: "<w:numPr><w:ins/></w:numPr>",
                owner_local: "ins",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    !p.numbering_revision_xml_positions.is_empty()
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "numbering_revision_position",
                xml: "<w:numPr><w:ins w:id='3' w:author='Author'/></w:numPr>",
                owner_local: "ins",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.numbering_revision_position.is_some()
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "change",
                xml: "<w:pPrChange w:id='3' w:author='Author'><w:pPr><w:keepNext/></w:pPr></w:pPrChange>",
                owner_local: "pPrChange",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    p.change.as_ref().is_some_and(|value| value.id() == 3)
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "revision_xml",
                xml: "<x:opaque xmlns:x='urn:raw' x:keep='&#65;'><w:b/></x:opaque>",
                owner_local: "opaque",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    !p.revision_xml.is_empty()
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "revision_xml_positions",
                xml: "<x:opaque xmlns:x='urn:raw' x:keep='&#65;'><w:b/></x:opaque>",
                owner_local: "opaque",
                premise: |style| {
                    let p = style.ppr.as_ref().unwrap();
                    !p.revision_xml_positions.is_empty()
                },
                canonical_owner: false,
                selected_owner: false,
            },
        ];
        let mut seen = std::collections::BTreeSet::new();
        let mut failures = Vec::new();
        for case in &cases {
            assert!(seen.insert(case.field), "duplicate literal field case");
            failures.extend(full_styles_field_case(StylesLayerFamily::Paragraph, case));
        }
        assert_eq!(seen.len(), 57);
        println!(
            "F357_FULL_FAMILY family=paragraph fields=57 complete=true failures={}",
            failures.len()
        );
        assert!(
            failures.is_empty(),
            "actual field ownership/unit failures: {failures:?}"
        );
    }

    #[test]
    fn full_field_table_roster_keeps_actual_producer_dispositions() {
        let cases: [FullStylesFieldCase; 20] = [
            FullStylesFieldCase {
                field: "style_id",
                xml: "<w:tblStyle w:val='Table'/>",
                owner_local: "tblStyle",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.style_id.as_deref() == Some("Table")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "float_position",
                xml: "<w:tblpPr w:tblpX='360'/>",
                owner_local: "tblpPr",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.float_position
                        .as_ref()
                        .is_some_and(|value| value.tbl_p_x == Some(crate::units::Twips(360)))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "overlap",
                xml: "<w:tblOverlap w:val='never'/>",
                owner_local: "tblOverlap",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.overlap.is_some_and(|value| value.to_str() == "never")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "bidi_visual",
                xml: "<w:bidiVisual w:val='true'/>",
                owner_local: "bidiVisual",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.bidi_visual == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "row_band_size",
                xml: "<w:tblStyleRowBandSize w:val='2'/>",
                owner_local: "tblStyleRowBandSize",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.row_band_size == Some(2)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "column_band_size",
                xml: "<w:tblStyleColBandSize w:val='3'/>",
                owner_local: "tblStyleColBandSize",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.column_band_size == Some(3)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "width",
                xml: "<w:tblW w:w='5000' w:type='dxa'/>",
                owner_local: "tblW",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.width
                        .as_ref()
                        .is_some_and(|value| value.w == 5000 && value.width_type == "dxa")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "jc",
                xml: "<w:jc w:val='center'/>",
                owner_local: "jc",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.jc.is_some_and(|value| value.to_str() == "center")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "cell_spacing",
                xml: "<w:tblCellSpacing w:w='40' w:type='dxa'/>",
                owner_local: "tblCellSpacing",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.cell_spacing
                        .as_ref()
                        .is_some_and(|value| value.w == 40 && value.width_type == "dxa")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "borders",
                xml: "<w:tblBorders><w:top w:val='single' w:sz='8'/></w:tblBorders>",
                owner_local: "tblBorders",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.borders
                        .as_ref()
                        .and_then(|value| value.top.as_ref())
                        .is_some_and(|value| value.sz == Some(8))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "cell_margin",
                xml: "<w:tblCellMar><w:top w:w='100' w:type='dxa'/></w:tblCellMar>",
                owner_local: "tblCellMar",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.cell_margin
                        .as_ref()
                        .is_some_and(|value| value.top == Some(crate::units::Twips(100)))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "layout",
                xml: "<w:tblLayout w:type='fixed'/>",
                owner_local: "tblLayout",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.layout.as_deref() == Some("fixed")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "indent",
                xml: "<w:tblInd w:w='60' w:type='dxa'/>",
                owner_local: "tblInd",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.indent
                        .as_ref()
                        .is_some_and(|value| value.w == 60 && value.width_type == "dxa")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "shading",
                xml: "<w:shd w:val='clear' w:fill='ABCDEF'/>",
                owner_local: "shd",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.shading
                        .as_ref()
                        .is_some_and(|value| value.fill.as_deref() == Some("ABCDEF"))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "look",
                xml: "<w:tblLook w:val='04A0' w:firstRow='true'/>",
                owner_local: "tblLook",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.look.as_ref().is_some_and(|value| {
                        value.val.as_deref() == Some("04A0") && value.first_row == Some(true)
                    })
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "caption",
                xml: "<w:tblCaption w:val='Caption'/>",
                owner_local: "tblCaption",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.caption.as_deref() == Some("Caption")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "description",
                xml: "<w:tblDescription w:val='Description'/>",
                owner_local: "tblDescription",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.description.as_deref() == Some("Description")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "change",
                xml: "<w:tblPrChange w:id='3' w:author='Author'><w:tblPr><w:tblW w:w='10' w:type='dxa'/></w:tblPr></w:tblPrChange>",
                owner_local: "tblPrChange",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    p.change.as_ref().is_some_and(|value| value.id() == 3)
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "revision_xml",
                xml: "<w:tblPrChange/>",
                owner_local: "tblPrChange",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    !p.revision_xml.is_empty()
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "extra_xml",
                xml: "<x:opaque xmlns:x='urn:raw' x:keep='&#65;'><w:b/></x:opaque>",
                owner_local: "opaque",
                premise: |style| {
                    let p = style.table_properties.as_ref().unwrap();
                    !p.extra_xml.is_empty()
                },
                canonical_owner: false,
                selected_owner: false,
            },
        ];
        let mut seen = std::collections::BTreeSet::new();
        let mut failures = Vec::new();
        for case in &cases {
            assert!(seen.insert(case.field), "duplicate literal field case");
            failures.extend(full_styles_field_case(StylesLayerFamily::Table, case));
        }
        assert_eq!(seen.len(), 20);
        println!(
            "F357_FULL_FAMILY family=table fields=20 complete=true failures={}",
            failures.len()
        );
        assert!(
            failures.is_empty(),
            "actual field ownership/unit failures: {failures:?}"
        );
    }

    #[test]
    fn full_field_row_roster_keeps_actual_producer_dispositions() {
        let cases: [FullStylesFieldCase; 17] = [
            FullStylesFieldCase {
                field: "height",
                xml: "<w:trHeight w:val='240' w:hRule='exact'/>",
                owner_local: "trHeight",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    p.height == Some(crate::units::Twips(240))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "height_rule",
                xml: "<w:trHeight w:val='240' w:hRule='exact'/>",
                owner_local: "trHeight",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    p.height_rule.as_deref() == Some("exact")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "header",
                xml: "<w:tblHeader w:val='true'/>",
                owner_local: "tblHeader",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    p.header == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "jc",
                xml: "<w:jc w:val='center'/>",
                owner_local: "jc",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    p.jc.is_some_and(|value| value.to_str() == "center")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "grid_before",
                xml: "<w:gridBefore w:val='2'/>",
                owner_local: "gridBefore",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    p.grid_before == Some(2)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "grid_after",
                xml: "<w:gridAfter w:val='3'/>",
                owner_local: "gridAfter",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    p.grid_after == Some(3)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "width_before",
                xml: "<w:wBefore w:w='40' w:type='dxa'/>",
                owner_local: "wBefore",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    p.width_before
                        .as_ref()
                        .is_some_and(|value| value.w == 40 && value.width_type == "dxa")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "width_after",
                xml: "<w:wAfter w:w='50' w:type='dxa'/>",
                owner_local: "wAfter",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    p.width_after
                        .as_ref()
                        .is_some_and(|value| value.w == 50 && value.width_type == "dxa")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "cell_spacing",
                xml: "<w:tblCellSpacing w:w='60' w:type='dxa'/>",
                owner_local: "tblCellSpacing",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    p.cell_spacing
                        .as_ref()
                        .is_some_and(|value| value.w == 60 && value.width_type == "dxa")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "hidden",
                xml: "<w:hidden w:val='true'/>",
                owner_local: "hidden",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    p.hidden == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "cant_split",
                xml: "<w:cantSplit w:val='true'/>",
                owner_local: "cantSplit",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    p.cant_split == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "cnf_style",
                xml: "<w:cnfStyle w:val='100000000000'/>",
                owner_local: "cnfStyle",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    p.cnf_style.as_deref() == Some("100000000000")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "revision_markers",
                xml: "<w:ins w:id='3' w:author='Author'/>",
                owner_local: "ins",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    p.revision_markers
                        .first()
                        .is_some_and(|value| value.id() == 3)
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "revision_xml",
                xml: "<w:ins/>",
                owner_local: "ins",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    !p.revision_xml.is_empty()
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "revision_xml_positions",
                xml: "<w:ins/>",
                owner_local: "ins",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    !p.revision_xml_positions.is_empty()
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "extra_xml",
                xml: "<x:opaque xmlns:x='urn:raw' x:keep='&#65;'><w:b/></x:opaque>",
                owner_local: "opaque",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    !p.extra_xml.is_empty()
                },
                canonical_owner: false,
                selected_owner: false,
            },
            FullStylesFieldCase {
                field: "moved_away",
                xml: "<w:moveFrom w:id='3' w:author='Author'/>",
                owner_local: "moveFrom",
                premise: |style| {
                    let p = style.table_row_properties.as_deref().unwrap();
                    p.moved_away
                },
                canonical_owner: false,
                selected_owner: false,
            },
        ];
        let mut seen = std::collections::BTreeSet::new();
        let mut failures = Vec::new();
        for case in &cases {
            assert!(seen.insert(case.field), "duplicate literal field case");
            failures.extend(full_styles_field_case(StylesLayerFamily::Row, case));
        }
        assert_eq!(seen.len(), 17);
        println!(
            "F357_FULL_FAMILY family=row fields=17 complete=true failures={}",
            failures.len()
        );
        assert!(
            failures.is_empty(),
            "actual field ownership/unit failures: {failures:?}"
        );
    }

    #[test]
    fn full_field_cell_roster_keeps_actual_producer_dispositions() {
        let cases: [FullStylesFieldCase; 12] = [
            FullStylesFieldCase {
                field: "width",
                xml: "<w:tcW w:w='720' w:type='dxa'/>",
                owner_local: "tcW",
                premise: |style| {
                    let p = style.table_cell_properties.as_deref().unwrap();
                    p.width
                        .as_ref()
                        .is_some_and(|value| value.w == 720 && value.width_type == "dxa")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "grid_span",
                xml: "<w:gridSpan w:val='2'/>",
                owner_local: "gridSpan",
                premise: |style| {
                    let p = style.table_cell_properties.as_deref().unwrap();
                    p.grid_span == Some(2)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "h_merge",
                xml: "<w:hMerge w:val='restart'/>",
                owner_local: "hMerge",
                premise: |style| {
                    let p = style.table_cell_properties.as_deref().unwrap();
                    p.h_merge.as_deref() == Some("restart")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "v_merge",
                xml: "<w:vMerge w:val='restart'/>",
                owner_local: "vMerge",
                premise: |style| {
                    let p = style.table_cell_properties.as_deref().unwrap();
                    p.v_merge
                        .is_some_and(|value| value == crate::table::VMerge::Restart)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "borders",
                xml: "<w:tcBorders><w:top w:val='single' w:sz='8'/></w:tcBorders>",
                owner_local: "tcBorders",
                premise: |style| {
                    let p = style.table_cell_properties.as_deref().unwrap();
                    p.borders
                        .as_ref()
                        .and_then(|value| value.top.as_ref())
                        .is_some_and(|value| value.sz == Some(8))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "shading",
                xml: "<w:shd w:val='clear' w:fill='ABCDEF'/>",
                owner_local: "shd",
                premise: |style| {
                    let p = style.table_cell_properties.as_deref().unwrap();
                    p.shading
                        .as_ref()
                        .is_some_and(|value| value.fill.as_deref() == Some("ABCDEF"))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "v_align",
                xml: "<w:vAlign w:val='center'/>",
                owner_local: "vAlign",
                premise: |style| {
                    let p = style.table_cell_properties.as_deref().unwrap();
                    p.v_align.is_some_and(|value| value.to_str() == "center")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "no_wrap",
                xml: "<w:noWrap w:val='true'/>",
                owner_local: "noWrap",
                premise: |style| {
                    let p = style.table_cell_properties.as_deref().unwrap();
                    p.no_wrap == Some(true)
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "cell_margin",
                xml: "<w:tcMar><w:top w:w='100' w:type='dxa'/></w:tcMar>",
                owner_local: "tcMar",
                premise: |style| {
                    let p = style.table_cell_properties.as_deref().unwrap();
                    p.cell_margin
                        .as_ref()
                        .is_some_and(|value| value.top == Some(crate::units::Twips(100)))
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "text_direction",
                xml: "<w:textDirection w:val='tbRl'/>",
                owner_local: "textDirection",
                premise: |style| {
                    let p = style.table_cell_properties.as_deref().unwrap();
                    p.text_direction.as_deref() == Some("tbRl")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "cnf_style",
                xml: "<w:cnfStyle w:val='100000000000'/>",
                owner_local: "cnfStyle",
                premise: |style| {
                    let p = style.table_cell_properties.as_deref().unwrap();
                    p.cnf_style.as_deref() == Some("100000000000")
                },
                canonical_owner: true,
                selected_owner: true,
            },
            FullStylesFieldCase {
                field: "extra_xml",
                xml: "<x:opaque xmlns:x='urn:raw' x:keep='&#65;'><w:b/></x:opaque>",
                owner_local: "opaque",
                premise: |style| {
                    let p = style.table_cell_properties.as_deref().unwrap();
                    !p.extra_xml.is_empty()
                },
                canonical_owner: false,
                selected_owner: false,
            },
        ];
        let mut seen = std::collections::BTreeSet::new();
        let mut failures = Vec::new();
        for case in &cases {
            assert!(seen.insert(case.field), "duplicate literal field case");
            failures.extend(full_styles_field_case(StylesLayerFamily::Cell, case));
        }
        assert_eq!(seen.len(), 12);
        println!(
            "F357_FULL_FAMILY family=cell fields=12 complete=true failures={}",
            failures.len()
        );
        assert!(
            failures.is_empty(),
            "actual field ownership/unit failures: {failures:?}"
        );
    }
    #[test]
    fn partial_last_color_assignments_keep_the_actual_shared_caller_owner() {
        let colors =
            "<w:color w:val='123456'/><w:color w:themeTint='40'/><w:color w:themeShade='80'/>";
        let mut failures = Vec::new();
        let mut visited = Vec::new();
        for caller in ["main", "default", "conditional", "paragraph-mark"] {
            let content = match caller {
                "main" => format!(
                    "<w:style w:type='paragraph' w:styleId='Color'><w:rPr>{colors}</w:rPr></w:style>"
                ),
                "default" => format!(
                    "<w:docDefaults><w:rPrDefault><w:rPr>{colors}</w:rPr></w:rPrDefault></w:docDefaults>"
                ),
                "conditional" => format!(
                    "<w:style w:type='table' w:styleId='Color'><w:tblStylePr w:type='firstRow'><w:rPr>{colors}</w:rPr></w:tblStylePr></w:style>"
                ),
                "paragraph-mark" => format!(
                    "<w:style w:type='paragraph' w:styleId='Color'><w:pPr><w:rPr>{colors}</w:rPr></w:pPr></w:style>"
                ),
                _ => unreachable!(),
            };
            let input = format!("<w:styles xmlns:w='{W_NS}'>{content}</w:styles>");
            let model = CT_Styles::from_xml(input.as_bytes()).unwrap();
            let rpr = match caller {
                "main" => model.styles[0].rpr.as_ref().unwrap(),
                "default" => model.doc_defaults.as_ref().unwrap().rpr.as_ref().unwrap(),
                "conditional" => model.styles[0].conditional_table_styles[0]
                    .run_properties
                    .as_deref()
                    .unwrap(),
                "paragraph-mark" => model.styles[0].ppr.as_ref().unwrap().rpr.as_ref().unwrap(),
                _ => unreachable!(),
            };
            assert_eq!(rpr.color.as_deref(), Some("123456"));
            assert_eq!(rpr.color_theme_tint, Some(0x40));
            assert_eq!(rpr.color_theme_shade, Some(0x80));
            let mut ordinary = Writer::new(Vec::new());
            if caller == "default" {
                model
                    .doc_defaults
                    .as_ref()
                    .unwrap()
                    .to_xml(&mut ordinary)
                    .unwrap();
            } else {
                model.styles[0].to_xml(&mut ordinary).unwrap();
            }
            let mut plan = model.full_publication_plan().unwrap();
            assert!(plan.pending.is_none());
            assert_eq!(plan.units.len(), 1);
            assert_eq!(&plan.xml[plan.units[0].span.clone()], ordinary.get_ref());
            let roots = plan
                .roots
                .iter()
                .filter(|root| {
                    root.family == StylesLayerFamily::Run
                        && plan.xml[root.span.clone()].starts_with(b"<w:color ")
                })
                .collect::<Vec<_>>();
            let actual = roots
                .iter()
                .map(|root| std::str::from_utf8(&plan.xml[root.span.clone()]).unwrap())
                .collect::<Vec<_>>();
            let last = actual.len() == 1
                && actual[0].contains("themeShade")
                && !actual[0].contains("123456")
                && !actual[0].contains("themeTint");
            if !last {
                failures.push(caller);
            }
            for root in &plan.roots {
                if let Some(parent) = root.parent {
                    assert!(
                        plan.roots[parent].span.start <= root.span.start
                            && root.span.end <= plan.roots[parent].span.end
                    );
                }
            }
            styles_qualify_publication_units(&plan.xml, &plan.xml, &mut plan.units, &plan.roots)
                .unwrap();
            assert!(
                plan.units[0].qualified,
                "{caller}: complete real unit equality"
            );
            println!(
                "F357_COLOR_LAST_CASE caller={caller} typed=true ordinary=true unit=true last={last} actual={actual:?}"
            );
            visited.push(caller);
        }
        assert_eq!(
            visited,
            ["main", "default", "conditional", "paragraph-mark"]
        );
        println!(
            "F357_COLOR_LAST cases=4 complete=true failures={}",
            failures.len()
        );
        assert!(
            failures.is_empty(),
            "actual last successful color assignment: {failures:?}"
        );
    }

    #[test]
    fn all_nested_projection_values_distinguish_changed_typed_members() {
        use crate::header_footer::{HdrFtrRef, HdrFtrType};
        use crate::units::Twips;
        // Each macro expansion uses a concrete existing type. Values come from
        // the real model reader, then one actual semantic member changes.
        let mut visited = Vec::new();
        macro_rules! optional_members {
            ($label:literal, $source:expr, $projection:ident, [$($field:ident),+ $(,)?]) => {{
                let original = $source;
                assert!($projection(Some(&original), Some(&original)), $label);
                assert!(!$projection(Some(&original), None), $label);
                let mut count = 0usize;
                $(
                    assert!(original.$field.is_some(), concat!($label, ".", stringify!($field), " actual premise"));
                    let mut changed = original.clone();
                    changed.$field = None;
                    assert!(!$projection(Some(&original), Some(&changed)), concat!($label, ".", stringify!($field)));
                    count += 1;
                )+
                println!("F357_NESTED_CASE type={} members={} complete=true", $label, count);
                visited.push($label);
                count
            }};
        }
        let xml = format!(
            concat!(
                "<w:styles xmlns:w='{}'><w:style w:type='table' w:styleId='Nested'>",
                "<w:rPr><w:fitText w:val='240' w:id='7'/><w:eastAsianLayout w:id='7' w:combine='1' w:combineBrackets='round' w:vert='1' w:vertCompress='1'/>",
                "<w:bdr w:val='single' w:sz='8' w:space='2' w:color='123456'/>",
                "<w:shd w:val='clear' w:color='111111' w:fill='222222' w:themeColor='accent1' w:themeTint='40' w:themeShade='80' w:themeFill='accent2' w:themeFillTint='41' w:themeFillShade='81'/></w:rPr>",
                "<w:pPr><w:framePr w:dropCap='drop' w:lines='2' w:w='360' w:h='720' w:vSpace='40' w:hSpace='41' w:wrap='around' w:hAnchor='page' w:vAnchor='text' w:x='10' w:xAlign='left' w:y='11' w:yAlign='top' w:hRule='exact' w:anchorLock='1'/>",
                "<w:pBdr><w:top w:val='single' w:sz='8'/><w:bottom w:val='single'/><w:left w:val='single'/><w:right w:val='single'/><w:between w:val='single'/><w:bar w:val='single'/></w:pBdr>",
                "<w:tabs><w:tab w:val='left' w:pos='720' w:leader='dot'/><w:tab w:val='right' w:pos='1440'/></w:tabs>",
                "<w:sectPr><w:pgSz w:w='11906' w:h='16838' w:orient='landscape'/><w:pgMar w:top='100' w:right='101' w:bottom='102' w:left='103' w:gutter='10' w:header='11' w:footer='12'/><w:type w:val='nextPage'/>",
                "<w:cols w:num='2' w:space='120' w:equalWidth='0' w:sep='1'><w:col w:w='3000' w:space='120'/><w:col w:w='3100' w:space='121'/></w:cols><w:pgNumType w:start='4'/>",
                "<w:footnotePr><w:pos w:val='beneathText'/><w:numFmt w:val='decimal'/><w:numStart w:val='2'/><w:numRestart w:val='eachSect'/><w:footnote w:id='-1'/></w:footnotePr>",
                "<w:endnotePr><w:pos w:val='sectEnd'/><w:numFmt w:val='decimal'/><w:numStart w:val='3'/><w:numRestart w:val='eachSect'/></w:endnotePr>",
                "<w:paperSrc w:first='1' w:other='2'/><w:pgBorders w:zOrder='front' w:display='allPages' w:offsetFrom='page'><w:top w:val='single'/><w:left w:val='single'/><w:bottom w:val='single'/><w:right w:val='single'/></w:pgBorders>",
                "<w:lnNumType w:countBy='2' w:start='3' w:distance='120' w:restart='newPage'/><w:vAlign w:val='center'/><w:textDirection w:val='tbRl'/><w:docGrid w:type='lines' w:linePitch='240' w:charSpace='10'/><w:titlePg/></w:sectPr></w:pPr>",
                "<w:tblPr><w:tblpPr w:leftFromText='10' w:rightFromText='11' w:topFromText='12' w:bottomFromText='13' w:horzAnchor='page' w:vertAnchor='text' w:tblpX='14' w:tblpXSpec='center' w:tblpY='15' w:tblpYSpec='top'/>",
                "<w:tblW w:w='2400' w:type='dxa'/><w:tblLook w:val='04A0' w:firstRow='1' w:lastRow='1' w:firstColumn='1' w:lastColumn='1' w:noHBand='1' w:noVBand='1'/>",
                "<w:tblBorders><w:top w:val='single'/><w:bottom w:val='single'/><w:left w:val='single'/><w:right w:val='single'/><w:insideH w:val='single'/><w:insideV w:val='single'/></w:tblBorders>",
                "<w:tblCellMar><w:top w:w='10' w:type='dxa'/><w:bottom w:w='11' w:type='dxa'/><w:left w:w='12' w:type='dxa'/><w:right w:w='13' w:type='dxa'/></w:tblCellMar></w:tblPr></w:style></w:styles>"
            ),
            W_NS
        );
        let styles = CT_Styles::from_xml(xml.as_bytes()).unwrap();
        let style = &styles.styles[0];
        let rpr = style.rpr.as_ref().unwrap();
        let ppr = style.ppr.as_ref().unwrap();
        let table = style.table_properties.as_ref().unwrap();
        let mut members = 0;
        let fit = rpr.fit_text.as_deref().unwrap().clone();
        assert_eq!(fit.val, Twips(240));
        members += optional_members!("CT_FitText", fit, styles_projection_fit_text, [id]);
        let mut changed_fit = rpr.fit_text.as_deref().unwrap().clone();
        changed_fit.val = Twips(241);
        assert!(!styles_projection_fit_text(
            rpr.fit_text.as_deref(),
            Some(&changed_fit)
        ));
        members += 1;
        members += optional_members!(
            "CT_EastAsianLayout",
            rpr.east_asian_layout.as_deref().unwrap().clone(),
            styles_projection_east_asian_layout,
            [id, combine, combine_brackets, vert, vert_compress]
        );
        members += optional_members!(
            "CT_FramePr",
            ppr.frame.as_deref().unwrap().clone(),
            styles_projection_frame_pr,
            [
                drop_cap,
                lines,
                w,
                h,
                v_space,
                h_space,
                wrap,
                h_anchor,
                v_anchor,
                x,
                x_align,
                y,
                y_align,
                h_rule,
                anchor_lock
            ]
        );
        let border = rpr.border.as_deref().unwrap().clone();
        members += optional_members!(
            "CT_BorderEdge",
            border.clone(),
            styles_projection_border_edge,
            [sz, space, color]
        );
        let mut changed_border = border.clone();
        changed_border.val = crate::shared::ST_Border::Double;
        assert!(!styles_projection_border_edge(
            Some(&border),
            Some(&changed_border)
        ));
        members += 1;
        members += optional_members!(
            "CT_PBdr",
            ppr.borders.as_deref().unwrap().clone(),
            styles_projection_p_bdr,
            [top, bottom, left, right, between, bar]
        );
        let tabs = ppr.tabs.as_ref().unwrap().clone();
        assert_eq!(tabs.tabs.len(), 2);
        let tab = tabs.tabs[0].clone();
        members += optional_members!(
            "CT_TabStop",
            tab.clone(),
            styles_projection_tab_stop,
            [leader]
        );
        let mut changed_tab = tab.clone();
        changed_tab.pos = Twips(721);
        assert!(!styles_projection_tab_stop(Some(&tab), Some(&changed_tab)));
        changed_tab = tab.clone();
        changed_tab.val = crate::shared::ST_TabJc::Right;
        assert!(!styles_projection_tab_stop(Some(&tab), Some(&changed_tab)));
        members += 2;
        let mut reordered_tabs = tabs.clone();
        reordered_tabs.tabs.reverse();
        assert!(!styles_projection_tabs(Some(&tabs), Some(&reordered_tabs)));
        reordered_tabs.tabs.pop();
        assert!(!styles_projection_tabs(Some(&tabs), Some(&reordered_tabs)));
        println!("F357_NESTED_CASE type=CT_Tabs members=1 complete=true");
        visited.push("CT_Tabs");
        members += 1;
        members += optional_members!(
            "CT_TblPPr",
            table.float_position.as_deref().unwrap().clone(),
            styles_projection_tblp_pr,
            [
                left_from_text,
                right_from_text,
                top_from_text,
                bottom_from_text,
                horz_anchor,
                vert_anchor,
                tbl_p_x,
                tbl_p_x_spec,
                tbl_p_y,
                tbl_p_y_spec
            ]
        );
        let width = table.width.as_ref().unwrap();
        assert_eq!(width.w, 2400);
        assert_eq!(width.width_type, "dxa");
        let mut changed_width = width.clone();
        changed_width.w = 2401;
        assert!(!styles_projection_tbl_width(
            Some(width),
            Some(&changed_width)
        ));
        changed_width = width.clone();
        changed_width.width_type = "pct".into();
        assert!(!styles_projection_tbl_width(
            Some(width),
            Some(&changed_width)
        ));
        println!("F357_NESTED_CASE type=CT_TblWidth members=2 complete=true");
        visited.push("CT_TblWidth");
        members += 2;
        members += optional_members!(
            "CT_TblLook",
            table.look.as_ref().unwrap().clone(),
            styles_projection_tbl_look,
            [
                val,
                first_row,
                last_row,
                first_column,
                last_column,
                no_h_band,
                no_v_band
            ]
        );
        members += optional_members!(
            "CT_TblBorders",
            table.borders.as_ref().unwrap().clone(),
            styles_projection_tbl_borders,
            [top, bottom, left, right, inside_h, inside_v]
        );
        members += optional_members!(
            "CT_TblCellMar",
            table.cell_margin.as_ref().unwrap().clone(),
            styles_projection_tbl_cell_mar,
            [top, bottom, left, right]
        );
        let shading = rpr.shading.as_deref().unwrap().clone();
        members += optional_members!(
            "CT_Shd",
            shading.clone(),
            styles_projection_shd,
            [
                color,
                fill,
                theme_color,
                theme_tint,
                theme_shade,
                theme_fill,
                theme_fill_tint,
                theme_fill_shade
            ]
        );
        let mut changed_shading = shading.clone();
        changed_shading.val = "solid".into();
        assert!(!styles_projection_shd(
            Some(&shading),
            Some(&changed_shading)
        ));
        members += 1;
        let mut section = ppr.sect_pr.as_ref().unwrap().clone();
        // The existing reader admission gap Q1218 is separate. Public authoring
        // supplies real reference values for the producer/projection controls.
        section.header_refs = vec![
            HdrFtrRef {
                hdr_ftr_type: HdrFtrType::Default,
                rel_id: "rId1".into(),
            },
            HdrFtrRef {
                hdr_ftr_type: HdrFtrType::Even,
                rel_id: "rId2".into(),
            },
        ];
        section.footer_refs = vec![HdrFtrRef {
            hdr_ftr_type: HdrFtrType::First,
            rel_id: "rId3".into(),
        }];
        members += optional_members!(
            "CT_SectPr",
            section.clone(),
            styles_projection_sect_pr,
            [
                page_width,
                page_height,
                orientation,
                margin_top,
                margin_right,
                margin_bottom,
                margin_left,
                gutter,
                header_distance,
                footer_distance,
                section_type,
                columns,
                page_number,
                footnote_pr,
                endnote_pr,
                paper_source,
                page_borders,
                line_numbers,
                vertical_alignment,
                text_direction,
                doc_grid,
                title_pg
            ]
        );
        let mut changed_section = section.clone();
        changed_section.header_refs.reverse();
        assert!(!styles_projection_sect_pr(
            Some(&section),
            Some(&changed_section)
        ));
        changed_section = section.clone();
        changed_section.footer_refs.clear();
        assert!(!styles_projection_sect_pr(
            Some(&section),
            Some(&changed_section)
        ));
        members += 2;
        let columns = section.columns.as_ref().unwrap().clone();
        members += optional_members!(
            "CT_Columns",
            columns.clone(),
            styles_projection_columns,
            [num, space, equal_width, sep]
        );
        let mut changed_columns = columns.clone();
        changed_columns.columns.reverse();
        assert!(!styles_projection_columns(
            Some(&columns),
            Some(&changed_columns)
        ));
        members += 1;
        members += optional_members!(
            "CT_Column",
            columns.columns[0].clone(),
            styles_projection_column,
            [width, space]
        );
        members += optional_members!(
            "CT_PageNumberType",
            section.page_number.as_ref().unwrap().clone(),
            styles_projection_page_number_type,
            [start]
        );
        members += optional_members!(
            "CT_PaperSource",
            section.paper_source.as_deref().unwrap().clone(),
            styles_projection_paper_source,
            [first, other]
        );
        members += optional_members!(
            "CT_PageBorders",
            section.page_borders.as_deref().unwrap().clone(),
            styles_projection_page_borders,
            [z_order, display, offset_from, top, left, bottom, right]
        );
        members += optional_members!(
            "CT_LineNumber",
            section.line_numbers.as_deref().unwrap().clone(),
            styles_projection_line_number,
            [count_by, start, distance, restart]
        );
        members += optional_members!(
            "CT_DocGrid",
            section.doc_grid.as_deref().unwrap().clone(),
            styles_projection_doc_grid,
            [grid_type, line_pitch, char_space]
        );
        let notes = section.footnote_pr.as_deref().unwrap().clone();
        assert_eq!(notes.special_references, [-1]);
        members += optional_members!(
            "CT_NoteProperties",
            notes.clone(),
            styles_projection_note_properties,
            [pos, num_fmt, num_start, num_restart]
        );
        let mut changed_notes = notes.clone();
        changed_notes.special_references.clear();
        assert!(!styles_projection_note_properties(
            Some(&notes),
            Some(&changed_notes)
        ));
        members += 1;
        let reference = &section.header_refs[0];
        let mut changed_reference = reference.clone();
        changed_reference.rel_id = "rId4".into();
        assert!(!styles_projection_hdr_ftr_ref(
            Some(reference),
            Some(&changed_reference)
        ));
        changed_reference = reference.clone();
        changed_reference.hdr_ftr_type = HdrFtrType::First;
        assert!(!styles_projection_hdr_ftr_ref(
            Some(reference),
            Some(&changed_reference)
        ));
        println!("F357_NESTED_CASE type=HdrFtrRef members=2 complete=true");
        visited.push("HdrFtrRef");
        members += 2;
        assert_eq!(visited.len(), 23);
        assert_eq!(
            visited
                .iter()
                .collect::<std::collections::BTreeSet<_>>()
                .len(),
            23
        );

        let mut coextensive = Vec::new();
        for case in [
            "selected",
            "canonical",
            "wrong-role",
            "wrong-parent",
            "cleared",
            "duplicate",
        ] {
            let property = if case == "duplicate" {
                "<w:rPr><w:b/></w:rPr><w:rPr><w:i/></w:rPr>"
            } else {
                "<w:rPr><w:b/></w:rPr>"
            };
            let input = format!(
                "<w:styles xmlns:w='{W_NS}'><w:style w:type='paragraph' w:styleId='Coextensive'><w:pPr>{property}</w:pPr></w:style></w:styles>"
            );
            let mut model = CT_Styles::from_xml(input.as_bytes()).unwrap();
            let rpr = model.styles[0].ppr.as_ref().unwrap().rpr.as_ref().unwrap();
            if case == "duplicate" {
                assert_eq!(rpr.bold, None);
                assert_eq!(rpr.italic, Some(true));
            } else {
                assert_eq!(rpr.bold, Some(true));
            }
            if case == "canonical" {
                model.styles[0].modeled_xml.retain(|(slot, _)| *slot != 20);
            }
            if case == "cleared" {
                model.styles[0]
                    .ppr
                    .as_mut()
                    .unwrap()
                    .rpr
                    .as_mut()
                    .unwrap()
                    .bold = None;
            }
            let mut ordinary = Writer::new(Vec::new());
            model.styles[0].to_xml(&mut ordinary).unwrap();
            let mut plan = model.full_publication_plan().unwrap();
            assert!(plan.pending.is_none());
            assert_eq!(plan.units.len(), 1);
            assert_eq!(&plan.xml[plan.units[0].span.clone()], ordinary.get_ref());
            let nested = plan
                .roots
                .iter()
                .position(|root| root.family == StylesLayerFamily::Paragraph && root.slot == 33);
            if case != "cleared" {
                let owner = nested.expect("real paragraph-mark composite owner");
                let root = &plan.roots[owner];
                assert!(plan.xml[root.span.clone()].starts_with(b"<w:rPr"));
                assert_eq!(
                    plan.roots
                        .iter()
                        .filter(|other| other.span == root.span)
                        .count(),
                    1,
                    "one coextensive physical root"
                );
                assert!(
                    styles_root_role(root.family, root.slot) == (StylesLayerFamily::Run, u8::MAX)
                );
                let child = plan
                    .roots
                    .iter()
                    .position(|child| {
                        child.parent == Some(owner) && child.family == StylesLayerFamily::Run
                    })
                    .expect("actual typed child has actual composite parent");
                assert!(
                    root.span.start < plan.roots[child].span.start
                        && plan.roots[child].span.end < root.span.end
                );
                if case == "wrong-role" {
                    plan.roots[owner].slot = 32;
                }
                if case == "wrong-parent" {
                    plan.roots[child].parent = None;
                }
            }
            if case == "cleared" || case == "duplicate" {
                assert!(
                    !plan
                        .roots
                        .iter()
                        .any(|root| plan.xml[root.span.clone()].starts_with(b"<w:b/")),
                    "retired or cleared bold has no authority"
                );
            }
            styles_qualify_publication_units(&plan.xml, &plan.xml, &mut plan.units, &plan.roots)
                .unwrap();
            let expected = case != "wrong-role" && case != "wrong-parent";
            assert_eq!(
                plan.units[0].qualified, expected,
                "{case}: exact physical role/parent/unit proof"
            );
            println!("F357_COEXTENSIVE_CASE case={case} ordinary=true qualified={expected}");
            coextensive.push(case);
        }
        assert_eq!(coextensive.len(), 6);
        println!("F357_ALL_NESTED types=23 members={members} coextensive=6 complete=true");
    }
    #[test]
    fn partial_property_groups_keep_successful_last_owners_and_unassigned_peers() {
        type PartialGroupCase = (
            &'static str,
            &'static str,
            &'static str,
            &'static str,
            &'static str,
            fn(&CT_Styles, bool) -> bool,
        );
        let cases: [PartialGroupCase; 4] = [
            (
                "fonts",
                "rPr",
                "rFonts",
                "<w:rFonts w:ascii='Alpha'/><w:rFonts w:hAnsi='Beta'/><w:rFonts/>",
                "hAnsi='Beta'",
                |model, default| {
                    let p = if default {
                        model.doc_defaults.as_ref().unwrap().rpr.as_ref().unwrap()
                    } else {
                        model.styles[0].rpr.as_ref().unwrap()
                    };
                    p.font_ascii.as_deref() == Some("Alpha")
                        && p.font_hansi.as_deref() == Some("Beta")
                },
            ),
            (
                "language",
                "rPr",
                "lang",
                "<w:lang w:val='en-US'/><w:lang w:bidi='ar-SA'/><w:lang/>",
                "bidi='ar-SA'",
                |model, default| {
                    let p = if default {
                        model.doc_defaults.as_ref().unwrap().rpr.as_ref().unwrap()
                    } else {
                        model.styles[0].rpr.as_ref().unwrap()
                    };
                    p.language.as_deref() == Some("en-US")
                        && p.language_bidi.as_deref() == Some("ar-SA")
                },
            ),
            (
                "spacing",
                "pPr",
                "spacing",
                "<w:spacing w:before='100'/><w:spacing w:after='200'/><w:spacing/>",
                "after='200'",
                |model, default| {
                    let p = if default {
                        model.doc_defaults.as_ref().unwrap().ppr.as_ref().unwrap()
                    } else {
                        model.styles[0].ppr.as_ref().unwrap()
                    };
                    p.space_before == Some(crate::units::Twips(100))
                        && p.space_after == Some(crate::units::Twips(200))
                },
            ),
            (
                "indent",
                "pPr",
                "ind",
                "<w:ind w:left='100'/><w:ind w:right='200'/><w:ind/>",
                "right='200'",
                |model, default| {
                    let p = if default {
                        model.doc_defaults.as_ref().unwrap().ppr.as_ref().unwrap()
                    } else {
                        model.styles[0].ppr.as_ref().unwrap()
                    };
                    p.ind_left == Some(crate::units::Twips(100))
                        && p.ind_right == Some(crate::units::Twips(200))
                },
            ),
        ];

        let mut visited = Vec::new();
        for (label, tag, local, properties, expected, premise) in cases {
            for default in [false, true] {
                let variants = if tag == "rPr" {
                    &[false, true][..]
                } else {
                    &[false][..]
                };
                for &attribute_assignment in variants {
                    let empty = format!("<w:{local}/>");
                    assert!(
                        properties.ends_with(&empty),
                        "source-verified empty no-assignment recipe"
                    );
                    let assigned = format!("<w:{local} x:keep='assigned'/>");
                    let actual_properties = if attribute_assignment {
                        properties.replace(&empty, &assigned)
                    } else {
                        properties.to_owned()
                    };
                    let opaque = format!("<x:{local} x:keep='&#65;'><w:b/></x:{local}>");
                    let content = |properties: &str| {
                        let layer = format!("<w:{tag}>{properties}{opaque}</w:{tag}>");
                        if default {
                            format!(
                                "<w:docDefaults><w:{tag}Default>{layer}</w:{tag}Default></w:docDefaults>"
                            )
                        } else {
                            format!(
                                "<w:style w:type='paragraph' w:styleId='Group'>{layer}</w:style>"
                            )
                        }
                    };
                    let input = format!(
                        "<w:styles xmlns:w='{W_NS}' xmlns:x='urn:opaque'>{}</w:styles>",
                        content(&actual_properties)
                    );
                    let without_peer = format!(
                        "<w:styles xmlns:w='{W_NS}' xmlns:x='urn:opaque'>{}</w:styles>",
                        content(properties.strip_suffix(&empty).unwrap())
                    );
                    let baseline = CT_Styles::from_xml(without_peer.as_bytes()).unwrap();
                    let model = CT_Styles::from_xml(input.as_bytes()).unwrap();
                    assert!(
                        premise(&model, default) && premise(&baseline, default),
                        "{label}/{default}: real typed partial contributors"
                    );
                    if tag == "rPr" {
                        let rpr = |m: &CT_Styles| -> crate::run_properties::CT_RPr {
                            if default {
                                m.doc_defaults
                                    .as_ref()
                                    .unwrap()
                                    .rpr
                                    .as_ref()
                                    .unwrap()
                                    .clone()
                            } else {
                                m.styles[0].rpr.as_ref().unwrap().clone()
                            }
                        };
                        let actual = rpr(&model);
                        let original = rpr(&baseline);
                        assert!(
                            styles_projection_r_pr(Some(&actual), Some(&original)),
                            "peer leaves every typed value unchanged"
                        );
                        let carrier = if label == "fonts" {
                            &actual.font_extra_attributes
                        } else {
                            &actual.language_extra_attributes
                        };
                        let old_carrier = if label == "fonts" {
                            &original.font_extra_attributes
                        } else {
                            &original.language_extra_attributes
                        };
                        assert!(old_carrier.is_empty());
                        if attribute_assignment {
                            assert!(
                                carrier
                                    .iter()
                                    .any(|(name, value)| name == "x:keep" && value == "assigned")
                            );
                        } else {
                            assert_eq!(carrier, old_carrier, "empty root leaves carrier unchanged");
                        }
                    } else {
                        let ppr = |m: &CT_Styles| -> crate::paragraph_properties::CT_PPr {
                            if default {
                                m.doc_defaults
                                    .as_ref()
                                    .unwrap()
                                    .ppr
                                    .as_ref()
                                    .unwrap()
                                    .clone()
                            } else {
                                m.styles[0].ppr.as_ref().unwrap().clone()
                            }
                        };
                        let actual = ppr(&model);
                        let original = ppr(&baseline);
                        assert!(
                            styles_projection_p_pr(Some(&actual), Some(&original)),
                            "empty root leaves every typed value unchanged"
                        );
                        assert_eq!(
                            actual.revision_xml, original.revision_xml,
                            "actual raw carrier bytes unchanged"
                        );
                    }
                    let mut ordinary = Writer::new(Vec::new());
                    if default {
                        model
                            .doc_defaults
                            .as_ref()
                            .unwrap()
                            .to_xml(&mut ordinary)
                            .unwrap();
                    } else {
                        model.styles[0].to_xml(&mut ordinary).unwrap();
                    }
                    let mut plan = model.full_publication_plan().unwrap();
                    assert!(plan.pending.is_none());
                    assert_eq!(plan.units.len(), 1);
                    assert_eq!(&plan.xml[plan.units[0].span.clone()], ordinary.get_ref());
                    let prefix = format!("<w:{local} ");
                    let owners = plan
                        .roots
                        .iter()
                        .filter(|root| plan.xml[root.span.clone()].starts_with(prefix.as_bytes()))
                        .collect::<Vec<_>>();
                    assert_eq!(
                        owners.len(),
                        1,
                        "{label}/{default}: one actual successful LAST owner"
                    );
                    let actual = std::str::from_utf8(&plan.xml[owners[0].span.clone()]).unwrap();
                    let expected = if attribute_assignment {
                        "keep='assigned'"
                    } else {
                        expected
                    };
                    assert!(
                        actual.contains(expected),
                        "{label}/{default}: actual source winner {actual}"
                    );
                    assert!(
                        !plan
                            .roots
                            .iter()
                            .any(|root| plan.xml[root.span.clone()] == *empty.as_bytes()),
                        "empty no-assignment root remains unowned"
                    );
                    assert!(std::str::from_utf8(&plan.xml).unwrap().contains("&#65;"));
                    let (raw_unowned, input_raw, ordinary_raw) =
                        full_styles_raw_descendants_unowned(
                            input.as_bytes(),
                            ordinary.get_ref(),
                            &plan,
                        );
                    assert!(
                        raw_unowned && input_raw > 0 && ordinary_raw > 0,
                        "no descendant authority inside actual opaque spans"
                    );
                    styles_qualify_publication_units(
                        &plan.xml,
                        &plan.xml,
                        &mut plan.units,
                        &plan.roots,
                    )
                    .unwrap();
                    assert!(plan.units[0].qualified, "{label}/{default}");
                    println!(
                        "F357_PARTIAL_GROUP_CASE group={label} default={default} attribute_assignment={attribute_assignment} typed=true last=true carrier=true opaque=true ordinary=true unit=true"
                    );
                    visited.push((label, default, attribute_assignment));
                }
            }
        }
        assert_eq!(visited.len(), 12);
        assert_eq!(
            visited.iter().filter(|(_, _, assigned)| !assigned).count(),
            8
        );
        println!(
            "F357_PARTIAL_GROUP cases=12 no_assignment=8 attribute_assignment=4 complete=true"
        );
    }
    #[test]
    fn unit_first_and_late_refusals_never_reactivate_a_failed_owner() {
        let input = format!(
            "<w:styles xmlns:w='{W_NS}'><w:style w:type='paragraph' w:styleId='First'><w:rPr><w:b/></w:rPr></w:style><w:style w:type='paragraph' w:styleId='Middle'><w:rPr><w:i/></w:rPr></w:style><w:style w:type='paragraph' w:styleId='Last'><w:pPr><w:keepNext/></w:pPr></w:style></w:styles>"
        );

        let ordinary_style = |raw: &[u8],
                              context: &StylesUnitRootContext<'_>|
         -> Result<CT_Style> {
            let mut reader = Reader::from_reader(raw);
            let root = match reader.read_event()? {
                Event::Start(root) => root.into_owned(),
                _ => return Err(OxmlError::MissingElement("actual Style start".into())),
            };
            let prefixes =
                word_prefixes_at(&root, context.word_prefixes.as_deref().unwrap_or(&[]), None)?;
            assert!(
                is_word_element(root.name().as_ref(), b"style", &prefixes),
                "actual namespace-qualified Style premise"
            );
            let bindings =
                namespace_bindings_at(&root, context.lexical_bindings.as_deref().unwrap_or(&[]))?;
            CT_Style::from_xml_with_prefixes(&mut reader, &root, &prefixes, &bindings, None)
        };
        let mut visited = Vec::new();
        for bad in 0..3 {
            let mut model = CT_Styles::from_xml(input.as_bytes()).unwrap();
            model.styles[bad]
                .extra_xml
                .push((254, b"<w:uiPriority w:val='not-u32'/>".to_vec()));
            let mut plan = model.full_publication_plan().unwrap();
            assert!(plan.pending.is_none());
            assert_eq!(plan.units.len(), 3);
            assert!(
                plan.roots.iter().any(|root| root.unit == bad),
                "real modeled producer initially certified roots"
            );

            let unit = &plan.xml[plan.units[bad].span.clone()];
            let bad_child = b"<w:uiPriority w:val='not-u32'/>";
            assert!(
                unit.windows(bad_child.len())
                    .any(|bytes| bytes == bad_child),
                "actual rank254 typed failure child emitted inside this unit"
            );
            let (actual_header, _) = styles_publication_root(&plan.xml).unwrap();
            let mut actual_context = StylesUnitRootContext::default();
            actual_context.prepare(&actual_header).unwrap();
            let ordinary = ordinary_style(unit, &actual_context);
            let mut observed_layer = StylesLayerObservation::new();
            let observed = styles_read_style_unit(unit, &mut actual_context, &mut observed_layer);
            println!(
                "F357_UNIT_REFUSAL_PREMISE bad={bad} child_emitted=true ordinary={ordinary:?} observed={observed:?}"
            );
            assert!(
                matches!(&ordinary, Err(OxmlError::InvalidValue(message)) if message == "invalid style UI priority: not-u32")
            );
            assert!(
                matches!(&observed, Err(OxmlError::InvalidValue(message)) if message == "invalid style UI priority: not-u32")
            );
            assert!(
                observed_layer.pending.is_none(),
                "actual semantic refusal, not metadata failure"
            );
            drop(observed_layer);
            drop(ordinary);
            drop(observed);
            drop(actual_context);
            styles_qualify_publication_units(&plan.xml, &plan.xml, &mut plan.units, &plan.roots)
                .unwrap();
            let qualified = plan
                .units
                .iter()
                .map(|unit| unit.qualified)
                .collect::<Vec<_>>();
            let expected = (0..3).map(|index| index != bad).collect::<Vec<_>>();
            assert_eq!(qualified, expected);
            assert!(plan.units.iter().all(|unit| unit.attempted));
            assert!(
                !plan
                    .roots
                    .iter()
                    .filter(|root| plan.units[root.unit].qualified)
                    .any(|root| root.unit == bad)
            );
            assert!(
                styles_qualify_publication_units(
                    &plan.xml,
                    &plan.xml,
                    &mut plan.units,
                    &plan.roots
                )
                .is_err(),
                "one monotonic attempt"
            );
            assert_eq!(
                plan.units
                    .iter()
                    .map(|unit| unit.qualified)
                    .collect::<Vec<_>>(),
                qualified,
                "retry and later siblings cannot reactivate failure"
            );
            println!(
                "F357_UNIT_FAILURE_CASE bad={bad} qualified={qualified:?} all_attempted=true retry=error no_resurrection=true"
            );
            visited.push(bad);
        }
        let root_xml = format!("<w:styles xmlns:w='{W_NS}'></w:styles>");
        let (header, _) = styles_publication_root(root_xml.as_bytes()).unwrap();
        let good_style = b"<w:style w:styleId='Probe'><w:rPr><w:b/></w:rPr></w:style>";
        let bad_style =
            b"<w:style w:styleId='Probe'><w:rPr><w:sz w:val='not-number'/></w:rPr></w:style>";
        let good_defaults =
            b"<w:docDefaults><w:rPrDefault><w:rPr><w:b/></w:rPr></w:rPrDefault></w:docDefaults>";
        let bad_defaults = b"<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val='not-number'/></w:rPr></w:rPrDefault></w:docDefaults>";
        let mut read_failures = 0usize;
        for defaults in [false, true] {
            for late in [false, true] {
                let (good, bad) = if defaults {
                    (good_defaults.as_slice(), bad_defaults.as_slice())
                } else {
                    (good_style.as_slice(), bad_style.as_slice())
                };

                assert!(
                    bad.windows(b"<w:sz w:val='not-number'/>".len())
                        .any(|bytes| bytes == b"<w:sz w:val='not-number'/>")
                );
                let mut premise_context = StylesUnitRootContext::default();
                premise_context.prepare(&header).unwrap();
                let ordinary = if defaults {
                    CT_DocDefaults::from_source_xml(
                        bad,
                        premise_context.word_prefixes.as_deref().unwrap(),
                        None,
                    )
                    .map(|_| ())
                } else {
                    ordinary_style(bad, &premise_context).map(|_| ())
                };
                let mut premise_layer = StylesLayerObservation::new();
                let observed = if defaults {
                    styles_read_defaults_unit(bad, &mut premise_context, &mut premise_layer)
                        .map(|_| ())
                } else {
                    styles_read_style_unit(bad, &mut premise_context, &mut premise_layer)
                        .map(|_| ())
                };
                println!(
                    "F357_UNIT_READ_PREMISE defaults={defaults} late={late} ordinary={ordinary:?} observed={observed:?}"
                );
                assert!(
                    matches!(&ordinary, Err(OxmlError::InvalidValue(message)) if message.contains("not-number") && message.contains("sz")),
                    "ordinary actual typed numeric decoder refused"
                );
                assert!(
                    matches!(&observed, Err(OxmlError::InvalidValue(message)) if message.contains("not-number") && message.contains("sz")),
                    "observed actual typed numeric decoder refused"
                );

                assert!(premise_layer.pending.is_none());
                assert_eq!(premise_layer.displacement, 0);
                if defaults {
                    let (index, generation) = premise_layer
                        .parent
                        .expect("restored actual Defaults wrapper parent");
                    assert!(
                        premise_layer.rows[index].family == StylesLayerFamily::Defaults
                            && premise_layer.rows[index].slot == 0
                    );
                    assert_eq!(premise_layer.rows[index].generation, generation);
                } else {
                    assert_eq!(premise_layer.parent, None);
                }
                assert!(premise_layer.vetoed, "actual failed layer remains declined");
                assert!(
                    premise_layer
                        .rows
                        .iter()
                        .all(|row| row.selection != StylesSelection::Selected
                            && row.emitted.is_none()
                            && row.copied.is_none()
                            && row.published.is_none()),
                    "failed parse retains no publication authority"
                );
                assert!(
                    premise_layer
                        .rows
                        .iter()
                        .filter(|row| row.family == StylesLayerFamily::Run
                            || (row.family == StylesLayerFamily::StyleProperty && row.slot == 21))
                        .all(|row| row.source.is_empty()),
                    "incomplete captured subtree is quarantined"
                );

                drop(premise_layer);
                drop(ordinary);
                drop(observed);
                drop(premise_context);
                let (original, selected) = if late { (good, bad) } else { (bad, good) };
                let mut left = StylesUnitRootContext::default();
                let mut right = StylesUnitRootContext::default();
                let result = if defaults {
                    styles_defaults_unit_projection_matches(
                        original,
                        selected,
                        (&header, &header),
                        (&mut left, Some(&mut right)),
                        &[],
                        (0, &(0..original.len())),
                    )
                } else {
                    styles_style_unit_projection_matches(
                        original,
                        selected,
                        (&header, &header),
                        (&mut left, Some(&mut right)),
                        &[],
                        (0, &(0..original.len())),
                    )
                };
                println!(
                    "F357_UNIT_READ_FAILURE_RESULT defaults={defaults} late={late} actual={result:?} first_reads={} second_reads={}",
                    left.unit_reads, right.unit_reads
                );
                assert!(
                    !result.unwrap(),
                    "actual unsupported read is false, not pending error"
                );
                assert_eq!((left.unit_reads, right.unit_reads), (1, usize::from(late)));
                let reused = if defaults {
                    styles_defaults_unit_projection_matches(
                        good,
                        good,
                        (&header, &header),
                        (&mut left, None),
                        &[],
                        (1, &(0..good.len())),
                    )
                } else {
                    styles_style_unit_projection_matches(
                        good,
                        good,
                        (&header, &header),
                        (&mut left, None),
                        &[],
                        (1, &(0..good.len())),
                    )
                };
                assert!(reused.unwrap());
                assert_eq!(
                    left.unit_reads, 2,
                    "error/result/model is not cached for sibling"
                );
                println!(
                    "F357_UNIT_READ_FAILURE defaults={defaults} late={late} first_reads=1 second_reads={} reuse_reads=1 result=false sibling=true",
                    usize::from(late)
                );
                read_failures += 1;
            }
        }
        assert_eq!(visited, [0, 1, 2]);
        assert_eq!(read_failures, 4);

        let captured = b"<w:rPr><w:sz w:val='not-number'/></w:rPr>";
        let opening = styles_captured_opening_end(captured).unwrap();
        let prefixes = word_prefixes_at(&header, &[], None).unwrap().into_owned();
        let mut priority = StylesLayerObservation::new();
        let frame = priority.begin_property(
            StylesLayerFamily::StyleProperty,
            21,
            0,
            0..captured.len(),
            true,
        );
        let previous_parent = frame.previous_parent;
        let previous_displacement = frame.previous_displacement;
        // The real metadata checked-add guard fails before any row insertion.
        // This is a coordinate-overflow negative, not an allocator/IO seed.
        priority.displacement = usize::MAX;
        priority.assigned(
            StylesLayerFamily::Run,
            0,
            0,
            None,
            1..2,
            StylesSelection::Selected,
        );
        assert!(matches!(
            priority.pending,
            Some(StylesPlanFailure::Coordinates)
        ));
        priority.displacement = 0;
        let actual = parse_style_rpr_with_styles(captured, &prefixes, Some(&mut priority));
        assert!(
            matches!(&actual, Err(OxmlError::InvalidValue(message)) if message.contains("not-number") && message.contains("sz"))
        );
        priority.finish_captured_property(frame, captured, &captured[opening..], false);
        priority.metadata_allocation_failed();
        assert!(
            matches!(priority.pending, Some(StylesPlanFailure::Coordinates)),
            "first real metadata failure is never cleared or replaced"
        );
        assert_eq!(priority.parent, previous_parent);
        assert_eq!(priority.displacement, previous_displacement);
        assert!(
            priority
                .rows
                .iter()
                .all(|row| row.selection != StylesSelection::Selected
                    && row.source.is_empty()
                    && row.emitted.is_none()
                    && row.copied.is_none()
                    && row.published.is_none())
        );
        let strict = styles_reader_owns_roots(&priority, &[], 0, &(0..captured.len()));
        assert!(
            matches!(strict, Err(OxmlError::InvalidValue(message)) if message == "invalid styles publication coordinates")
        );
        println!(
            "F357_CAPTURE_FAILURE_PRIORITY checked_add_overflow=true original_typed_error=true sticky_coordinates=true restored=true retired=true"
        );
        println!(
            "F357_UNIT_FAILURE cases=8 style_bytes={} defaults_bytes={} observation_bytes={} complete=true",
            std::mem::size_of::<CT_Style>(),
            std::mem::size_of::<CT_DocDefaults>(),
            std::mem::size_of::<StylesLayerObservation>()
        );
    }

    #[test]
    fn public_selected_bytes_decline_unproved_views_without_losing_pending_error() {
        let input = format!(
            "<w:styles xmlns:w='{W_NS}'><w:style w:type='paragraph' w:styleId='Selection'><w:rPr><w:b/></w:rPr></w:style></w:styles>"
        );
        let model = CT_Styles::from_xml(input.as_bytes()).unwrap();
        let original = model.full_publication_plan().unwrap().xml;
        let (_, opening) = styles_publication_root(&original).unwrap();
        let root = format!(
            "<w:styles xmlns:w='{W_NS}' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xmlns:x='urn:retained'>"
        );
        let mut replayed = original[..opening.start].to_vec();
        replayed.extend_from_slice(root.as_bytes());
        replayed.extend_from_slice(&original[opening.end..]);
        let mut changed = original.clone();
        let at = changed
            .windows(b"<w:b/>".len())
            .position(|bytes| bytes == b"<w:b/>")
            .expect("real ordinary modeled leaf");
        changed[at + 3] = b'i';
        let mut prolog = original.clone();
        prolog.insert(0, b' ');
        let mut suffix = original.clone();
        suffix.push(b' ');
        let mut foreign = original[..opening.start].to_vec();
        foreign.extend_from_slice(b"<w:styles xmlns:w='urn:foreign'>");
        foreign.extend_from_slice(&original[opening.end..]);
        let mut unbound = original[..opening.start].to_vec();
        unbound.extend_from_slice(b"<w:styles>");
        unbound.extend_from_slice(&original[opening.end..]);
        let cases = [
            ("none", None, false),
            ("owned-copy", Some(original.clone()), false),
            ("root-replay", Some(replayed), false),
            ("empty", Some(Vec::new()), true),
            ("absent", Some(b"<!--no root-->".to_vec()), true),
            (
                "empty-root",
                Some(format!("<w:styles xmlns:w='{W_NS}'/>").into_bytes()),
                true,
            ),
            ("changed-prolog", Some(prolog), true),
            ("changed-suffix", Some(suffix), true),
            ("foreign-root-binding", Some(foreign), true),
            ("unbound-root-binding", Some(unbound), true),
            ("malformed", Some(b"<".to_vec()), true),
            (
                "wrong-root",
                Some(format!("<q:styles xmlns:q='{W_NS}'></q:styles>").into_bytes()),
                true,
            ),
            ("changed-body", Some(changed), true),
        ];
        let mut failures = Vec::new();
        let mut visited = Vec::new();
        for (name, selected, decline) in cases {
            for pending in ["none", "allocation", "coordinates", "reader-channel"] {
                let mut plan = model.full_publication_plan().unwrap();
                let expected_bytes = selected.as_ref().unwrap_or(&plan.xml).clone();
                let supplied = selected.clone();
                let expected_pointer = supplied
                    .as_ref()
                    .map_or(plan.xml.as_ptr(), |bytes| bytes.as_ptr());
                plan.pending = match pending {
                    "none" => None,
                    "allocation" => Some(StylesPlanFailure::Allocation),
                    "coordinates" => Some(StylesPlanFailure::Coordinates),
                    "reader-channel" => Some(StylesPlanFailure::ReaderIo(
                        std::io::ErrorKind::PermissionDenied,
                    )),
                    _ => unreachable!(),
                };
                let (bytes, result) = plan.into_namespace_plan(supplied);
                assert_eq!(
                    bytes, expected_bytes,
                    "supplied actual bytes returned even on decline/error"
                );
                assert_eq!(
                    bytes.as_ptr(),
                    expected_pointer,
                    "actual owned Vec is returned, not cloned or replaced"
                );
                let actual = match &result {
                    Ok(ranges) => {
                        if ranges.is_empty() {
                            "ok-empty"
                        } else {
                            "ok-ranges"
                        }
                    }
                    Err(OxmlError::Io(error)) => match error.kind() {
                        std::io::ErrorKind::OutOfMemory => "out-of-memory",
                        std::io::ErrorKind::PermissionDenied => "permission-denied",
                        std::io::ErrorKind::InvalidInput => "invalid-input",
                        _ => "other-io",
                    },
                    Err(OxmlError::InvalidValue(_)) => "invalid-value",
                    Err(_) => "other-error",
                };
                let qualified = match pending {
                    "none" => result
                        .as_ref()
                        .is_ok_and(|ranges| !decline || ranges.is_empty()),
                    "allocation" => actual == "out-of-memory",
                    "coordinates" => actual == "invalid-value",
                    "reader-channel" => actual == "permission-denied",
                    _ => false,
                };
                println!(
                    "F357_PUBLIC_SELECTION_CASE view={name} pending={pending} actual={actual} actual_result={result:?} bytes=true same_owned_vec=true contract={qualified}"
                );
                if !qualified {
                    failures.push((name, pending));
                }
                visited.push((name, pending));
            }
        }
        assert_eq!(visited.len(), 52);
        for case in [
            "attempted-none",
            "attempted-proved-some",
            "coordinates-none",
            "original-missing",
        ] {
            let mut plan = model.full_publication_plan().unwrap();
            let selected = if case == "attempted-proved-some" {
                Some(plan.xml.clone())
            } else {
                None
            };
            match case {
                "attempted-none" | "attempted-proved-some" => plan.units[0].attempted = true,
                "coordinates-none" => plan.units[0].span.end = usize::MAX,
                "original-missing" => plan.xml.clear(),
                _ => unreachable!(),
            }
            let (_, result) = plan.into_namespace_plan(selected);
            println!("F357_PUBLIC_INTERNAL_CASE case={case} actual={result:?}");
            let strict = match result {
                Err(OxmlError::Io(error)) => {
                    case != "coordinates-none" && error.kind() == std::io::ErrorKind::InvalidInput
                }
                Err(OxmlError::InvalidValue(_)) => case == "coordinates-none",
                _ => false,
            };
            if !strict {
                failures.push((case, "internal"));
            }
        }
        println!(
            "F357_PUBLIC_SELECTION cases=56 selected=52 internal=4 complete=true failures={}",
            failures.len()
        );
        assert!(
            failures.is_empty(),
            "public decline/pending contract: {failures:?}"
        );
    }

    #[test]
    fn whole_style_old_write_failure_dominates_pending_metadata_channel() {
        struct BoundaryWriter<'a> {
            bytes: Vec<u8>,
            position: &'a std::cell::Cell<usize>,
            fail_at: usize,
        }
        impl std::io::Write for BoundaryWriter<'_> {
            fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
                if self.bytes.len() >= self.fail_at {
                    return Err(std::io::ErrorKind::PermissionDenied.into());
                }
                let count = bytes.len().min(self.fail_at - self.bytes.len());
                self.bytes.extend_from_slice(&bytes[..count]);
                self.position.set(self.bytes.len());
                Ok(count)
            }
            fn flush(&mut self) -> std::io::Result<()> {
                Ok(())
            }
        }
        let input = format!(
            "<w:styles xmlns:w='{W_NS}'><w:style w:type='paragraph' w:styleId='Priority'><w:name w:val='Priority'/><w:rPr><w:b/></w:rPr></w:style></w:styles>"
        );
        let model = CT_Styles::from_xml(input.as_bytes()).unwrap();
        let style = &model.styles[0];
        let (header, _) = styles_publication_root(input.as_bytes()).unwrap();
        let _binding = crate::text::emitted_root_binding_scope(&header, 0, false).unwrap();
        let mut ordinary = Writer::new(Vec::new());
        style.to_xml(&mut ordinary).unwrap();
        let expected = ordinary.into_inner();
        let mut visited = Vec::new();
        for cut in [0, 3, expected.len() / 2, expected.len()] {
            let mut observations = Vec::new();
            for observe in [false, true] {
                let position = std::cell::Cell::new(0);
                let mut layer = StylesLayerObservation::new();
                if observe {
                    layer.pending = Some(StylesPlanFailure::Allocation);
                }
                let mut observation = StylesWriterObservation {
                    position: &position,
                    layer: &mut layer,
                };
                let mut writer = Writer::new(BoundaryWriter {
                    bytes: Vec::new(),
                    position: &position,
                    fail_at: cut,
                });
                let result = style.write_xml_with_styles(
                    &mut writer,
                    observe.then_some(&mut observation),
                    observe.then_some(&header),
                );
                let bytes = writer.into_inner().bytes;
                assert_eq!(bytes, expected[..cut]);
                let old_io = match result {
                    Err(OxmlError::Io(error)) => {
                        assert_eq!(error.kind(), std::io::ErrorKind::PermissionDenied);
                        true
                    }
                    Ok(()) => false,
                    Err(error) => panic!("unexpected old writer result {error:?}"),
                };
                assert_eq!(old_io, cut < expected.len());
                if observe {
                    assert!(
                        matches!(layer.pending, Some(StylesPlanFailure::Allocation)),
                        "seeded pending metadata channel retained without preempting old write"
                    );
                }
                observations.push((bytes, old_io));
                println!(
                    "F357_OLD_STYLE_IO_CASE cut={cut} observe={observe} written={} old_io={old_io} pending_channel_only={observe}",
                    position.get()
                );
                visited.push((cut, observe));
            }
            assert_eq!(
                observations[0], observations[1],
                "actual old result/bytes unchanged by pending observation"
            );
        }
        assert_eq!(visited.len(), 8);
        println!(
            "F357_OLD_STYLE_IO cases=8 old_results_bytes=true pending_channel_only=true complete=true"
        );
    }

    #[test]
    fn qualified_style_unit_headers_omit_only_redundant_bindings_with_or_without_children() {
        let mut failures = Vec::new();
        let mut visited = 0;
        for children in [false, true] {
            for case in [
                "redundant-word",
                "same-prefix",
                "different-prefix",
                "rebound",
                "absent",
            ] {
                let body = if children {
                    format!("<w:rPr xmlns:w=\"{W_NS}\"><w:b/></w:rPr>")
                } else {
                    String::new()
                };
                let input = format!(
                    "<w:styles xmlns:w=\"{W_NS}\" xmlns:f=\"urn:opaque\"><w:style w:type=\"paragraph\" w:styleId=\"Header\">{body}<f:opaque f:keep='&#65;'/></w:style></w:styles>"
                );
                let mut model = CT_Styles::from_xml(input.as_bytes()).unwrap();
                assert_eq!(model.styles.len(), 1);
                assert_eq!(model.styles[0].rpr.is_some(), children);
                if children {
                    assert_eq!(model.styles[0].rpr.as_ref().unwrap().bold, Some(true));
                }
                let (prefix, uri, parent) = match case {
                    "redundant-word" => ("w", W_NS, String::new()),
                    "same-prefix" => ("q", "urn:context", " xmlns:q=\"urn:context\"".to_owned()),
                    "different-prefix" => {
                        ("q", "urn:context", " xmlns:s=\"urn:context\"".to_owned())
                    }
                    "rebound" => ("q", "urn:context", " xmlns:q=\"urn:other\"".to_owned()),
                    "absent" => ("q", "urn:context", String::new()),
                    _ => unreachable!(),
                };
                model.styles[0]
                    .extra_attributes
                    .push((format!("xmlns:{prefix}"), uri.to_owned()));
                model.styles[0]
                    .extra_attributes
                    .push(("xmlns:z".to_owned(), "urn:unknown".to_owned()));
                model.styles[0]
                    .extra_attributes
                    .push(("z:keep".to_owned(), "A&B".to_owned()));
                let plan = model.full_publication_plan().unwrap();
                let conservative = plan.conservative_xml().to_vec();
                let text = std::str::from_utf8(&conservative).unwrap();
                let root_start = text.find("<w:styles ").unwrap();
                let root_end = root_start + text[root_start..].find('>').unwrap() + 1;
                let mut selected = conservative[..root_end - 1].to_vec();
                selected.extend_from_slice(parent.as_bytes());
                selected.extend_from_slice(&conservative[root_end - 1..]);
                let selected_text = std::str::from_utf8(&selected).unwrap();
                let style_start = selected_text.find("<w:style ").unwrap();
                let style_end = style_start + selected_text[style_start..].find('>').unwrap() + 1;
                let token = format!(" xmlns:{prefix}=\"{uri}\"");
                let target_start =
                    style_start + selected_text[style_start..style_end].find(&token).unwrap();
                let target = target_start..target_start + token.len();
                assert_eq!(&selected[target.clone()], token.as_bytes());
                assert!(selected_text.contains("z:keep=\"A&amp;B\""));
                assert!(selected_text.contains("f:keep='&#65;'"));
                let should_omit = matches!(case, "redundant-word" | "same-prefix");
                let mut expected_ranges = Vec::new();
                if should_omit {
                    expected_ranges.push(target);
                }
                if children {
                    let body_tail = &selected_text[style_end..];
                    assert_eq!(
                        body_tail.matches(&body).count(),
                        1,
                        "actual closed provider property"
                    );
                    let property_start = style_end + body_tail.find(&body).unwrap();
                    let word_token = format!(" xmlns:w=\"{W_NS}\"");
                    let word_start = property_start + "<w:rPr".len();
                    let word_range = word_start..word_start + word_token.len();
                    assert_eq!(&selected[word_range.clone()], word_token.as_bytes());
                    assert!(
                        style_end <= property_start && word_range.end < property_start + body.len()
                    );
                    expected_ranges.push(word_range);
                }
                expected_ranges.sort_by_key(|range| range.start);
                let mut expected = selected.clone();
                for range in expected_ranges.iter().rev() {
                    expected.drain(range.clone());
                }
                let (returned, result) = plan.into_namespace_plan(Some(selected));
                let ranges = result.unwrap();
                let actual_ranges = ranges == expected_ranges;
                let mut compacted = Vec::new();
                let mut cursor = 0;
                for range in &ranges {
                    assert!(
                        cursor <= range.start
                            && range.start < range.end
                            && range.end <= returned.len()
                    );
                    compacted.extend_from_slice(&returned[cursor..range.start]);
                    cursor = range.end;
                }
                compacted.extend_from_slice(&returned[cursor..]);
                let exact = compacted == expected;
                let reopened = CT_Styles::from_xml(&compacted).unwrap();
                assert_eq!(reopened.styles[0].style_id, "Header");
                assert_eq!(reopened.styles[0].rpr.is_some(), children);
                println!(
                    "F357_UNIT_HEADER_CASE case={case} children={children} omit={should_omit} ranges_exact={actual_ranges} bytes_exact={exact}"
                );
                if !actual_ranges || !exact {
                    failures.push((case, children, actual_ranges, exact));
                }
                visited += 1;
            }
        }
        assert_eq!(visited, 10);
        println!("F357_UNIT_HEADER cases=10 complete=true");
        assert!(failures.is_empty(), "{failures:?}");
    }

    #[test]
    fn qualified_property_namespace_omissions_follow_actual_parent_prefix_and_decoded_uri() {
        let mut failures = Vec::new();
        let mut visited = 0;
        for case in [
            "same",
            "different-prefix",
            "different-uri",
            "unit-shadow",
            "entity",
            "default",
            "default-reset",
            "tab",
            "cr",
            "lf",
        ] {
            let (declaration, parent, unit_shadow, omit) = match case {
                "same" => (
                    "xmlns:q='urn:context'",
                    " xmlns:q='urn:context'",
                    false,
                    true,
                ),
                "different-prefix" => (
                    "xmlns:q='urn:context'",
                    " xmlns:s='urn:context'",
                    false,
                    false,
                ),
                "different-uri" => (
                    "xmlns:q='urn:context'",
                    " xmlns:q='urn:other'",
                    false,
                    false,
                ),
                "unit-shadow" => (
                    "xmlns:q='urn:context'",
                    " xmlns:q='urn:context'",
                    true,
                    false,
                ),
                "entity" => (
                    "xmlns:q='urn:a&amp;b'",
                    " xmlns:q='urn:a&#38;b'",
                    false,
                    true,
                ),
                "default" => ("xmlns='urn:context'", " xmlns='urn:context'", false, true),
                "default-reset" => ("xmlns=''", " xmlns='urn:context'", false, false),
                "tab" => (
                    "xmlns:q = 'urn:context'",
                    " xmlns:q='urn:context'",
                    false,
                    true,
                ),
                "cr" => (
                    "xmlns:q=\"urn:context\"",
                    " xmlns:q='urn:context'",
                    false,
                    true,
                ),
                "lf" => (
                    "xmlns:q='urn:context'",
                    " xmlns:q='urn:context'",
                    false,
                    true,
                ),
                _ => unreachable!(),
            };
            let separator = match case {
                "tab" => "\t",
                "cr" => "\r",
                "lf" => "\n",
                _ => " ",
            };
            let property = format!(
                "<w:rPr xmlns:w=\"{W_NS}\"{separator}{declaration} data-keep='&#65;'><w:b/></w:rPr>"
            );
            let input = format!(
                "<w:styles xmlns:w=\"{W_NS}\"><w:style w:type=\"paragraph\" w:styleId=\"Scope\">{property}</w:style></w:styles>"
            );
            let mut model = CT_Styles::from_xml(input.as_bytes()).unwrap();
            assert_eq!(model.styles[0].rpr.as_ref().unwrap().bold, Some(true));
            if unit_shadow {
                model.styles[0]
                    .extra_attributes
                    .push(("xmlns:q".to_owned(), "urn:shadow".to_owned()));
            }
            let mut fragment = Writer::new(Vec::new());
            model.styles[0].to_xml(&mut fragment).unwrap();
            let fragment = fragment.into_inner();
            assert!(
                fragment
                    .windows(property.len())
                    .any(|bytes| bytes == property.as_bytes())
            );
            let plan = model.full_publication_plan().unwrap();
            let conservative = plan.conservative_xml().to_vec();
            let text = std::str::from_utf8(&conservative).unwrap();
            let root_start = text.find("<w:styles ").unwrap();
            let root_end = root_start + text[root_start..].find('>').unwrap() + 1;
            let mut selected = conservative[..root_end - 1].to_vec();
            selected.extend_from_slice(parent.as_bytes());
            selected.extend_from_slice(&conservative[root_end - 1..]);
            let selected_text = std::str::from_utf8(&selected).unwrap();
            let style_start = selected_text.find("<w:style ").unwrap();
            let style_end = style_start + selected_text[style_start..].find('>').unwrap() + 1;
            let property_tail = &selected_text[style_end..];
            assert_eq!(
                property_tail.matches(&property).count(),
                1,
                "actual closed provider property"
            );
            let property_start = style_end + property_tail.find(&property).unwrap();
            let property_header_end = property_start + property.find('>').unwrap() + 1;
            assert!(
                style_end <= property_start
                    && property_header_end < property_start + property.len()
            );
            let property_header = &selected_text[property_start..property_header_end];
            let exact_token = format!("{separator}{declaration}");
            assert_eq!(property_header.matches(&exact_token).count(), 1);
            let target_start = property_start + property_header.find(&exact_token).unwrap();
            let target = target_start..target_start + exact_token.len();
            assert!(property_start < target.start && target.end < property_header_end);
            assert_eq!(&selected[target.clone()], exact_token.as_bytes());
            let word_token = format!(" xmlns:w=\"{W_NS}\"");
            let word_start = property_start + "<w:rPr".len();
            let word_range = word_start..word_start + word_token.len();
            assert_eq!(&selected[word_range.clone()], word_token.as_bytes());
            let mut expected_ranges = vec![word_range];
            if omit {
                expected_ranges.push(target);
            }
            expected_ranges.sort_by_key(|range| range.start);
            let mut expected = selected.clone();
            for range in expected_ranges.iter().rev() {
                expected.drain(range.clone());
            }
            let (returned, result) = plan.into_namespace_plan(Some(selected));
            let ranges = result.unwrap();
            let range_exact = ranges == expected_ranges;
            let mut compacted = Vec::new();
            let mut cursor = 0;
            for range in &ranges {
                assert!(
                    cursor <= range.start && range.start < range.end && range.end <= returned.len()
                );
                compacted.extend_from_slice(&returned[cursor..range.start]);
                cursor = range.end;
            }
            compacted.extend_from_slice(&returned[cursor..]);
            let bytes_exact = compacted == expected;
            assert!(
                std::str::from_utf8(&compacted)
                    .unwrap()
                    .contains("data-keep='&#65;'")
            );
            let reopened = CT_Styles::from_xml(&compacted).unwrap();
            assert_eq!(reopened.styles[0].rpr.as_ref().unwrap().bold, Some(true));
            println!(
                "F357_NAMESPACE_SCOPE_CASE case={case} omit={omit} ranges_exact={range_exact} bytes_exact={bytes_exact}"
            );
            if !range_exact || !bytes_exact {
                failures.push((case, range_exact, bytes_exact));
            }
            visited += 1;
        }
        assert_eq!(visited, 10);
        println!("F357_NAMESPACE_SCOPE cases=10 complete=true");
        assert!(failures.is_empty(), "{failures:?}");
    }
    #[test]
    fn f408_retained_column_styles_intervals_follow_actual_written_and_read_tokens() {
        use crate::document::{CT_Column, CT_SectPr};
        use crate::units::Twips;

        let parse = |xml: &[u8]| {
            let mut reader = Reader::from_reader(xml);
            let Event::Start(root) = reader.read_event().unwrap() else {
                panic!("actual section root");
            };
            let root = root.into_owned();
            let prefixes = word_prefixes_at(&root, &[], None).unwrap();
            assert!(is_word_element(root.name().as_ref(), b"sectPr", &prefixes));
            let bindings = crate::text::raw_namespace_declarations(&root, None).unwrap();
            let mut layer = StylesLayerObservation::new();
            let section = CT_SectPr::from_xml_with_styles_observation(
                &mut reader,
                &prefixes,
                &bindings,
                Some(&root),
                None,
                Some(&mut layer),
            )
            .unwrap();
            (section, layer)
        };
        let first = "<w:col w:w='2000' x:keep='direct'/>";
        let second = "<w:col w:w='3000' w:space='120' x:keep='second'/>";
        let input = format!(
            "<w:sectPr xmlns:w='{W_NS}' xmlns:x='urn:opaque'><w:cols w:equalWidth='0' x:producer='keep'><!--before-->{first}<!--between-->{second}<x:tail/></w:cols></w:sectPr>"
        );
        for legacy in [false, true] {
            for edited in [false, true] {
                let (mut section, original) = parse(input.as_bytes());
                assert!(original.pending.is_none() && !original.vetoed);
                let original_columns = original
                    .rows
                    .iter()
                    .filter(|row| row.family == StylesLayerFamily::Columns)
                    .collect::<Vec<_>>();
                assert_eq!(original_columns.len(), 2);
                for (item, token) in [first, second].iter().enumerate() {
                    let row = original_columns
                        .iter()
                        .find(|row| row.item == Some(item))
                        .unwrap();
                    assert!(row.selection == StylesSelection::Selected);
                    let start = input.find(*token).unwrap();
                    assert_eq!(row.source, start..start + token.len());
                    assert_eq!(&input.as_bytes()[row.source.clone()], token.as_bytes());
                }
                assert_eq!(section.columns.as_ref().unwrap().columns.len(), 2);
                if edited {
                    let columns = section.columns.as_mut().unwrap();
                    columns.columns[0].width = Some(Twips(2100));
                    columns.columns.push(CT_Column {
                        width: Some(Twips(4000)),
                        space: None,
                    });
                }
                if legacy {
                    section.extra_xml_positions.clear();
                }
                let mut plain = Writer::new(Vec::new());
                section.to_xml(&mut plain).unwrap();
                let position = std::cell::Cell::new(0);
                let mut layer = StylesLayerObservation::new();
                let mut writer = Writer::new(StylesWriteOutput {
                    bytes: Vec::new(),
                    position: &position,
                });
                {
                    let mut observation = StylesWriterObservation {
                        position: &position,
                        layer: &mut layer,
                    };
                    section
                        .write_xml_role_observed(
                            &mut writer,
                            crate::text::XmlWriteRole::Publication,
                            None,
                            None,
                            Some(&mut observation),
                            None,
                        )
                        .unwrap();
                }
                let output = writer.into_inner().bytes;
                assert_eq!(position.get(), output.len());
                assert_eq!(
                    output,
                    plain.into_inner(),
                    "observation cannot change the actual writer bytes"
                );
                assert!(layer.pending.is_none() && !layer.vetoed);
                for opaque in [
                    "x:producer='keep'",
                    "<!--before-->",
                    "<!--between-->",
                    "<x:tail/>",
                ] {
                    assert!(
                        output
                            .windows(opaque.len())
                            .any(|bytes| bytes == opaque.as_bytes())
                    );
                }
                assert!(
                    !output
                        .windows(b"rdocxSectionLeaf".len())
                        .any(|bytes| bytes == b"rdocxSectionLeaf")
                );
                let first_current = if edited {
                    "<w:col w:w='2100' x:keep='direct'/>"
                } else {
                    first
                };
                let mut expected = vec![first_current, second];
                if edited {
                    expected.push("<w:col w:w=\"4000\"/>");
                }
                let (reopened, independent) = parse(&output);
                assert!(independent.pending.is_none() && !independent.vetoed);
                assert_eq!(reopened.columns, section.columns);
                let emitted = layer
                    .rows
                    .iter()
                    .filter(|row| row.family == StylesLayerFamily::Columns)
                    .collect::<Vec<_>>();
                let read = independent
                    .rows
                    .iter()
                    .filter(|row| row.family == StylesLayerFamily::Columns)
                    .collect::<Vec<_>>();
                assert_eq!(emitted.len(), expected.len());
                assert_eq!(read.len(), expected.len());
                let mut previous_end = 0;
                for (item, token) in expected.iter().enumerate() {
                    let row = emitted.iter().find(|row| row.item == Some(item)).unwrap();
                    assert!(row.selection == StylesSelection::Selected);
                    let range = row.emitted.as_ref().unwrap();
                    assert!(range.start >= previous_end && range.end <= output.len());
                    assert_eq!(
                        &output[range.clone()],
                        token.as_bytes(),
                        "one emitted col token, never its containing raw subtree"
                    );
                    previous_end = range.end;
                    let (parent, generation) = row.parent.unwrap();
                    assert!(layer.rows[parent].family == StylesLayerFamily::Section);
                    assert_eq!(layer.rows[parent].slot, 11);
                    assert_eq!(layer.rows[parent].generation, generation);
                    let actual_read = read.iter().find(|read| read.item == Some(item)).unwrap();
                    assert!(actual_read.selection == StylesSelection::Selected);
                    assert_eq!(
                        &actual_read.source, range,
                        "independent reader consumes the actual emitted interval"
                    );
                }
            }
        }
    }

    #[test]
    fn f408_nested_column_styles_assignment_remains_unproved_after_actual_output() {
        use crate::document::CT_SectPr;
        use crate::units::Twips;

        let parse = |xml: &[u8]| {
            let mut reader = Reader::from_reader(xml);
            let Event::Start(root) = reader.read_event().unwrap() else {
                panic!("actual section root");
            };
            let root = root.into_owned();
            let prefixes = word_prefixes_at(&root, &[], None).unwrap();
            assert!(is_word_element(root.name().as_ref(), b"sectPr", &prefixes));
            let bindings = crate::text::raw_namespace_declarations(&root, None).unwrap();
            let mut layer = StylesLayerObservation::new();
            let section = CT_SectPr::from_xml_with_styles_observation(
                &mut reader,
                &prefixes,
                &bindings,
                Some(&root),
                None,
                Some(&mut layer),
            )
            .unwrap();
            (section, layer)
        };
        let nested = "<w:col w:w='3000' x:keep='nested'/>";
        let input = format!(
            "<w:sectPr xmlns:w='{W_NS}' xmlns:x='urn:opaque'><w:cols w:equalWidth='0'><w:col w:w='2000'/><x:outer><x:inner>{nested}</x:inner></x:outer><w:col w:w='4000'/></w:cols></w:sectPr>"
        );
        for legacy in [false, true] {
            let (mut section, original) = parse(input.as_bytes());
            assert!(original.pending.is_none() && !original.vetoed);
            assert_eq!(
                section.columns.as_ref().unwrap().columns.len(),
                3,
                "old reader still assigns the actual nested Empty col"
            );
            let nested_row = original
                .rows
                .iter()
                .find(|row| row.family == StylesLayerFamily::Columns && row.item == Some(1))
                .unwrap();
            assert!(nested_row.selection == StylesSelection::Unproved);
            let start = input.find(nested).unwrap();
            assert_eq!(nested_row.source, start..start + nested.len());
            assert_eq!(
                &input.as_bytes()[nested_row.source.clone()],
                nested.as_bytes()
            );
            section.columns.as_mut().unwrap().columns[1].width = Some(Twips(3100));
            if legacy {
                section.extra_xml_positions.clear();
            }
            let mut plain = Writer::new(Vec::new());
            section.to_xml(&mut plain).unwrap();
            let position = std::cell::Cell::new(0);
            let mut layer = StylesLayerObservation::new();
            let mut writer = Writer::new(StylesWriteOutput {
                bytes: Vec::new(),
                position: &position,
            });
            {
                let mut observation = StylesWriterObservation {
                    position: &position,
                    layer: &mut layer,
                };
                section
                    .write_xml_role_observed(
                        &mut writer,
                        crate::text::XmlWriteRole::Publication,
                        None,
                        None,
                        Some(&mut observation),
                        None,
                    )
                    .unwrap();
            }
            let output = writer.into_inner().bytes;
            assert_eq!(position.get(), output.len());
            assert_eq!(
                output,
                plain.into_inner(),
                "Styles refusal does not alter the old successful XML Result"
            );
            assert!(layer.pending.is_none());
            assert!(
                layer.vetoed,
                "actual nested interval producer must decline Styles qualification"
            );
            assert!(
                !layer
                    .rows
                    .iter()
                    .any(|row| row.family == StylesLayerFamily::Columns
                        && row.selection == StylesSelection::Selected)
            );
            assert!(
                layer
                    .rows
                    .iter()
                    .any(|row| row.family == StylesLayerFamily::Columns
                        && row.item == Some(0)
                        && row.emitted.is_some()
                        && row.selection == StylesSelection::Unproved),
                "real successful direct-column prefix remains, without surviving qualification"
            );
            let owner = layer
                .rows
                .iter()
                .position(|row| row.family == StylesLayerFamily::Section && row.slot == u8::MAX)
                .unwrap();
            let owner = (owner, layer.rows[owner].generation);
            assert!(
                !layer.selected_merge_staged(Some(owner)),
                "existing Styles consumer cannot qualify the vetoed actual owner"
            );
            let kept = "<x:outer><x:inner><w:col w:w='3100' x:keep='nested'/></x:inner></x:outer>";
            assert!(
                output
                    .windows(kept.len())
                    .any(|bytes| bytes == kept.as_bytes())
            );
            let (reopened, independent) = parse(&output);
            assert_eq!(reopened.columns, section.columns);
            let row = independent
                .rows
                .iter()
                .find(|row| row.family == StylesLayerFamily::Columns && row.item == Some(1))
                .unwrap();
            assert!(
                row.selection == StylesSelection::Unproved,
                "successful physical reopen cannot heal nested selection"
            );
            assert!(row.emitted.is_none());
        }
    }
    #[test]
    fn q3219_source_closed_columns_publish_actual_emitted_ranges_only_after_copy() {
        use std::io::Write;
        struct BoundedOutput<'a> {
            remaining: &'a mut [u8],
            position: &'a std::cell::Cell<usize>,
        }
        impl Write for BoundedOutput<'_> {
            fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
                let count = self.remaining.write(bytes)?;
                self.position.set(
                    self.position
                        .get()
                        .checked_add(count)
                        .ok_or_else(|| std::io::Error::other("test position overflow"))?,
                );
                Ok(count)
            }
            fn flush(&mut self) -> std::io::Result<()> {
                self.remaining.flush()
            }
        }
        let first = "<w:col w:w='120'/>";
        let second = "<w:col w:w='240'/>";
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}" xmlns:q="{W_NS}" xmlns:x="urn:opaque"><w:body><w:sectPr><w:cols w:num='2'>{first}{second}<x:opaque xmlns:w='urn:inner'><w:opaque/><!--keep--><n xmlns='urn:default'><n xmlns=''/></n></x:opaque></w:cols></w:sectPr></w:body></w:document>"#
        );
        let document = crate::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let section = document.body.sect_pr.as_ref().unwrap();
        let context = [("q", W_NS), ("w", "urn:foreign"), ("x", "urn:opaque")];
        let mut plain = Writer::new(Vec::new());
        section
            .write_xml_role(
                &mut plain,
                crate::text::XmlWriteRole::Source,
                Some(&context),
            )
            .unwrap();
        let reference = plain.into_inner();
        let position = std::cell::Cell::new(0);
        let mut layer = StylesLayerObservation::new();
        let mut writer = Writer::new(StylesWriteOutput {
            bytes: Vec::new(),
            position: &position,
        });
        section
            .write_xml_role_observed(
                &mut writer,
                crate::text::XmlWriteRole::Source,
                Some(&context),
                None,
                Some(&mut StylesWriterObservation {
                    position: &position,
                    layer: &mut layer,
                }),
                None,
            )
            .unwrap();
        let output = writer.into_inner().bytes;
        assert_eq!(output, reference);
        assert_eq!(position.get(), output.len());
        assert!(layer.pending.is_none() && !layer.vetoed);
        let rows = layer
            .rows
            .iter()
            .filter(|row| row.family == StylesLayerFamily::Columns)
            .collect::<Vec<_>>();
        assert_eq!(rows.len(), 2);
        for (item, expected) in [first, second].into_iter().enumerate() {
            let row = rows.iter().find(|row| row.item == Some(item)).unwrap();
            assert!(row.selection == StylesSelection::Selected);
            let range = row.emitted.as_ref().unwrap();
            assert!(range.start < range.end && range.end <= output.len());
            assert_eq!(&output[range.clone()], expected.as_bytes());
        }
        let first_range = rows
            .iter()
            .find(|row| row.item == Some(0))
            .unwrap()
            .emitted
            .as_ref()
            .unwrap()
            .clone();
        let capacity = first_range.start + 3;
        assert!(first_range.start < capacity && capacity < first_range.end);
        for observed in [false, true] {
            let mut storage = vec![0; capacity];
            let position = std::cell::Cell::new(0);
            let mut layer = StylesLayerObservation::new();
            let mut writer = Writer::new(BoundedOutput {
                remaining: &mut storage,
                position: &position,
            });
            let mut observation = StylesWriterObservation {
                position: &position,
                layer: &mut layer,
            };
            let error = section
                .write_xml_role_observed(
                    &mut writer,
                    crate::text::XmlWriteRole::Source,
                    Some(&context),
                    None,
                    if observed {
                        Some(&mut observation)
                    } else {
                        None
                    },
                    None,
                )
                .unwrap_err();
            assert!(matches!(error, OxmlError::Io(ref error)
                if error.kind() == std::io::ErrorKind::WriteZero));
            drop(writer);
            assert_eq!(position.get(), capacity);
            assert_eq!(storage, reference[..capacity]);
            assert!(
                !layer
                    .rows
                    .iter()
                    .any(|row| row.family == StylesLayerFamily::Columns),
                "incomplete physical columns copy cannot publish child ranges"
            );
        }
    }

    #[test]
    fn fx554_styles_projection_preserves_paragraph_grid_units_without_duplication() {
        let word = crate::namespace::W_NS;
        let xml = format!(
            r#"<w:styles xmlns:w="{word}"><w:style w:type="paragraph" w:styleId="GridPara"><w:name w:val="GridPara"/><w:pPr><w:spacing w:before="120" w:beforeLines="50" w:afterLines="100"/><w:ind w:left="240" w:leftChars="100" w:firstLineChars="200"/></w:pPr></w:style></w:styles>"#
        );
        let mut parsed = CT_Styles::from_xml(xml.as_bytes()).expect("parse styles");
        // Mutate a sibling property to trigger re-serialization through retained producer merging.
        parsed.styles[0].ppr.as_mut().unwrap().keep_next = Some(true);
        let serialized = String::from_utf8(parsed.to_xml().expect("write styles")).unwrap();
        for attr in [
            r#"w:beforeLines="50""#,
            r#"w:afterLines="100""#,
            r#"w:leftChars="100""#,
            r#"w:firstLineChars="200""#,
        ] {
            assert_eq!(
                serialized.matches(attr).count(),
                1,
                "expected exactly one {attr} without duplication in {serialized}"
            );
        }
        let reopened = CT_Styles::from_xml(serialized.as_bytes()).expect("reopen styles");
        assert!(
            styles_projection_p_pr(
                parsed.styles[0].ppr.as_ref(),
                reopened.styles[0].ppr.as_ref()
            ),
            "reopened style must preserve grid_units projection parity"
        );
    }

    #[test]
    fn fx579_doc_defaults_from_xml_parses_empty_rpr_and_ppr() {
        let xml = r#"<w:docDefaults xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPrDefault><w:rPr/></w:rPrDefault><w:pPrDefault><w:pPr/></w:pPrDefault></w:docDefaults>"#;
        let mut reader = quick_xml::Reader::from_str(xml);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf).unwrap() {
                quick_xml::events::Event::Start(_) => break,
                quick_xml::events::Event::Eof => panic!("missing docDefaults start"),
                _ => buf.clear(),
            }
        }
        let defaults = CT_DocDefaults::from_xml(&mut reader).expect("parse docDefaults");
        assert_eq!(defaults.rpr, Some(CT_RPr::default()));
        assert_eq!(defaults.ppr, Some(CT_PPr::default()));
        assert!(defaults.has_run_default_record());
        assert!(defaults.has_paragraph_default_record());
    }

    #[test]
    fn fx589_doc_defaults_has_run_default_record_matrix() {
        let parse_styles = |dd: &str| {
            CT_Styles::from_xml(
                format!(
                    r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{dd}<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>"#
                )
                .as_bytes(),
            )
            .unwrap()
        };
        assert!(parse_styles("").doc_defaults.is_none());
        assert!(
            !parse_styles("<w:docDefaults/>")
                .doc_defaults
                .unwrap()
                .has_run_default_record()
        );
        assert!(
            !parse_styles("<w:docDefaults><w:pPrDefault/></w:docDefaults>")
                .doc_defaults
                .unwrap()
                .has_run_default_record()
        );
        assert!(
            parse_styles("<w:docDefaults><w:rPrDefault/></w:docDefaults>")
                .doc_defaults
                .unwrap()
                .has_run_default_record()
        );
        assert!(
            parse_styles("<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault></w:docDefaults>")
                .doc_defaults
                .unwrap()
                .has_run_default_record()
        );
        // N4: Custom WordprocessingML prefix counts; foreign namespace wrapper does not.
        let custom_ns = CT_Styles::from_xml(
            br#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:f="urn:foreign"><w:docDefaults><wp:rPrDefault/></w:docDefaults></w:styles>"#,
        )
        .unwrap();
        assert!(custom_ns.doc_defaults.unwrap().has_run_default_record());
        let foreign_ns = CT_Styles::from_xml(
            br#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:f="urn:foreign"><w:docDefaults><f:rPrDefault/></w:docDefaults></w:styles>"#,
        )
        .unwrap();
        assert!(!foreign_ns.doc_defaults.unwrap().has_run_default_record());
    }
}
