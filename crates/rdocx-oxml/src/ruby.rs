//! Ruby phonetic guides (`w:ruby`).
//!
//! `w:ruby` is a child of `w:r` inside WordprocessingML run content. It owns
//! its geometry (`w:rubyPr`), its phonetic line (`w:rt`), and its base line
//! (`w:rubyBase`). Both lines hold ordinary Word runs ([`CT_R`]), including
//! complete complex fields whose emitted form remains run-only.
//!
//! Ordinary text extraction, search, layout, and base-only exporters read
//! [`CT_Ruby::base_runs`] in order and exclude [`CT_Ruby::ruby_text`]. Current
//! state lives behind copy-on-write storage so unchanged imported annotations
//! share their baseline allocation and retain their original captured source
//! without eager cloning.
//!
//! The typed model admits only the shapes whose projected structure it
//! preserves. Retained raw fragments gain only necessary root namespace
//! declarations at initial capture, completing their original context against
//! canonical Word publication. A `w:ruby` carrying an attribute, a `w:rt` or
//! `w:rubyBase` child that is not a run, non-whitespace character data between
//! children, or an empty base line is left as preserved raw XML inside its
//! owning run instead. Whitespace between children is layout indentation that
//! this crate's own writer produces, so it is read and dropped rather than
//! rejected.

use std::sync::Arc;

use quick_xml::events::{BytesEnd, BytesStart, Event};
use quick_xml::{Reader, Writer};

use crate::error::{OxmlError, Result};
use crate::numbering::word_prefixes_at;
use crate::properties::{get_word_val_attr, is_word_element, parse_word_toggle};
use crate::raw_xml::{capture_element, capture_empty_element};
use crate::text::{CT_R, RunContent};
use crate::units::HalfPoint;

/// `ST_RubyAlign` - the horizontal distribution of the phonetic line over the
/// base line, on `w:rubyAlign/@w:val`.
#[derive(Debug, Clone, PartialEq, Eq)]
#[allow(non_camel_case_types)]
pub enum ST_RubyAlign {
    Center,
    DistributeLetter,
    DistributeSpace,
    Left,
    RightVertical,
    Right,
    /// A token outside the ECMA-376 inventory, retained verbatim.
    Other(String),
}

impl ST_RubyAlign {
    pub fn from_str(value: &str) -> Self {
        match value {
            "center" => ST_RubyAlign::Center,
            "distributeLetter" => ST_RubyAlign::DistributeLetter,
            "distributeSpace" => ST_RubyAlign::DistributeSpace,
            "left" => ST_RubyAlign::Left,
            "rightVertical" => ST_RubyAlign::RightVertical,
            "right" => ST_RubyAlign::Right,
            other => ST_RubyAlign::Other(other.to_owned()),
        }
    }

    pub fn as_str(&self) -> &str {
        match self {
            ST_RubyAlign::Center => "center",
            ST_RubyAlign::DistributeLetter => "distributeLetter",
            ST_RubyAlign::DistributeSpace => "distributeSpace",
            ST_RubyAlign::Left => "left",
            ST_RubyAlign::RightVertical => "rightVertical",
            ST_RubyAlign::Right => "right",
            ST_RubyAlign::Other(value) => value.as_str(),
        }
    }
}

/// `CT_RubyPr` - the geometry of one phonetic guide.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[allow(non_camel_case_types)]
pub struct CT_RubyPr {
    /// Distribution of the phonetic line over the base (`w:rubyAlign`).
    pub align: Option<ST_RubyAlign>,
    /// Phonetic line size in half-points (`w:hps`).
    pub hps: Option<HalfPoint>,
    /// Phonetic baseline raise above the base baseline in signed half-points
    /// (`w:hpsRaise`).
    ///
    /// Schema-valid new or edited values fit `i16` (`-32768..=32767`). Widened
    /// `i64` storage also retains imported legacy unsigned counts up to
    /// `u32::MAX` for source-backed no-op preservation and layout continuity.
    pub hps_raise: Option<i64>,
    /// Base line size in half-points (`w:hpsBaseText`).
    pub hps_base_text: Option<HalfPoint>,
    /// Language identifier for the phonetic line (`w:lid/@w:val`).
    pub language: Option<String>,
    /// Producer-set dirty flag (`w:dirty`).
    pub dirty: Option<bool>,
    /// Unmodelled `w:rubyPr` children, written after the modelled ones.
    /// Initial capture may add needed root xmlns declarations to retain their
    /// original namespace context under canonical Word publication.
    #[doc(hidden)]
    pub raw_xml: Vec<Vec<u8>>,
}

/// Shared Start/Empty action of the actual Ruby root reader.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum RubyChildAction {
    Properties,
    Text,
    Base,
    Raw,
    Reject,
}

impl RubyChildAction {
    pub(crate) fn for_names(local: &[u8], word: bool, empty: bool) -> Self {
        if !word {
            return Self::Raw;
        }
        match local {
            b"rubyPr" => Self::Properties,
            b"rt" if !empty => Self::Text,
            b"rubyBase" if !empty => Self::Base,
            b"rt" | b"rubyBase" => Self::Reject,
            _ => Self::Raw,
        }
    }
}

/// Actual run-container action, shared by its reader and source qualification.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum RubyContentAction {
    Run,
    Reject,
}

impl RubyContentAction {
    pub(crate) fn for_names(local: &[u8], word: bool) -> Self {
        if word && local == b"r" {
            Self::Run
        } else {
            Self::Reject
        }
    }
}

/// Character events that force an exact raw fallback at the current Ruby reader.
pub(crate) fn rejects_direct_characters(event: &Event<'_>) -> bool {
    match event {
        Event::Text(text) => !text.iter().all(u8::is_ascii_whitespace),
        Event::CData(_) => true,
        _ => false,
    }
}

fn is_required_ruby_property_local(local: &[u8]) -> bool {
    matches!(
        local,
        b"rubyAlign" | b"hps" | b"hpsRaise" | b"hpsBaseText" | b"lid"
    )
}

fn raw_fragment_is_required_property(raw: &[u8]) -> Result<bool> {
    let mut reader = Reader::from_reader(raw);
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    let default_prefixes = ["w".to_owned()];
    loop {
        match reader.read_event_into(&mut buffer)? {
            Event::Start(element) | Event::Empty(element) => {
                let prefixes = word_prefixes_at(&element, &default_prefixes, None)?;
                let name = element.name();
                let local = element.local_name();
                return Ok(is_required_ruby_property_local(local.as_ref())
                    && is_word_element(name.as_ref(), local.as_ref(), &prefixes));
            }
            Event::Eof => return Ok(false),
            _ => {}
        }
        buffer.clear();
    }
}

impl CT_RubyPr {
    /// Whether all five schema-required `w:rubyPr` children are populated.
    pub(crate) fn has_required_fields(&self) -> bool {
        self.align.is_some()
            && self.hps.is_some()
            && self.hps_raise.is_some()
            && self.hps_base_text.is_some()
            && self.language.is_some()
    }

    /// Validate that this property set is complete and schema-valid for fresh
    /// or edited publication.
    pub(crate) fn validate_for_publication(&self) -> Result<()> {
        match self.align.as_ref() {
            None => {
                return Err(OxmlError::InvalidValue(
                    "w:rubyPr requires w:rubyAlign before publication".into(),
                ));
            }
            Some(ST_RubyAlign::Other(other)) => {
                return Err(OxmlError::InvalidValue(format!(
                    "w:rubyAlign value {other:?} is outside the schema inventory for edited ruby"
                )));
            }
            Some(_) => {}
        }
        match self.hps {
            None => {
                return Err(OxmlError::InvalidValue(
                    "w:rubyPr requires w:hps before publication".into(),
                ));
            }
            Some(HalfPoint(0)) => {
                return Err(OxmlError::InvalidValue(
                    "w:rubyPr w:hps must be at least 1 half-point".into(),
                ));
            }
            Some(_) => {}
        }
        match self.hps_raise {
            None => {
                return Err(OxmlError::InvalidValue(
                    "w:rubyPr requires w:hpsRaise before publication".into(),
                ));
            }
            Some(raise) if !(-32768..=32767).contains(&raise) => {
                return Err(OxmlError::InvalidValue(format!(
                    "w:rubyPr w:hpsRaise {raise} is outside signed i16 range -32768..=32767"
                )));
            }
            Some(_) => {}
        }
        match self.hps_base_text {
            None => {
                return Err(OxmlError::InvalidValue(
                    "w:rubyPr requires w:hpsBaseText before publication".into(),
                ));
            }
            Some(HalfPoint(0)) => {
                return Err(OxmlError::InvalidValue(
                    "w:rubyPr w:hpsBaseText must be at least 1 half-point".into(),
                ));
            }
            Some(_) => {}
        }
        match self.language.as_deref() {
            None => {
                return Err(OxmlError::InvalidValue(
                    "w:rubyPr requires w:lid before publication".into(),
                ));
            }
            Some("") => {
                return Err(OxmlError::InvalidValue(
                    "w:rubyPr w:lid must be non-empty before publication".into(),
                ));
            }
            Some(lang) if lang.chars().count() > 84 => {
                return Err(OxmlError::InvalidValue(
                    "w:rubyPr w:lid exceeds 84-character schema limit".into(),
                ));
            }
            Some(lang) => {
                oxml_core::xml::reject_non_xml_characters("ruby language", lang)?;
            }
        }
        for raw in &self.raw_xml {
            if raw_fragment_is_required_property(raw)? {
                return Err(OxmlError::InvalidValue(
                    "edited w:rubyPr cannot retain a raw duplicate required property slot".into(),
                ));
            }
        }
        Ok(())
    }

    /// Parse `w:rubyPr` from its captured source.
    ///
    /// `None` reports non-whitespace character data this model cannot write
    /// back exactly, so the whole annotation stays raw.
    fn from_raw(raw: &[u8], word_prefixes: &[String]) -> Result<Option<Self>> {
        let mut reader = Reader::from_reader(raw);
        reader.config_mut().trim_text(false);
        let mut properties = CT_RubyPr::default();
        let mut word_prefixes = word_prefixes.to_vec();
        let mut buffer = Vec::new();
        let mut depth = 0usize;
        loop {
            let mut child = None;
            match reader.read_event_into(&mut buffer)? {
                Event::Start(element) => {
                    if depth == 0 {
                        word_prefixes =
                            word_prefixes_at(&element, &word_prefixes, None)?.into_owned();
                        depth = 1;
                    } else {
                        let prefixes = word_prefixes_at(&element, &word_prefixes, None)?;
                        let raw = capture_element(&mut reader, &element)?;
                        child = Some((element.into_owned(), prefixes, Some(raw)));
                    }
                }
                Event::Empty(element) => {
                    if depth == 0 {
                        return Ok(Some(properties));
                    }
                    let prefixes = word_prefixes_at(&element, &word_prefixes, None)?;
                    child = Some((element.into_owned(), prefixes, None));
                }
                event if depth == 1 && rejects_direct_characters(&event) => return Ok(None),
                Event::End(_) => depth = depth.saturating_sub(1),
                Event::Eof => break,
                _ => {}
            }
            if let Some((element, prefixes, raw)) = child
                && !properties.read_child(&element, &prefixes)?
            {
                properties.raw_xml.push(match raw {
                    Some(raw) => raw,
                    None => capture_empty_element(&element)?,
                });
            }
            buffer.clear();
        }
        complete_fragments(&mut properties.raw_xml, &word_prefixes, raw.len())?;
        Ok(Some(properties))
    }

    /// Record one modelled `w:rubyPr` child, reporting whether it was modelled.
    fn read_child(&mut self, element: &BytesStart<'_>, prefixes: &[String]) -> Result<bool> {
        match RubyPropertyChild::read(element, prefixes)? {
            RubyPropertyChild::Align(value) => self.align = Some(value),
            RubyPropertyChild::Size(value) => self.hps = Some(value),
            RubyPropertyChild::Raise(value) => self.hps_raise = Some(value),
            RubyPropertyChild::BaseSize(value) => self.hps_base_text = Some(value),
            RubyPropertyChild::Language(value) => self.language = Some(value),
            RubyPropertyChild::Dirty(value) => self.dirty = Some(value),
            RubyPropertyChild::Raw => return Ok(false),
        }
        Ok(true)
    }

    /// Write `w:rubyPr` in `xsd:sequence` order with the fixed `w:` prefix.
    pub(crate) fn to_xml<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        body_work: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> Result<()> {
        let mut start = crate::text::FieldXmlStart::new("w:rubyPr", emission)?;
        let prefix = if role == crate::text::XmlWriteRole::Source {
            start.qualify(&[], role, source_context)?
        } else {
            "w".to_owned()
        };
        start.write(writer, false)?;
        if let Some(ref align) = self.align {
            let mut element = crate::text::FieldXmlStart::word(&prefix, "rubyAlign", emission)?;
            element.push_word(&prefix, "val", align.as_str())?;
            element.write(writer, true)?;
        }
        let mut buffer = itoa::Buffer::new();
        if let Some(value) = self.hps {
            let mut element = crate::text::FieldXmlStart::word(&prefix, "hps", emission)?;
            element.push_word(&prefix, "val", buffer.format(value.0))?;
            element.write(writer, true)?;
        }
        if let Some(value) = self.hps_raise {
            let mut element = crate::text::FieldXmlStart::word(&prefix, "hpsRaise", emission)?;
            element.push_word(&prefix, "val", buffer.format(value))?;
            element.write(writer, true)?;
        }
        if let Some(value) = self.hps_base_text {
            let mut element = crate::text::FieldXmlStart::word(&prefix, "hpsBaseText", emission)?;
            element.push_word(&prefix, "val", buffer.format(value.0))?;
            element.write(writer, true)?;
        }
        if let Some(ref language) = self.language {
            let mut element = crate::text::FieldXmlStart::word(&prefix, "lid", emission)?;
            element.push_word(&prefix, "val", language.as_str())?;
            element.write(writer, true)?;
        }
        if let Some(dirty) = self.dirty {
            let mut element = crate::text::FieldXmlStart::new("w:dirty", emission)?;
            let dirty_prefix = if role == crate::text::XmlWriteRole::Source {
                element.qualify(&[], role, source_context)?
            } else {
                "w".to_owned()
            };
            if !dirty {
                element.push_word(&dirty_prefix, "val", "false")?;
            }
            element.write(writer, true)?;
        }
        for raw in &self.raw_xml {
            if role == crate::text::XmlWriteRole::Source {
                let mut destination = source_context.unwrap_or(&[]).to_vec();
                destination.retain(|(known, _)| *known != prefix);
                destination.push((&prefix, crate::namespace::W_NS));
                let original = ["w".to_owned()];
                let budget = crate::text::retained_owner_work(raw.len(), &original, 0)?;
                let plan = crate::text::retained_root_plan(raw, &original, &destination, budget)?;
                let (bytes, prepaid, _) = crate::text::emit_retained_roots_mapped_in(
                    raw, plan, emission, None, body_work,
                )?;
                let _transport = emission
                    .filter(|_| prepaid)
                    .map(|emission| emission.prepaid_xml_transport(&bytes))
                    .transpose()?;
                writer.get_mut().write_all(&bytes)?;
            } else {
                writer.get_mut().write_all(raw)?;
            }
        }
        if let Some(emission) = emission {
            emission.write_word_end(writer, &prefix, "rubyPr")?;
        } else {
            writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:rubyPr"))))?;
        }
        Ok(())
    }
}

/// Report whether the element carries an attribute other than a namespace
/// declaration.
///
/// `w:ruby`, `w:rt` and `w:rubyBase` have no attributes of their own, so one
/// that is not `xmlns` is content this model cannot write back exactly.
pub(crate) fn has_foreign_attributes(element: &BytesStart<'_>) -> Result<bool> {
    for attribute in element.attributes() {
        let key = attribute?.key;
        let key = key.as_ref();
        if key != b"xmlns" && !key.starts_with(b"xmlns:") {
            return Ok(true);
        }
    }
    Ok(false)
}

#[cfg(test)]
thread_local! {
    pub(crate) static RUBY_PROPERTY_READS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static RUBY_PROPERTY_LANGUAGE_BYTES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// Actual property scalar outcome, shared with source constructor qualification.
/// Started children reach this only after their complete capture succeeds.
pub(crate) enum RubyPropertyChild {
    Align(ST_RubyAlign),
    Size(HalfPoint),
    Raise(i64),
    BaseSize(HalfPoint),
    Language(String),
    Dirty(bool),
    Raw,
}

impl RubyPropertyChild {
    pub(crate) fn read(element: &BytesStart<'_>, prefixes: &[String]) -> Result<Self> {
        #[cfg(test)]
        RUBY_PROPERTY_READS.set(RUBY_PROPERTY_READS.get() + 1);
        let name = element.name();
        let name = name.as_ref();
        Ok(if is_word_element(name, b"rubyAlign", prefixes) {
            get_word_val_attr(element, prefixes)?
                .map(|value| Self::Align(ST_RubyAlign::from_str(&value)))
                .unwrap_or(Self::Raw)
        } else if is_word_element(name, b"hps", prefixes) {
            half_point_value(element, prefixes)?
                .map(Self::Size)
                .unwrap_or(Self::Raw)
        } else if is_word_element(name, b"hpsRaise", prefixes) {
            raise_value(element, prefixes)?
                .map(Self::Raise)
                .unwrap_or(Self::Raw)
        } else if is_word_element(name, b"hpsBaseText", prefixes) {
            half_point_value(element, prefixes)?
                .map(Self::BaseSize)
                .unwrap_or(Self::Raw)
        } else if is_word_element(name, b"lid", prefixes) {
            get_word_val_attr(element, prefixes)?
                .map(|value| {
                    #[cfg(test)]
                    RUBY_PROPERTY_LANGUAGE_BYTES
                        .set(RUBY_PROPERTY_LANGUAGE_BYTES.get() + value.len());
                    Self::Language(value)
                })
                .unwrap_or(Self::Raw)
        } else if is_word_element(name, b"dirty", prefixes) {
            Self::Dirty(parse_word_toggle(element, prefixes)?)
        } else {
            Self::Raw
        })
    }
}

/// Read a `w:val` half-point attribute, leaving the slot empty when the
/// required attribute is absent or is not an unsigned integer.
fn half_point_value(element: &BytesStart<'_>, prefixes: &[String]) -> Result<Option<HalfPoint>> {
    Ok(get_word_val_attr(element, prefixes)?
        .and_then(|value| value.parse().ok())
        .map(HalfPoint))
}

/// Read a `w:hpsRaise/@w:val` signed half-point attribute.
///
/// Accepts both schema-valid `i16` values (`-32768..=32767`) and imported
/// legacy unsigned `u32` counts (`0..=u32::MAX`). Values outside that range or
/// non-integer unit strings stay raw in `raw_xml`.
fn raise_value(element: &BytesStart<'_>, prefixes: &[String]) -> Result<Option<i64>> {
    Ok(get_word_val_attr(element, prefixes)?
        .and_then(|value| value.parse::<i64>().ok())
        .filter(|value| (-32768..=i64::from(u32::MAX)).contains(value)))
}

#[derive(Debug, Clone, Default)]
pub(crate) struct RubyState {
    properties: Option<CT_RubyPr>,
    ruby_text: Vec<CT_R>,
    base_runs: Vec<CT_R>,
    raw_xml: Vec<Vec<u8>>,
}

#[derive(Debug)]
pub(crate) struct RubySourceFact {
    raw: Arc<Vec<u8>>,
    word_prefixes: Vec<String>,
    baseline: Arc<RubyState>,
}

impl RubyState {
    pub(crate) fn collect_held_input<'a>(
        &'a self,
        acquisition: &mut crate::document::HeldModelAcquisition<'a>,
        owner: (u16, usize),
    ) -> Result<()> {
        use crate::document::{HeldModelNode, WordOwner};
        for (index, raw) in self.raw_xml.iter().enumerate() {
            acquisition.raw_slot(owner, 0, index, raw)?;
        }
        for run in self.ruby_text.iter().chain(&self.base_runs) {
            acquisition.enqueue(HeldModelNode::Word(WordOwner::Run(run)))?;
        }
        if let Some(properties) = &self.properties {
            acquisition.enqueue(HeldModelNode::RubyProperties(properties))?;
        }
        Ok(())
    }
}

impl RubySourceFact {
    pub(crate) fn collect_held_input<'a>(
        &'a self,
        acquisition: &mut crate::document::HeldModelAcquisition<'a>,
        owner: (u16, usize),
    ) -> Result<()> {
        use crate::document::HeldModelNode;
        acquisition.context_strings(owner, 0, &self.word_prefixes)?;
        acquisition.enqueue(HeldModelNode::SharedRaw(&self.raw))?;
        acquisition.enqueue(HeldModelNode::RubyState(&self.baseline))
    }
}

/// Outcome of reading a captured `<w:ruby>` element without cloning on fallback.
pub(crate) enum RubyRead {
    Typed(CT_Ruby),
    Raw(Vec<u8>),
}

/// `CT_Ruby` - one phonetic guide owned by a Word run (`w:r/w:ruby`).
#[derive(Debug, Clone)]
#[allow(non_camel_case_types)]
pub struct CT_Ruby {
    state: Arc<RubyState>,
    source_fact: Option<Arc<RubySourceFact>>,
}

impl Default for CT_Ruby {
    fn default() -> Self {
        Self {
            state: Arc::new(RubyState::default()),
            source_fact: None,
        }
    }
}

impl PartialEq for CT_Ruby {
    fn eq(&self, other: &Self) -> bool {
        if Arc::ptr_eq(&self.state, &other.state) {
            return true;
        }
        self.state.properties == other.state.properties
            && self.state.ruby_text == other.state.ruby_text
            && self.state.base_runs == other.state.base_runs
            && self.state.raw_xml == other.state.raw_xml
    }
}

fn ruby_source_matches(ruby: &CT_Ruby, fact: &RubySourceFact) -> bool {
    if Arc::ptr_eq(&ruby.state, &fact.baseline) {
        return true;
    }
    ruby_state_source_eq(&ruby.state, &fact.baseline)
}

fn ruby_state_source_eq(left: &RubyState, right: &RubyState) -> bool {
    if std::ptr::eq(left, right) {
        return true;
    }
    left.properties == right.properties
        && left.raw_xml == right.raw_xml
        && left.ruby_text.len() == right.ruby_text.len()
        && left.base_runs.len() == right.base_runs.len()
        && left
            .ruby_text
            .iter()
            .zip(&right.ruby_text)
            .all(|(l, r)| crate::text::ruby_run_source_state_eq(l, r))
        && left
            .base_runs
            .iter()
            .zip(&right.base_runs)
            .all(|(l, r)| crate::text::ruby_run_source_state_eq(l, r))
}

impl CT_Ruby {
    pub(crate) fn collect_held_input<'a>(
        &'a self,
        acquisition: &mut crate::document::HeldModelAcquisition<'a>,
    ) -> Result<()> {
        use crate::document::HeldModelNode;
        acquisition.enqueue(HeldModelNode::RubyState(&self.state))?;
        if let Some(source) = &self.source_fact {
            acquisition.enqueue(HeldModelNode::RubySource(source))?;
        }
        Ok(())
    }

    /// Construct a fresh ruby annotation without a retained source baseline.
    #[doc(hidden)]
    pub fn from_parts(
        properties: Option<CT_RubyPr>,
        ruby_text: Vec<CT_R>,
        base_runs: Vec<CT_R>,
    ) -> Self {
        Self {
            state: Arc::new(RubyState {
                properties,
                ruby_text,
                base_runs,
                raw_xml: Vec::new(),
            }),
            source_fact: None,
        }
    }

    /// Iteratively extract uniquely owned child runs when discarding a checked
    /// candidate so deeply nested ruby trees never recurse on `Drop`.
    pub(crate) fn into_discard_runs(mut self) -> Vec<CT_R> {
        let mut runs = Vec::new();
        if let Ok(state) = Arc::try_unwrap(self.state) {
            runs.extend(state.ruby_text);
            runs.extend(state.base_runs);
        }
        if let Some(fact) = self.source_fact.take()
            && let Ok(fact) = Arc::try_unwrap(fact)
            && let Ok(baseline) = Arc::try_unwrap(fact.baseline)
        {
            runs.extend(baseline.ruby_text);
            runs.extend(baseline.base_runs);
        }
        runs
    }

    /// Borrow the phonetic geometry (`w:rubyPr`), if present.
    pub fn properties(&self) -> Option<&CT_RubyPr> {
        self.state.properties.as_ref()
    }

    /// Borrow the phonetic annotation runs (`w:rt`).
    pub fn ruby_text(&self) -> &[CT_R] {
        &self.state.ruby_text
    }

    /// Borrow the base text runs (`w:rubyBase`).
    pub fn base_runs(&self) -> &[CT_R] {
        &self.state.base_runs
    }

    /// Borrow unmodelled `w:ruby` children, written after `w:rubyBase`.
    #[doc(hidden)]
    pub fn raw_xml(&self) -> &[Vec<u8>] {
        &self.state.raw_xml
    }

    /// Mutably borrow the phonetic geometry (`w:rubyPr`), detaching COW state.
    pub fn properties_mut(&mut self) -> &mut Option<CT_RubyPr> {
        &mut Arc::make_mut(&mut self.state).properties
    }

    /// Mutably borrow the phonetic annotation runs (`w:rt`), detaching COW state.
    pub fn ruby_text_mut(&mut self) -> &mut Vec<CT_R> {
        &mut Arc::make_mut(&mut self.state).ruby_text
    }

    /// Mutably borrow the base text runs (`w:rubyBase`), detaching COW state.
    pub fn base_runs_mut(&mut self) -> &mut Vec<CT_R> {
        &mut Arc::make_mut(&mut self.state).base_runs
    }

    /// Mutably borrow unmodelled `w:ruby` children, detaching COW state.
    #[doc(hidden)]
    pub fn raw_xml_mut(&mut self) -> &mut Vec<Vec<u8>> {
        &mut Arc::make_mut(&mut self.state).raw_xml
    }

    /// Report whether this ruby matches its retained imported source baseline.
    pub(crate) fn is_unchanged_imported(&self) -> bool {
        self.source_fact
            .as_deref()
            .is_some_and(|fact| ruby_source_matches(self, fact))
    }

    /// Report whether staged publication needs to fill missing required
    /// properties on this ruby.
    pub fn needs_property_completion(&self) -> bool {
        if self.is_unchanged_imported() {
            return false;
        }
        !self
            .state
            .properties
            .as_ref()
            .is_some_and(CT_RubyPr::has_required_fields)
    }

    /// Exact source-state equality used by the replay comparator, distinct from
    /// semantic [`PartialEq`].
    pub(crate) fn source_state_eq(&self, other: &Self) -> bool {
        let same_fact = match (&self.source_fact, &other.source_fact) {
            (None, None) => true,
            (Some(l), Some(r)) => {
                Arc::ptr_eq(l, r)
                    || (l.raw == r.raw
                        && l.word_prefixes == r.word_prefixes
                        && ruby_state_source_eq(&l.baseline, &r.baseline))
            }
            _ => false,
        };
        same_fact
            && (Arc::ptr_eq(&self.state, &other.state)
                || ruby_state_source_eq(&self.state, &other.state))
    }

    /// Validate that this ruby is ready for checked publication or Field cache
    /// attachment.
    pub(crate) fn validate_for_publication(&self) -> Result<()> {
        self.validate_for_publication_in(None)
    }

    pub(crate) fn validate_for_publication_in(
        &self,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> Result<()> {
        if self.is_unchanged_imported() {
            return Ok(());
        }
        let Some(properties) = self.state.properties.as_ref() else {
            return Err(OxmlError::InvalidValue(
                "w:ruby requires w:rubyPr before publication".into(),
            ));
        };
        properties.validate_for_publication()?;
        validate_ruby_container_runs(&self.state.ruby_text, capture)?;
        validate_ruby_container_runs(&self.state.base_runs, capture)?;
        Ok(())
    }

    /// Parse `w:ruby` from a captured slice (convenience wrapper for tests).
    #[cfg(test)]
    pub(crate) fn from_raw(raw: &[u8], word_prefixes: &[String]) -> Result<Option<Self>> {
        match Self::from_captured_with_texts(raw.to_vec(), word_prefixes, None, None, None)? {
            RubyRead::Typed(ruby) => Ok(Some(ruby)),
            RubyRead::Raw(_) => Ok(None),
        }
    }

    /// Parse `w:ruby` from a single captured byte vector, moving that buffer
    /// into [`RubySourceFact`] on typed success or returning it intact on raw
    /// fallback without re-parsing or cloning.
    pub(crate) fn from_captured_with_texts(
        raw: Vec<u8>,
        word_prefixes: &[String],
        input: Option<&crate::document::WordFieldInput>,
        ruby_facts: Option<&mut crate::text::ParsedWordRubyFacts>,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> Result<RubyRead> {
        let parsed = {
            let mut reader = Reader::from_reader(raw.as_slice());
            reader.config_mut().trim_text(false);
            let cursor = input.map(|input| input.cursor(&raw)).transpose()?;
            let mut properties = None;
            let mut ruby_text = Vec::new();
            let mut base_runs = Vec::new();
            let mut raw_xml = Vec::new();
            let mut rt_facts = Vec::new();
            let mut base_facts = Vec::new();
            let mut seen_base = false;
            let mut active_prefixes = word_prefixes.to_vec();
            let mut buffer = Vec::new();
            let mut depth = 0usize;
            let mut rejected = false;
            loop {
                let event_start = reader.buffer_position();
                match reader.read_event_into(&mut buffer)? {
                    Event::Start(element) => {
                        if depth == 0 {
                            if has_foreign_attributes(&element)? {
                                rejected = true;
                                break;
                            }
                            active_prefixes =
                                word_prefixes_at(&element, &active_prefixes, None)?.into_owned();
                            depth = 1;
                        } else {
                            let prefixes = word_prefixes_at(&element, &active_prefixes, None)?;
                            let name = element.name().as_ref().to_vec();
                            let child = capture_element(&mut reader, &element)?;
                            let local = element.local_name();
                            let action = RubyChildAction::for_names(
                                local.as_ref(),
                                is_word_element(&name, local.as_ref(), &prefixes),
                                false,
                            );
                            if action == RubyChildAction::Properties {
                                let Some(parsed_props) = CT_RubyPr::from_raw(&child, &prefixes)?
                                else {
                                    rejected = true;
                                    break;
                                };
                                properties = Some(parsed_props);
                            } else if action == RubyChildAction::Text {
                                let mapped = cursor.as_ref().and_then(|cursor| {
                                    cursor.field_input(
                                        crate::document::CursorReadPosition::from_slice(&reader),
                                        event_start..reader.buffer_position(),
                                        &child,
                                    )
                                });
                                let mut facts = Vec::new();
                                let Some(runs) = parse_ruby_content(
                                    &child,
                                    &prefixes,
                                    mapped.as_ref(),
                                    ruby_facts.as_ref().map(|_| &mut facts),
                                    capture,
                                )?
                                else {
                                    rejected = true;
                                    break;
                                };
                                rt_facts = facts;
                                ruby_text = runs;
                            } else if action == RubyChildAction::Base {
                                let mapped = cursor.as_ref().and_then(|cursor| {
                                    cursor.field_input(
                                        crate::document::CursorReadPosition::from_slice(&reader),
                                        event_start..reader.buffer_position(),
                                        &child,
                                    )
                                });
                                let mut facts = Vec::new();
                                let Some(runs) = parse_ruby_content(
                                    &child,
                                    &prefixes,
                                    mapped.as_ref(),
                                    ruby_facts.as_ref().map(|_| &mut facts),
                                    capture,
                                )?
                                else {
                                    rejected = true;
                                    break;
                                };
                                base_facts = facts;
                                seen_base = true;
                                base_runs = runs;
                            } else {
                                raw_xml.push(child);
                            }
                        }
                    }
                    Event::Empty(element) => {
                        if depth == 0 {
                            rejected = true;
                            break;
                        }
                        let prefixes = word_prefixes_at(&element, &active_prefixes, None)?;
                        let name = element.name();
                        let local = element.local_name();
                        let action = RubyChildAction::for_names(
                            local.as_ref(),
                            is_word_element(name.as_ref(), local.as_ref(), &prefixes),
                            true,
                        );
                        if action == RubyChildAction::Properties {
                            properties = Some(CT_RubyPr::default());
                        } else if action == RubyChildAction::Reject {
                            rejected = true;
                            break;
                        } else {
                            raw_xml.push(capture_empty_element(&element)?);
                        }
                    }
                    event if depth == 1 && rejects_direct_characters(&event) => {
                        rejected = true;
                        break;
                    }
                    Event::End(_) => depth = depth.saturating_sub(1),
                    Event::Eof => break,
                    _ => {}
                }
                buffer.clear();
            }
            if rejected || !seen_base || base_runs.is_empty() {
                None
            } else {
                complete_fragments(&mut raw_xml, &active_prefixes, raw.len())?;
                Some((
                    RubyState {
                        properties,
                        ruby_text,
                        base_runs,
                        raw_xml,
                    },
                    crate::text::ParsedWordRubyFacts {
                        rt_texts: rt_facts,
                        base_texts: base_facts,
                    },
                ))
            }
        };
        let Some((state, parsed_ruby_facts)) = parsed else {
            return Ok(RubyRead::Raw(raw));
        };
        if let Some(output) = ruby_facts {
            *output = parsed_ruby_facts;
        }
        let state = Arc::new(state);
        let fact = Arc::new(RubySourceFact {
            raw: Arc::new(raw),
            word_prefixes: word_prefixes.to_vec(),
            baseline: Arc::clone(&state),
        });
        Ok(RubyRead::Typed(CT_Ruby {
            state,
            source_fact: Some(fact),
        }))
    }

    /// Write `w:ruby` in `xsd:sequence` order (`w:rubyPr`, `w:rt`, `w:rubyBase`)
    /// or replay the exact captured source when unchanged and admitted.
    pub(crate) fn write_xml_role<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        capture: &crate::text::RunCaptureContext<'_>,
    ) -> Result<()> {
        if let Some(fact) = self.source_fact.as_deref()
            && ruby_source_matches(self, fact)
        {
            let destination_storage;
            let destination: &[(&str, &str)] = if role == crate::text::XmlWriteRole::Source {
                source_context.unwrap_or(&[])
            } else {
                destination_storage = [("w", crate::namespace::W_NS)];
                &destination_storage
            };
            let budget = crate::text::retained_owner_work(fact.raw.len(), &fact.word_prefixes, 0)?;
            let plan = crate::text::retained_root_plan(
                &fact.raw,
                &fact.word_prefixes,
                destination,
                budget,
            )?;
            let (produced, prepaid) =
                crate::text::emit_retained_roots_in(&fact.raw, plan, emission)?;
            let _transport = emission
                .filter(|_| prepaid)
                .map(|emission| emission.prepaid_xml_transport(&produced))
                .transpose()?;
            writer.get_mut().write_all(&produced)?;
            return Ok(());
        }

        self.validate_for_publication_in(capture.body)?;

        let mut start = crate::text::FieldXmlStart::new("w:ruby", emission)?;
        let prefix = if role == crate::text::XmlWriteRole::Source {
            start.qualify(&[], role, source_context)?
        } else {
            start.restore_word_binding()?;
            "w".to_owned()
        };
        let _scope = crate::text::emitted_binding_scope(start.element(), false, false)?;
        start.write(writer, false)?;
        let mut context = source_context.unwrap_or(&[]).to_vec();
        context.retain(|(known, _)| *known != prefix);
        context.push((&prefix, crate::namespace::W_NS));
        let child_context =
            (role == crate::text::XmlWriteRole::Source).then_some(context.as_slice());

        if let Some(properties) = &self.state.properties {
            properties.to_xml(writer, role, child_context, emission, capture.body)?;
        }

        crate::text::FieldXmlStart::word(&prefix, "rt", emission)?.write(writer, false)?;
        crate::text::write_ruby_container_runs(
            writer,
            &self.state.ruby_text,
            role,
            child_context,
            emission,
            capture,
        )?;
        if let Some(emission) = emission {
            emission.write_word_end(writer, &prefix, "rt")?;
        } else {
            writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:rt"))))?;
        }

        crate::text::FieldXmlStart::word(&prefix, "rubyBase", emission)?.write(writer, false)?;
        crate::text::write_ruby_container_runs(
            writer,
            &self.state.base_runs,
            role,
            child_context,
            emission,
            capture,
        )?;
        if let Some(emission) = emission {
            emission.write_word_end(writer, &prefix, "rubyBase")?;
        } else {
            writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:rubyBase"))))?;
        }

        for raw in &self.state.raw_xml {
            if role == crate::text::XmlWriteRole::Source {
                let original = ["w".to_owned()];
                let budget = crate::text::retained_owner_work(raw.len(), &original, 0)?;
                let plan = crate::text::retained_root_plan(raw, &original, &context, budget)?;
                let (bytes, prepaid, _) = crate::text::emit_retained_roots_mapped_in(
                    raw,
                    plan,
                    emission,
                    None,
                    capture.body,
                )?;
                let _transport = emission
                    .filter(|_| prepaid)
                    .map(|emission| emission.prepaid_xml_transport(&bytes))
                    .transpose()?;
                writer.get_mut().write_all(&bytes)?;
            } else {
                writer.get_mut().write_all(raw)?;
            }
        }
        if let Some(emission) = emission {
            emission.write_word_end(writer, &prefix, "ruby")?;
        } else {
            writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:ruby"))))?;
        }
        Ok(())
    }
}

fn validate_ruby_container_runs(
    runs: &[CT_R],
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> Result<()> {
    for run in runs {
        for content in &run.content {
            match content {
                RunContent::Text(text) | RunContent::DeletedText(text) => {
                    oxml_core::xml::reject_non_xml_characters("ruby text", &text.text)?;
                }
                RunContent::Ruby(nested) => nested.validate_for_publication_in(capture)?,
                RunContent::Field(field) => {
                    crate::text::validate_ruby_inner_field_in(field, capture)?;
                }
                _ => {}
            }
        }
    }
    Ok(())
}

// Capture completion is independent of current publication globals. Canonical
// Word is the existing consumer contract for these public retained vectors.
fn complete_fragments(
    fragments: &mut [Vec<u8>],
    original: &[String],
    source_bytes: usize,
) -> Result<()> {
    let budget = crate::text::retained_owner_work(source_bytes, original, 0)?;
    let destination = [("w", crate::namespace::W_NS)];
    let mut projected = source_bytes;
    let mut plans = Vec::with_capacity(fragments.len());
    for fragment in fragments.iter() {
        let plan = crate::text::retained_root_plan(fragment, original, &destination, budget)?;
        projected = projected
            .checked_add(plan.added_bytes(fragment))
            .filter(|bytes| *bytes <= budget)
            .ok_or_else(|| {
                OxmlError::InvalidValue(
                    "Ruby namespace completion exceeds affected-source work budget".into(),
                )
            })?;
        plans.push(plan);
    }
    for (fragment, plan) in fragments.iter_mut().zip(plans) {
        if plan.added_bytes(fragment) != 0 {
            *fragment = crate::text::emit_retained_roots(fragment, plan)?.into_owned();
        }
    }
    Ok(())
}

fn parse_ruby_content(
    raw: &[u8],
    word_prefixes: &[String],
    input: Option<&crate::document::WordFieldInput>,
    text_facts: Option<&mut crate::text::WordParagraphTextFacts>,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> Result<Option<Vec<CT_R>>> {
    let mut reader = Reader::from_reader(raw);
    reader.config_mut().trim_text(false);
    let cursor = input.map(|input| input.cursor(raw)).transpose()?;
    let mut facts = Vec::new();
    let mut runs = Vec::new();
    let mut run_sources = Vec::new();
    let mut word_prefixes = word_prefixes.to_vec();
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    loop {
        let event_start = reader.buffer_position();
        match reader.read_event_into(&mut buffer)? {
            Event::Start(element) => {
                if depth == 0 {
                    if has_foreign_attributes(&element)? {
                        return Ok(None);
                    }
                    word_prefixes = word_prefixes_at(&element, &word_prefixes, None)?.into_owned();
                    depth = 1;
                } else {
                    let prefixes = word_prefixes_at(&element, &word_prefixes, None)?;
                    if RubyContentAction::for_names(
                        element.local_name().as_ref(),
                        is_word_element(element.name().as_ref(), b"r", &prefixes),
                    ) == RubyContentAction::Reject
                    {
                        return Ok(None);
                    }
                    let child = capture_element(&mut reader, &element)?;
                    let mapped = cursor.as_ref().and_then(|cursor| {
                        cursor.field_input(
                            crate::document::CursorReadPosition::from_slice(&reader),
                            event_start..reader.buffer_position(),
                            &child,
                        )
                    });
                    let mut parsed_texts = Vec::new();
                    runs.push(crate::text::parse_run_raw_with_observation(
                        &child,
                        &prefixes,
                        text_facts.as_ref().map(|_| &mut parsed_texts),
                        mapped.as_ref(),
                        None,
                        capture,
                        None,
                    )?);
                    if text_facts.is_some() {
                        facts.push(
                            cursor
                                .as_ref()
                                .and_then(|cursor| {
                                    cursor.captured_map(
                                        crate::document::CursorReadPosition::from_slice(&reader),
                                        event_start..reader.buffer_position(),
                                        &child,
                                    )
                                })
                                .map(|source_map| crate::text::ParsedWordRunTexts {
                                    source: 0..child.len(),
                                    source_map: Some(source_map),
                                    texts: parsed_texts,
                                }),
                        );
                    }
                    run_sources.push(Some(child));
                }
            }
            Event::Empty(element) => {
                if depth == 0 {
                    return Ok(None);
                }
                let prefixes = word_prefixes_at(&element, &word_prefixes, None)?;
                if RubyContentAction::for_names(
                    element.local_name().as_ref(),
                    is_word_element(element.name().as_ref(), b"r", &prefixes),
                ) == RubyContentAction::Reject
                {
                    return Ok(None);
                }
                let child = capture_empty_element(&element)?;
                runs.push(CT_R::from_empty_root(&element, &prefixes)?);
                if text_facts.is_some() {
                    facts.push(None);
                }
                run_sources.push(Some(child));
            }
            event if depth == 1 && rejects_direct_characters(&event) => return Ok(None),
            Event::End(_) => depth = depth.saturating_sub(1),
            Event::Eof => break,
            _ => {}
        }
        buffer.clear();
    }
    let has_fld_char = run_sources
        .iter()
        .flatten()
        .any(|bytes| bytes.windows(7).any(|w| w == b"fldChar"));
    if has_fld_char {
        crate::text::project_ruby_complex_fields(
            &mut runs,
            &mut run_sources,
            &word_prefixes,
            if text_facts.is_some() {
                Some(&mut facts)
            } else {
                None
            },
            capture,
        )?;
    }
    if let Some(output) = text_facts {
        *output = facts;
    }
    Ok(Some(runs))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::namespace::W_NS;

    fn parse(inner: &str) -> Option<CT_Ruby> {
        let source = format!(r#"<w:ruby xmlns:w="{W_NS}">{inner}</w:ruby>"#);
        CT_Ruby::from_raw(source.as_bytes(), &["w".to_owned()]).unwrap()
    }

    #[test]
    fn a_full_ruby_parses_its_properties_its_phonetic_runs_and_its_base_runs() {
        let ruby = parse(concat!(
            r#"<w:rubyPr><w:rubyAlign w:val="distributeSpace"/><w:hps w:val="10"/>"#,
            r#"<w:hpsRaise w:val="22"/><w:hpsBaseText w:val="21"/><w:lid w:val="ja-JP"/>"#,
            r#"<w:dirty w:val="false"/></w:rubyPr>"#,
            r#"<w:rt><w:r><w:t>かんじ</w:t></w:r></w:rt>"#,
            r#"<w:rubyBase><w:r><w:t>漢字</w:t></w:r></w:rubyBase>"#,
        ))
        .expect("a well formed ruby is modelled");
        let properties = ruby.properties().expect("w:rubyPr is modelled");
        assert_eq!(properties.align, Some(ST_RubyAlign::DistributeSpace));
        assert_eq!(properties.hps, Some(HalfPoint(10)));
        assert_eq!(properties.hps_raise, Some(22));
        assert_eq!(properties.hps_base_text, Some(HalfPoint(21)));
        assert_eq!(properties.language.as_deref(), Some("ja-JP"));
        assert_eq!(properties.dirty, Some(false));
        assert_eq!(ruby.ruby_text().len(), 1);
        assert_eq!(ruby.ruby_text()[0].text(), "かんじ");
        assert_eq!(ruby.base_runs().len(), 1);
        assert_eq!(ruby.base_runs()[0].text(), "漢字");
        assert!(ruby.is_unchanged_imported());
    }

    #[test]
    fn signed_and_legacy_raise_values_parse_into_i64() {
        let negative = parse(concat!(
            r#"<w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/>"#,
            r#"<w:hpsRaise w:val="-12"/><w:hpsBaseText w:val="22"/><w:lid w:val="ja-JP"/></w:rubyPr>"#,
            r#"<w:rt><w:r><w:t>よみ</w:t></w:r></w:rt>"#,
            r#"<w:rubyBase><w:r><w:t>読</w:t></w:r></w:rubyBase>"#,
        ))
        .expect("negative signed raise parses typed");
        assert_eq!(negative.properties().unwrap().hps_raise, Some(-12));
        assert!(negative.validate_for_publication().is_ok());

        let legacy = parse(concat!(
            r#"<w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/>"#,
            r#"<w:hpsRaise w:val="40000"/><w:hpsBaseText w:val="22"/><w:lid w:val="ja-JP"/></w:rubyPr>"#,
            r#"<w:rt><w:r><w:t>よみ</w:t></w:r></w:rt>"#,
            r#"<w:rubyBase><w:r><w:t>読</w:t></w:r></w:rubyBase>"#,
        ))
        .expect("legacy unsigned raise above i16 max parses typed");
        assert_eq!(legacy.properties().unwrap().hps_raise, Some(40000));
        assert!(legacy.is_unchanged_imported());
        assert!(legacy.validate_for_publication().is_ok());

        let mut edited = legacy.clone();
        edited.properties_mut().as_mut().unwrap().align = Some(ST_RubyAlign::Left);
        assert!(!edited.is_unchanged_imported());
        assert!(edited.validate_for_publication().is_err());
    }

    #[test]
    fn cow_detach_and_away_back_restoration_preserve_exact_source_match() {
        let mut ruby = parse(concat!(
            r#"<w:rubyPr><w:hps w:val="10"/></w:rubyPr>"#,
            r#"<w:rt><w:r><w:t>よみ</w:t></w:r></w:rt>"#,
            r#"<w:rubyBase><w:r><w:t>読</w:t></w:r></w:rubyBase>"#,
        ))
        .expect("partial legacy ruby parses typed");
        let cloned = ruby.clone();
        assert!(Arc::ptr_eq(&ruby.state, &cloned.state));
        assert!(ruby.is_unchanged_imported());

        // Detach and mutate away.
        ruby.properties_mut().as_mut().unwrap().hps = Some(HalfPoint(14));
        assert!(!Arc::ptr_eq(&ruby.state, &cloned.state));
        assert!(!ruby.is_unchanged_imported());

        // Restore exact baseline value: matches baseline again without re-sharing Arc.
        ruby.properties_mut().as_mut().unwrap().hps = Some(HalfPoint(10));
        assert!(ruby.is_unchanged_imported());
        assert_eq!(ruby, cloned);
    }

    #[test]
    fn a_prefix_aliased_ruby_reads_through_its_own_alias() {
        let source = format!(
            concat!(
                r#"<q:ruby xmlns:q="{ns}"><q:rt><q:r><q:t>よみ</q:t></q:r></q:rt>"#,
                r#"<q:rubyBase><q:r><q:t>読</q:t></q:r></q:rubyBase></q:ruby>"#,
            ),
            ns = W_NS
        );
        let ruby = CT_Ruby::from_raw(source.as_bytes(), &[])
            .unwrap()
            .expect("an aliased ruby is modelled");
        assert_eq!(ruby.ruby_text()[0].text(), "よみ");
        assert_eq!(ruby.base_runs()[0].text(), "読");
    }

    #[test]
    fn a_ruby_without_a_base_line_is_not_modelled() {
        assert!(parse(r#"<w:rt><w:r><w:t>よみ</w:t></w:r></w:rt>"#).is_none());
        assert!(parse(r#"<w:rt><w:r><w:t>よみ</w:t></w:r></w:rt><w:rubyBase/>"#).is_none());
    }

    #[test]
    fn a_ruby_content_child_that_is_not_a_run_is_not_modelled() {
        assert!(
            parse(concat!(
                r#"<w:rt><w:r><w:t>よみ</w:t></w:r></w:rt>"#,
                r#"<w:rubyBase><w:sdt><w:sdtContent/></w:sdt></w:rubyBase>"#,
            ))
            .is_none()
        );
    }

    /// A `w:rubyPr` child without its required `w:val` names no value, so it
    /// is kept verbatim rather than normalised into an empty modelled slot.
    #[test]
    fn a_ruby_property_child_without_its_required_value_stays_raw() {
        let ruby = parse(concat!(
            r#"<w:rubyPr><w:hps/><w:rubyAlign/></w:rubyPr>"#,
            r#"<w:rt><w:r><w:t>よみ</w:t></w:r></w:rt>"#,
            r#"<w:rubyBase><w:r><w:t>読</w:t></w:r></w:rubyBase>"#,
        ))
        .expect("a valueless property child does not reject the ruby");
        let properties = ruby.properties().expect("w:rubyPr is modelled");
        assert_eq!(properties.hps, None);
        assert_eq!(properties.align, None);
        assert_eq!(properties.raw_xml.len(), 2);
    }

    #[test]
    fn unmodelled_ruby_property_children_are_retained_and_written_back() {
        let ruby = parse(concat!(
            r#"<w:rubyPr><w:hps w:val="10"/><w:producerOnly w:val="1"/></w:rubyPr>"#,
            r#"<w:rt><w:r><w:t>よみ</w:t></w:r></w:rt>"#,
            r#"<w:rubyBase><w:r><w:t>読</w:t></w:r></w:rubyBase>"#,
        ))
        .expect("an unmodelled property child does not reject the ruby");
        let properties = ruby.properties().expect("w:rubyPr is modelled");
        assert_eq!(properties.raw_xml.len(), 1);

        let mut output = Vec::new();
        properties
            .to_xml(
                &mut Writer::new(&mut output),
                crate::text::XmlWriteRole::Publication,
                None,
                None,
                None,
            )
            .unwrap();
        let output = String::from_utf8(output).unwrap();
        assert!(
            output.contains(r#"<w:producerOnly w:val="1"/>"#),
            "{output}"
        );
        assert!(output.contains(r#"<w:hps w:val="10"/>"#), "{output}");
    }

    #[test]
    fn fx358_cow_sharing_signed_and_legacy_raise_and_validation_contracts() {
        // 1. Imported ruby shares COW state across clones and ignores source_fact in PartialEq.
        let imported = parse(concat!(
            r#"<w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/>"#,
            r#"<w:hpsRaise w:val="-14"/><w:hpsBaseText w:val="22"/><w:lid w:val="ja-JP"/></w:rubyPr>"#,
            r#"<w:rt><w:r><w:t>とうきょう</w:t></w:r></w:rt>"#,
            r#"<w:rubyBase><w:r><w:t>東京</w:t></w:r></w:rubyBase>"#,
        ))
        .expect("signed negative hpsRaise parses");
        assert_eq!(imported.properties().unwrap().hps_raise, Some(-14));
        assert!(imported.is_unchanged_imported());
        assert!(!imported.needs_property_completion());

        let cloned = imported.clone();
        assert!(Arc::ptr_eq(&imported.state, &cloned.state));
        assert_eq!(imported, cloned);

        // Fresh ruby with identical fields compares equal even without source_fact.
        let fresh = CT_Ruby::from_parts(
            imported.properties().cloned(),
            imported.ruby_text().to_vec(),
            imported.base_runs().to_vec(),
        );
        assert_eq!(imported, fresh);
        assert!(!fresh.is_unchanged_imported());
        assert!(!fresh.needs_property_completion());

        // Mutating away and back detaches COW but retains source_state_eq.
        let mut edited = imported.clone();
        edited.properties_mut().as_mut().unwrap().hps_raise = Some(-10);
        assert!(!Arc::ptr_eq(&imported.state, &edited.state));
        assert!(!edited.is_unchanged_imported());
        edited.properties_mut().as_mut().unwrap().hps_raise = Some(-14);
        assert!(edited.is_unchanged_imported());

        // 2. Legacy unsigned hpsRaise > 32767 is readable and preserved on no-op,
        //    but rejected after a material edit until reassigned within i16.
        let legacy = parse(concat!(
            r#"<w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/>"#,
            r#"<w:hpsRaise w:val="40000"/><w:hpsBaseText w:val="22"/><w:lid w:val="ja-JP"/></w:rubyPr>"#,
            r#"<w:rt><w:r><w:t>よみ</w:t></w:r></w:rt>"#,
            r#"<w:rubyBase><w:r><w:t>読</w:t></w:r></w:rubyBase>"#,
        ))
        .expect("legacy unsigned hpsRaise > 32767 parses");
        assert_eq!(legacy.properties().unwrap().hps_raise, Some(40000));
        assert!(legacy.validate_for_publication().is_ok());

        let mut legacy_edited = legacy.clone();
        legacy_edited.properties_mut().as_mut().unwrap().align = Some(ST_RubyAlign::Left);
        assert!(
            legacy_edited.validate_for_publication().is_err(),
            "materially edited ruby with hpsRaise > 32767 must fail validation"
        );
        legacy_edited.properties_mut().as_mut().unwrap().hps_raise = Some(32767);
        assert!(legacy_edited.validate_for_publication().is_ok());

        // 3. Fresh incomplete or out-of-domain ruby fails publication validation.
        let incomplete = CT_Ruby::from_parts(None, vec![CT_R::new("rt")], vec![CT_R::new("base")]);
        assert!(incomplete.needs_property_completion());
        assert!(incomplete.validate_for_publication().is_err());

        let bad_lang = CT_Ruby::from_parts(
            Some(CT_RubyPr {
                align: Some(ST_RubyAlign::Center),
                hps: Some(HalfPoint(10)),
                hps_raise: Some(20),
                hps_base_text: Some(HalfPoint(22)),
                language: Some("x".repeat(85)),
                dirty: None,
                raw_xml: Vec::new(),
            }),
            vec![CT_R::new("rt")],
            vec![CT_R::new("base")],
        );
        assert!(bad_lang.validate_for_publication().is_err());

        // 4. Authored inner simple field inside rt or rubyBase is refused,
        //    while a complete complex inner field is accepted.
        let simple_field = crate::text::Field::from_instruction(
            crate::text::FieldInstruction::new("PAGE", Vec::new(), Vec::new()).unwrap(),
            crate::text::FieldForm::Simple,
            vec![CT_R::new("1")],
        )
        .unwrap();
        let mut simple_run = CT_R::new("");
        simple_run.content = vec![crate::text::RunContent::Field(simple_field)];
        let bad_inner_simple = CT_Ruby::from_parts(
            fresh.properties().cloned(),
            vec![CT_R::new("rt")],
            vec![simple_run],
        );
        assert!(bad_inner_simple.validate_for_publication().is_err());

        let complex_field = crate::text::Field::from_instruction(
            crate::text::FieldInstruction::new("PAGE", Vec::new(), Vec::new()).unwrap(),
            crate::text::FieldForm::Complex,
            vec![CT_R::new("1")],
        )
        .unwrap();
        let mut complex_run = CT_R::new("");
        complex_run.content = vec![crate::text::RunContent::Field(complex_field)];
        let good_inner_complex = CT_Ruby::from_parts(
            fresh.properties().cloned(),
            vec![CT_R::new("rt")],
            vec![complex_run],
        );
        assert!(good_inner_complex.validate_for_publication().is_ok());

        // 5. Context-free Field::from_instruction refuses incomplete ruby in cached runs.
        let mut incomplete_run = CT_R::new("");
        incomplete_run.content = vec![crate::text::RunContent::Ruby(incomplete)];
        assert!(
            crate::text::Field::from_instruction(
                crate::text::FieldInstruction::new("REF", Vec::new(), Vec::new()).unwrap(),
                crate::text::FieldForm::Complex,
                vec![incomplete_run],
            )
            .is_err()
        );

        // 6. Ordered complex field scalar override retires whole RunContent::Ruby
        //    (base + annotation), and refuses when a locked descendant field lives in rt/rubyBase.
        let ordered_xml = format!(
            concat!(
                r#"<w:p xmlns:w="{W_NS}">"#,
                r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
                r#"<w:r><w:instrText xml:space="preserve"> REF target </w:instrText></w:r>"#,
                r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
                r#"<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/><w:hpsRaise w:val="22"/><w:hpsBaseText w:val="22"/><w:lid w:val="ja-JP"/></w:rubyPr>"#,
                r#"<w:rt><w:r><w:t>よみ</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>漢字</w:t></w:r></w:rubyBase></w:ruby></w:r>"#,
                r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
                r#"</w:p>"#,
            ),
            W_NS = W_NS
        );
        let mut ordered_p = crate::text::CT_P::from_xml_fragment(ordered_xml.as_bytes()).unwrap();
        let crate::text::RunContent::Field(field) = &mut ordered_p.runs[0].content[0] else {
            panic!("expected complex field");
        };
        assert_eq!(field.cached_result, "漢字");
        field.cached_result = "PLAIN".to_owned();
        field.normalize_cached_result_owner().unwrap();
        let mut out = Vec::new();
        ordered_p
            .to_xml(&mut quick_xml::Writer::new(&mut out))
            .unwrap();
        let out_str = String::from_utf8(out).unwrap();
        assert!(
            out_str.contains("PLAIN"),
            "scalar override written: {out_str}"
        );
        assert!(
            !out_str.contains("<w:ruby") && !out_str.contains("よみ"),
            "whole ruby including annotation must retire on scalar override: {out_str}"
        );

        let locked_desc_xml = format!(
            concat!(
                r#"<w:p xmlns:w="{W_NS}">"#,
                r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
                r#"<w:r><w:instrText xml:space="preserve"> REF target </w:instrText></w:r>"#,
                r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
                r#"<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/><w:hpsRaise w:val="22"/><w:hpsBaseText w:val="22"/><w:lid w:val="ja-JP"/></w:rubyPr>"#,
                r#"<w:rt><w:r><w:t>よみ</w:t></w:r></w:rt>"#,
                r#"<w:rubyBase><w:r><w:fldChar w:fldCharType="begin" w:fldLock="true"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:rubyBase></w:ruby></w:r>"#,
                r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
                r#"</w:p>"#,
            ),
            W_NS = W_NS
        );
        let mut locked_p =
            crate::text::CT_P::from_xml_fragment(locked_desc_xml.as_bytes()).unwrap();
        let crate::text::RunContent::Field(locked_field) = &mut locked_p.runs[0].content[0] else {
            panic!("expected complex field with locked ruby descendant");
        };
        locked_field.cached_result = "OVERRIDE".to_owned();
        assert!(
            locked_field.normalize_cached_result_owner().is_err(),
            "scalar override retiring ruby with locked descendant field must refuse"
        );
    }
}
