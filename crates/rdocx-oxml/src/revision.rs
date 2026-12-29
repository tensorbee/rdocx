//! Tracked revision metadata and read-only content projections.

use std::sync::Arc;

use quick_xml::events::Event;
use quick_xml::{Reader, XmlVersion};

use crate::content_control::{CT_Sdt, SdtContent};
use crate::document::{BodyContent, CT_Document, CT_SectPr};
use crate::numbering::{parse_scoped_ppr, parse_scoped_rpr, word_prefixes_at};
use crate::properties::{CT_PPr, CT_RPr, is_word_attribute, is_word_element};
use crate::raw_xml::capture_empty_element;
use crate::table::{CT_Row, CT_Tbl, CT_TblPr, CT_Tc, CellContent};
use crate::text::{AcceptedRunPath, AcceptedRunPathSegment, CT_P, CT_R, hyperlink_revision_index};

const MAX_REVISION_NESTING_DEPTH: usize = 32;

/// Physical legacy read facts captured by the one canonical paragraph parser.
/// These are operation-local, before complex fields regroup physical runs.
#[derive(Default)]
pub(crate) struct RevisionSourceFacts {
    pub(crate) runs: Vec<CT_R>,
    pub(crate) revisions: Vec<(usize, CT_Revision)>,
    pub(crate) simple_fields_deferred: bool,
    copy_nodes_bound: usize,
    copy_bytes_bound: usize,
    copy_nodes: usize,
    copy_bytes: usize,
}

impl RevisionSourceFacts {
    fn with_copy_bound(bound: (usize, usize)) -> Self {
        Self {
            copy_nodes_bound: bound.0,
            copy_bytes_bound: bound.1,
            ..Self::default()
        }
    }

    fn charge(&mut self, nodes: usize, bytes: usize) -> crate::Result<()> {
        #[cfg(test)]
        let (node_increment, byte_increment) = (nodes, bytes);
        let nodes = self.copy_nodes.checked_add(nodes).ok_or_else(|| {
            crate::OxmlError::InvalidValue("secondary source-copy visit overflow".into())
        })?;
        let bytes = self.copy_bytes.checked_add(bytes).ok_or_else(|| {
            crate::OxmlError::InvalidValue("secondary source-copy byte overflow".into())
        })?;
        if nodes > self.copy_nodes_bound || bytes > self.copy_bytes_bound {
            return Err(crate::OxmlError::InvalidValue(
                "secondary source-copy work exceeds its admitted source ancestry".into(),
            ));
        }
        self.copy_nodes = nodes;
        self.copy_bytes = bytes;
        #[cfg(test)]
        {
            ORDERED_DIAGNOSTIC_SECONDARY_COPY_NODES.set(
                ORDERED_DIAGNOSTIC_SECONDARY_COPY_NODES
                    .get()
                    .checked_add(node_increment)
                    .expect("secondary copy counter overflow"),
            );
            ORDERED_DIAGNOSTIC_SECONDARY_CHARGED_SOURCE_BYTES.set(
                ORDERED_DIAGNOSTIC_SECONDARY_CHARGED_SOURCE_BYTES
                    .get()
                    .checked_add(byte_increment)
                    .expect("secondary copy counter overflow"),
            );
        }
        Ok(())
    }

    pub(crate) fn push_run(&mut self, run: &CT_R, source: &[u8]) -> crate::Result<()> {
        self.charge(1, source.len())?;
        self.runs.push(run.clone());
        Ok(())
    }

    pub(crate) fn push_revision(&mut self, revision: &CT_Revision) -> crate::Result<()> {
        let mut reader = Reader::from_reader(revision.raw_xml.as_slice());
        let root = match reader.read_event()? {
            Event::Start(root) | Event::Empty(root) => root,
            _ => return Ok(()),
        };
        let prefixes = word_prefixes_at(&root, &revision.parse_word_prefixes, None)?;
        if optional_word_attribute(&root, b"author", &prefixes)?.is_none() {
            return Ok(());
        }
        let mut nodes = 0usize;
        let mut visible_raw_bytes = 0usize;
        let mut pending = vec![revision];
        while let Some(current) = pending.pop() {
            nodes = nodes.checked_add(1).ok_or_else(|| {
                crate::OxmlError::InvalidValue("secondary revision-copy visit overflow".into())
            })?;
            visible_raw_bytes = visible_raw_bytes
                .checked_add(current.raw_xml.len())
                .ok_or_else(|| {
                    crate::OxmlError::InvalidValue("secondary revision-copy byte overflow".into())
                })?;
            if let RevisionContent::Runs(runs) = current.content() {
                nodes = nodes.checked_add(runs.len()).ok_or_else(|| {
                    crate::OxmlError::InvalidValue("secondary run-copy visit overflow".into())
                })?;
                for run in runs {
                    for raw in &run.extra_xml {
                        visible_raw_bytes =
                            visible_raw_bytes.checked_add(raw.len()).ok_or_else(|| {
                                crate::OxmlError::InvalidValue(
                                    "secondary run-copy byte overflow".into(),
                                )
                            })?;
                    }
                    if let Some(properties) = &run.properties {
                        if let Some(change) = &properties.change {
                            visible_raw_bytes = visible_raw_bytes
                                .checked_add(change.raw_xml.len())
                                .ok_or_else(|| {
                                    crate::OxmlError::InvalidValue(
                                        "secondary typed run-property copy byte overflow".into(),
                                    )
                                })?;
                        }
                        for raw in &properties.revision_xml {
                            visible_raw_bytes =
                                visible_raw_bytes.checked_add(raw.len()).ok_or_else(|| {
                                    crate::OxmlError::InvalidValue(
                                        "secondary run-property copy byte overflow".into(),
                                    )
                                })?;
                        }
                    }
                }
            }
            let prior_raw: Vec<&[u8]> = match current.content() {
                RevisionContent::PriorRunProperties(properties) => {
                    properties.revision_xml.iter().map(Vec::as_slice).collect()
                }
                RevisionContent::PriorParagraphProperties(properties) => properties
                    .revision_xml
                    .iter()
                    .chain(&properties.numbering_revision_xml)
                    .map(Vec::as_slice)
                    .chain(
                        properties
                            .num_pr_extra_xml
                            .iter()
                            .map(|(_, _, raw)| raw.as_slice()),
                    )
                    .chain(
                        properties
                            .num_ilvl_raw
                            .iter()
                            .map(|(_, raw, _)| raw.as_slice()),
                    )
                    .chain(
                        properties
                            .num_id_raw
                            .iter()
                            .map(|(_, raw, _)| raw.as_slice()),
                    )
                    .collect(),
                RevisionContent::PriorTableProperties(properties) => properties
                    .revision_xml
                    .iter()
                    .map(Vec::as_slice)
                    .chain(properties.extra_xml.iter().map(|(_, raw)| raw.as_slice()))
                    .collect(),
                RevisionContent::PriorSectionProperties(properties) => {
                    properties.extra_xml.iter().map(Vec::as_slice).collect()
                }
                _ => Vec::new(),
            };
            for raw in prior_raw {
                visible_raw_bytes = visible_raw_bytes.checked_add(raw.len()).ok_or_else(|| {
                    crate::OxmlError::InvalidValue(
                        "secondary prior-property copy byte overflow".into(),
                    )
                })?;
            }
            pending.extend(current.nested_revisions.iter().map(|(_, nested)| nested));
        }
        // The visible retained buffers above are observations of known copies.
        // Source allowance also covers private payloads, never as a measurement.
        let copy_bound = crate::document::admit_word_xml(
            &revision.raw_xml,
            &revision.parse_word_prefixes,
            None,
        )?;
        self.charge(nodes, visible_raw_bytes.max(copy_bound.1))?;
        #[cfg(test)]
        {
            ORDERED_DIAGNOSTIC_SECONDARY_VISIBLE_RAW_BYTES.set(
                ORDERED_DIAGNOSTIC_SECONDARY_VISIBLE_RAW_BYTES
                    .get()
                    .checked_add(visible_raw_bytes)
                    .expect("secondary visible raw byte overflow"),
            );
        }
        let mut legacy = revision.clone();
        legacy.require_author = true;
        self.revisions.push((self.runs.len(), legacy));
        Ok(())
    }

    /// Only a hyperlink subtree that the canonical reader retained opaque.
    /// Its legacy direct runs have not been parsed by the canonical route.
    pub(crate) fn append_opaque_hyperlink(
        &mut self,
        raw: &[u8],
        prefixes: &[String],
    ) -> crate::Result<()> {
        let mut reader = Reader::from_reader(raw);
        let root = match reader.read_event()? {
            Event::Start(root) => root,
            _ => return Ok(()),
        };
        let prefixes = word_prefixes_at(&root, prefixes, None)?;
        parse_run_content_container(
            &mut reader,
            b"hyperlink",
            &prefixes,
            &mut self.runs,
            &mut self.revisions,
            None,
            None,
        )
    }
}

/// The modeled tracked-change element kind.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RevisionKind {
    Insertion,
    Deletion,
    MoveFrom,
    MoveTo,
    RunPropertyChange,
    ParagraphPropertyChange,
    TablePropertyChange,
    SectionPropertyChange,
}

/// Existing substantive body-reader modes. Deletions need the real source
/// ownership probe, never a header-only guess.
#[derive(Clone, Copy, Debug)]
pub(crate) enum RevisionBodyMode {
    Ordered,
    Legacy(RevisionKind),
}

impl RevisionBodyMode {
    pub(crate) fn without_source_probe(kind: RevisionKind) -> Option<Self> {
        match kind {
            RevisionKind::Insertion | RevisionKind::MoveTo => Some(Self::Ordered),
            RevisionKind::Deletion | RevisionKind::MoveFrom => None,
            _ => Some(Self::Legacy(kind)),
        }
    }

    fn selected(kind: RevisionKind, ordered_owner: bool) -> Self {
        Self::without_source_probe(kind).unwrap_or(if ordered_owner {
            Self::Ordered
        } else {
            Self::Legacy(kind)
        })
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum RevisionContentAction {
    Run,
    NestedRevision,
    Hyperlink,
    PriorRunProperties,
    PriorParagraphProperties,
    PriorTableProperties,
    PriorSectionProperties,
    Skip,
}

impl RevisionContentAction {
    pub(crate) fn for_names(
        kind: Option<RevisionKind>,
        local: &[u8],
        word: bool,
        empty: bool,
    ) -> Self {
        if !word {
            return Self::Skip;
        }
        if revision_kind_for_local(local).is_some() {
            return Self::NestedRevision;
        }
        if empty {
            return Self::Skip;
        }
        match local {
            b"r" => Self::Run,
            b"hyperlink" => Self::Hyperlink,
            b"rPr" if kind == Some(RevisionKind::RunPropertyChange) => Self::PriorRunProperties,
            b"pPr" if kind == Some(RevisionKind::ParagraphPropertyChange) => {
                Self::PriorParagraphProperties
            }
            b"tblPr" if kind == Some(RevisionKind::TablePropertyChange) => {
                Self::PriorTableProperties
            }
            b"sectPr" if kind == Some(RevisionKind::SectionPropertyChange) => {
                Self::PriorSectionProperties
            }
            _ => Self::Skip,
        }
    }
}

// Both the actual depth reader and source postorder fact use this exact old
// inclusive constructor boundary. It is a raw-fallback outcome, not a quota.
pub(crate) fn revision_depth_exceeds(depth: usize) -> bool {
    depth > MAX_REVISION_NESTING_DEPTH
}

pub(crate) fn revision_depth_height(parent: bool, child: usize) -> usize {
    (child + usize::from(parent)).min(MAX_REVISION_NESTING_DEPTH + 1)
}

/// The typed content projected from a preserved revision subtree.
#[derive(Debug, Clone, PartialEq)]
pub enum RevisionContent {
    Runs(Vec<CT_R>),
    Marker,
    PriorRunProperties(Box<CT_RPr>),
    PriorParagraphProperties(Box<CT_PPr>),
    PriorTableProperties(Box<CT_TblPr>),
    PriorSectionProperties(Box<CT_SectPr>),
}

/// A tracked revision whose captured subtree remains its serialization source.
#[derive(Debug, Clone)]
#[allow(non_camel_case_types)]
pub struct CT_Revision {
    kind: RevisionKind,
    id: i32,
    author: String,
    timestamp: Option<String>,
    raw_xml: Vec<u8>,
    content: RevisionContent,
    content_paragraph: Option<Arc<CT_P>>,
    nested_revisions: Vec<(usize, CT_Revision)>,
    parse_word_prefixes: Vec<String>,
    require_author: bool,
    accepted_fields_pending: bool,
    accepted_payload_pending: bool,
    semantic_fields_pending: bool,
    read_context: Option<Arc<RevisionReadContext>>,
}

// Numeric facts belong to this successful constructor and its real typed
// clones. The weak operation anchor carries neither Work nor input ownership.
struct RevisionReadContext {
    registry: std::sync::Weak<std::sync::Mutex<crate::text::FieldOriginRegistry>>,
    raw_map: crate::document::WordSourceMap,
    maps: crate::text::WordBlockSourceMaps,
}
impl std::fmt::Debug for RevisionReadContext {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("RevisionReadContext")
            .field("raw_len", &self.raw_map.len())
            .finish_non_exhaustive()
    }
}

#[cfg(test)]
thread_local! {
    static F366_PARAGRAPH_OPERAND_PAIRS: std::cell::RefCell<Option<Vec<(usize, usize)>>> = const { std::cell::RefCell::new(None) };
}

#[cfg(test)]
fn f366_record_paragraph_operand(left: &Option<Arc<CT_P>>, right: &Option<Arc<CT_P>>) {
    if let (Some(left), Some(right)) = (left, right) {
        F366_PARAGRAPH_OPERAND_PAIRS.with(|state| {
            if let Some(pairs) = state.borrow_mut().as_mut() {
                pairs.push((Arc::as_ptr(left) as usize, Arc::as_ptr(right) as usize));
            }
        });
    }
}

// Completed results belong only to one immutable recursive revision comparison.
#[derive(Default)]
struct RevisionComparisonContext {
    depth: std::cell::Cell<usize>,
    bypass: std::cell::Cell<usize>,
    completed: std::cell::RefCell<std::collections::HashMap<(usize, usize), bool>>,
}

thread_local! {
    static REVISION_COMPARISON_CONTEXT: RevisionComparisonContext = RevisionComparisonContext::default();
}

struct RevisionComparisonScope {
    active: bool,
}

impl RevisionComparisonScope {
    fn enter() -> Self {
        let active = REVISION_COMPARISON_CONTEXT
            .try_with(|context| {
                if context.bypass.get() != 0 {
                    context.bypass.set(context.bypass.get().saturating_add(1));
                    return false;
                }
                let Ok(mut completed) = context.completed.try_borrow_mut() else {
                    context.bypass.set(1);
                    return false;
                };
                let Some(depth) = context.depth.get().checked_add(1) else {
                    context.bypass.set(1);
                    return false;
                };
                if context.depth.get() == 0 {
                    *completed = std::collections::HashMap::new();
                }
                context.depth.set(depth);
                true
            })
            .unwrap_or(false);
        Self { active }
    }

    fn paragraphs_equal(&self, left: &Option<Arc<CT_P>>, right: &Option<Arc<CT_P>>) -> bool {
        let (Some(left_paragraph), Some(right_paragraph)) = (left, right) else {
            return !(left != right);
        };
        if !self.active {
            #[cfg(test)]
            revision_comparison_test_full();
            #[cfg(test)]
            f366_record_paragraph_operand(left, right);
            return !(left != right);
        }
        let pair = (
            Arc::as_ptr(left_paragraph) as usize,
            Arc::as_ptr(right_paragraph) as usize,
        );
        let prior = REVISION_COMPARISON_CONTEXT
            .try_with(|context| {
                context
                    .completed
                    .try_borrow()
                    .map(|completed| completed.get(&pair).copied())
                    .map_err(|_| ())
            })
            .unwrap_or(Err(()));
        match prior {
            Ok(Some(result)) => {
                #[cfg(test)]
                REVISION_COMPARISON_TEST.with(|state| state.borrow_mut().hits += 1);
                return result;
            }
            Err(()) => {
                #[cfg(test)]
                revision_comparison_test_full();
                #[cfg(test)]
                f366_record_paragraph_operand(left, right);
                return !(left != right);
            }
            Ok(None) => {}
        }
        #[cfg(test)]
        revision_comparison_test_full();
        #[cfg(test)]
        f366_record_paragraph_operand(left, right);
        let result = !(left != right);
        let _ = REVISION_COMPARISON_CONTEXT.try_with(|context| {
            let Ok(mut completed) = context.completed.try_borrow_mut() else {
                return;
            };
            #[cfg(not(test))]
            let additional = 1;
            #[cfg(test)]
            let additional =
                REVISION_COMPARISON_NEXT_RESERVE.with(|value| value.take().unwrap_or(1));
            if completed.try_reserve(additional).is_err() {
                #[cfg(test)]
                REVISION_COMPARISON_TEST.with(|state| state.borrow_mut().reserve_failures += 1);
                return;
            }
            completed.insert(pair, result);
            #[cfg(test)]
            REVISION_COMPARISON_TEST.with(|state| {
                let mut state = state.borrow_mut();
                state.maximum_keys = state.maximum_keys.max(completed.len());
            });
        });
        result
    }
}

impl Drop for RevisionComparisonScope {
    fn drop(&mut self) {
        let _ = REVISION_COMPARISON_CONTEXT.try_with(|context| {
            if self.active {
                let depth = context.depth.get().saturating_sub(1);
                context.depth.set(depth);
                if depth == 0 {
                    // Private code never lends this metadata borrow to equality.
                    if let Ok(mut completed) = context.completed.try_borrow_mut() {
                        *completed = std::collections::HashMap::new();
                    }
                }
            } else {
                context.bypass.set(context.bypass.get().saturating_sub(1));
            }
        });
    }
}

#[cfg(test)]
#[derive(Default, Clone, Copy)]
struct RevisionComparisonTestObservation {
    full: usize,
    hits: usize,
    maximum_keys: usize,
    reserve_failures: usize,
}
#[cfg(test)]
thread_local! {
    static REVISION_COMPARISON_TEST: std::cell::RefCell<RevisionComparisonTestObservation> = std::cell::RefCell::new(RevisionComparisonTestObservation::default());
    static REVISION_COMPARISON_NEXT_RESERVE: std::cell::Cell<Option<usize>> = const { std::cell::Cell::new(None) };
}
#[cfg(test)]
fn revision_comparison_test_full() {
    REVISION_COMPARISON_TEST.with(|state| state.borrow_mut().full += 1);
}

impl PartialEq for CT_Revision {
    fn eq(&self, other: &Self) -> bool {
        let comparison = RevisionComparisonScope::enter();
        if self.kind != other.kind
            || self.id != other.id
            || self.author != other.author
            || self.timestamp != other.timestamp
            || self.raw_xml != other.raw_xml
            || self.content != other.content
            || !comparison.paragraphs_equal(&self.content_paragraph, &other.content_paragraph)
            || self.nested_revisions != other.nested_revisions
            || self.require_author != other.require_author
        {
            return false;
        }
        // Context enumeration order is parser bookkeeping, not revision identity.
        // Keep complete entries and multiplicity without changing parser inputs.
        let mut left = self.parse_word_prefixes.iter().collect::<Vec<_>>();
        let mut right = other.parse_word_prefixes.iter().collect::<Vec<_>>();
        left.sort_unstable();
        right.sort_unstable();
        left == right
    }
}

#[cfg(test)]
thread_local! {
    pub(crate) static ORDERED_DIAGNOSTIC_REVISION_PARSE_CALLS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static ORDERED_DIAGNOSTIC_REVISION_PARSE_BYTES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static ORDERED_DIAGNOSTIC_SECONDARY_COPY_NODES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static ORDERED_DIAGNOSTIC_SECONDARY_CHARGED_SOURCE_BYTES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static ORDERED_DIAGNOSTIC_SECONDARY_VISIBLE_RAW_BYTES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// The actual root decoder, shared by construction and contextual source actions.
pub(crate) struct RevisionHeader {
    pub(crate) kind: RevisionKind,
    id: i32,
    pub(crate) author: String,
    timestamp: Option<String>,
}

impl RevisionHeader {
    pub(crate) fn read(
        start: &quick_xml::events::BytesStart<'_>,
        prefixes: &[String],
        require_author: bool,
    ) -> crate::Result<Self> {
        let kind = revision_kind(start.name().as_ref(), prefixes).ok_or_else(|| {
            crate::OxmlError::InvalidValue("unsupported revision element".to_owned())
        })?;
        Self::read_for_kind(start, prefixes, require_author, kind)
    }

    pub(crate) fn read_for_kind(
        start: &quick_xml::events::BytesStart<'_>,
        prefixes: &[String],
        require_author: bool,
        kind: RevisionKind,
    ) -> crate::Result<Self> {
        let id = required_word_attribute(start, b"id", prefixes)?.parse()?;
        let author = optional_word_attribute(start, b"author", prefixes)?;
        let author = match (author, require_author) {
            (Some(author), _) => author,
            (None, true) => required_word_attribute(start, b"author", prefixes)?,
            (None, false) => String::new(),
        };
        let timestamp = optional_word_attribute(start, b"date", prefixes)?;
        Ok(Self {
            kind,
            id,
            author,
            timestamp,
        })
    }
}

impl CT_Revision {
    pub(crate) fn collect_held_input<'a>(
        &'a self,
        acquisition: &mut crate::document::HeldModelAcquisition<'a>,
    ) -> crate::error::Result<()> {
        use crate::document::{HeldModelNode as N, WordOwner};
        let (kind, address) = WordOwner::Revision(self).key();
        let owner = (u16::from(kind), address);
        acquisition.raw_slot(owner, 0, 0, &self.raw_xml)?;
        acquisition.context_strings(owner, 1, &self.parse_word_prefixes)?;
        if let Some(paragraph) = &self.content_paragraph {
            acquisition.enqueue(N::Word(WordOwner::Paragraph(paragraph.as_ref())))?;
        }
        for (_, revision) in &self.nested_revisions {
            acquisition.enqueue(N::Word(WordOwner::Revision(revision)))?;
        }
        match &self.content {
            RevisionContent::Runs(runs) => {
                for run in runs {
                    acquisition.enqueue(N::Word(WordOwner::Run(run)))?;
                }
            }
            RevisionContent::Marker => {}
            RevisionContent::PriorRunProperties(value) => {
                acquisition.enqueue(N::RunProperties(value))?
            }
            RevisionContent::PriorParagraphProperties(value) => {
                acquisition.enqueue(N::ParagraphProperties(value))?
            }
            RevisionContent::PriorTableProperties(value) => {
                acquisition.enqueue(N::TableProperties(value))?
            }
            RevisionContent::PriorSectionProperties(value) => {
                acquisition.enqueue(N::SectionProperties(value))?
            }
        }
        Ok(())
    }

    /// Borrow the stored revision record without rebuilding its typed projection.
    #[doc(hidden)]
    pub fn retained_xml(&self) -> &[u8] {
        &self.raw_xml
    }

    pub(crate) fn from_raw(raw_xml: Vec<u8>, word_prefixes: &[String]) -> Option<Self> {
        Self::try_from_raw(raw_xml, word_prefixes, true, None).ok()
    }

    pub(crate) fn from_raw_with_input(
        raw_xml: Vec<u8>,
        word_prefixes: &[String],
        require_author: bool,
        input: Option<&crate::document::WordFieldInput>,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> crate::Result<Option<Self>> {
        Self::from_raw_with_read_output(
            raw_xml,
            word_prefixes,
            require_author,
            input,
            None,
            capture,
        )
    }

    pub(crate) fn from_raw_with_read_output(
        raw_xml: Vec<u8>,
        word_prefixes: &[String],
        require_author: bool,
        input: Option<&crate::document::WordFieldInput>,
        output: Option<&mut crate::text::WordBlockSourceMaps>,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> crate::Result<Option<Self>> {
        if let Some(error) = input.and_then(crate::document::WordFieldInput::resource_failure) {
            return Err(error);
        }
        let mut staged =
            (output.is_some() || input.is_some()).then(crate::text::WordBlockSourceMaps::default);
        let parsed = Self::try_from_raw_with_read_output(
            raw_xml,
            word_prefixes,
            require_author,
            input,
            staged.as_mut(),
            capture,
        );
        if let Some(error) = input.and_then(crate::document::WordFieldInput::resource_failure) {
            return Err(error);
        }
        // Only the actual producer's classified receipt makes a checked error.
        // All ordinary constructor failures retain the old None policy.
        match parsed {
            Ok(mut revision) => {
                if let (Some(input), Some(staged)) = (input, staged.as_ref()) {
                    revision.attach_read_context(input, staged.clone());
                }
                if let (Some(output), Some(staged)) = (output, staged) {
                    *output = staged;
                }
                Ok(Some(revision))
            }
            Err(_) => Ok(None),
        }
    }

    /// Whether a preserved wrapper is admitted by the complete typed parser.
    #[doc(hidden)]
    pub fn story_raw_is_typed(raw_xml: &[u8], word_prefixes: &[String]) -> bool {
        Self::try_from_raw(raw_xml.to_vec(), word_prefixes, true, None).is_ok()
    }

    pub(crate) fn into_raw_xml(self) -> Vec<u8> {
        self.raw_xml
    }

    /// Original retained wrapper bytes still owned by this revision.
    pub(crate) fn retained_source_len(&self) -> usize {
        self.raw_xml.len()
    }

    fn try_from_raw(
        raw_xml: Vec<u8>,
        word_prefixes: &[String],
        require_author: bool,
        input: Option<&crate::document::WordFieldInput>,
    ) -> crate::Result<Self> {
        Self::try_from_raw_with_read_output(
            raw_xml,
            word_prefixes,
            require_author,
            input,
            None,
            None,
        )
    }

    fn try_from_raw_with_read_output(
        raw_xml: Vec<u8>,
        word_prefixes: &[String],
        require_author: bool,
        input: Option<&crate::document::WordFieldInput>,
        output: Option<&mut crate::text::WordBlockSourceMaps>,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> crate::Result<Self> {
        #[cfg(test)]
        {
            ORDERED_DIAGNOSTIC_REVISION_PARSE_CALLS.set(
                ORDERED_DIAGNOSTIC_REVISION_PARSE_CALLS
                    .get()
                    .checked_add(1)
                    .expect("constructor counter overflow"),
            );
            ORDERED_DIAGNOSTIC_REVISION_PARSE_BYTES.set(
                ORDERED_DIAGNOSTIC_REVISION_PARSE_BYTES
                    .get()
                    .checked_add(raw_xml.len())
                    .expect("constructor counter overflow"),
            );
        }
        validate_revision_nesting_depth(&raw_xml, word_prefixes)?;
        let mut reader = Reader::from_reader(raw_xml.as_slice());
        reader.config_mut().trim_text(false);
        let mut buffer = Vec::new();
        let (kind, prefixes) = loop {
            let event = reader.read_event_into(&mut buffer)?;
            let empty = matches!(event, Event::Empty(_));
            match event {
                Event::Start(start) | Event::Empty(start) => {
                    let prefixes = word_prefixes_at(&start, word_prefixes, None)?;
                    let RevisionHeader {
                        kind,
                        id,
                        author,
                        timestamp,
                    } = RevisionHeader::read(&start, &prefixes, require_author)?;
                    if !empty {
                        break ((kind, id, author, timestamp), prefixes);
                    }
                    return Ok(Self {
                        kind,
                        id,
                        author,
                        timestamp,
                        raw_xml,
                        content: RevisionContent::Marker,
                        content_paragraph: None,
                        nested_revisions: Vec::new(),
                        parse_word_prefixes: word_prefixes.to_vec(),
                        require_author,
                        accepted_fields_pending: false,
                        accepted_payload_pending: false,
                        semantic_fields_pending: false,
                        read_context: None,
                    });
                }
                Event::Eof => {
                    return Err(crate::OxmlError::MissingElement(
                        "revision element".to_owned(),
                    ));
                }
                _ => {}
            }
            buffer.clear();
        };
        let (kind, id, author, timestamp) = kind;
        let (content, content_paragraph, nested_revisions, semantic_fields_pending) = if matches!(
            RevisionBodyMode::selected(
                kind,
                RevisionBodyMode::without_source_probe(kind).is_none()
                    && crate::text::source_has_ordered_field_owner(&raw_xml, &prefixes)?
            ),
            RevisionBodyMode::Ordered
        ) {
            let copy_bound = crate::document::admit_revision_field_input(
                &raw_xml,
                word_prefixes,
                require_author,
                input.map(crate::document::WordFieldInput::registry),
            )?;
            let (paragraph, facts) = parse_revision_content_with_facts(
                &raw_xml, &prefixes, copy_bound, input, output, capture,
            )?;
            let semantic_fields_pending = facts.simple_fields_deferred;
            let content = if facts.runs.is_empty() {
                RevisionContent::Marker
            } else {
                RevisionContent::Runs(facts.runs)
            };
            (
                content,
                Some(Arc::new(paragraph)),
                facts.revisions,
                semantic_fields_pending,
            )
        } else {
            let cursor = input.map(|input| input.cursor(&raw_xml)).transpose()?;
            let (content, nested_revisions) =
                parse_content(&mut reader, kind, &prefixes, cursor.as_ref(), capture)?;
            (content, None, nested_revisions, false)
        };
        Ok(Self {
            kind,
            id,
            author,
            timestamp,
            raw_xml,
            content,
            content_paragraph,
            nested_revisions,
            parse_word_prefixes: word_prefixes.to_vec(),
            require_author,
            accepted_fields_pending: false,
            accepted_payload_pending: false,
            semantic_fields_pending,
            read_context: None,
        })
    }

    fn attach_read_context(
        &mut self,
        input: &crate::document::WordFieldInput,
        maps: crate::text::WordBlockSourceMaps,
    ) {
        let mut raw_map = input.projection_parts().0.clone();
        raw_map.freeze_publication();
        self.read_context = Some(Arc::new(RevisionReadContext {
            registry: Arc::downgrade(input.registry()),
            raw_map,
            maps,
        }));
    }

    fn read_context_for(
        &self,
        work: &crate::text::WordOperationWork,
    ) -> Option<Arc<RevisionReadContext>> {
        let context = self.read_context.as_ref()?;
        let registry = context.registry.upgrade()?;
        Arc::ptr_eq(&registry, &work.field_origins).then(|| Arc::clone(context))
    }

    pub(crate) fn validate_template_install_context(
        &self,
        work: &crate::text::WordOperationWork,
        required: bool,
    ) -> crate::Result<()> {
        if self.read_context_for(work).is_none() && required {
            return Err(crate::OxmlError::InvalidValue(
                "revision has no successful scoped read".into(),
            ));
        }
        Ok(())
    }

    pub fn kind(&self) -> RevisionKind {
        self.kind
    }

    pub fn id(&self) -> i32 {
        self.id
    }

    pub fn author(&self) -> &str {
        &self.author
    }

    pub fn timestamp(&self) -> Option<&str> {
        self.timestamp.as_deref()
    }

    pub fn content(&self) -> &RevisionContent {
        &self.content
    }

    /// Return the paragraph projection for an insertion, when it has inline wrappers.
    #[doc(hidden)]
    pub fn content_paragraph(&self) -> Option<&CT_P> {
        self.content_paragraph.as_deref()
    }

    /// Return direct `<w:commentRangeStart>` / `<w:commentRangeEnd>` markers
    /// inside a legacy-mode revision (`content_paragraph() == None`, such as
    /// `<w:del>` or `<w:moveFrom>` without ordered field owners), together with
    /// whether an `End` marker immediately precedes the next `<w:r>` at the
    /// same container scope with no intervening non-comment-range sibling.
    #[doc(hidden)]
    pub fn legacy_comment_ranges(&self) -> Vec<(crate::text::CommentRangeMarker, bool)> {
        use crate::text::CommentRangeMarker;
        if self.content_paragraph.is_some()
            || !self
                .raw_xml
                .windows(b"commentRange".len())
                .any(|w| w == b"commentRange")
        {
            return Vec::new();
        }
        let mut reader = Reader::from_reader(self.raw_xml.as_slice());
        let mut buf = Vec::new();
        let mut skip_buf = Vec::new();
        let mut markers: Vec<(CommentRangeMarker, bool)> = Vec::new();
        let mut pending_ends: Vec<usize> = Vec::new();
        let mut run_index = 0usize;
        let mut raw_before = 0usize;
        let mut container_stack: Vec<Vec<String>> = Vec::new();

        let parse_id =
            |e: &quick_xml::events::BytesStart<'_>, prefixes: &[String]| -> Option<i32> {
                for attr in e.attributes().flatten() {
                    if is_word_attribute(attr.key.as_ref(), b"id", prefixes)
                        && let Ok(val) =
                            attr.decoded_and_normalized_value(XmlVersion::Implicit1_0, e.decoder())
                        && let Ok(id) = val.trim().parse::<i32>()
                    {
                        return Some(id);
                    }
                }
                None
            };

        let read_comment_marker_has_child = |reader: &mut Reader<&[u8]>| -> bool {
            let mut child_buf = Vec::new();
            let mut has_child_content = false;
            let mut sub_depth = 1usize;
            while sub_depth > 0 {
                match reader.read_event_into(&mut child_buf) {
                    Ok(Event::Start(_)) => {
                        has_child_content = true;
                        sub_depth += 1;
                    }
                    Ok(Event::Empty(_)) => {
                        has_child_content = true;
                    }
                    Ok(Event::Text(t)) if !t.as_ref().iter().all(u8::is_ascii_whitespace) => {
                        has_child_content = true;
                    }
                    Ok(Event::End(_)) => sub_depth -= 1,
                    Ok(Event::Eof) | Err(_) => break,
                    _ => {}
                }
                child_buf.clear();
            }
            has_child_content
        };

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) => {
                    let parent_prefixes = container_stack
                        .last()
                        .map_or(self.parse_word_prefixes.as_slice(), Vec::as_slice);
                    let prefixes = word_prefixes_at(e, parent_prefixes, None)
                        .unwrap_or(std::borrow::Cow::Borrowed(parent_prefixes));
                    if container_stack.is_empty() {
                        container_stack.push(prefixes.into_owned());
                        buf.clear();
                        continue;
                    }
                    let name = e.name();
                    if is_word_element(name.as_ref(), b"r", &prefixes) {
                        for idx in pending_ends.drain(..) {
                            markers[idx].1 = true;
                        }
                        run_index += 1;
                        raw_before = 0;
                        skip_buf.clear();
                        if reader.read_to_end_into(name, &mut skip_buf).is_err() {
                            break;
                        }
                    } else if is_word_element(name.as_ref(), b"hyperlink", &prefixes) {
                        pending_ends.clear();
                        raw_before += 1;
                        container_stack.push(prefixes.into_owned());
                    } else if is_word_element(name.as_ref(), b"commentRangeStart", &prefixes) {
                        let id = parse_id(e, &prefixes);
                        let has_child_content = read_comment_marker_has_child(&mut reader);
                        if let Some(id) = id {
                            markers.push((
                                CommentRangeMarker::Start {
                                    id,
                                    run_index,
                                    raw_before,
                                    has_child_content,
                                },
                                false,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"commentRangeEnd", &prefixes) {
                        let id = parse_id(e, &prefixes);
                        let has_child_content = read_comment_marker_has_child(&mut reader);
                        if let Some(id) = id {
                            let idx = markers.len();
                            markers.push((
                                CommentRangeMarker::End {
                                    id,
                                    run_index,
                                    raw_before,
                                    has_child_content,
                                },
                                false,
                            ));
                            pending_ends.push(idx);
                        }
                    } else {
                        pending_ends.clear();
                        raw_before += 1;
                        skip_buf.clear();
                        if reader.read_to_end_into(name, &mut skip_buf).is_err() {
                            break;
                        }
                    }
                }
                Ok(Event::Empty(ref e)) => {
                    if container_stack.is_empty() {
                        break;
                    }
                    let parent_prefixes = container_stack
                        .last()
                        .map_or(self.parse_word_prefixes.as_slice(), Vec::as_slice);
                    let prefixes = word_prefixes_at(e, parent_prefixes, None)
                        .unwrap_or(std::borrow::Cow::Borrowed(parent_prefixes));
                    let name = e.name();
                    if is_word_element(name.as_ref(), b"commentRangeStart", &prefixes) {
                        if let Some(id) = parse_id(e, &prefixes) {
                            markers.push((
                                CommentRangeMarker::Start {
                                    id,
                                    run_index,
                                    raw_before,
                                    has_child_content: false,
                                },
                                false,
                            ));
                        }
                    } else if is_word_element(name.as_ref(), b"commentRangeEnd", &prefixes) {
                        if let Some(id) = parse_id(e, &prefixes) {
                            let idx = markers.len();
                            markers.push((
                                CommentRangeMarker::End {
                                    id,
                                    run_index,
                                    raw_before,
                                    has_child_content: false,
                                },
                                false,
                            ));
                            pending_ends.push(idx);
                        }
                    } else {
                        // Empty `<w:r/>` is not pushed into `RevisionContent::Runs`
                        // by `parse_content`, so treat it and any other empty
                        // sibling as a non-run intervening element.
                        pending_ends.clear();
                        raw_before += 1;
                    }
                }
                Ok(Event::End(_)) => {
                    pending_ends.clear();
                    if container_stack.pop().is_none() || container_stack.is_empty() {
                        break;
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
            buf.clear();
        }
        markers
    }

    /// Mutate physical read-projection metadata without rewriting revision XML.
    /// Used on layout-only clones before selecting the accepted revision view.
    /// The original raw XML remains the serializer's authority.
    #[doc(hidden)]
    pub fn physical_content_paragraph_mut(&mut self) -> crate::Result<Option<&mut CT_P>> {
        self.physical_content_paragraph_mut_in(None)
    }

    #[doc(hidden)]
    pub fn physical_content_paragraph_mut_with_body_work(
        &mut self,
        work: &crate::document::ParseCaptureWork<'_>,
    ) -> crate::Result<Option<&mut CT_P>> {
        self.physical_content_paragraph_mut_in(Some(work))
    }

    fn physical_content_paragraph_mut_in(
        &mut self,
        inherited: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> crate::Result<Option<&mut CT_P>> {
        if !matches!(
            self.kind,
            RevisionKind::Insertion
                | RevisionKind::Deletion
                | RevisionKind::MoveFrom
                | RevisionKind::MoveTo
        ) {
            return Ok(None);
        }
        let owned = if inherited.is_none() {
            Some(crate::document::acquire_model_capture(&[
                crate::document::HeldModelInput::Word(crate::document::WordOwner::Revision(self)),
            ])?)
        } else {
            None
        };
        let capture = inherited.or(owned.as_ref());
        let paragraph = if self.content_paragraph.is_none() || self.semantic_fields_pending {
            // Forward only this actual original reader's live registry and map.
            let input = self.read_context.as_ref().and_then(|context| {
                context.registry.upgrade().map(|registry| {
                    crate::document::WordFieldInput::produced(context.raw_map.clone(), registry)
                })
            });
            Some(parse_accepted_revision_content(
                &self.raw_xml,
                &self.parse_word_prefixes,
                input.as_ref(),
                capture,
            )?)
        } else {
            None
        };
        if let Some(capture) = capture {
            capture.admit_namespace(0)?;
        }
        if let Some(owned) = &owned {
            owned.finish()?;
        }
        if let Some(paragraph) = paragraph {
            self.content_paragraph = Some(Arc::new(paragraph));
            self.semantic_fields_pending = false;
        }
        self.read_context = None;
        Ok(self.content_paragraph.as_mut().map(Arc::make_mut))
    }

    /// Return nested revision wrappers at their direct-run boundaries.
    #[doc(hidden)]
    pub fn nested_revisions(&self) -> &[(usize, CT_Revision)] {
        &self.nested_revisions
    }

    pub(crate) fn append_accepted_run_paths(
        &self,
        prefix: &mut Vec<AcceptedRunPathSegment>,
        output: &mut Vec<AcceptedRunPath>,
    ) {
        if !matches!(self.kind, RevisionKind::Insertion | RevisionKind::MoveTo) {
            return;
        }
        if let Some(paragraph) = self.content_paragraph.as_deref() {
            super::text::append_accepted_paragraph_run_paths(paragraph, prefix, output);
        }
    }

    pub(crate) fn accepted_run_segments(&self, path: &[AcceptedRunPathSegment]) -> Option<&CT_R> {
        if !matches!(self.kind, RevisionKind::Insertion | RevisionKind::MoveTo) {
            return None;
        }
        self.content_paragraph
            .as_deref()?
            .accepted_run_segments(path)
    }

    pub(crate) fn template_text_mut(
        &mut self,
        path: &[AcceptedRunPathSegment],
        content: usize,
    ) -> Option<&mut String> {
        if !matches!(self.kind, RevisionKind::Insertion | RevisionKind::MoveTo) {
            return None;
        }
        // This read never makes a shared paragraph owned just to move text.
        let paragraph = Arc::get_mut(self.content_paragraph.as_mut()?)?;
        crate::placeholder::owned_paragraph_text_mut(paragraph, path, content)
    }

    pub(crate) fn accepted_run_segments_mut(
        &mut self,
        path: &[AcceptedRunPathSegment],
    ) -> Option<&mut CT_R> {
        self.read_context = None;
        if !matches!(self.kind, RevisionKind::Insertion | RevisionKind::MoveTo) {
            return None;
        }
        self.accepted_fields_pending = true;
        Arc::make_mut(self.content_paragraph.as_mut()?).accepted_run_segments_mut(path)
    }

    pub(crate) fn ordered_paragraph_mut(&mut self) -> Option<&mut CT_P> {
        self.read_context = None;
        if !matches!(self.kind, RevisionKind::Insertion | RevisionKind::MoveTo) {
            return None;
        }
        self.accepted_fields_pending = true;
        self.accepted_payload_pending = true;
        Some(Arc::make_mut(self.content_paragraph.as_mut()?))
    }

    pub(crate) fn replace_ordered_result_slot(
        &mut self,
        path: &[AcceptedRunPathSegment],
        replacement: Vec<CT_R>,
    ) -> crate::Result<bool> {
        self.read_context = None;
        if !matches!(self.kind, RevisionKind::Insertion | RevisionKind::MoveTo) {
            return Ok(false);
        }
        let mut reader = Reader::from_reader(self.raw_xml.as_slice());
        let root = match reader.read_event()? {
            Event::Start(root) | Event::Empty(root) => root,
            _ => {
                return Err(crate::OxmlError::MissingElement(
                    "revision source root".into(),
                ));
            }
        };
        let local = crate::text::raw_namespace_declarations(&root, None)?;
        let mut context = crate::text::field_scope_bindings(&self.parse_word_prefixes);
        for (prefix, uri) in &local {
            context.retain(|(known, _)| *known != prefix);
            context.push((prefix, uri));
        }
        let Some(paragraph) = self.content_paragraph.as_mut().map(Arc::make_mut) else {
            return Ok(false);
        };
        self.accepted_fields_pending = true;
        self.accepted_payload_pending = true;
        paragraph.replace_ordered_result_slot(path, replacement, Some(&context))
    }

    pub(crate) fn normalize_pending_fields_in(
        &mut self,
        work: &mut crate::text::WordOperationWork,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> crate::Result<()> {
        let Some(paragraph) = self.content_paragraph.as_deref() else {
            if let Some(capture) = capture {
                capture.admit_namespace(0)?;
            }
            return Ok(());
        };
        if !self.accepted_fields_pending
            && !self.accepted_payload_pending
            && !paragraph.has_changed_field_owners()
        {
            if let Some(capture) = capture {
                capture.admit_namespace(0)?;
            }
            return Ok(());
        }
        if !self.accepted_payload_pending && !paragraph.has_changed_field_owners() {
            if let Some(capture) = capture {
                capture.admit_namespace(0)?;
            }
            self.accepted_fields_pending = false;
            return Ok(());
        }
        let mut candidate = self.clone();
        Arc::make_mut(
            candidate
                .content_paragraph
                .as_mut()
                .expect("stored paragraph"),
        )
        .normalize_field_owners_in(work, capture)?;
        candidate.refresh_accepted_content_in(work, None, false, None, capture)?;
        if let Some(capture) = capture {
            capture.admit_namespace(0)?;
        }
        *self = candidate;
        Ok(())
    }

    pub(crate) fn replace_accepted_run_segments(
        &mut self,
        path: &[AcceptedRunPathSegment],
        replacement: CT_R,
    ) -> crate::Result<bool> {
        self.replace_accepted_run_segments_in(path, replacement, None, None, false)
    }

    pub(crate) fn replace_accepted_run_segments_in(
        &mut self,
        path: &[AcceptedRunPathSegment],
        replacement: CT_R,
        work: Option<&mut crate::text::WordOperationWork>,
        emission: Option<&crate::text::FieldXmlEmission>,
        prepared_fields: bool,
    ) -> crate::Result<bool> {
        if !prepared_fields {
            return self.edit_accepted_paragraph_in(work, emission, |paragraph, work| {
                paragraph.replace_accepted_run_segments_in(path, replacement, work, emission, false)
            });
        }
        let work = work.ok_or_else(|| {
            crate::OxmlError::InvalidValue(
                "prepared Revision install requires its operation".into(),
            )
        })?;
        if !matches!(self.kind, RevisionKind::Insertion | RevisionKind::MoveTo) {
            return Ok(false);
        }
        ensure_revision_word_prefix_is_mutable(&self.raw_xml)?;
        let mut candidate = self.clone();
        let Some(paragraph) = candidate.content_paragraph.as_mut().map(Arc::make_mut) else {
            return Ok(false);
        };
        if !paragraph.replace_accepted_run_segments_in(
            path,
            replacement,
            Some(work),
            emission,
            true,
        )? {
            return Ok(false);
        }
        candidate.refresh_accepted_content_in(
            work,
            emission,
            true,
            self.content_paragraph.as_deref(),
            None,
        )?;
        *self = candidate;
        Ok(true)
    }

    pub(crate) fn split_accepted_run_segments(
        &mut self,
        path: &[AcceptedRunPathSegment],
        offset: usize,
    ) -> crate::Result<bool> {
        self.split_accepted_run_segments_in(path, offset, None, None)
    }

    pub(crate) fn split_accepted_run_segments_in(
        &mut self,
        path: &[AcceptedRunPathSegment],
        offset: usize,
        work: Option<&mut crate::text::WordOperationWork>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> crate::Result<bool> {
        self.edit_accepted_paragraph_in(work, emission, |paragraph, work| {
            paragraph.split_accepted_run_segments_in(path, offset, work, emission)
        })
    }

    /// Remove an accepted-view run of an insertion. Returns `None` for a
    /// stale path, and otherwise whether nothing is left in the wrapper, which
    /// is then left unchanged for its owner to remove. A move destination is
    /// refused, since its source would no longer match it.
    pub(crate) fn remove_accepted_run_segments(
        &mut self,
        path: &[AcceptedRunPathSegment],
    ) -> crate::Result<Option<bool>> {
        if self.kind == RevisionKind::MoveTo {
            return Err(crate::OxmlError::InvalidValue(
                "it is part of a tracked move destination, whose source would no longer match it"
                    .to_owned(),
            ));
        }
        let mut outcome = None;
        self.edit_accepted_paragraph(|paragraph| {
            if !paragraph.remove_accepted_run_segments(path)? {
                return Ok(false);
            }
            let emptied = paragraph.has_no_children();
            outcome = Some(emptied);
            Ok(!emptied)
        })?;
        Ok(outcome)
    }

    /// The paragraph of an insertion or a move destination, when
    /// [`Self::edit_accepted_paragraph`] can write an edit of it back.
    pub(crate) fn editable_accepted_paragraph(&self) -> Option<&CT_P> {
        if !matches!(self.kind, RevisionKind::Insertion | RevisionKind::MoveTo)
            || ensure_revision_word_prefix_is_mutable(&self.raw_xml).is_err()
        {
            return None;
        }
        self.content_paragraph.as_deref()
    }

    /// Apply `edit` to the paragraph of an insertion or a move destination
    /// and, when it reports a change, write its runs back inside the
    /// wrapper, whose start tag keeps its id, author and date. Returns false
    /// for any other revision.
    pub(crate) fn edit_accepted_paragraph(
        &mut self,
        edit: impl FnOnce(&mut CT_P) -> crate::Result<bool>,
    ) -> crate::Result<bool> {
        self.edit_accepted_paragraph_in(None, None, |paragraph, _| edit(paragraph))
    }

    pub(crate) fn edit_accepted_paragraph_in(
        &mut self,
        mut work: Option<&mut crate::text::WordOperationWork>,
        emission: Option<&crate::text::FieldXmlEmission>,
        edit: impl FnOnce(&mut CT_P, Option<&mut crate::text::WordOperationWork>) -> crate::Result<bool>,
    ) -> crate::Result<bool> {
        if !matches!(self.kind, RevisionKind::Insertion | RevisionKind::MoveTo) {
            return Ok(false);
        }
        ensure_revision_word_prefix_is_mutable(&self.raw_xml)?;
        let mut candidate = self.clone();
        candidate.read_context = None;
        let Some(paragraph) = candidate.content_paragraph.as_mut().map(Arc::make_mut) else {
            return Ok(false);
        };
        if !edit(paragraph, work.as_deref_mut())? {
            return Ok(false);
        }
        if let Some(work) = work {
            candidate.refresh_accepted_content_in(work, emission, true, None, None)?;
        } else {
            candidate.refresh_accepted_content()?;
        }
        *self = candidate;
        Ok(true)
    }

    /// Move the actual retained owners out of a discarded checked candidate.
    pub(crate) fn into_discard_parts(
        self,
    ) -> (RevisionContent, Option<Arc<CT_P>>, Vec<CT_Revision>) {
        (
            self.content,
            self.content_paragraph,
            self.nested_revisions
                .into_iter()
                .map(|(_, revision)| revision)
                .collect(),
        )
    }

    pub(crate) fn shared_content_paragraph(&self) -> Option<Arc<CT_P>> {
        self.content_paragraph.clone()
    }

    // The caller retained this exact fresh parser occurrence before identity
    // rebinding. Legacy caches were cloned from it by RevisionSourceFacts.
    // Transfer only those proven construction aliases, not matching text/IDs.
    pub(crate) fn synchronize_source_fact_aliases(
        &mut self,
        before: &Arc<CT_P>,
    ) -> crate::Result<()> {
        let Some(after) = &mut self.content_paragraph else {
            return Ok(());
        };
        if Arc::ptr_eq(before, after) {
            return Ok(());
        }
        let after = Arc::make_mut(after);
        if before.revisions.len() != after.revisions.len() {
            return Err(crate::OxmlError::InvalidValue(
                "revision source-fact occurrences changed".into(),
            ));
        }
        for ((old_run, old_raw, old), (new_run, new_raw, new)) in
            before.revisions.iter().zip(&mut after.revisions)
        {
            if (old_run, old_raw) != (new_run, new_raw) || old.raw_xml != new.raw_xml {
                return Err(crate::OxmlError::InvalidValue(
                    "revision source-fact physical slot changed".into(),
                ));
            }
            if let Some(source) = &old.content_paragraph {
                new.synchronize_source_fact_aliases(source)?;
            }
        }
        for (_, legacy) in &mut self.nested_revisions {
            let Some(source) = &legacy.content_paragraph else {
                continue;
            };
            let mut matches =
                before
                    .revisions
                    .iter()
                    .enumerate()
                    .filter(|(_, (_, _, canonical))| {
                        canonical
                            .content_paragraph
                            .as_ref()
                            .is_some_and(|paragraph| Arc::ptr_eq(source, paragraph))
                    });
            let Some((index, (_, _, original))) = matches.next() else {
                continue;
            };
            if matches.next().is_some() || legacy.raw_xml != original.raw_xml {
                return Err(crate::OxmlError::InvalidValue(
                    "revision source-fact alias is ambiguous".into(),
                ));
            }
            legacy.adopt_source_fact_aliases(&after.revisions[index].2)?;
        }
        Ok(())
    }

    fn adopt_source_fact_aliases(&mut self, current: &Self) -> crate::Result<()> {
        if self.raw_xml != current.raw_xml
            || self.nested_revisions.len() != current.nested_revisions.len()
        {
            return Err(crate::OxmlError::InvalidValue(
                "revision source-fact cache occurrence changed".into(),
            ));
        }
        self.content_paragraph = current.content_paragraph.clone();
        for ((old_slot, old), (new_slot, new)) in self
            .nested_revisions
            .iter_mut()
            .zip(&current.nested_revisions)
        {
            if old_slot != new_slot {
                return Err(crate::OxmlError::InvalidValue(
                    "revision source-fact cache slot changed".into(),
                ));
            }
            old.adopt_source_fact_aliases(new)?;
        }
        Ok(())
    }

    fn refresh_accepted_content(&mut self) -> crate::Result<()> {
        let paragraph = self.content_paragraph.as_deref().ok_or_else(|| {
            crate::OxmlError::MissingElement("accepted revision paragraph".to_owned())
        })?;
        let mut work =
            crate::text::WordOperationWork::model_fields(paragraph.writer_field_roots())?;
        self.refresh_accepted_content_in(&mut work, None, false, None, None)
    }

    fn refresh_accepted_content_in(
        &mut self,
        work: &mut crate::text::WordOperationWork,
        emission: Option<&crate::text::FieldXmlEmission>,
        scoped: bool,
        clone_from: Option<&CT_P>,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> crate::Result<()> {
        let paragraph = self.content_paragraph.as_deref().ok_or_else(|| {
            crate::OxmlError::MissingElement("accepted revision paragraph".to_owned())
        })?;
        let mut reader = Reader::from_reader(self.raw_xml.as_slice());
        let own_prefixes = match reader.read_event()? {
            Event::Start(root) | Event::Empty(root) => {
                word_prefixes_at(&root, &self.parse_word_prefixes, None)?
            }
            _ => {
                return Err(crate::OxmlError::MissingElement(
                    "revision source root".into(),
                ));
            }
        };
        let context = if scoped {
            self.read_context_for(work)
        } else {
            None
        };
        let (texts, raws) = if let Some(context) = &context {
            crate::document::returned_block_inputs(
                crate::document::WordOwner::Revision(self),
                &context.maps,
            )?
        } else {
            (Vec::new(), Vec::new())
        };
        let emit = |active_work: &mut crate::text::WordOperationWork| -> crate::Result<_> {
            let clone_lease = clone_from
                .map(|previous| {
                    crate::text::TemplateParagraphCloneLease::new(previous, paragraph, active_work)
                })
                .transpose()?
                .flatten();
            let (bytes, map) = if scoped {
                let (bytes, map) = crate::text::paragraph_content_mapped_in(
                    paragraph,
                    Some(&crate::text::field_scope_bindings(&own_prefixes)),
                    active_work,
                    None,
                    emission,
                    None,
                    capture,
                )?;
                (bytes, Some(map))
            } else {
                (
                    crate::text::ordered_paragraph_xml_in(
                        paragraph,
                        Some(&crate::text::field_scope_bindings(&own_prefixes)),
                        active_work,
                        None,
                        capture,
                    )?,
                    None,
                )
            };
            let raw_map = if scoped {
                Some(if let Some(context) = &context {
                    context.raw_map.clone()
                } else {
                    active_work.template_word_raw_map(&self.raw_xml)?
                })
            } else {
                None
            };
            drop(clone_lease);
            Ok((bytes, map, raw_map))
        };
        let (paragraph_xml, paragraph_map, original_map) = if context.is_some() {
            let lease = work.template_revision_read_context(&texts, &raws)?;
            emit(lease.work)?
        } else {
            emit(work)?
        };
        let span = revision_body_span(&self.raw_xml)?;
        let updated = match &span {
            RevisionBodySpan::Delimited {
                content_start,
                content_end,
            } => {
                let capacity = self
                    .raw_xml
                    .len()
                    .checked_sub(content_end - content_start)
                    .and_then(|bytes| bytes.checked_add(paragraph_xml.len()))
                    .ok_or_else(|| {
                        crate::OxmlError::InvalidValue(
                            "revision refresh source byte overflow".into(),
                        )
                    })?;
                if let Some(emission) = emission {
                    emission.reserve_inner_xml(capacity)?;
                }
                let mut updated = Vec::with_capacity(capacity);
                updated.extend_from_slice(&self.raw_xml[..*content_start]);
                updated.extend_from_slice(&paragraph_xml);
                updated.extend_from_slice(&self.raw_xml[*content_end..]);
                updated
            }
            RevisionBodySpan::Empty {
                slash_pos,
                tag_name,
            } => {
                if paragraph_xml.is_empty() {
                    self.raw_xml.clone()
                } else {
                    let capacity = slash_pos
                        .checked_add(1)
                        .and_then(|bytes| bytes.checked_add(paragraph_xml.len()))
                        .and_then(|bytes| bytes.checked_add(tag_name.len() + 3))
                        .ok_or_else(|| {
                            crate::OxmlError::InvalidValue(
                                "revision refresh source byte overflow".into(),
                            )
                        })?;
                    if let Some(emission) = emission {
                        emission.reserve_inner_xml(capacity)?;
                    }
                    let mut updated = Vec::with_capacity(capacity);
                    updated.extend_from_slice(&self.raw_xml[..*slash_pos]);
                    updated.push(b'>');
                    updated.extend_from_slice(&paragraph_xml);
                    updated.extend_from_slice(b"</");
                    updated.extend_from_slice(tag_name);
                    updated.push(b'>');
                    updated
                }
            }
        };
        let prefixes = self.parse_word_prefixes.clone();
        let require_author = self.require_author;
        let mut read_maps = crate::text::WordBlockSourceMaps::default();
        let mapped = if let (Some(body_map), Some(original_map)) = (paragraph_map, original_map) {
            let map = match &span {
                RevisionBodySpan::Delimited {
                    content_start,
                    content_end,
                } => crate::document::WordSourceMap::concat(&[
                    original_map.slice(0..*content_start)?,
                    body_map,
                    original_map.slice(*content_end..self.raw_xml.len())?,
                ])?,
                RevisionBodySpan::Empty {
                    slash_pos,
                    tag_name,
                } => {
                    if paragraph_xml.is_empty() {
                        original_map.slice(0..self.raw_xml.len())?
                    } else {
                        crate::document::WordSourceMap::concat(&[
                            original_map.slice(0..*slash_pos)?,
                            crate::document::WordSourceMap::generated(1),
                            body_map,
                            crate::document::WordSourceMap::generated(tag_name.len() + 3),
                        ])?
                    }
                }
            };
            Some(crate::document::WordFieldInput::produced(
                map,
                Arc::clone(&work.field_origins),
            ))
        } else {
            None
        };
        let mut normalized = Self::try_from_raw_with_read_output(
            updated,
            &prefixes,
            require_author,
            mapped.as_ref(),
            mapped.as_ref().map(|_| &mut read_maps),
            capture,
        )?;
        if let Some(mapped) = &mapped {
            normalized.attach_read_context(mapped, read_maps);
        }
        if !self.semantic_fields_pending && normalized.semantic_fields_pending {
            // The prior edited owner already has typed simple fields. The
            // physical refresh reader deliberately defers those fields, so
            // prepare this same revision's checked view before identity proof.
            // Keep its actual produced read context for the scoped publisher.
            normalized.content_paragraph = Some(Arc::new(parse_accepted_revision_content(
                &normalized.raw_xml,
                &normalized.parse_word_prefixes,
                mapped.as_ref(),
                capture,
            )?));
            normalized.semantic_fields_pending = false;
        }
        let parsed_source = normalized.content_paragraph.clone();
        if let Some(current) = normalized.content_paragraph.as_mut() {
            if scoped {
                crate::text::retain_ordered_field_source_identities_in(
                    paragraph,
                    Arc::make_mut(current),
                    Some(&work.field_origins),
                )?;
            } else {
                crate::text::retain_ordered_field_source_identities(
                    paragraph,
                    Arc::make_mut(current),
                )?;
            }
        }
        if let Some(source) = parsed_source {
            normalized.synchronize_source_fact_aliases(&source)?;
        }
        // Rebinding follows current source slots and does not create a new edit.
        normalized.accepted_fields_pending = false;
        normalized.accepted_payload_pending = false;
        *self = normalized;
        Ok(())
    }

    pub(crate) fn write_xml_role_in<W: std::io::Write>(
        &self,
        writer: &mut quick_xml::Writer<W>,
        replay: &crate::text::PropertyReplayContext<'_>,
        work: &mut crate::text::WordOperationWork,
    ) -> crate::Result<()> {
        let role = replay.role;
        let source_context = replay.original;
        let emission = replay.emission;
        if role == crate::text::XmlWriteRole::Source {
            let emitted = crate::text::emitted_bindings();
            let destination =
                emitted.source_destination_bindings_for(&self.raw_xml, source_context);
            let closure = crate::text::plan_retained_revision_source_root(
                &self.raw_xml,
                &self.parse_word_prefixes,
                &destination,
                source_context.is_some(),
            )?;
            let _transport = work.retained_revision_transport(&self.raw_xml)?;
            let map = if work.template_word_capture().is_some() {
                self.read_context_for(work)
                    .map(|context| context.raw_map.clone())
            } else {
                None
            };
            let _mapped = map
                .map(|map| {
                    work.field_xml_emission()
                        .mapped_source_record(&self.raw_xml, map)
                })
                .transpose()?;
            if let Some(closure) = closure {
                crate::text::write_retained_revision_source_root(
                    writer,
                    &self.raw_xml,
                    &closure,
                    emission,
                )?;
            } else {
                writer.get_mut().write_all(&self.raw_xml)?;
            }
            Ok(())
        } else {
            let destination = crate::text::emitted_bindings();
            let bindings = destination.retained_raw_bindings_for(&self.raw_xml);
            let budget =
                crate::text::retained_owner_work(self.raw_xml.len(), &self.parse_word_prefixes, 0)?;
            let plan = crate::text::retained_root_plan(
                &self.raw_xml,
                &self.parse_word_prefixes,
                &bindings,
                budget,
            )?;
            let map = if work.template_word_capture().is_some() {
                Some(if let Some(context) = self.read_context_for(work) {
                    context.raw_map.clone()
                } else {
                    work.template_word_raw_map(&self.raw_xml)?
                })
            } else {
                None
            };
            let (produced, prepaid, mapped) = crate::text::emit_retained_roots_mapped_in(
                &self.raw_xml,
                plan,
                emission,
                map.as_ref(),
                None,
            )?;
            let _transport = emission
                .filter(|_| prepaid)
                .map(|emission| emission.prepaid_xml_transport(&produced))
                .transpose()?;
            let _mapped = mapped
                .map(|map| {
                    work.field_xml_emission()
                        .mapped_source_record(&produced, map)
                })
                .transpose()?;
            writer.get_mut().write_all(&produced)?;
            Ok(())
        }
    }

    pub(crate) fn write_xml_with_role_override<W: std::io::Write>(
        &self,
        writer: &mut quick_xml::Writer<W>,
        foreign_word_namespace: Option<&str>,
        role: crate::text::XmlWriteRole,
        _source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
    ) -> crate::Result<()> {
        if role == crate::text::XmlWriteRole::Source {
            return crate::text::write_raw_with_word_override_in(
                writer,
                &self.raw_xml,
                foreign_word_namespace,
                emission,
                None,
            );
        }

        let destination = crate::text::emitted_bindings();
        let mut bindings = destination.retained_raw_bindings_for(&self.raw_xml);
        if let Some(namespace) = foreign_word_namespace {
            bindings.retain(|(prefix, _)| *prefix != "w");
            bindings.push(("w", namespace));
        }
        let budget =
            crate::text::retained_owner_work(self.raw_xml.len(), &self.parse_word_prefixes, 0)?;
        let plan = crate::text::retained_root_plan(
            &self.raw_xml,
            &self.parse_word_prefixes,
            &bindings,
            budget,
        )?;
        let (produced, prepaid) =
            crate::text::emit_retained_roots_in(&self.raw_xml, plan, emission)?;
        let stripped = if foreign_word_namespace.is_none() {
            crate::text::without_publication_redundant_declarations(&produced, role)?
        } else {
            std::borrow::Cow::Borrowed(produced.as_ref())
        };
        let _transport = emission
            .filter(|_| prepaid)
            .map(|emission| emission.prepaid_xml_transport(&stripped))
            .transpose()?;
        writer.get_mut().write_all(&stripped)?;
        Ok(())
    }
}

fn validate_revision_nesting_depth(raw_xml: &[u8], word_prefixes: &[String]) -> crate::Result<()> {
    let mut reader = Reader::from_reader(raw_xml);
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    let mut scopes = vec![(Arc::new(word_prefixes.to_vec()), false)];
    let mut revision_depth = 0usize;

    loop {
        match reader.read_event_into(&mut buffer)? {
            Event::Start(start) => {
                let inherited = &scopes.last().expect("root namespace scope").0;
                let prefixes = revision_scope_at(&start, inherited)?;
                let is_revision = revision_kind(start.name().as_ref(), &prefixes).is_some();
                if is_revision {
                    revision_depth = revision_depth_height(true, revision_depth);
                    if revision_depth_exceeds(revision_depth) {
                        return Err(crate::OxmlError::InvalidValue(
                            "revision nesting depth exceeds reader limit".to_owned(),
                        ));
                    }
                }
                scopes.push((prefixes, is_revision));
            }
            Event::Empty(start) => {
                let inherited = &scopes.last().expect("root namespace scope").0;
                let prefixes = revision_scope_at(&start, inherited)?;
                if revision_kind(start.name().as_ref(), &prefixes).is_some()
                    && revision_depth_exceeds(revision_depth_height(true, revision_depth))
                {
                    return Err(crate::OxmlError::InvalidValue(
                        "revision nesting depth exceeds reader limit".to_owned(),
                    ));
                }
            }
            Event::End(_) => {
                let (_, was_revision) = scopes.pop().expect("balanced namespace scope");
                if was_revision {
                    revision_depth -= 1;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buffer.clear();
    }

    Ok(())
}

impl CT_Document {
    /// Return every valid modeled main-document revision in document order.
    pub fn revisions(&self) -> Vec<&CT_Revision> {
        self.body.revisions()
    }
}

impl crate::document::CT_Body {
    /// Return every valid modeled revision in this body in source order.
    pub fn revisions(&self) -> Vec<&CT_Revision> {
        let mut revisions = Vec::new();
        for content in &self.content {
            collect_body_content(content, &mut revisions);
        }
        if let Some(section) = &self.sect_pr {
            collect_section_properties(section, &mut revisions);
        }
        revisions
    }
}

impl CT_P {
    /// Return every valid modeled revision in this paragraph in source order.
    pub fn collect_revisions(&self) -> Vec<&CT_Revision> {
        let mut revisions = Vec::new();
        collect_paragraph(self, &mut revisions);
        revisions
    }
}

fn collect_body_content<'a>(content: &'a BodyContent, revisions: &mut Vec<&'a CT_Revision>) {
    match content {
        BodyContent::Paragraph(paragraph) => collect_paragraph(paragraph, revisions),
        BodyContent::Table(table) => collect_table(table, revisions),
        BodyContent::ContentControl(control) => collect_control(control, revisions),
        BodyContent::RawXml(_) => {}
    }
}

fn collect_paragraph<'a>(paragraph: &'a CT_P, revisions: &mut Vec<&'a CT_Revision>) {
    if let Some(properties) = &paragraph.properties {
        if let Some(revision) = &properties.numbering_revision {
            revisions.push(revision);
        }
        if let Some(run_properties) = &properties.rpr {
            collect_run_properties(run_properties, revisions);
        }
        if let Some(section) = &properties.sect_pr {
            collect_section_properties(section, revisions);
        }
        if let Some(change) = &properties.change {
            revisions.push(change);
        }
    }

    for boundary in 0..=paragraph.runs.len() {
        let raw_count = paragraph
            .extra_xml
            .iter()
            .filter(|(at, _)| *at == boundary)
            .count();
        for raw_index in 0..=raw_count {
            for (_, _, _, control) in
                paragraph
                    .content_controls
                    .iter()
                    .filter(|(at, raw_before, _, _)| {
                        *at == boundary && (*raw_before).min(raw_count) == raw_index
                    })
            {
                collect_control(control, revisions);
            }
            for (_, _, revision) in paragraph.revisions.iter().filter(|(at, raw_before, _)| {
                *at == boundary
                    && hyperlink_revision_index(*raw_before).is_none()
                    && (*raw_before).min(raw_count) == raw_index
            }) {
                collect_revision(revision, revisions);
            }
            for (hyperlink_index, _hyperlink) in
                paragraph
                    .hyperlinks
                    .iter()
                    .enumerate()
                    .filter(|(_, hyperlink)| {
                        hyperlink.run_start == boundary
                            && hyperlink.run_end == boundary
                            && hyperlink.preserved_raw_before == Some(raw_index)
                    })
            {
                for (_, _, revision) in paragraph.revisions.iter().filter(|(at, slot, _)| {
                    *at == boundary && hyperlink_revision_index(*slot) == Some(hyperlink_index)
                }) {
                    collect_revision(revision, revisions);
                }
            }
        }
        for (_, _, revision) in paragraph.revisions.iter().filter(|(at, slot, _)| {
            *at == boundary
                && hyperlink_revision_index(*slot).is_some_and(|index| {
                    paragraph
                        .hyperlinks
                        .get(index)
                        .is_none_or(|hyperlink| hyperlink.preserved_raw_before.is_none())
                })
        }) {
            collect_revision(revision, revisions);
        }
        if let Some(run) = paragraph.runs.get(boundary) {
            collect_run(run, revisions);
        }
    }
}

fn collect_run<'a>(run: &'a CT_R, revisions: &mut Vec<&'a CT_Revision>) {
    for content in &run.content {
        if let crate::text::RunContent::Field(field) = content {
            collect_field(field, revisions);
        }
    }
    if let Some(properties) = &run.properties {
        collect_run_properties(properties, revisions);
    }
}

fn collect_field<'a>(field: &'a crate::text::Field, revisions: &mut Vec<&'a CT_Revision>) {
    if let Some(paragraph) = field.stored_ordered_result() {
        collect_paragraph(paragraph, revisions);
    } else {
        for child in field.cached_fields_in_source_order() {
            collect_field(child, revisions);
        }
    }
}

fn collect_run_properties<'a>(properties: &'a CT_RPr, revisions: &mut Vec<&'a CT_Revision>) {
    revisions.extend(properties.revision_markers.iter());
    if let Some(change) = &properties.change {
        revisions.push(change);
    }
}

fn collect_section_properties<'a>(properties: &'a CT_SectPr, revisions: &mut Vec<&'a CT_Revision>) {
    if let Some(change) = &properties.change {
        revisions.push(change);
    }
}

fn collect_table<'a>(table: &'a CT_Tbl, revisions: &mut Vec<&'a CT_Revision>) {
    if let Some(change) = table
        .properties
        .as_ref()
        .and_then(|properties| properties.change.as_ref())
    {
        revisions.push(change);
    }
    for boundary in 0..=table.rows.len() {
        collect_controls_at_table_boundary(table, boundary, revisions);
        if let Some(row) = table.rows.get(boundary) {
            collect_row(row, revisions);
        }
    }
}

fn collect_controls_at_table_boundary<'a>(
    table: &'a CT_Tbl,
    boundary: usize,
    revisions: &mut Vec<&'a CT_Revision>,
) {
    let raw_count = table
        .extra_xml
        .iter()
        .filter(|(at, _)| *at == boundary)
        .count();
    for raw_index in 0..=raw_count {
        for (_, _, control) in table.content_controls.iter().filter(|(at, raw_before, _)| {
            *at == boundary && (*raw_before).min(raw_count) == raw_index
        }) {
            collect_control(control, revisions);
        }
    }
}

fn collect_row<'a>(row: &'a CT_Row, revisions: &mut Vec<&'a CT_Revision>) {
    if let Some(properties) = &row.properties {
        revisions.extend(properties.revision_markers.iter());
    }
    for boundary in 0..=row.cells.len() {
        let raw_count = row
            .extra_xml
            .iter()
            .filter(|(at, _)| *at == boundary)
            .count();
        for raw_index in 0..=raw_count {
            for (_, _, control) in row.content_controls.iter().filter(|(at, raw_before, _)| {
                *at == boundary && (*raw_before).min(raw_count) == raw_index
            }) {
                collect_control(control, revisions);
            }
        }
        if let Some(cell) = row.cells.get(boundary) {
            collect_cell(cell, revisions);
        }
    }
}

fn collect_cell<'a>(cell: &'a CT_Tc, revisions: &mut Vec<&'a CT_Revision>) {
    for content in &cell.content {
        match content {
            CellContent::Paragraph(paragraph) => collect_paragraph(paragraph, revisions),
            CellContent::Table(table) => collect_table(table, revisions),
            CellContent::ContentControl(control) => collect_control(control, revisions),
        }
    }
}

fn collect_control<'a>(control: &'a CT_Sdt, revisions: &mut Vec<&'a CT_Revision>) {
    for (content_index, content) in control.content.iter().enumerate() {
        for (_, revision) in control
            .revisions
            .iter()
            .filter(|(at, _)| *at == content_index)
        {
            collect_revision(revision, revisions);
        }
        match content {
            SdtContent::Paragraph(paragraph) => collect_paragraph(paragraph, revisions),
            SdtContent::Table(table) => collect_table(table, revisions),
            SdtContent::Row(row) => collect_row(row, revisions),
            SdtContent::Cell(cell) => collect_cell(cell, revisions),
            SdtContent::Run(run) => collect_run(run, revisions),
            SdtContent::ContentControl(control) => collect_control(control, revisions),
            SdtContent::RawXml(_) => {}
        }
    }
}

fn collect_revision<'a>(revision: &'a CT_Revision, revisions: &mut Vec<&'a CT_Revision>) {
    revisions.push(revision);
    if let Some(paragraph) = revision.content_paragraph() {
        collect_paragraph(paragraph, revisions);
        return;
    }
    if let RevisionContent::Runs(runs) = revision.content() {
        for boundary in 0..=runs.len() {
            for (_, nested) in revision
                .nested_revisions
                .iter()
                .filter(|(at, _)| *at == boundary)
            {
                collect_revision(nested, revisions);
            }
            if let Some(run) = runs.get(boundary) {
                collect_run(run, revisions);
            }
        }
    } else {
        for (_, nested) in &revision.nested_revisions {
            collect_revision(nested, revisions);
        }
    }
}

pub(crate) fn prepare_semantic_paragraph_projection(
    value: &mut CT_P,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> crate::Result<()> {
    for (_, _, revision) in &mut value.revisions {
        if let Some(paragraph) = revision.physical_content_paragraph_mut_in(capture)? {
            prepare_semantic_paragraph_projection(paragraph, capture)?;
        }
    }
    for (_, _, _, control) in &mut value.content_controls {
        prepare_semantic_control_projection(control, capture)?;
    }
    for run in &mut value.runs {
        prepare_semantic_run_projection(run, capture)?;
    }
    Ok(())
}

fn prepare_semantic_run_projection(
    value: &mut CT_R,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> crate::Result<()> {
    for drawing in value
        .content
        .iter_mut()
        .filter_map(|content| {
            if let crate::text::RunContent::Drawing(drawing) = content {
                Some(drawing)
            } else {
                None
            }
        })
        .chain(value.alt_drawings.iter_mut())
    {
        let shape = drawing
            .anchor
            .as_mut()
            .and_then(|anchor| anchor.shape.as_mut());
        if let Some(shape) = shape {
            if let Some(body) = &mut shape.text_body {
                prepare_semantic_body_projection(&mut body.content, capture)?;
            } else {
                for paragraph in &mut shape.text {
                    prepare_semantic_paragraph_projection(paragraph, capture)?;
                }
            }
        }
    }
    Ok(())
}

fn prepare_semantic_control_projection(
    value: &mut CT_Sdt,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> crate::Result<()> {
    for (_, revision) in value.physical_revisions_mut() {
        if let Some(paragraph) = revision.physical_content_paragraph_mut_in(capture)? {
            prepare_semantic_paragraph_projection(paragraph, capture)?;
        }
    }
    for child in &mut value.content {
        match child {
            SdtContent::Paragraph(p) => prepare_semantic_paragraph_projection(p, capture)?,
            SdtContent::Table(t) => prepare_semantic_table_projection(t, capture)?,
            SdtContent::Row(r) => prepare_semantic_row_projection(r, capture)?,
            SdtContent::Cell(c) => prepare_semantic_cell_projection(c, capture)?,
            SdtContent::Run(r) => prepare_semantic_run_projection(r, capture)?,
            SdtContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,
            SdtContent::RawXml(_) => {}
        }
    }
    Ok(())
}

fn prepare_semantic_table_projection(
    value: &mut CT_Tbl,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> crate::Result<()> {
    for (_, _, control) in &mut value.content_controls {
        prepare_semantic_control_projection(control, capture)?;
    }
    for row in &mut value.rows {
        prepare_semantic_row_projection(row, capture)?;
    }
    Ok(())
}

fn prepare_semantic_row_projection(
    value: &mut CT_Row,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> crate::Result<()> {
    for (_, _, control) in &mut value.content_controls {
        prepare_semantic_control_projection(control, capture)?;
    }
    for cell in &mut value.cells {
        prepare_semantic_cell_projection(cell, capture)?;
    }
    Ok(())
}

fn prepare_semantic_cell_projection(
    value: &mut CT_Tc,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> crate::Result<()> {
    for content in &mut value.content {
        match content {
            CellContent::Paragraph(p) => prepare_semantic_paragraph_projection(p, capture)?,
            CellContent::Table(t) => prepare_semantic_table_projection(t, capture)?,
            CellContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,
        }
    }
    Ok(())
}

/// Whether `prepare_semantic_body_projection` can change a slot. It changes only revisions, which it
/// reaches through paragraphs, controls, tables, rows, cells and the text
/// bodies of run drawings and alternate drawings. A slot holding no revision
/// and no drawing is left exactly as it is, and no error is possible there.
fn semantic_projection_may_touch(content: &BodyContent) -> bool {
    fn paragraph(value: &CT_P) -> bool {
        !value.revisions.is_empty()
            || value
                .content_controls
                .iter()
                .any(|(_, _, _, value)| control(value))
            || value.runs.iter().any(run)
    }
    fn run(value: &CT_R) -> bool {
        !value.alt_drawings.is_empty()
            || value
                .content
                .iter()
                .any(|content| matches!(content, crate::text::RunContent::Drawing(_)))
    }
    fn control(value: &CT_Sdt) -> bool {
        !value.revisions().is_empty()
            || value.content.iter().any(|content| match content {
                SdtContent::Paragraph(value) => paragraph(value),
                SdtContent::Table(value) => table(value),
                SdtContent::Row(value) => row(value),
                SdtContent::Cell(value) => cell(value),
                SdtContent::Run(value) => run(value),
                SdtContent::ContentControl(value) => control(value),
                SdtContent::RawXml(_) => false,
            })
    }
    fn table(value: &CT_Tbl) -> bool {
        value
            .content_controls
            .iter()
            .any(|(_, _, value)| control(value))
            || value.rows.iter().any(row)
    }
    fn row(value: &CT_Row) -> bool {
        value
            .content_controls
            .iter()
            .any(|(_, _, value)| control(value))
            || value.cells.iter().any(cell)
    }
    fn cell(value: &CT_Tc) -> bool {
        value.content.iter().any(|content| match content {
            CellContent::Paragraph(value) => paragraph(value),
            CellContent::Table(value) => table(value),
            CellContent::ContentControl(value) => control(value),
        })
    }
    match content {
        BodyContent::Paragraph(value) => paragraph(value),
        BodyContent::Table(value) => table(value),
        BodyContent::ContentControl(value) => control(value),
        BodyContent::RawXml(_) => false,
    }
}

fn prepare_semantic_body_projection(
    values: &mut [std::sync::Arc<BodyContent>],
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> crate::Result<()> {
    for value in values {
        if !semantic_projection_may_touch(value) {
            continue;
        }
        match std::sync::Arc::make_mut(value) {
            BodyContent::Paragraph(p) => prepare_semantic_paragraph_projection(p, capture)?,
            BodyContent::Table(t) => prepare_semantic_table_projection(t, capture)?,
            BodyContent::ContentControl(c) => prepare_semantic_control_projection(c, capture)?,
            BodyContent::RawXml(_) => {}
        }
    }
    Ok(())
}

fn parse_accepted_revision_content(
    raw_xml: &[u8],
    word_prefixes: &[String],
    input: Option<&crate::document::WordFieldInput>,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> crate::Result<CT_P> {
    // The successful original revision reader owns these boundaries and scope.
    // This later semantic view is checked separately from its raw admission.
    let (content_start, content_end) = revision_content_bounds(raw_xml)?;
    let mut root_reader = Reader::from_reader(raw_xml);
    let prefixes = match root_reader.read_event()? {
        Event::Start(root) | Event::Empty(root) => word_prefixes_at(&root, word_prefixes, None)?,
        _ => {
            return Err(crate::OxmlError::MissingElement(
                "revision source root".into(),
            ));
        }
    };
    let bindings = crate::text::field_scope_bindings(&prefixes);
    let prefix = bindings
        .iter()
        .find_map(|(prefix, uri)| crate::namespace::is_word_namespace_str(uri).then_some(*prefix))
        .ok_or_else(|| crate::OxmlError::MissingElement("revision Word namespace".into()))?;
    let name = if prefix.is_empty() {
        "p".to_owned()
    } else {
        format!("{prefix}:p")
    };
    let opening = format!("<{name}>");
    let closing = format!("</{name}>");
    let chunks = [
        opening.as_bytes(),
        &raw_xml[content_start..content_end],
        closing.as_bytes(),
    ];
    // Same actual paragraph and field constructor roles, before payload growth.
    crate::document::admit_word_field_input(
        crate::document::WordXmlInput::pieces(&chunks),
        &prefixes,
        input.map(crate::document::WordFieldInput::registry),
    )?;
    let paragraph_input = input
        .map(|input| {
            input
                .slice(content_start..content_end)?
                .with_shell(opening.len(), closing.len())
        })
        .transpose()?;
    let bytes = chunks
        .iter()
        .try_fold(0usize, |sum, chunk| sum.checked_add(chunk.len()))
        .ok_or_else(|| {
            crate::OxmlError::InvalidValue("semantic revision source overflow".into())
        })?;
    let mut paragraph_xml = Vec::with_capacity(bytes);
    for chunk in chunks {
        paragraph_xml.extend_from_slice(chunk);
    }
    let mut reader = Reader::from_reader(paragraph_xml.as_slice());
    let start = match reader.read_event()? {
        Event::Start(start) => start,
        _ => {
            return Err(crate::OxmlError::MissingElement(
                "semantic revision paragraph".into(),
            ));
        }
    };
    let cursor = paragraph_input
        .as_ref()
        .map(|input| input.cursor(&paragraph_xml))
        .transpose()?;
    let mut parse_context = Some(crate::document::WordParseContext {
        body_lexicals: None,
        namespace_read: None,
        cursor,
        capture,
    });
    let mut paragraph = CT_P::from_xml_with_revision_facts(
        &mut reader,
        &prefixes,
        Some(&start),
        None,
        parse_context.as_mut(),
        None,
        None,
    )?;
    prepare_semantic_paragraph_projection(&mut paragraph, capture)?;
    Ok(paragraph)
}

fn parse_revision_content_with_facts(
    raw_xml: &[u8],
    word_prefixes: &[String],
    copy_bound: (usize, usize),
    input: Option<&crate::document::WordFieldInput>,
    output: Option<&mut crate::text::WordBlockSourceMaps>,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> crate::Result<(CT_P, RevisionSourceFacts)> {
    let (content_start, content_end) = revision_content_bounds(raw_xml)?;
    let paragraph_input = input
        .map(|input| input.slice(content_start..content_end)?.with_shell(5, 6))
        .transpose()?;
    let mut paragraph_xml = Vec::from(b"<w:p>".as_slice());
    paragraph_xml.extend_from_slice(&raw_xml[content_start..content_end]);
    paragraph_xml.extend_from_slice(b"</w:p>");
    let paragraph_controls = paragraph_input
        .as_ref()
        .map(|input| input.cursor(&paragraph_xml))
        .transpose()?;
    let mut parse_context = Some(crate::document::WordParseContext {
        body_lexicals: None,
        namespace_read: None,
        cursor: paragraph_controls,
        capture,
    });
    let mut paragraph_reader = Reader::from_reader(paragraph_xml.as_slice());
    let mut paragraph_buffer = Vec::new();
    match paragraph_reader.read_event_into(&mut paragraph_buffer)? {
        Event::Start(start) => {
            let mut facts = RevisionSourceFacts::with_copy_bound(copy_bound);
            let mut extras = Vec::new();
            let mut texts = Vec::new();
            let mut nested = crate::text::WordBlockSourceMaps::default();
            let paragraph = CT_P::from_xml_with_read_output(
                &mut paragraph_reader,
                word_prefixes,
                Some(&start),
                parse_context
                    .as_mut()
                    .map(crate::document::WordParseContext::paragraph_inputs),
                crate::text::WordParagraphReadOutput {
                    source_facts: Some(&mut facts),
                    extra_maps: output.as_ref().map(|_| &mut extras),
                    text_facts: output.as_ref().map(|_| &mut texts),
                    nested_maps: output.as_ref().map(|_| &mut nested),
                    ..Default::default()
                },
            )?;
            if let (Some(output), Some(input)) = (output, paragraph_input.as_ref()) {
                nested.paragraph(extras);
                nested.word_texts.push((
                    Vec::new(),
                    Some(crate::text::WordParagraphReadFacts {
                        source_map: Arc::new(input.projection_parts().0.clone()),
                        texts,
                        nested: Default::default(),
                    }),
                ));
                output.append(crate::text::WordBlockComponent::RevisionParagraph, nested);
            }
            Ok((paragraph, facts))
        }
        _ => Err(crate::OxmlError::MissingElement(
            "insertion content".to_owned(),
        )),
    }
}

enum RevisionBodySpan {
    Delimited {
        content_start: usize,
        content_end: usize,
    },
    Empty {
        slash_pos: usize,
        tag_name: Vec<u8>,
    },
}

fn revision_body_span(raw_xml: &[u8]) -> crate::Result<RevisionBodySpan> {
    let mut reader = Reader::from_reader(raw_xml);
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    let content_start = loop {
        match reader.read_event_into(&mut buffer)? {
            Event::Start(_) => break reader.buffer_position() as usize,
            Event::Empty(empty) => {
                let end_pos = reader.buffer_position() as usize;
                let slash_pos = raw_xml[..end_pos]
                    .iter()
                    .rposition(|&byte| byte == b'/')
                    .ok_or_else(|| {
                        crate::OxmlError::MissingElement("insertion close tag".to_owned())
                    })?;
                return Ok(RevisionBodySpan::Empty {
                    slash_pos,
                    tag_name: empty.name().as_ref().to_vec(),
                });
            }
            Event::Eof => {
                return Err(crate::OxmlError::MissingElement(
                    "insertion element".to_owned(),
                ));
            }
            _ => {}
        }
        buffer.clear();
    };
    let content_end = raw_xml
        .iter()
        .enumerate()
        .rev()
        .find_map(|(index, byte)| (*byte == b'<').then_some(index))
        .ok_or_else(|| crate::OxmlError::MissingElement("insertion close tag".to_owned()))?;
    Ok(RevisionBodySpan::Delimited {
        content_start,
        content_end,
    })
}

fn revision_content_bounds(raw_xml: &[u8]) -> crate::Result<(usize, usize)> {
    match revision_body_span(raw_xml)? {
        RevisionBodySpan::Delimited {
            content_start,
            content_end,
        } => Ok((content_start, content_end)),
        RevisionBodySpan::Empty { .. } => Ok((0, 0)),
    }
}

fn ensure_revision_word_prefix_is_mutable(raw_xml: &[u8]) -> crate::Result<()> {
    let mut reader = Reader::from_reader(raw_xml);
    let mut buffer = Vec::new();
    let root = match reader.read_event_into(&mut buffer)? {
        Event::Start(root) | Event::Empty(root) => root,
        _ => {
            return Err(crate::OxmlError::MissingElement(
                "revision start".to_owned(),
            ));
        }
    };
    for attribute in root.attributes() {
        let attribute = attribute?;
        if attribute.key.as_ref() != b"xmlns:w" {
            continue;
        }
        let namespace =
            attribute.decoded_and_normalized_value(XmlVersion::Implicit1_0, root.decoder())?;
        if !crate::namespace::is_word_namespace_str(namespace.as_ref()) {
            return Err(crate::OxmlError::InvalidValue(
                "revision binds the reserved w prefix to a foreign namespace".to_owned(),
            ));
        }
    }
    Ok(())
}

pub(crate) fn revision_kind(name: &[u8], prefixes: &[String]) -> Option<RevisionKind> {
    let local = match name.iter().position(|byte| *byte == b':') {
        Some(colon) => &name[colon + 1..],
        None => name,
    };
    is_word_element(name, local, prefixes)
        .then(|| revision_kind_for_local(local))
        .flatten()
}

pub(crate) fn revision_kind_for_local(local: &[u8]) -> Option<RevisionKind> {
    [
        (b"ins".as_slice(), RevisionKind::Insertion),
        (b"del".as_slice(), RevisionKind::Deletion),
        (b"moveFrom".as_slice(), RevisionKind::MoveFrom),
        (b"moveTo".as_slice(), RevisionKind::MoveTo),
        (b"rPrChange".as_slice(), RevisionKind::RunPropertyChange),
        (
            b"pPrChange".as_slice(),
            RevisionKind::ParagraphPropertyChange,
        ),
        (b"tblPrChange".as_slice(), RevisionKind::TablePropertyChange),
        (
            b"sectPrChange".as_slice(),
            RevisionKind::SectionPropertyChange,
        ),
    ]
    .into_iter()
    .find_map(|(name, kind)| (name == local).then_some(kind))
}

fn parse_content(
    reader: &mut Reader<&[u8]>,
    kind: RevisionKind,
    word_prefixes: &[String],
    cursor: Option<&crate::document::ControlSourceCursor<'_>>,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> crate::Result<(RevisionContent, Vec<(usize, CT_Revision)>)> {
    let mut runs = Vec::new();
    let mut nested_revisions = Vec::new();
    let mut buffer = Vec::new();
    loop {
        let event_start = reader.buffer_position();
        match reader.read_event_into(&mut buffer)? {
            Event::Start(start) => {
                let prefixes = word_prefixes_at(&start, word_prefixes, None)?;
                let name = start.name();
                let local = start.local_name();
                let action = RevisionContentAction::for_names(
                    Some(kind),
                    local.as_ref(),
                    is_word_element(name.as_ref(), local.as_ref(), &prefixes),
                    false,
                );
                if action == RevisionContentAction::Run {
                    runs.push(CT_R::from_xml_with_prefixes_and_root_in(
                        reader,
                        &prefixes,
                        Some(&start),
                        None,
                        cursor,
                        capture,
                    )?);
                } else if action == RevisionContentAction::NestedRevision {
                    let raw = crate::raw_xml::capture_element(reader, &start)?;
                    let mapped = cursor.and_then(|cursor| {
                        cursor.field_input(
                            crate::document::CursorReadPosition::from_slice(reader),
                            event_start..reader.buffer_position(),
                            &raw,
                        )
                    });
                    if let Some(revision) = CT_Revision::from_raw_with_input(
                        raw,
                        &prefixes,
                        true,
                        mapped.as_ref(),
                        capture,
                    )? {
                        nested_revisions.push((runs.len(), revision));
                    }
                } else if action == RevisionContentAction::Hyperlink {
                    parse_run_content_container(
                        reader,
                        b"hyperlink",
                        &prefixes,
                        &mut runs,
                        &mut nested_revisions,
                        cursor,
                        capture,
                    )?;
                } else if action == RevisionContentAction::PriorRunProperties {
                    let raw = crate::raw_xml::capture_element(reader, &start)?;
                    return Ok((
                        RevisionContent::PriorRunProperties(Box::new(parse_scoped_rpr(
                            &raw,
                            word_prefixes,
                        )?)),
                        nested_revisions,
                    ));
                } else if action == RevisionContentAction::PriorParagraphProperties {
                    let raw = crate::raw_xml::capture_element(reader, &start)?;
                    return Ok((
                        RevisionContent::PriorParagraphProperties(Box::new(parse_scoped_ppr(
                            &raw,
                            word_prefixes,
                        )?)),
                        nested_revisions,
                    ));
                } else if action == RevisionContentAction::PriorTableProperties {
                    let owner_bindings =
                        crate::numbering::local_namespace_overrides(&start, word_prefixes)?;
                    return Ok((
                        RevisionContent::PriorTableProperties(Box::new(
                            CT_TblPr::from_xml_with_prefixes_and_owner_bindings(
                                reader,
                                &prefixes,
                                &owner_bindings,
                            )?,
                        )),
                        nested_revisions,
                    ));
                } else if action == RevisionContentAction::PriorSectionProperties {
                    let local_bindings = crate::numbering::local_namespace_overrides(&start, &[])?;
                    let owner_bindings = crate::numbering::merged_owner_bindings(
                        &crate::numbering::namespace_bindings(word_prefixes),
                        &local_bindings,
                    );
                    return Ok((
                        RevisionContent::PriorSectionProperties(Box::new(
                            CT_SectPr::from_xml_with_prefixes_owner_bindings_and_root(
                                reader,
                                &prefixes,
                                &owner_bindings,
                                Some(&start),
                                None,
                            )?,
                        )),
                        nested_revisions,
                    ));
                } else {
                    reader.read_to_end_into(name, &mut Vec::new())?;
                }
            }
            Event::Empty(start) => {
                let prefixes = word_prefixes_at(&start, word_prefixes, None)?;
                let local = start.local_name();
                if RevisionContentAction::for_names(
                    Some(kind),
                    local.as_ref(),
                    is_word_element(start.name().as_ref(), local.as_ref(), &prefixes),
                    true,
                ) == RevisionContentAction::NestedRevision
                {
                    let raw = capture_empty_element(&start)?;
                    let mapped = cursor.and_then(|cursor| {
                        cursor.field_input(
                            crate::document::CursorReadPosition::from_slice(reader),
                            event_start..reader.buffer_position(),
                            &raw,
                        )
                    });
                    if let Some(revision) = CT_Revision::from_raw_with_input(
                        raw,
                        &prefixes,
                        true,
                        mapped.as_ref(),
                        capture,
                    )? {
                        nested_revisions.push((runs.len(), revision));
                    }
                }
            }
            Event::End(_) | Event::Eof => break,
            _ => {}
        }
        buffer.clear();
    }
    if runs.is_empty() {
        Ok((RevisionContent::Marker, nested_revisions))
    } else {
        Ok((RevisionContent::Runs(runs), nested_revisions))
    }
}

struct RunContainerFrame {
    closing_local: Vec<u8>,
    prefixes: Arc<Vec<String>>,
}

// No declaration means the actual decoder would retain exactly this scope.
// Stop at the first declaration so its decoder/error order stays authoritative.
fn revision_scope_at(
    start: &quick_xml::events::BytesStart<'_>,
    inherited: &Arc<Vec<String>>,
) -> crate::Result<Arc<Vec<String>>> {
    for attribute in start.attributes() {
        let attribute = attribute?;
        let name = attribute.key.as_ref();
        if name == b"xmlns" || name.starts_with(b"xmlns:") {
            return Ok(Arc::new(
                word_prefixes_at(start, inherited, None)?.into_owned(),
            ));
        }
    }
    Ok(Arc::clone(inherited))
}

fn parse_run_content_container(
    reader: &mut Reader<&[u8]>,
    closing_local: &[u8],
    word_prefixes: &[String],
    runs: &mut Vec<CT_R>,
    nested_revisions: &mut Vec<(usize, CT_Revision)>,
    cursor: Option<&crate::document::ControlSourceCursor<'_>>,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> crate::Result<()> {
    let mut frames = vec![RunContainerFrame {
        closing_local: closing_local.to_vec(),
        prefixes: Arc::new(word_prefixes.to_vec()),
    }];
    let mut buffer = Vec::new();
    loop {
        let event_start = reader.buffer_position();
        match reader.read_event_into(&mut buffer)? {
            Event::Start(start) => {
                let prefixes =
                    revision_scope_at(&start, &frames.last().expect("container frame").prefixes)?;
                let name = start.name();
                let local = start.local_name();
                let action = RevisionContentAction::for_names(
                    None,
                    local.as_ref(),
                    is_word_element(name.as_ref(), local.as_ref(), &prefixes),
                    false,
                );
                if action == RevisionContentAction::Run {
                    runs.push(CT_R::from_xml_with_prefixes_and_root_in(
                        reader,
                        &prefixes,
                        Some(&start),
                        None,
                        cursor,
                        capture,
                    )?);
                } else if action == RevisionContentAction::NestedRevision {
                    let raw = crate::raw_xml::capture_element(reader, &start)?;
                    let mapped = cursor.and_then(|cursor| {
                        cursor.field_input(
                            crate::document::CursorReadPosition::from_slice(reader),
                            event_start..reader.buffer_position(),
                            &raw,
                        )
                    });
                    if let Some(revision) = CT_Revision::from_raw_with_input(
                        raw,
                        &prefixes,
                        true,
                        mapped.as_ref(),
                        capture,
                    )? {
                        nested_revisions.push((runs.len(), revision));
                    }
                } else if action == RevisionContentAction::Hyperlink {
                    frames.push(RunContainerFrame {
                        closing_local: b"hyperlink".to_vec(),
                        prefixes,
                    });
                } else {
                    reader.read_to_end_into(name, &mut Vec::new())?;
                }
            }
            Event::Empty(start) => {
                let prefixes =
                    revision_scope_at(&start, &frames.last().expect("container frame").prefixes)?;
                let local = start.local_name();
                if RevisionContentAction::for_names(
                    None,
                    local.as_ref(),
                    is_word_element(start.name().as_ref(), local.as_ref(), &prefixes),
                    true,
                ) == RevisionContentAction::NestedRevision
                {
                    let raw = capture_empty_element(&start)?;
                    let mapped = cursor.and_then(|cursor| {
                        cursor.field_input(
                            crate::document::CursorReadPosition::from_slice(reader),
                            event_start..reader.buffer_position(),
                            &raw,
                        )
                    });
                    if let Some(revision) = CT_Revision::from_raw_with_input(
                        raw,
                        &prefixes,
                        true,
                        mapped.as_ref(),
                        capture,
                    )? {
                        nested_revisions.push((runs.len(), revision));
                    }
                }
            }
            Event::End(end)
                if frames.last().is_some_and(|frame| {
                    is_word_element(end.name().as_ref(), &frame.closing_local, &frame.prefixes)
                }) =>
            {
                frames.pop();
                if frames.is_empty() {
                    break;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buffer.clear();
    }
    Ok(())
}

fn required_word_attribute(
    start: &quick_xml::events::BytesStart<'_>,
    local: &[u8],
    prefixes: &[String],
) -> crate::Result<String> {
    optional_word_attribute(start, local, prefixes)?.ok_or_else(|| {
        crate::OxmlError::MissingElement(format!("w:{} attribute", String::from_utf8_lossy(local)))
    })
}

fn optional_word_attribute(
    start: &quick_xml::events::BytesStart<'_>,
    local: &[u8],
    prefixes: &[String],
) -> crate::Result<Option<String>> {
    for attribute in start.attributes() {
        let attribute = attribute?;
        let key = attribute.key.as_ref();
        let Some(separator) = key.iter().position(|byte| *byte == b':') else {
            continue;
        };
        if key.get(separator + 1..) == Some(local)
            && prefixes
                .iter()
                .any(|prefix| prefix.as_bytes() == &key[..separator])
        {
            return Ok(Some(
                attribute
                    .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())?
                    .into_owned(),
            ));
        }
    }
    Ok(None)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::namespace::W_NS;
    use crate::text::RunContent;

    // Shared by the three exact revision-closure oracle tests below.
    fn assert_revision_raw_owner(
        output: &str,
        expected: &str,
        expected_namespace: &str,
        owner: &[&str],
    ) -> std::ops::Range<usize> {
        assert_eq!(output.matches(expected).count(), 1, "{output}");
        let offset = output.match_indices(expected).next().unwrap().0;
        let mut reader = quick_xml::NsReader::from_str(output);
        let mut path: Vec<(bool, String)> = Vec::new();
        let mut selected_depth = None;
        loop {
            let before = reader.buffer_position() as usize;
            let (namespace, event) = reader.read_resolved_event().unwrap();
            let word = matches!(namespace, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == W_NS.as_bytes());
            let selected_namespace = matches!(namespace, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == expected_namespace.as_bytes());
            let start = matches!(&event, quick_xml::events::Event::Start(_));
            match event {
                quick_xml::events::Event::Start(element)
                | quick_xml::events::Event::Empty(element) => {
                    if before == offset {
                        assert!(selected_namespace, "{expected}");
                        assert_eq!(
                            path,
                            owner
                                .iter()
                                .map(|local| (true, (*local).to_owned()))
                                .collect::<Vec<_>>()
                        );
                        assert_eq!(start, !expected.ends_with("/>"));
                        for attribute in element.attributes() {
                            let attribute = attribute.unwrap();
                            let key = attribute.key.as_ref();
                            if key == b"xmlns" || key.starts_with(b"xmlns:") {
                                continue;
                            }
                            let (namespace, _) = reader.resolver().resolve_attribute(attribute.key);
                            assert!(
                                matches!(namespace, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == expected_namespace.as_bytes()),
                                "{expected}"
                            );
                        }
                        if !start {
                            let end = reader.buffer_position() as usize;
                            assert_eq!(&output[offset..end], expected);
                            return offset..end;
                        }
                        selected_depth = Some(path.len());
                    }
                    if start {
                        path.push((
                            word,
                            String::from_utf8(element.local_name().as_ref().to_vec()).unwrap(),
                        ));
                    }
                }
                quick_xml::events::Event::End(_) => {
                    path.pop().unwrap();
                    if selected_depth == Some(path.len()) {
                        assert!(selected_namespace, "{expected}");
                        let end = reader.buffer_position() as usize;
                        assert_eq!(&output[offset..end], expected);
                        return offset..end;
                    }
                }
                quick_xml::events::Event::Eof => {
                    panic!("missing qualified physical operand: {expected}")
                }
                _ => {}
            }
        }
    }

    #[test]
    fn prior_section_properties_preserve_inherited_opaque_names_when_serialized() {
        use quick_xml::{name::ResolveResult, reader::NsReader};
        let relationships = crate::namespace::R_NS;
        let mut observations = 0;
        for (label, section_attributes, expected_uri) in [
            ("inherited", "", "urn:prior"),
            ("local", " xmlns:x='urn:section'", "urn:section"),
            (
                "root_attributes",
                " x:root='a&amp;b' plain='unqualified'",
                "urn:prior",
            ),
        ] {
            let raw = format!(
                "<w:sectPrChange xmlns:w='{W_NS}' xmlns:x='urn:prior' xmlns:rel='{relationships}' w:id='401' w:author='Ada'><w:sectPr{section_attributes}><x:headerReference x:type='default' rel:id='decoy'/><w:headerReference w:type='default' rel:id='h1'/><x:payload keep='a&amp;b'><x:inner xmlns:x='urn:child' x:flag='local'/><x:inner x:flag='parent'/></x:payload><x:footerReference x:type='even' rel:id='decoy'/></w:sectPr></w:sectPrChange>"
            );
            let revision = CT_Revision::from_raw(raw.as_bytes().to_vec(), &[])
                .expect("F401 prior fixture must return Some on OLD before any semantic RED");
            assert_eq!(revision.kind(), RevisionKind::SectionPropertyChange);
            assert_eq!(revision.id(), 401);
            assert_eq!(revision.author(), "Ada");
            assert_eq!(revision.retained_xml(), raw.as_bytes());
            let RevisionContent::PriorSectionProperties(properties) = revision.content() else {
                panic!("F401 prior fixture must genuinely admit PriorSectionProperties on OLD")
            };
            assert_eq!(properties.header_refs.len(), 1);
            assert_eq!(properties.header_refs[0].rel_id, "h1");
            assert!(properties.footer_refs.is_empty());
            eprintln!(
                "F401_PRIOR_ADMITTED case={label} some=true variant=PriorSectionProperties raw_exact=true"
            );
            let mut section = properties.as_ref().clone();
            for epoch in ["projected", "ordinary_reopen"] {
                assert_eq!(
                    section
                        .header_refs
                        .iter()
                        .map(|reference| (
                            reference.hdr_ftr_type.to_str(),
                            reference.rel_id.as_str()
                        ))
                        .collect::<Vec<_>>(),
                    [("default", "h1")],
                    "{label}/{epoch}"
                );
                assert!(section.footer_refs.is_empty(), "{label}/{epoch}");
                let mut writer = quick_xml::Writer::new(Vec::new());
                section.to_xml(&mut writer).unwrap();
                let output = writer.into_inner();
                let wrapped = format!(
                    "<w:document xmlns:w='{W_NS}' xmlns:r='{relationships}'><w:body>{}</w:body></w:document>",
                    String::from_utf8_lossy(&output)
                );
                let mut reader = NsReader::from_reader(wrapped.as_bytes());
                let mut facts = Vec::new();
                loop {
                    match reader.read_event().unwrap() {
                        quick_xml::events::Event::Start(element)
                        | quick_xml::events::Event::Empty(element) => {
                            let local = element.local_name();
                            if !matches!(
                                local.as_ref(),
                                b"sectPr"
                                    | b"headerReference"
                                    | b"footerReference"
                                    | b"payload"
                                    | b"inner"
                            ) {
                                continue;
                            }
                            let uri = match reader.resolver().resolve_element(element.name()).0 {
                                ResolveResult::Bound(namespace) => {
                                    String::from_utf8(namespace.as_ref().to_vec()).unwrap()
                                }
                                namespace => panic!(
                                    "{label}/{epoch}: lost projected element namespace {element:?}: {namespace:?}"
                                ),
                            };
                            let mut attributes = Vec::new();
                            for attribute in element.attributes() {
                                let attribute = attribute.unwrap();
                                let key = attribute.key.as_ref();
                                if key == b"xmlns" || key.starts_with(b"xmlns:") {
                                    continue;
                                }
                                let (namespace, name) =
                                    reader.resolver().resolve_attribute(attribute.key);
                                let namespace = match namespace {
                                    ResolveResult::Bound(namespace) => {
                                        String::from_utf8(namespace.as_ref().to_vec()).unwrap()
                                    }
                                    ResolveResult::Unbound => String::new(),
                                    namespace => panic!(
                                        "{label}/{epoch}: lost projected attribute namespace {attribute:?}: {namespace:?}"
                                    ),
                                };
                                attributes.push((
                                    namespace,
                                    String::from_utf8(name.as_ref().to_vec()).unwrap(),
                                    attribute
                                        .decoded_and_normalized_value(
                                            quick_xml::XmlVersion::Implicit1_0,
                                            element.decoder(),
                                        )
                                        .unwrap()
                                        .into_owned(),
                                ));
                            }
                            attributes.sort();
                            facts.push((
                                String::from_utf8(local.as_ref().to_vec()).unwrap(),
                                uri,
                                attributes,
                            ));
                        }
                        quick_xml::events::Event::Eof => break,
                        _ => {}
                    }
                }
                let root_attributes = if label == "root_attributes" {
                    vec![
                        (String::new(), "plain".to_owned(), "unqualified".to_owned()),
                        (expected_uri.to_owned(), "root".to_owned(), "a&b".to_owned()),
                    ]
                } else {
                    vec![]
                };
                assert_eq!(
                    facts,
                    vec![
                        ("sectPr".into(), W_NS.into(), root_attributes),
                        (
                            "headerReference".into(),
                            expected_uri.into(),
                            vec![
                                (relationships.into(), "id".into(), "decoy".into()),
                                (expected_uri.into(), "type".into(), "default".into()),
                            ]
                        ),
                        (
                            "headerReference".into(),
                            W_NS.into(),
                            vec![
                                (relationships.into(), "id".into(), "h1".into()),
                                (W_NS.into(), "type".into(), "default".into()),
                            ]
                        ),
                        (
                            "payload".into(),
                            expected_uri.into(),
                            vec![(String::new(), "keep".into(), "a&b".into())]
                        ),
                        (
                            "inner".into(),
                            "urn:child".into(),
                            vec![("urn:child".into(), "flag".into(), "local".into())]
                        ),
                        (
                            "inner".into(),
                            expected_uri.into(),
                            vec![(expected_uri.into(), "flag".into(), "parent".into())]
                        ),
                        (
                            "footerReference".into(),
                            expected_uri.into(),
                            vec![
                                (relationships.into(), "id".into(), "decoy".into()),
                                (expected_uri.into(), "type".into(), "even".into()),
                            ]
                        ),
                    ],
                    "{label}/{epoch}: exact projected names/attributes/count/order"
                );
                let text = String::from_utf8_lossy(&output);
                assert!(text.contains("keep='a&amp;b'"), "{label}/{epoch}: {text}");
                assert!(
                    text.contains(
                        "<x:inner xmlns:x='urn:child' x:flag='local'/><x:inner x:flag='parent'/>"
                    ),
                    "{label}/{epoch}: {text}"
                );
                assert_eq!(
                    revision.retained_xml(),
                    raw.as_bytes(),
                    "projection write changes no retained revision bytes"
                );
                observations += 1;
                if epoch == "projected" {
                    section = CT_Document::from_xml(wrapped.as_bytes())
                        .unwrap()
                        .body
                        .sect_pr
                        .unwrap();
                }
            }
        }
        assert_eq!(observations, 6);
        println!(
            "F401_PRIOR cases=3 epochs=2 observations=6 admitted=true raw_exact=true projected_custody=true"
        );
    }

    // F-X298 stage 2g, review pass 4 D1: the text-box body projection inside
    // revision content detaches only a slot it can change.
    #[test]
    fn fx298_semantic_body_projection_detaches_only_revision_slots() {
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body>{}</w:body></w:document>"#,
            r#"<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:ins w:id="1" w:author="R" w:date="2024-01-01T00:00:00Z"><w:r><w:t>b</w:t></w:r></w:ins></w:p><w:p><w:r><w:t>c</w:t></w:r></w:p><w:p><w:r><w:t>d</w:t></w:r></w:p>"#
        );
        let document = CT_Document::from_xml(xml.as_bytes()).unwrap();
        let mut copy = document.body.content.clone();
        prepare_semantic_body_projection(&mut copy, None).unwrap();
        let detached = (0..copy.len())
            .filter(|slot| !Arc::ptr_eq(&copy[*slot], &document.body.content[*slot]))
            .collect::<Vec<_>>();
        eprintln!("FX298_REVISION_PROJECTION_SEMANTIC_READY {detached:?}");
        assert_eq!(detached, vec![1], "only the revision slot detaches");
    }

    fn revision_identity_context() -> Vec<String> {
        vec![
            crate::numbering::namespace_binding("w", W_NS),
            "w".to_owned(),
            crate::numbering::namespace_binding("v", "urn:producer"),
            crate::numbering::namespace_binding("", ""),
        ]
    }

    #[test]
    fn deleted_hyperlink_frames_preserve_alias_scope_empty_events_and_reader_boundary() {
        let raw = format!(
            "<w:del xmlns:w=\"{W_NS}\" xmlns:q=\"{W_NS}\" w:id=\"1\" w:author=\"A\"><w:hyperlink><q:hyperlink xmlns:w=\"urn:foreign\"><w:r><w:delText>foreign</w:delText></w:r><q:r><q:delText>nested</q:delText></q:r><q:ins q:id=\"2\" q:author=\"A\"/><q:hyperlink/></q:hyperlink><w:r><w:delText>tail</w:delText></w:r></w:hyperlink></w:del>"
        );
        let revision = CT_Revision::from_raw(raw.into_bytes(), &[]).unwrap();
        let RevisionContent::Runs(runs) = revision.content() else {
            panic!("runs")
        };
        assert_eq!(
            runs.iter().map(CT_R::text).collect::<Vec<_>>(),
            ["nested", "tail"]
        );
        assert_eq!(revision.nested_revisions()[0].0, 1);
        let mut reader = Reader::from_reader(b"<w:hyperlink><w:hyperlink/><w:r><w:delText>inside</w:delText></w:r></w:hyperlink><w:r/>".as_slice());
        reader.read_event().unwrap();
        let mut runs = Vec::new();
        parse_run_content_container(
            &mut reader,
            b"hyperlink",
            &["w".into()],
            &mut runs,
            &mut Vec::new(),
            None,
            None,
        )
        .unwrap();
        assert_eq!(runs[0].text(), "inside");
        assert!(
            matches!(reader.read_event().unwrap(), Event::Empty(start) if start.name().as_ref() == b"w:r")
        );
    }

    #[test]
    fn deleted_hyperlink_containers_schedule_zero_weight_source_depth() {
        const CHILD: &str = "RDOCX_C1_DELETED_HYPERLINK_CHILD";
        if std::env::var_os(CHILD).is_none() {
            let output = std::process::Command::new(std::env::current_exe().unwrap())
                .args(["--exact", "revision::tests::deleted_hyperlink_containers_schedule_zero_weight_source_depth", "--nocapture"])
                .env(CHILD, "1").output().unwrap();
            assert!(
                output.status.success(),
                "finite isolated worker failed: {}",
                String::from_utf8_lossy(&output.stderr)
            );
            return;
        }
        std::thread::Builder::new().stack_size(512 * 1024).spawn(|| {
            let depth = 4096;
            let raw = format!("<w:del xmlns:w=\"{}\" w:id=\"1\" w:author=\"A\">{}<w:r><w:delText>x</w:delText></w:r>{}</w:del>", crate::namespace::W_NS, "<w:hyperlink>".repeat(depth), "</w:hyperlink>".repeat(depth));
            validate_revision_nesting_depth(raw.as_bytes(), &[]).unwrap();
            let revision = CT_Revision::from_raw(raw.into_bytes(), &[]).expect("one revision with flattened hyperlink runs");
            let RevisionContent::Runs(runs) = revision.content() else { panic!("runs") };
            assert_eq!(runs.len(), 1);
            assert_eq!(runs[0].text(), "x");
        }).unwrap().join().unwrap();
    }

    #[test]
    fn revision_identity_reordered_context_preserves_marker_and_nested_projection() {
        let context = revision_identity_context();
        let mut reordered = context.clone();
        reordered.rotate_left(2);
        let mut outcomes = Vec::new();
        for (label, raw) in [
            ("empty marker", br#"<w:ins w:id="7" w:author="Ada"/>"#.as_slice()),
            ("nested projection", br#"<w:ins w:id="7" w:author="Ada"><w:r><w:t>kept</w:t><v:opaque v:flag="preserved"/></w:r><w:del w:id="8" w:author="Ben"><w:r><w:delText>old</w:delText></w:r></w:del></w:ins>"#.as_slice()),
        ] {
            let left = CT_Revision::from_raw(raw.to_vec(), &context).unwrap();
            let right = CT_Revision::from_raw(raw.to_vec(), &reordered).unwrap();
            assert_eq!(left.parse_word_prefixes, context);
            assert_eq!(right.parse_word_prefixes, reordered);
            assert_eq!(left.raw_xml, raw);
            assert_eq!(right.raw_xml, raw);
            let mut writer = quick_xml::Writer::new(Vec::new());
            left.write_xml_with_role_override(&mut writer, None, crate::text::XmlWriteRole::Source, None, None).unwrap();
            assert_eq!(writer.into_inner(), raw);
            if label == "nested projection" {
                assert_eq!(left.nested_revisions().len(), 1);
                assert_eq!(left.nested_revisions()[0].1.author(), "Ben");
                assert_eq!(left.content_paragraph().unwrap().runs[0].text(), "kept");
            }
            outcomes.push((label, left == right));
        }
        assert!(outcomes.iter().all(|(_, equal)| *equal), "{outcomes:?}");
    }

    #[test]
    fn revision_identity_keeps_complete_namespace_values_and_multiplicity() {
        let context = revision_identity_context();
        let raw = br#"<w:ins w:id="7" w:author="Ada"><w:r><w:t>kept</w:t><v:opaque v:flag="preserved"/></w:r></w:ins>"#;
        let baseline = CT_Revision::from_raw(raw.to_vec(), &context).unwrap();
        for namespace in ["urn:other-producer", W_NS] {
            let mut changed = context.clone();
            changed[2] = crate::numbering::namespace_binding("v", namespace);
            if namespace == W_NS {
                changed.push("v".to_owned());
            }
            let changed = CT_Revision::from_raw(raw.to_vec(), &changed).unwrap();
            assert_eq!(changed.raw_xml, baseline.raw_xml);
            assert_ne!(changed, baseline);
        }
        for default in [Some("urn:default"), None] {
            let mut changed = context.clone();
            changed.pop();
            if let Some(default) = default {
                changed.push(crate::numbering::namespace_binding("", default));
            }
            assert_ne!(
                CT_Revision::from_raw(raw.to_vec(), &changed).unwrap(),
                baseline
            );
        }
        let mut duplicated = context.clone();
        duplicated.push(context[2].clone());
        assert_ne!(
            CT_Revision::from_raw(raw.to_vec(), &duplicated).unwrap(),
            baseline
        );
    }

    #[test]
    fn revision_identity_preserves_physical_projection_edit_and_parse_policy() {
        let context = revision_identity_context();
        let raw =
            br#"<w:del w:id="7" w:author="Ada"><w:r><w:delText>old</w:delText></w:r></w:del>"#;
        let baseline = CT_Revision::from_raw(raw.to_vec(), &context).unwrap();
        let mut physical = baseline.clone();
        physical
            .physical_content_paragraph_mut()
            .unwrap()
            .unwrap()
            .runs[0] = CT_R::new("physical");
        assert_eq!(physical.raw_xml, baseline.raw_xml);
        assert_eq!(physical.parse_word_prefixes, context);
        assert_ne!(physical, baseline);
        assert_ne!(
            CT_Revision::from_raw_with_input(raw.to_vec(), &context, false, None, None)
                .unwrap()
                .unwrap(),
            baseline
        );
        let insertion = br#"<w:ins w:id="7" w:author="Ada"><w:r><w:t>kept</w:t><v:opaque v:flag="preserved"/></w:r></w:ins>"#;
        let original = CT_Revision::from_raw(insertion.to_vec(), &context).unwrap();
        let mut edited = original.clone();
        assert!(
            edited
                .edit_accepted_paragraph(|paragraph| {
                    paragraph.runs[0] = CT_R::new("edited");
                    Ok(true)
                })
                .unwrap()
        );
        assert_eq!(edited.parse_word_prefixes, context);
        assert_eq!(edited.content_paragraph().unwrap().runs[0].text(), "edited");
        assert_ne!(edited, original);
        assert_eq!(original.raw_xml, insertion);
        let changed_opaque = String::from_utf8(insertion.to_vec())
            .unwrap()
            .replace("preserved", "changed");
        assert_ne!(
            CT_Revision::from_raw(changed_opaque.into_bytes(), &context).unwrap(),
            original
        );
    }

    fn nested_insertions(depth: usize) -> Vec<u8> {
        let mut xml = format!(r#"<w:ins xmlns:w="{W_NS}" w:id="0" w:author="Ada">"#);
        for id in 1..depth {
            xml.push_str(&format!(r#"<w:ins w:id="{id}" w:author="Ada">"#));
        }
        xml.push_str("<w:r><w:t>visible</w:t></w:r>");
        for _ in 0..depth {
            xml.push_str("</w:ins>");
        }
        xml.into_bytes()
    }

    #[test]
    fn c1_revision_prior_properties_started_empty_and_empty_event_are_distinct() {
        let prefixes = ["w".to_owned()];
        let bad_run = r#"<w:r><w:commentReference w:id="bad"/></w:r>"#;
        assert!(crate::text::parse_run_raw(bad_run.as_bytes(), &prefixes, None).is_err());
        for (kind, property) in [
            ("rPrChange", "rPr"),
            ("pPrChange", "pPr"),
            ("tblPrChange", "tblPr"),
            ("sectPrChange", "sectPr"),
        ] {
            for empty in [false, true] {
                let prior = if empty {
                    format!("<w:{property}/>")
                } else {
                    format!("<w:{property}></w:{property}>")
                };
                let raw = format!(r#"<w:{kind} w:id="1" w:author="A">{prior}{bad_run}</w:{kind}>"#);
                crate::text::PARSED_RUN_CONSTRUCTIONS.set(0);
                let revision = CT_Revision::from_raw(raw.into_bytes(), &prefixes);
                assert_eq!(revision.is_none(), empty, "{kind}, empty={empty}");
                assert_eq!(
                    crate::text::PARSED_RUN_CONSTRUCTIONS.get(),
                    usize::from(empty)
                );
            }
        }
    }

    #[test]
    fn c1_revision_checked_root_records_only_actual_resource_failure() {
        let deep = format!(
            "{}<w:r/>{}",
            "<w:sdt><w:sdtContent>".repeat(257),
            "</w:sdtContent></w:sdt>".repeat(257)
        );
        for (body, resource) in [
            (
                format!(r#"<w:r><w:commentReference w:id="bad"/></w:r>{deep}"#),
                false,
            ),
            (deep, true),
        ] {
            let raw = format!(r#"<w:ins w:id="1" w:author="A">{body}</w:ins>"#);
            let registry = std::sync::Arc::new(std::sync::Mutex::new(
                crate::text::FieldOriginRegistry::default(),
            ));
            let input = crate::document::WordFieldInput::produced(
                crate::document::WordSourceMap::generated(raw.len()),
                std::sync::Arc::clone(&registry),
            );
            let parsed = CT_Revision::from_raw_with_input(
                raw.into_bytes(),
                &["w".into()],
                true,
                Some(&input),
                None,
            );
            if resource {
                assert_eq!(
                    parsed.unwrap_err().to_string(),
                    input.resource_failure().unwrap().to_string()
                );
                let valid = br#"<w:ins w:id="3" w:author="A"><w:r><w:t>next</w:t></w:r></w:ins>"#;
                let next_input = crate::document::WordFieldInput::produced(
                    crate::document::WordSourceMap::generated(valid.len()),
                    std::sync::Arc::clone(&registry),
                );
                ORDERED_DIAGNOSTIC_REVISION_PARSE_CALLS.set(0);
                assert!(
                    CT_Revision::from_raw_with_input(
                        valid.to_vec(),
                        &["w".into()],
                        true,
                        Some(&next_input),
                        None
                    )
                    .is_err()
                );
                assert_eq!(
                    ORDERED_DIAGNOSTIC_REVISION_PARSE_CALLS.get(),
                    0,
                    "sticky checked refusal precedes factory growth"
                );
                assert!(
                    CT_Revision::from_raw(valid.to_vec(), &["w".into()]).is_some(),
                    "legacy Option parsing has no ambient checked ledger"
                );
            } else {
                assert!(parsed.unwrap().is_none());
            }
            assert_eq!(input.resource_failure().is_some(), resource);
        }
    }

    #[test]
    fn c1_revision_shared_depth_precedes_bad_header_without_changing_boundary() {
        assert_eq!(MAX_REVISION_NESTING_DEPTH, 32);
        let prefixes = ["w".to_owned()];
        let over = format!(
            r#"<w:ins w:id="bad">{}</w:ins>"#,
            std::str::from_utf8(&nested_insertions(32)).unwrap()
        );
        let error =
            CT_Revision::try_from_raw(over.into_bytes(), &prefixes, true, None).unwrap_err();
        assert!(
            error
                .to_string()
                .contains("revision nesting depth exceeds reader limit")
        );
        let within = format!(
            r#"<w:ins w:id="bad">{}</w:ins>"#,
            std::str::from_utf8(&nested_insertions(31)).unwrap()
        );
        let error =
            CT_Revision::try_from_raw(within.into_bytes(), &prefixes, true, None).unwrap_err();
        assert!(
            !error
                .to_string()
                .contains("revision nesting depth exceeds reader limit")
        );
    }

    #[test]
    fn revision_nesting_depth_is_bounded_before_recursive_projection() {
        let prefixes = ["w".to_owned()];
        assert!(
            validate_revision_nesting_depth(
                &nested_insertions(MAX_REVISION_NESTING_DEPTH),
                &prefixes,
            )
            .is_ok()
        );
        let too_deep = nested_insertions(MAX_REVISION_NESTING_DEPTH + 1);
        assert!(validate_revision_nesting_depth(&too_deep, &prefixes).is_err());
        assert!(CT_Revision::from_raw(too_deep, &prefixes).is_none());
    }

    #[test]
    fn revision_attributes_are_prefix_tolerant_and_namespace_checked() {
        let raw = format!(
            r#"<word:ins xmlns:word="{W_NS}" word:id="7" word:author="Ada"><word:r><word:t>added</word:t></word:r></word:ins>"#
        )
        .into_bytes();
        let revision = CT_Revision::from_raw(raw, &["word".to_owned()])
            .expect("aliased WordprocessingML revision should be projected");
        assert_eq!(revision.id(), 7);
        assert_eq!(revision.author(), "Ada");
        assert_eq!(revision.timestamp(), None);
        assert_eq!(revision.kind(), RevisionKind::Insertion);

        let escaped = format!(
            r#"<word:ins xmlns:word="{W_NS}" word:id="8" word:author="A &amp; B" word:date="2026-08-17T09:00:00+01:00 &amp; later"/>"#
        )
        .into_bytes();
        let escaped = CT_Revision::from_raw(escaped, &["word".to_owned()])
            .expect("escaped revision metadata should parse");
        assert_eq!(escaped.author(), "A & B");
        assert_eq!(
            escaped.timestamp(),
            Some("2026-08-17T09:00:00+01:00 & later")
        );

        let foreign = br#"<x:ins xmlns:x="urn:not-word" x:id="9" x:author="Eve"/>"#.to_vec();
        assert!(CT_Revision::from_raw(foreign, &["word".to_owned()]).is_none());

        let missing_author = format!(r#"<word:del xmlns:word="{W_NS}" word:id="9"/>"#).into_bytes();
        assert!(CT_Revision::from_raw(missing_author, &["word".to_owned()]).is_none());

        let document_xml = format!(
            r#"<word:document xmlns:word="{W_NS}" xmlns:x="urn:not-word"><word:body><word:p><word:pPr><word:pPrChange word:id="10" word:author="Gia"><word:pPr><word:jc word:val="right"/></word:pPr></word:pPrChange><x:pPrChange x:id="11" x:author="No"/><word:pPrChange word:id="12"/></word:pPr></word:p></word:body></word:document>"#
        );
        let document = CT_Document::from_xml(document_xml.as_bytes()).expect("document parses");
        assert_eq!(document.revisions().len(), 1);
        assert_eq!(document.revisions()[0].id(), 10);
        let output = String::from_utf8(document.to_xml().expect("document writes")).unwrap();
        for (raw, prefix, expected_namespace) in [
            (
                r#"<word:pPrChange word:id="10" word:author="Gia"><word:pPr><word:jc word:val="right"/></word:pPr></word:pPrChange>"#,
                "word",
                W_NS,
            ),
            (
                r#"<x:pPrChange x:id="11" x:author="No"/>"#,
                "x",
                "urn:not-word",
            ),
            (r#"<word:pPrChange word:id="12"/>"#, "word", W_NS),
        ] {
            let declaration = format!(r#" xmlns:{prefix}="{expected_namespace}""#);
            let raw_head = raw[..raw.find('>').unwrap()].trim_end_matches('/');
            assert!(
                !output.contains(&format!(r#"{raw_head}{declaration}"#)),
                "unexpected redundant declaration {declaration} in {output}"
            );
            let owner = &["document", "body", "p", "pPr"];
            assert_revision_raw_owner(&output, raw, expected_namespace, owner);
        }

        let collision_xml = format!(
            r#"<word:document xmlns:word="{W_NS}" xmlns:x="urn:not-word"><word:body>
<word:tbl><word:tblPr><word:tblPrChange word:id="20" word:author="Tab"><word:tblPr><x:jc x:val="center"/><word:jc x:val="right"/><word:tblBorders><x:top x:val="single" word:sz="invalid"/><word:bottom x:val="single"/></word:tblBorders><word:tblCellMar><x:top x:w="120"/><word:bottom x:w="240"/></word:tblCellMar></word:tblPr></word:tblPrChange></word:tblPr><word:tblGrid/><word:tr><word:tc><word:p/></word:tc></word:tr></word:tbl>
<word:sectPr><word:sectPrChange word:id="21" word:author="Sec"><word:sectPr><x:titlePg/><word:pgSz x:w="12240" x:h="15840"/><word:pgMar x:producer="not-a-number" word:top="720"/></word:sectPr></word:sectPrChange></word:sectPr>
</word:body></word:document>"#
        );
        let collision = CT_Document::from_xml(collision_xml.as_bytes()).expect("document parses");
        let collision_revisions = collision.revisions();
        assert!(matches!(
            collision_revisions[0].content(),
            RevisionContent::PriorTableProperties(properties)
                if properties.jc.is_none()
                    && properties
                        .borders
                        .as_ref()
                        .is_some_and(|borders| borders.top.is_none()
                            && borders.bottom.as_ref().is_some_and(|edge| {
                                edge.val == crate::shared::ST_Border::None
                            }))
                    && properties
                        .cell_margin
                        .as_ref()
                        .is_some_and(|margin| margin.top.is_none() && margin.bottom.is_none())
        ));
        assert!(matches!(
            collision_revisions[1].content(),
            RevisionContent::PriorSectionProperties(properties)
                if properties.title_pg.is_none()
                    && properties.page_width.is_none()
                    && properties.page_height.is_none()
                    && properties.margin_top == Some(crate::units::Twips(720))
        ));

        let paragraph_collision_xml = format!(
            r#"<word:document xmlns:word="{W_NS}" xmlns:x="urn:not-word"><word:body><word:p><word:pPr><word:pPrChange word:id="22" word:author="Para"><word:pPr><word:pBdr><x:top x:val="single" word:sz="invalid"/><word:bottom x:val="single"/></word:pBdr></word:pPr></word:pPrChange></word:pPr></word:p></word:body></word:document>"#
        );
        let paragraph_collision =
            CT_Document::from_xml(paragraph_collision_xml.as_bytes()).expect("document parses");
        assert!(matches!(
            paragraph_collision.revisions()[0].content(),
            RevisionContent::PriorParagraphProperties(properties)
                if properties.borders.as_ref().is_some_and(|borders| {
                    borders.top.is_none()
                        && borders.bottom.as_ref().is_some_and(|edge| {
                            edge.val == crate::shared::ST_Border::None
                        })
                })
        ));

        let control_xml = format!(
            r#"<word:document xmlns:word="{W_NS}"><word:body><word:p><word:sdt><word:sdtContent><word:ins word:id="30" word:author="Sdt"><word:r><word:t>inside</word:t></word:r></word:ins></word:sdtContent></word:sdt></word:p></word:body></word:document>"#
        );
        let control = CT_Document::from_xml(control_xml.as_bytes()).expect("document parses");
        assert_eq!(
            control
                .revisions()
                .iter()
                .map(|revision| revision.id())
                .collect::<Vec<_>>(),
            vec![30]
        );
    }

    #[test]
    fn insertion_content_retains_inline_paragraph_structure() {
        let raw = format!(
            r#"<w:ins xmlns:w="{W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" w:id="7" w:author="Ada"><w:r><w:t>before</w:t></w:r><w:hyperlink r:id="rId9"><w:r><w:t>linked</w:t></w:r></w:hyperlink></w:ins>"#
        )
        .into_bytes();
        let revision = CT_Revision::from_raw(raw, &["w".to_owned()]).expect("insertion parses");
        let paragraph = revision
            .content_paragraph()
            .expect("insertion exposes paragraph content");

        assert_eq!(paragraph.text(), "beforelinked");
        assert_eq!(paragraph.hyperlinks.len(), 1);
        assert_eq!(paragraph.hyperlinks[0].rel_id.as_deref(), Some("rId9"));
    }

    #[test]
    fn accepted_content_revisions_retain_inline_content_controls() {
        for kind in ["ins", "moveTo"] {
            let raw = format!(
                r#"<w:{kind} xmlns:w="{W_NS}" w:id="7" w:author="Ada"><w:r><w:t>before</w:t></w:r><w:sdt><w:sdtContent><w:r><w:t>control</w:t></w:r></w:sdtContent></w:sdt></w:{kind}>"#
            )
            .into_bytes();
            let revision = CT_Revision::from_raw(raw, &["w".to_owned()]).expect("revision parses");
            let paragraph = revision
                .content_paragraph()
                .expect("accepted revision exposes paragraph content");

            assert_eq!(paragraph.text(), "beforecontrol");
            assert_eq!(paragraph.content_controls.len(), 1);
            let crate::content_control::SdtContent::Run(run) =
                &paragraph.content_controls[0].3.content[0]
            else {
                panic!("expected controlled run");
            };
            assert_eq!(run.text(), "control");
        }
    }

    #[test]
    fn accepted_revision_mutation_rejects_a_shadowed_reserved_word_prefix() {
        let raw = format!(
            r#"<wx:ins xmlns:wx="{W_NS}" xmlns:w="urn:foreign" wx:id="7" wx:author="Ada"><wx:r><wx:t>before</wx:t></wx:r></wx:ins>"#
        )
        .into_bytes();
        let mut revision =
            CT_Revision::from_raw(raw, &["wx".to_owned()]).expect("insertion parses");
        let error = revision
            .replace_accepted_run_segments(&[AcceptedRunPathSegment::Run(0)], CT_R::new("after"))
            .expect_err("shadowed reserved prefix must fail closed");

        assert_eq!(
            error.to_string(),
            "invalid value: revision binds the reserved w prefix to a foreign namespace"
        );
        assert_eq!(
            revision
                .content_paragraph()
                .expect("accepted content remains available")
                .text(),
            "before"
        );
    }

    #[test]
    fn accepted_revision_refresh_changes_one_field_of_a_shared_run() {
        let raw = format!(
            concat!(
                r#"<w:ins xmlns:w="{}" w:id="7" w:author="Ada"><w:r>"#,
                r#"<w:fldChar w:fldCharType="begin"/><w:instrText>DATE</w:instrText><w:fldChar w:fldCharType="separate"/><w:t>first</w:t><w:fldChar w:fldCharType="end"/>"#,
                r#"<w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:t>second</w:t><w:fldChar w:fldCharType="end"/>"#,
                r#"</w:r></w:ins>"#,
            ),
            W_NS
        )
        .into_bytes();
        let mut revision = CT_Revision::from_raw(raw, &["w".to_owned()]).expect("insertion parses");
        let paragraph = revision
            .content_paragraph()
            .expect("accepted content is projected");
        let page_index = paragraph
            .runs
            .iter()
            .position(|run| {
                run.content.iter().any(|content| {
                    matches!(content, crate::text::RunContent::Field(field) if field.instruction.name == "PAGE")
                })
            })
            .expect("PAGE field is projected");
        let mut replacement = paragraph.runs[page_index].clone();
        let field = replacement
            .content
            .iter_mut()
            .find_map(|content| match content {
                crate::text::RunContent::Field(field) => Some(field),
                _ => None,
            })
            .expect("replacement contains a field");
        field.cached_result = "changed".to_owned();

        assert!(
            revision
                .replace_accepted_run_segments(
                    &[AcceptedRunPathSegment::Run(page_index)],
                    replacement
                )
                .expect("one field of a shared physical run can change")
        );

        assert_eq!(
            revision
                .content_paragraph()
                .expect("accepted content remains")
                .text(),
            "firstchanged"
        );
        let raw = std::str::from_utf8(&revision.raw_xml).unwrap();
        assert!(raw.contains("<w:instrText>DATE</w:instrText>"), "{raw}");
        assert!(raw.contains("<w:t>first</w:t>"), "{raw}");
        assert!(!raw.contains("second"), "{raw}");
        // Source emission is the retained raw wrapper verbatim, and reopening
        // that same source under the same original parent prefixes reproduces
        // the refreshed accepted content.
        let mut emitted = Vec::new();
        revision
            .write_xml_with_role_override(
                &mut quick_xml::Writer::new(&mut emitted),
                None,
                crate::text::XmlWriteRole::Source,
                None,
                None,
            )
            .expect("source emission");
        assert_eq!(emitted, revision.raw_xml);
        let reopened = CT_Revision::from_raw(revision.raw_xml.clone(), &["w".to_owned()])
            .expect("refreshed revision reopens");
        assert_eq!(
            reopened
                .content_paragraph()
                .expect("reopened accepted content")
                .text(),
            "firstchanged"
        );
    }

    #[test]
    fn insertion_content_retains_nested_revision_projection() {
        let raw = format!(
            r#"<w:ins xmlns:w="{W_NS}" w:id="7" w:author="Ada"><w:r><w:t>before</w:t></w:r><w:del w:id="8" w:author="Ben"><w:r><w:delText>removed</w:delText></w:r></w:del><w:ins w:id="9" w:author="Cy"><w:r><w:t>nested</w:t></w:r></w:ins><w:r><w:t>after</w:t></w:r></w:ins>"#
        )
        .into_bytes();
        let revision = CT_Revision::from_raw(raw, &["w".to_owned()]).expect("insertion parses");

        let RevisionContent::Runs(runs) = revision.content() else {
            panic!("insertion exposes direct runs");
        };
        assert_eq!(
            runs.iter().map(CT_R::text).collect::<String>(),
            "beforeafter"
        );
        assert_eq!(
            revision
                .nested_revisions()
                .iter()
                .map(|(boundary, nested)| (*boundary, nested.kind()))
                .collect::<Vec<_>>(),
            vec![(1, RevisionKind::Deletion), (1, RevisionKind::Insertion),]
        );
        let paragraph = revision
            .content_paragraph()
            .expect("insertion exposes paragraph content");
        assert_eq!(paragraph.text(), "beforeafter");
        assert_eq!(
            paragraph
                .revisions
                .iter()
                .map(|(_, _, nested)| nested.kind())
                .collect::<Vec<_>>(),
            vec![RevisionKind::Deletion, RevisionKind::Insertion]
        );
    }

    #[test]
    fn property_changes_write_in_their_schema_final_slots() {
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body>
<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange w:id="1" w:author="Ada"><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange></w:pPr>
<w:r><w:rPr><w:b/><w:rPrChange w:id="2" w:author="Ben"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>x</w:t></w:r></w:p>
<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblPrChange w:id="3" w:author="Cy"><w:tblPr><w:jc w:val="right"/></w:tblPr></w:tblPrChange></w:tblPr><w:tblGrid/><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:sectPrChange w:id="4" w:author="Dee"><w:sectPr><w:titlePg/></w:sectPr></w:sectPrChange></w:sectPr>
</w:body></w:document>"#
        );
        let document = CT_Document::from_xml(xml.as_bytes()).expect("document parses");
        let output =
            String::from_utf8(document.to_xml().expect("document writes")).expect("UTF-8 output");

        for change in ["pPrChange", "rPrChange", "tblPrChange", "sectPrChange"] {
            assert_eq!(
                output.matches(&format!("<w:{change} ")).count(),
                1,
                "{output}"
            );
        }
        assert!(
            output.find("<w:jc w:val=\"center\"").unwrap() < output.find("<w:pPrChange ").unwrap()
        );
        assert!(output.find("<w:b").unwrap() < output.find("<w:rPrChange ").unwrap());
        assert!(output.find("<w:tblW").unwrap() < output.find("<w:tblPrChange ").unwrap());
        assert!(output.find("<w:pgSz").unwrap() < output.find("<w:sectPrChange ").unwrap());
    }

    #[test]
    fn run_property_raw_positions_cannot_follow_the_schema_final_change() {
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}" xmlns:x="urn:producer"><w:body><w:p><w:r><w:rPr><x:raw/><w:rPrChange w:id="1" w:author="Ada"><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr><w:t>x</w:t></w:r></w:p></w:body></w:document>"#
        );
        let mut document = CT_Document::from_xml(xml.as_bytes()).expect("document parses");
        {
            let BodyContent::Paragraph(paragraph) =
                std::sync::Arc::make_mut(&mut document.body.content[0])
            else {
                panic!("expected paragraph");
            };
            paragraph.runs[0]
                .properties
                .as_mut()
                .expect("run properties")
                .revision_xml_positions[0] = (41, 9);
        }

        let output = String::from_utf8(document.to_xml().expect("document writes")).unwrap();
        assert!(output.find("<x:raw").unwrap() < output.find("<w:rPrChange").unwrap());

        {
            let BodyContent::Paragraph(paragraph) =
                std::sync::Arc::make_mut(&mut document.body.content[0])
            else {
                panic!("expected paragraph");
            };
            paragraph.runs[0]
                .properties
                .as_mut()
                .expect("run properties")
                .revision_xml_positions
                .clear();
        }
        let output = String::from_utf8(document.to_xml().expect("fallback writes")).unwrap();
        assert!(output.find("<x:raw").unwrap() < output.find("<w:rPrChange").unwrap());

        let BodyContent::Paragraph(paragraph) =
            std::sync::Arc::make_mut(&mut document.body.content[0])
        else {
            panic!("expected paragraph");
        };
        paragraph.runs[0]
            .properties
            .as_mut()
            .expect("run properties")
            .revision_xml_positions
            .extend([(41, 0), (41, 1)]);
        let output = String::from_utf8(document.to_xml().expect("mismatch writes")).unwrap();
        assert!(output.find("<x:raw").unwrap() < output.find("<w:rPrChange").unwrap());
    }

    #[test]
    fn retained_run_property_children_keep_owner_local_namespace_bindings() {
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body><w:p><w:r><w:rPr xmlns:x="urn:producer" xmlns:wa="{W_NS}"><x:raw/><wa:outline><wa:opaque/></wa:outline><wa:rPrChange wa:id="7" wa:author="Ada"><wa:rPr><wa:b/></wa:rPr></wa:rPrChange></w:rPr><w:t>x</w:t></w:r></w:p></w:body></w:document>"#
        );
        let document = CT_Document::from_xml(xml.as_bytes()).expect("document parses");
        assert_eq!(document.revisions()[0].id(), 7);

        let output = String::from_utf8(document.to_xml().expect("document writes")).unwrap();
        assert_eq!(
            output.matches(r#"<x:raw xmlns:x="urn:producer"/>"#).count(),
            1
        );
        assert_eq!(
            output
                .matches(&format!(r#"<wa:outline xmlns:wa="{W_NS}">"#))
                .count(),
            1
        );
        assert_eq!(
            output
                .matches(&format!(
                    r#"<wa:rPrChange wa:id="7" wa:author="Ada" xmlns:wa="{W_NS}">"#
                ))
                .count(),
            1
        );

        let reopened = CT_Document::from_xml(output.as_bytes()).expect("output reparses");
        assert_eq!(reopened.revisions()[0].id(), 7);
        let rewritten = String::from_utf8(reopened.to_xml().expect("output rewrites")).unwrap();
        assert_eq!(rewritten.matches(r#"xmlns:x="urn:producer""#).count(), 1);
        assert_eq!(
            rewritten.matches(&format!(r#"xmlns:wa="{W_NS}""#)).count(),
            2
        );
    }

    #[test]
    fn duplicate_property_changes_are_retained_without_replacing_the_first_projection() {
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}" xmlns:x="urn:producer"><w:body>
<w:p><w:pPr><w:numPr><w:ins w:id="501" w:author="Ada"/><x:ins x:mark="num"/><w:ins w:id="502" w:author="Ada"/></w:numPr><w:pPrChange w:id="101" w:author="Ada"><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange><x:pPrChange x:mark="paragraph"/><w:pPrChange w:id="102" w:author="Ada"><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange></w:pPr><w:r><w:rPr><w:rPrChange w:id="201" w:author="Ada"><w:rPr><w:b/></w:rPr></w:rPrChange><x:rPrChange x:mark="run"/><w:rPrChange w:id="202" w:author="Ada"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>x</w:t></w:r></w:p>
<w:tbl><w:tblPr><w:tblPrChange w:id="301" w:author="Ada"><w:tblPr><w:jc w:val="left"/></w:tblPr></w:tblPrChange><x:tblPrChange x:mark="table"/><w:tblPrChange w:id="302" w:author="Ada"><w:tblPr><w:jc w:val="right"/></w:tblPr></w:tblPrChange></w:tblPr><w:tblGrid/><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
<w:sectPr><w:sectPrChange w:id="401" w:author="Ada"><w:sectPr><w:titlePg/></w:sectPr></w:sectPrChange><x:sectPrChange x:mark="section"/><w:sectPrChange w:id="402" w:author="Ada"><w:sectPr><w:pgSz w:w="12240"/></w:sectPr></w:sectPrChange></w:sectPr>
</w:body></w:document>"#
        );
        let document = CT_Document::from_xml(xml.as_bytes()).expect("document parses");
        let mut ids = document
            .revisions()
            .iter()
            .map(|revision| revision.id())
            .collect::<Vec<_>>();
        ids.sort_unstable();
        assert_eq!(ids, [102, 202, 302, 402, 502]);

        let output = String::from_utf8(document.to_xml().expect("document writes")).unwrap();
        for id in [101, 102, 201, 202, 301, 302, 401, 402, 501, 502] {
            assert_eq!(output.matches(&format!(r#"w:id="{id}""#)).count(), 1);
        }
        for owner in ["pPr", "rPr", "tblPr", "sectPr"] {
            let first = output
                .find(&format!(
                    r#"w:{owner}Change w:id="{}""#,
                    match owner {
                        "pPr" => 101,
                        "rPr" => 201,
                        "tblPr" => 301,
                        _ => 401,
                    }
                ))
                .unwrap();
            let typed = output
                .find(&format!(
                    r#"w:{owner}Change w:id="{}""#,
                    match owner {
                        "pPr" => 102,
                        "rPr" => 202,
                        "tblPr" => 302,
                        _ => 402,
                    }
                ))
                .unwrap();
            assert!(
                first < typed,
                "duplicate must precede typed schema-final change"
            );
            let foreign = output
                .find(&format!(r#"<x:{owner}Change x:mark="#))
                .unwrap();
            assert!(first < foreign && foreign < typed);
        }
        let numbering_positions = [
            output.find(r#"w:id="501""#).unwrap(),
            output.find("<x:ins ").unwrap(),
            output.find(r#"w:id="502""#).unwrap(),
        ];
        assert!(output.contains(r#"x:mark="num""#));
        assert!(numbering_positions.windows(2).all(|pair| pair[0] < pair[1]));

        let reopened = CT_Document::from_xml(output.as_bytes()).expect("output reparses");
        let mut reopened_ids = reopened
            .revisions()
            .iter()
            .map(|revision| revision.id())
            .collect::<Vec<_>>();
        reopened_ids.sort_unstable();
        assert_eq!(reopened_ids, [102, 202, 302, 402, 502]);
    }

    #[test]
    fn every_property_revision_keeps_owner_local_aliases() {
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body>
<w:p><w:pPr xmlns:pa="{W_NS}" xmlns:px="urn:paragraph"><w:numPr xmlns:na="{W_NS}" xmlns:nx="urn:numbering"><na:ins na:id="501" na:author="Ada"/><nx:ins nx:mark="raw"/><na:ins na:id="502" na:author="Ada"/></w:numPr><pa:pPrChange pa:id="101" pa:author="Ada"><pa:pPr/></pa:pPrChange><px:pPrChange px:mark="raw"/><pa:pPrChange pa:id="102" pa:author="Ada"><pa:pPr/></pa:pPrChange></w:pPr><w:r><w:t>x</w:t></w:r></w:p>
<w:tbl><w:tblPr xmlns:ta="{W_NS}" xmlns:tx="urn:table"><ta:tblPrChange ta:id="301" ta:author="Ada"><ta:tblPr/></ta:tblPrChange><tx:tblPrChange tx:mark="raw"/><ta:tblPrChange ta:id="302" ta:author="Ada"><ta:tblPr/></ta:tblPrChange></w:tblPr><w:tblGrid/><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
<w:sectPr xmlns:sa="{W_NS}" xmlns:sx="urn:section"><sa:sectPrChange sa:id="401" sa:author="Ada"><sa:sectPr/></sa:sectPrChange><sx:sectPrChange sx:mark="raw"/><sa:sectPrChange sa:id="402" sa:author="Ada"><sa:sectPr/></sa:sectPrChange></w:sectPr>
</w:body></w:document>"#
        );
        let document = CT_Document::from_xml(xml.as_bytes()).expect("document parses");
        let output = String::from_utf8(document.to_xml().expect("document writes")).unwrap();
        for (prefix, local) in [
            ("pa", "pPrChange"),
            ("na", "ins"),
            ("ta", "tblPrChange"),
            ("sa", "sectPrChange"),
        ] {
            assert_eq!(output.matches(&format!("<{prefix}:{local} ")).count(), 2);
            assert_eq!(
                output
                    .matches(&format!(r#"xmlns:{prefix}="{W_NS}""#))
                    .count(),
                if prefix == "na" { 1 } else { 2 }
            );
        }
        for (prefix, namespace, local) in [
            ("px", "urn:paragraph", "pPrChange"),
            ("nx", "urn:numbering", "ins"),
            ("tx", "urn:table", "tblPrChange"),
            ("sx", "urn:section", "sectPrChange"),
        ] {
            assert_eq!(output.matches(&format!("<{prefix}:{local} ")).count(), 1);
            assert_eq!(
                output
                    .matches(&format!(r#"xmlns:{prefix}="{namespace}""#))
                    .count(),
                1
            );
        }
        for (first, foreign, second) in [
            (101, "<px:pPrChange", 102),
            (501, "<nx:ins", 502),
            (301, "<tx:tblPrChange", 302),
            (401, "<sx:sectPrChange", 402),
        ] {
            let positions = [
                output.find(&format!(r#"id="{first}""#)).unwrap(),
                output.find(foreign).unwrap(),
                output.find(&format!(r#"id="{second}""#)).unwrap(),
            ];
            assert!(positions.windows(2).all(|pair| pair[0] < pair[1]));
        }

        let reopened = CT_Document::from_xml(output.as_bytes()).expect("output reparses");
        let mut ids = reopened
            .revisions()
            .iter()
            .map(|revision| revision.id())
            .collect::<Vec<_>>();
        ids.sort_unstable();
        assert_eq!(ids, [102, 302, 402, 502]);
        let rewritten = String::from_utf8(reopened.to_xml().expect("output rewrites")).unwrap();
        for prefix in ["pa", "na", "ta", "sa"] {
            assert_eq!(
                rewritten
                    .matches(&format!(r#"xmlns:{prefix}="{W_NS}""#))
                    .count(),
                if prefix == "na" { 1 } else { 2 }
            );
        }
        for (prefix, namespace) in [
            ("px", "urn:paragraph"),
            ("nx", "urn:numbering"),
            ("tx", "urn:table"),
            ("sx", "urn:section"),
        ] {
            assert_eq!(
                rewritten
                    .matches(&format!(r#"xmlns:{prefix}="{namespace}""#))
                    .count(),
                1
            );
        }
    }

    #[test]
    fn a_section_root_retains_no_namespace_declaration_its_attributes_do_not_use() {
        // F-X128 retained every attribute on a modeled root, declarations
        // included, so a binding used only by a child was written twice, once
        // on `w:sectPr` and once on the child that already carried it.
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body><w:p/>
<w:sectPr xmlns:sa="{W_NS}" xmlns:sx="urn:section"><sa:sectPrChange sa:id="401" sa:author="Ada"><sa:sectPr/></sa:sectPrChange><sx:sectPrChange sx:mark="raw"/></w:sectPr>
</w:body></w:document>"#
        );
        let document = CT_Document::from_xml(xml.as_bytes()).expect("document parses");
        let output = String::from_utf8(document.to_xml().expect("document writes")).unwrap();

        // The declaration reaches the one child that uses it, and no more.
        assert_eq!(
            output.matches(&format!(r#"xmlns:sa="{W_NS}""#)).count(),
            1,
            "{output}"
        );
        assert_eq!(
            output.matches(r#"xmlns:sx="urn:section""#).count(),
            1,
            "{output}"
        );
        assert!(
            !output.contains(&format!(r#"<w:sectPr xmlns:sa="{W_NS}""#)),
            "the section root kept a declaration none of its attributes use: {output}"
        );
        assert!(output.contains(r#"sa:id="401""#), "{output}");
        assert!(output.contains(r#"sx:mark="raw""#), "{output}");
    }

    #[test]
    fn revision_elements_round_trip_unchanged_and_report_metadata() {
        let revisions = [
            r#"<w:ins w:id="1" w:author="Ada" w:date="2026-08-01T10:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins>"#,
            r#"<w:del w:id="2" w:author="Ben"><w:r><w:delText xml:space="preserve"> gone </w:delText></w:r></w:del>"#,
            r#"<w:moveFrom w:id="3" w:author="Cy"><w:r><w:t>from</w:t></w:r></w:moveFrom>"#,
            r#"<w:moveTo w:id="4" w:author="Dee"><w:r><w:t>to</w:t></w:r></w:moveTo>"#,
        ];
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body><w:p>{}<w:r><w:rPr><w:ins w:id="5" w:author="Eve"/><w:rPrChange w:id="6" w:author="Fox"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>end</w:t></w:r><x:ins xmlns:x="urn:not-word" x:id="99" x:author="No"/></w:p><w:tbl><w:tblPr><w:tblPrChange w:id="7" w:author="Gia"><w:tblPr><w:jc w:val="center"/></w:tblPr></w:tblPrChange></w:tblPr><w:tblGrid/><w:tr><w:trPr><w:del w:id="8" w:author="Hal"/></w:trPr><w:tc><w:p><w:pPr><w:pPrChange w:id="9" w:author="Ivy"><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange></w:pPr></w:p></w:tc></w:tr></w:tbl><w:sectPr><w:sectPrChange w:id="10" w:author="Jay"><w:sectPr><w:titlePg/></w:sectPr></w:sectPrChange></w:sectPr></w:body></w:document>"#,
            revisions.concat()
        );
        let document = CT_Document::from_xml(xml.as_bytes()).expect("document parses");
        let reported = document.revisions();
        assert_eq!(
            reported
                .iter()
                .map(|revision| revision.id())
                .collect::<Vec<_>>(),
            (1..=10).collect::<Vec<_>>()
        );
        assert_eq!(reported[0].author(), "Ada");
        assert_eq!(reported[0].timestamp(), Some("2026-08-01T10:00:00Z"));
        assert_eq!(reported[1].timestamp(), None);
        assert_eq!(reported[1].kind(), RevisionKind::Deletion);
        let RevisionContent::Runs(runs) = reported[1].content() else {
            panic!("deletion should project runs");
        };
        assert!(matches!(
            runs[0].content.as_slice(),
            [RunContent::DeletedText(text)] if text.text == " gone " && text.preserve_space
        ));
        assert!(matches!(
            reported[5].content(),
            RevisionContent::PriorRunProperties(properties) if properties.italic == Some(true)
        ));
        assert!(matches!(
            reported[6].content(),
            RevisionContent::PriorTableProperties(properties) if properties.jc.is_some()
        ));
        assert!(matches!(
            reported[8].content(),
            RevisionContent::PriorParagraphProperties(properties) if properties.jc.is_some()
        ));
        assert!(matches!(
            reported[9].content(),
            RevisionContent::PriorSectionProperties(properties) if properties.title_pg == Some(true)
        ));

        let output =
            String::from_utf8(document.to_xml().expect("document writes")).expect("UTF-8 output");
        for raw in revisions {
            assert!(
                output.contains(raw),
                "missing exact subtree {raw} in {output}"
            );
        }
        for (raw, owner) in [
            (
                r#"<w:rPrChange w:id="6" w:author="Fox"><w:rPr><w:i/></w:rPr></w:rPrChange>"#,
                &["document", "body", "p", "r", "rPr"][..],
            ),
            (
                r#"<w:tblPrChange w:id="7" w:author="Gia"><w:tblPr><w:jc w:val="center"/></w:tblPr></w:tblPrChange>"#,
                &["document", "body", "tbl", "tblPr"][..],
            ),
            (
                r#"<w:pPrChange w:id="9" w:author="Ivy"><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange>"#,
                &["document", "body", "tbl", "tr", "tc", "p", "pPr"][..],
            ),
            (
                r#"<w:sectPrChange w:id="10" w:author="Jay"><w:sectPr><w:titlePg/></w:sectPr></w:sectPrChange>"#,
                &["document", "body", "sectPr"][..],
            ),
        ] {
            let declaration = format!(r#" xmlns:w="{W_NS}""#);
            let mut redundant = raw.to_owned();
            redundant.insert_str(raw.find('>').unwrap(), &declaration);
            assert!(
                !output.contains(&redundant),
                "unexpected redundant declaration in {output}"
            );
            let expected_namespace = W_NS;
            assert_revision_raw_owner(&output, raw, expected_namespace, owner);
        }
        assert!(output.contains(r#"<x:ins xmlns:x="urn:not-word" x:id="99" x:author="No"/>"#));
        let reopened = CT_Document::from_xml(output.as_bytes()).expect("output reparses");
        assert_eq!(reopened.revisions().len(), 10);
    }

    #[test]
    fn hyperlink_and_nested_content_revisions_round_trip_and_report_in_order() {
        let nested = r#"<w:ins w:id="11" w:author="Ada"><w:del w:id="12" w:author="Ben"><w:r><w:delText>nested</w:delText></w:r></w:del></w:ins>"#;
        let hyperlink_before = r#"<w:hyperlink><w:ins w:id="21" w:author="Cy"><w:r><w:t>before</w:t></w:r></w:ins></w:hyperlink>"#;
        let direct_after =
            r#"<w:del w:id="22" w:author="Dee"><w:r><w:delText>after</w:delText></w:r></w:del>"#;
        let direct_before =
            r#"<w:ins w:id="23" w:author="Eve"><w:r><w:t>before</w:t></w:r></w:ins>"#;
        let hyperlink_after = r#"<w:hyperlink><w:del w:id="24" w:author="Fox"><w:r><w:delText>after</w:delText></w:r></w:del></w:hyperlink>"#;
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:hyperlink r:id="rId5"><w:r><w:t xml:space="preserve">before </w:t></w:r>{nested}<w:r><w:t xml:space="preserve"> after</w:t></w:r></w:hyperlink></w:p><w:p>{hyperlink_before}{direct_after}{direct_before}{hyperlink_after}</w:p></w:body></w:document>"#
        );
        let document = CT_Document::from_xml(xml.as_bytes()).expect("document parses");

        assert_eq!(
            document
                .revisions()
                .iter()
                .map(|revision| revision.id())
                .collect::<Vec<_>>(),
            [11, 12, 21, 22, 23, 24]
        );
        let output =
            String::from_utf8(document.to_xml().expect("document writes")).expect("UTF-8 output");
        assert!(output.contains(nested), "missing exact subtree in {output}");
        for raw in [
            hyperlink_before,
            direct_after,
            direct_before,
            hyperlink_after,
        ] {
            assert!(
                output.contains(raw),
                "missing exact subtree {raw} in {output}"
            );
        }
        let positions = [21, 22, 23, 24].map(|id| {
            output
                .find(&format!(r#"w:id="{id}""#))
                .expect("revision id remains present")
        });
        assert!(positions.windows(2).all(|pair| pair[0] < pair[1]));

        let reopened = CT_Document::from_xml(output.as_bytes()).expect("output reparses");
        assert_eq!(
            reopened
                .revisions()
                .iter()
                .map(|revision| revision.id())
                .collect::<Vec<_>>(),
            [11, 12, 21, 22, 23, 24]
        );
    }

    #[test]
    fn modeled_hyperlinks_preserve_unreported_raw_children_and_foreign_owners() {
        let malformed = r#"<w:ins w:id="bad"><w:r><w:t>raw revision</w:t></w:r></w:ins>"#;
        let foreign_child = r#"<x:opaque x:flag="1"/>"#;
        let foreign_hyperlink = r#"<x:hyperlink xmlns:x="urn:not-word"><w:r><w:t>foreign owner</w:t></w:r></x:hyperlink>"#;
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:hyperlink r:id="rId5" xmlns:x="urn:opaque"><w:r><w:t>before</w:t></w:r>{malformed}<w:ins w:id="31" w:author="Ada"><w:r><w:t>reported</w:t></w:r></w:ins>{foreign_child}<w:r><w:t>after</w:t></w:r></w:hyperlink>{foreign_hyperlink}</w:p></w:body></w:document>"#
        );
        let document = CT_Document::from_xml(xml.as_bytes()).expect("document parses");

        assert_eq!(
            document
                .revisions()
                .iter()
                .map(|revision| revision.id())
                .collect::<Vec<_>>(),
            [31]
        );
        let output =
            String::from_utf8(document.to_xml().expect("document writes")).expect("UTF-8 output");
        assert!(
            output.contains(malformed),
            "missing malformed subtree in {output}"
        );
        assert!(
            output.contains(foreign_child),
            "missing foreign child in {output}"
        );
        assert!(
            output.contains(foreign_hyperlink),
            "foreign owner was promoted or lost in {output}"
        );
        let positions = [
            output.find("<w:t>before</w:t>").unwrap(),
            output.find(malformed).unwrap(),
            output.find(r#"w:id="31""#).unwrap(),
            output.find(foreign_child).unwrap(),
            output.find("<w:t>after</w:t>").unwrap(),
        ];
        assert!(positions.windows(2).all(|pair| pair[0] < pair[1]));

        let reopened = CT_Document::from_xml(output.as_bytes()).expect("output reparses");
        assert_eq!(reopened.revisions().len(), 1);
        assert_eq!(reopened.revisions()[0].id(), 31);
    }

    #[test]
    fn aliased_hyperlink_runs_survive_a_locally_shadowed_word_prefix() {
        let foreign_run_properties = r#"<w:rPr/>"#;
        let foreign_text = r#"<w:t>foreign</w:t>"#;
        let foreign_drawing = r#"<w:drawing><w:opaque/></w:drawing>"#;
        let foreign_after = r#"<w:after/>"#;
        let lexical_literal = r#"<f:literal xmlns:f="urn:foreign" f:value="w: >">w:</f:literal>"#;
        let nested_word =
            r#"<f:box xmlns:f="urn:foreign" xmlns:w2="urn:two" f:value=">"><w:nested/></f:box>"#;
        let raw_at_boundary = r#"<w:boundary/>"#;
        let xml = format!(
            r#"<w:document xmlns:w="{W_NS}" xmlns:wx="{W_NS}"><w:body><w:p><wx:hyperlink xmlns:w="urn:foreign"><wx:r>{foreign_run_properties}<wx:rPr><wx:rStyle><wx:opaque/></wx:rStyle><w:pre/><wx:b wx:val="0"/><w:betweenDuplicate/><wx:b/><w:b/><w:between/><wx:i/><w:beforeChange/><wx:rPrChange wx:id="62" wx:author="Ada"><wx:rPr><wx:b/></wx:rPr></wx:rPrChange><w:afterChange/></wx:rPr>{foreign_text}<wx:t>before</wx:t>{foreign_drawing}<wx:t>middle</wx:t>{foreign_after}{lexical_literal}{nested_word}</wx:r><wx:ins wx:id="61" wx:author="Ada"><wx:r><wx:t>reported</wx:t></wx:r></wx:ins>{raw_at_boundary}<wx:r><wx:t>after</wx:t></wx:r></wx:hyperlink></w:p></w:body></w:document>"#
        );
        let document = CT_Document::from_xml(xml.as_bytes()).expect("document parses");

        assert_eq!(
            document.body.paragraphs().next().unwrap().text(),
            "beforemiddleafter"
        );
        assert_eq!(
            document
                .revisions()
                .iter()
                .map(|revision| revision.id())
                .collect::<Vec<_>>(),
            vec![62, 61]
        );
        let output =
            String::from_utf8(document.to_xml().expect("document writes")).expect("UTF-8 output");
        assert!(output.contains(r#"xmlns:w="urn:foreign""#));
        let foreign_run_properties = r#"<w:rPr xmlns:w="urn:foreign"/>"#;
        let foreign_property = r#"<w:b xmlns:w="urn:foreign"/>"#;
        let foreign_before_property = r#"<w:pre xmlns:w="urn:foreign"/>"#;
        let foreign_between_duplicate = r#"<w:betweenDuplicate xmlns:w="urn:foreign"/>"#;
        let foreign_between_property = r#"<w:between xmlns:w="urn:foreign"/>"#;
        let foreign_before_change = r#"<w:beforeChange xmlns:w="urn:foreign"/>"#;
        let foreign_after_change = r#"<w:afterChange xmlns:w="urn:foreign"/>"#;
        let foreign_text = r#"<w:t xmlns:w="urn:foreign">foreign</w:t>"#;
        let foreign_drawing = r#"<w:drawing xmlns:w="urn:foreign"><w:opaque/></w:drawing>"#;
        let foreign_after = r#"<w:after xmlns:w="urn:foreign"/>"#;
        for raw in [
            foreign_run_properties,
            foreign_before_property,
            foreign_between_duplicate,
            foreign_property,
            foreign_between_property,
            foreign_before_change,
            foreign_after_change,
            foreign_text,
            foreign_drawing,
            foreign_after,
        ] {
            assert_eq!(output.matches(raw).count(), 1, "raw child {raw}");
        }
        assert_eq!(output.matches(lexical_literal).count(), 1);
        assert!(!output.contains(r#"<f:literal xmlns:w="urn:foreign""#));
        let nested_word = r#"<f:box xmlns:f="urn:foreign" xmlns:w2="urn:two" f:value=">" xmlns:w="urn:foreign"><w:nested/></f:box>"#;
        assert_eq!(output.matches(nested_word).count(), 1);
        assert!(output.contains(raw_at_boundary));
        assert!(output.contains(&format!(r#"<w:r xmlns:w="{W_NS}">"#)));
        let expected = "<wx:rStyle><wx:opaque/></wx:rStyle>";
        let redundant = format!(r#"<wx:rStyle xmlns:wx="{W_NS}"><wx:opaque/></wx:rStyle>"#);
        assert!(
            !output.contains(&redundant),
            "unexpected redundant wx declaration in {output}"
        );
        let owner = &["document", "body", "p", "hyperlink", "r", "rPr"];
        let expected_namespace = W_NS;
        let span = assert_revision_raw_owner(&output, expected, expected_namespace, owner);
        assert_eq!(&output[span], expected);
        let positions = [
            output.find(foreign_run_properties).unwrap(),
            output.find(expected).unwrap(),
            output.find(foreign_before_property).unwrap(),
            output.find(foreign_between_duplicate).unwrap(),
            output.find("<w:b/>").unwrap(),
            output.find(foreign_property).unwrap(),
            output.find(foreign_between_property).unwrap(),
            output.find("<w:i/>").unwrap(),
            output.find(foreign_before_change).unwrap(),
            output.find(foreign_after_change).unwrap(),
            output.find(r#"wx:id="62""#).unwrap(),
            output.find(foreign_text).unwrap(),
            output.find("<w:t>before</w:t>").unwrap(),
            output.find(foreign_drawing).unwrap(),
            output.find("<w:t>middle</w:t>").unwrap(),
            output.find(foreign_after).unwrap(),
            output.find(r#"wx:id="61""#).unwrap(),
            output.find(raw_at_boundary).unwrap(),
            output.find("<w:t>after</w:t>").unwrap(),
        ];
        assert!(positions.windows(2).all(|pair| pair[0] < pair[1]));

        let reopened = CT_Document::from_xml(output.as_bytes()).expect("output reparses");
        assert_eq!(
            reopened.body.paragraphs().next().unwrap().text(),
            "beforemiddleafter"
        );
        assert_eq!(
            reopened
                .revisions()
                .iter()
                .map(|revision| revision.id())
                .collect::<Vec<_>>(),
            vec![62, 61]
        );
    }

    #[test]
    fn issue425_ordered_result_current_wrappers_and_bounded_construction() {
        for (depth, siblings) in [(1, 1), (2, 1), (4, 1), (6, 1), (12, 1), (4, 3)] {
            for prefix in ["w:", "q:", ""] {
                let mut payload = format!("<{prefix}r><{prefix}t>cache</{prefix}t></{prefix}r>");
                for level in 0..depth {
                    payload = format!(
                        r#"<{prefix}fldSimple {prefix}instr="DATE"><{prefix}ins {prefix}id="{level}" {prefix}author="Prior"><{prefix}sdt><{prefix}sdtPr/><{prefix}sdtContent>{payload}</{prefix}sdtContent></{prefix}sdt></{prefix}ins></{prefix}fldSimple>"#
                    );
                }
                // Attributes require a namespace prefix even for default-Word roots.
                if prefix.is_empty() {
                    payload = payload
                        .replace(" instr=", " q:instr=")
                        .replace(" id=", " q:id=")
                        .replace(" author=", " q:author=");
                }
                let declarations = if prefix == "w:" {
                    format!(r#"xmlns:w="{W_NS}""#)
                } else {
                    format!(r#"xmlns:q="{W_NS}" xmlns="{W_NS}" xmlns:w="urn:foreign""#)
                };
                let xml = format!(
                    "<{prefix}document {declarations}><{prefix}body><{prefix}p>{}</{prefix}p></{prefix}body></{prefix}document>",
                    payload.repeat(siblings)
                );
                crate::text::ORDERED_DIAGNOSTIC_SIMPLE_PARSE_CALLS.set(0);
                ORDERED_DIAGNOSTIC_REVISION_PARSE_CALLS.set(0);
                ORDERED_DIAGNOSTIC_REVISION_PARSE_BYTES.set(0);
                let model = CT_Document::from_xml(xml.as_bytes()).unwrap();
                let fields = crate::text::ORDERED_DIAGNOSTIC_SIMPLE_PARSE_CALLS.get();
                let revisions = ORDERED_DIAGNOSTIC_REVISION_PARSE_CALLS.get();
                let revision_bytes = ORDERED_DIAGNOSTIC_REVISION_PARSE_BYTES.get();
                assert_eq!(
                    fields,
                    depth * siblings,
                    "one actual recursive Field construction per source owner: {depth}/{siblings}/{prefix:?}"
                );
                assert_eq!(
                    revisions,
                    depth * siblings,
                    "legacy cache must derive from the canonical revision construction"
                );
                assert!(revision_bytes <= depth.checked_mul(xml.len()).unwrap());
                let current = model.revisions();
                assert_eq!(current.len(), depth * siblings);
                assert_eq!(
                    current
                        .iter()
                        .map(|revision| revision.id())
                        .collect::<Vec<_>>(),
                    (0..siblings)
                        .flat_map(|_| (0..depth).rev().map(|level| level as i32))
                        .collect::<Vec<_>>()
                );
                assert!(current.iter().all(|revision| {
                    revision.content_paragraph().unwrap().accepted_text() == "cache"
                }));
                let mut secondary_nodes = 0usize;
                let mut pending = current.to_vec();
                while let Some(revision) = pending.pop() {
                    secondary_nodes = secondary_nodes.checked_add(1).unwrap();
                    pending.extend(revision.nested_revisions().iter().map(|(_, nested)| nested));
                }
                assert!(
                    secondary_nodes
                        <= depth
                            .checked_mul(depth)
                            .unwrap()
                            .checked_mul(siblings)
                            .unwrap(),
                    "stored legacy caches must have a finite ancestry bound, not a duplicate canonical subtree"
                );
                let cloned = (*current[0]).clone();
                assert!(Arc::ptr_eq(
                    current[0].content_paragraph.as_ref().unwrap(),
                    cloned.content_paragraph.as_ref().unwrap()
                ));
                model.to_xml().unwrap();
                assert_eq!(
                    crate::text::ORDERED_DIAGNOSTIC_SIMPLE_PARSE_CALLS.get(),
                    fields,
                    "unchanged current serialization does not reconstruct source owners"
                );
                assert_eq!(ORDERED_DIAGNOSTIC_REVISION_PARSE_CALLS.get(), revisions);
            }
        }
        let prior =
            r#"<w:rPrChange w:id="82" w:author="Prior"><w:rPr><w:i/></w:rPr></w:rPrChange>"#;
        let inner = format!(
            r#"<w:ins w:id="81" w:author="Prior"><w:r><w:rPr>{prior}</w:rPr><w:t>copy</w:t></w:r></w:ins>"#
        );
        let source = format!(
            r#"<w:document xmlns:w="{W_NS}"><w:body><w:p><w:ins w:id="80" w:author="Prior">{inner}</w:ins></w:p></w:body></w:document>"#
        );
        let copies_before = ORDERED_DIAGNOSTIC_SECONDARY_COPY_NODES.get();
        let visible_before = ORDERED_DIAGNOSTIC_SECONDARY_VISIBLE_RAW_BYTES.get();
        let charged_before = ORDERED_DIAGNOSTIC_SECONDARY_CHARGED_SOURCE_BYTES.get();
        let model = CT_Document::from_xml(source.as_bytes()).unwrap();
        assert_eq!(
            ORDERED_DIAGNOSTIC_SECONDARY_COPY_NODES.get() - copies_before,
            3,
            "one physical run fact plus the inner revision and its legacy run cache"
        );
        // The legacy copy holds the original wrapper and a namespace-closed
        // typed property revision in separate buffers.
        let closed_prior = prior.replacen("><w:rPr>", &format!(" xmlns:w=\"{W_NS}\"><w:rPr>"), 1);
        let revisions = model.revisions();
        let copied = revisions
            .iter()
            .find(|revision| revision.id() == 81)
            .unwrap();
        assert_eq!(copied.raw_xml, inner.as_bytes());
        let RevisionContent::Runs(runs) = copied.content() else {
            panic!("the legacy copy retains the actual run");
        };
        let [run] = runs.as_slice() else {
            panic!("the legacy copy retains exactly one direct run");
        };
        let properties = run.properties.as_ref().unwrap();
        let change = properties.change.as_ref().unwrap();
        assert_eq!(change.id(), 82);
        assert_eq!(change.raw_xml, closed_prior.as_bytes());
        assert!(properties.revision_xml.is_empty());
        assert_eq!(
            ORDERED_DIAGNOSTIC_SECONDARY_VISIBLE_RAW_BYTES.get() - visible_before,
            inner.len() + closed_prior.len(),
            "count the copied wrapper and the separately closed property revision buffer"
        );
        assert!(
            ORDERED_DIAGNOSTIC_SECONDARY_CHARGED_SOURCE_BYTES.get() - charged_before
                >= ORDERED_DIAGNOSTIC_SECONDARY_VISIBLE_RAW_BYTES.get() - visible_before
        );
        assert!(
            String::from_utf8(model.to_xml().unwrap())
                .unwrap()
                .contains(prior)
        );
        let nested = format!(
            "{}<w:r/><w:r/>{}",
            (0..33)
                .map(|id| format!(r#"<w:ins w:id="{id}" w:author="Prior">"#))
                .collect::<String>(),
            "</w:ins>".repeat(33)
        );
        assert!(
            CT_Revision::try_from_raw(nested.into_bytes(), &["w".into()], true, None).is_err(),
            "the existing qualified revision nesting admission remains binding"
        );
    }
    #[test]
    fn semantic_revision_projection_keeps_initial_raw_admission_and_models_actual_simple_fields() {
        for kind in ["ins", "moveTo", "del", "moveFrom"] {
            let raw = format!(
                r#"<w:{kind} xmlns:w="{W_NS}" w:id="7" w:author="Ada"><w:fldSimple w:instr="SEQ item"><w:r><w:t>old</w:t></w:r></w:fldSimple><w:fldSimple w:instr="TC &quot;Entry&quot; \l 1"/></w:{kind}>"#
            );
            let mut revision = CT_Revision::from_raw(raw.as_bytes().to_vec(), &[]).unwrap();
            if matches!(kind, "ins" | "moveTo") {
                assert!(revision.content_paragraph().unwrap().runs.is_empty());
            } else {
                assert!(revision.content_paragraph().is_none());
            }
            let paragraph = revision.physical_content_paragraph_mut().unwrap().unwrap();
            let names = paragraph
                .runs
                .iter()
                .flat_map(|run| &run.content)
                .filter_map(|content| {
                    if let crate::text::RunContent::Field(field) = content {
                        Some(field.instruction.name.as_str())
                    } else {
                        None
                    }
                })
                .collect::<Vec<_>>();
            assert_eq!(names, ["SEQ", "TC"]);
            let mut accepted = Vec::new();
            revision.append_accepted_run_paths(&mut Vec::new(), &mut accepted);
            assert_eq!(accepted.is_empty(), matches!(kind, "del" | "moveFrom"));
            assert_eq!(revision.into_raw_xml(), raw.as_bytes());
        }
    }

    #[test]
    fn materialized_simple_field_revision_refresh_keeps_checked_typed_owner() {
        for kind in ["ins", "moveTo"] {
            let raw = format!(
                r#"<w:{kind} xmlns:w="{W_NS}" w:id="7" w:author="Ada"><w:fldSimple w:instr="SEQ item" w:dirty="0"><w:r><w:t>old</w:t></w:r></w:fldSimple></w:{kind}>"#
            );
            let mut revision = CT_Revision::from_raw(raw.as_bytes().to_vec(), &[]).unwrap();
            assert!(revision.semantic_fields_pending);
            let paragraph = revision.physical_content_paragraph_mut().unwrap().unwrap();
            let crate::text::RunContent::Field(field) = &mut paragraph.runs[0].content[0] else {
                panic!("actual simple field owner");
            };
            field.cached_result = "1".into();
            field.dirty = Some(false);
            revision.refresh_accepted_content().unwrap();
            assert!(!revision.semantic_fields_pending);
            let paragraph = revision.content_paragraph().unwrap();
            assert_eq!(paragraph.runs.len(), 1);
            let crate::text::RunContent::Field(field) = &paragraph.runs[0].content[0] else {
                panic!("refreshed simple field owner");
            };
            assert_eq!(field.instruction.raw, "SEQ item");
            assert_eq!(field.cached_result, "1");
            assert_eq!(field.form(), crate::text::FieldForm::Simple);
            let raw = revision.into_raw_xml();
            let mut reopened = CT_Revision::from_raw(raw, &[]).unwrap();
            assert!(reopened.semantic_fields_pending);
            let paragraph = reopened.physical_content_paragraph_mut().unwrap().unwrap();
            assert_eq!(paragraph.accepted_text(), "1");
        }
    }

    #[test]
    fn semantic_revision_projection_uses_actual_alias_scope_without_rebinding_foreign_w() {
        let raw = format!(
            r#"<q:ins xmlns:q="{W_NS}" xmlns:w="urn:foreign" w:id="opaque" q:id="7" q:author="Ada"><q:fldSimple xmlns="" q:instr="SEQ item"><q:r><q:t>old</q:t></q:r></q:fldSimple><w:fldSimple w:instr="SEQ foreign"><w:r><w:t>foreign</w:t></w:r></w:fldSimple></q:ins>"#
        );
        let mut revision = CT_Revision::from_raw(raw.as_bytes().to_vec(), &[]).unwrap();
        let paragraph = revision.physical_content_paragraph_mut().unwrap().unwrap();
        let names = paragraph
            .runs
            .iter()
            .flat_map(|run| &run.content)
            .filter_map(|content| {
                if let crate::text::RunContent::Field(field) = content {
                    Some(field.instruction.name.as_str())
                } else {
                    None
                }
            })
            .collect::<Vec<_>>();
        assert_eq!(names, ["SEQ"]);
        assert!(paragraph.extra_xml.iter().any(|(_, raw)| {
            raw.windows(b"SEQ foreign".len())
                .any(|piece| piece == b"SEQ foreign")
        }));
        assert_eq!(revision.into_raw_xml(), raw.as_bytes());
    }

    fn f366_oracle_observe(label: &str, actual: bool, expected: bool) {
        eprintln!("F366_OLD_EQ case={label} actual={actual} expected={expected}");
        assert_eq!(actual, expected, "{label}");
    }

    #[test]
    fn f366_original_eq_oracle_shallow_documents() {
        for depth in [0, 1, 2, 4, 8, 12] {
            let mut payload = String::new();
            for _ in 0..depth {
                payload.push_str("<w:ins w:id=\"81\" w:author=\"Fixture\">");
            }
            payload.push_str("<w:r><w:t>visible</w:t></w:r>");
            for _ in 0..depth {
                payload.push_str("</w:ins>");
            }
            let xml = format!(
                "<w:document xmlns:w=\"{W_NS}\"><w:body><w:p>{payload}</w:p></w:body></w:document>"
            );
            let left = CT_Document::from_xml(xml.as_bytes()).unwrap();
            let cloned = left.clone();
            let independent = CT_Document::from_xml(xml.as_bytes()).unwrap();
            let changed =
                CT_Document::from_xml(xml.replace("visible", "changed").as_bytes()).unwrap();
            f366_oracle_observe(&format!("depth{depth}_clone"), left == cloned, true);
            f366_oracle_observe(
                &format!("depth{depth}_independent"),
                left == independent,
                true,
            );
            f366_oracle_observe(&format!("depth{depth}_deep_text"), left == changed, false);
        }
    }

    #[test]
    fn f366_original_eq_oracle_revision_metadata_and_exclusions() {
        let context = revision_identity_context();
        let base = CT_Revision::from_raw(nested_insertions(3), &context).unwrap();
        let mut cases = Vec::new();
        let mut value = base.clone();
        value.kind = RevisionKind::MoveTo;
        cases.push(("kind", value, false));
        let mut value = base.clone();
        value.id += 1;
        cases.push(("id", value, false));
        let mut value = base.clone();
        value.author.push_str("other");
        cases.push(("author", value, false));
        let mut value = base.clone();
        value.timestamp = Some("2026-01-01T00:00:00Z".into());
        cases.push(("timestamp", value, false));
        let mut value = base.clone();
        value.raw_xml.push(b' ');
        cases.push(("raw", value, false));
        let mut value = base.clone();
        value.content = RevisionContent::Runs(vec![CT_R::new("changed-content")]);
        cases.push(("content", value, false));
        let mut value = base.clone();
        value.require_author = !value.require_author;
        cases.push(("require_author", value, false));
        let mut value = base.clone();
        value.accepted_fields_pending = !value.accepted_fields_pending;
        cases.push(("excluded_fields_pending", value, true));
        let mut value = base.clone();
        value.accepted_payload_pending = !value.accepted_payload_pending;
        cases.push(("excluded_payload_pending", value, true));
        let mut value = base.clone();
        value.semantic_fields_pending = !value.semantic_fields_pending;
        cases.push(("excluded_semantic_pending", value, true));
        let mut value = base.clone();
        value.read_context = Some(Arc::new(RevisionReadContext {
            registry: std::sync::Weak::new(),
            raw_map: crate::document::WordSourceMap::generated(0),
            maps: crate::text::WordBlockSourceMaps::default(),
        }));
        cases.push(("excluded_read_context_inert_metadata", value, true));
        for (label, value, expected) in cases {
            f366_oracle_observe(label, base == value, expected);
        }
        let mut reordered = context.clone();
        reordered.reverse();
        let other = CT_Revision::from_raw(nested_insertions(3), &reordered).unwrap();
        f366_oracle_observe("prefix_order", base == other, true);
        let mut value = base.clone();
        value.parse_word_prefixes.push(context[2].clone());
        f366_oracle_observe("prefix_multiplicity", base == value, false);
        let mut value = base.clone();
        value.parse_word_prefixes[2] = crate::numbering::namespace_binding("v", "urn:changed");
        f366_oracle_observe("prefix_value", base == value, false);
        let mut value = base.clone();
        value.parse_word_prefixes[3] = crate::numbering::namespace_binding("", "urn:default");
        f366_oracle_observe("prefix_default", base == value, false);
    }

    #[test]
    fn f366_original_eq_oracle_canonical_and_legacy_projection() {
        let base =
            CT_Revision::from_raw(nested_insertions(4), &revision_identity_context()).unwrap();
        let mut current = base.clone();
        let mut owner = &mut current;
        loop {
            let paragraph = Arc::make_mut(owner.content_paragraph.as_mut().unwrap());
            if paragraph.revisions.is_empty() {
                paragraph.runs[0] = CT_R::new("physical-only");
                break;
            }
            owner = &mut paragraph.revisions[0].2;
        }
        assert_eq!(base.raw_xml, current.raw_xml);
        assert_eq!(base.nested_revisions, current.nested_revisions);
        f366_oracle_observe("deep_physical_text_same_raw", base == current, false);
        let mut current = base.clone();
        let paragraph = Arc::make_mut(current.content_paragraph.as_mut().unwrap());
        paragraph.properties.get_or_insert_default().style_id = Some("ChangedStyle".into());
        assert_eq!(base.raw_xml, current.raw_xml);
        f366_oracle_observe("physical_property_same_raw", base == current, false);
        let mut legacy = base.clone();
        assert!(!legacy.nested_revisions.is_empty());
        legacy.nested_revisions[0].1.id += 1;
        assert_eq!(base.content_paragraph, legacy.content_paragraph);
        assert_eq!(base.raw_xml, legacy.raw_xml);
        f366_oracle_observe("legacy_only_id", base == legacy, false);
        let mut legacy = base.clone();
        legacy.nested_revisions[0].0 += 1;
        f366_oracle_observe("legacy_only_slot", base == legacy, false);
        let mut no_paragraph = base.clone();
        no_paragraph.content_paragraph = None;
        f366_oracle_observe("paragraph_option_shape", base == no_paragraph, false);
    }

    #[test]
    fn f366_original_eq_oracle_field_and_comment_private_policy() {
        use crate::text::CommentRangeMarker;
        let mut reference = CT_R::new("");
        reference.content = vec![RunContent::CommentReference {
            id: 7,
            raw_before: 0,
        }];
        let base_runs = vec![CT_R::new("cached"), reference];
        let base_ranges = vec![
            CommentRangeMarker::Start {
                id: 7,
                run_index: 0,
                raw_before: 0,
                has_child_content: false,
            },
            CommentRangeMarker::End {
                id: 7,
                run_index: 1,
                raw_before: 0,
                has_child_content: false,
            },
        ];
        assert_eq!(base_runs.len(), 2);
        assert!(matches!(
            base_runs[1].content.as_slice(),
            [RunContent::CommentReference {
                id: 7,
                raw_before: 0
            }]
        ));
        let mut base =
            CT_Revision::from_raw(nested_insertions(1), &revision_identity_context()).unwrap();
        let mut run = CT_R::new("");
        let mut field = crate::text::Field::new("REF Loop", "cached");
        field
            .set_cached_runs_with_comment_ranges(base_runs.clone(), base_ranges.clone())
            .unwrap();
        assert_eq!(field.cached_result, "cached");
        assert_eq!(field.cached_result_runs(), Some(base_runs.as_slice()));
        assert_eq!(field.cached_result_comment_ranges(), base_ranges.as_slice());
        run.content = vec![RunContent::Field(field)];
        Arc::make_mut(base.content_paragraph.as_mut().unwrap()).runs = vec![run];
        f366_oracle_observe("field_clone", base == base.clone(), true);
        for change in ["cache", "dirty", "locked", "cached_runs", "comment_ranges"] {
            let mut changed = base.clone();
            let paragraph = Arc::make_mut(changed.content_paragraph.as_mut().unwrap());
            let RunContent::Field(field) = &mut paragraph.runs[0].content[0] else {
                panic!("Field");
            };
            match change {
                "cache" => field.cached_result = "override".into(),
                "dirty" => field.dirty = Some(true),
                "locked" => field.set_locked(Some(true)),
                "cached_runs" => {
                    let mut runs = base_runs.clone();
                    runs[0].properties.get_or_insert_default().bold = Some(true);
                    field
                        .set_cached_runs_with_comment_ranges(runs, base_ranges.clone())
                        .unwrap();
                    assert_eq!(field.cached_result_comment_ranges(), base_ranges.as_slice());
                }
                "comment_ranges" => {
                    let mut ranges = base_ranges.clone();
                    let CommentRangeMarker::Start { run_index, .. } = &mut ranges[0] else {
                        panic!("start");
                    };
                    *run_index = 1;
                    assert!(matches!(
                        ranges.as_slice(),
                        [
                            CommentRangeMarker::Start {
                                id: 7,
                                run_index: 1,
                                raw_before: 0,
                                has_child_content: false
                            },
                            CommentRangeMarker::End {
                                id: 7,
                                run_index: 1,
                                raw_before: 0,
                                has_child_content: false
                            }
                        ]
                    ));
                    field
                        .set_cached_runs_with_comment_ranges(base_runs.clone(), ranges.clone())
                        .unwrap();
                    assert_eq!(field.cached_result_runs(), Some(base_runs.as_slice()));
                    assert_eq!(field.cached_result_comment_ranges(), ranges.as_slice());
                }
                _ => unreachable!(),
            }
            assert_eq!(base.raw_xml, changed.raw_xml);
            f366_oracle_observe(change, base == changed, false);
        }
    }

    #[test]
    fn f366_original_eq_oracle_bookmark_private_boundaries() {
        let raw = b"<w:ins w:id=\"1\" w:author=\"A\"><w:r><w:t>one</w:t></w:r><w:bookmarkStart w:id=\"7\" w:name=\"Here\"/><w:r><w:t>two</w:t></w:r></w:ins>";
        let moved = b"<w:ins w:id=\"1\" w:author=\"A\"><w:bookmarkStart w:id=\"7\" w:name=\"Here\"/><w:r><w:t>one</w:t></w:r><w:r><w:t>two</w:t></w:r></w:ins>";
        let base = CT_Revision::from_raw(raw.to_vec(), &revision_identity_context()).unwrap();
        let other = CT_Revision::from_raw(moved.to_vec(), &revision_identity_context()).unwrap();
        assert_eq!(base.content_paragraph().unwrap().bookmark_markers.len(), 1);
        assert_eq!(other.content_paragraph().unwrap().bookmark_markers.len(), 1);
        let mut changed = base.clone();
        Arc::make_mut(changed.content_paragraph.as_mut().unwrap()).bookmark_markers =
            other.content_paragraph().unwrap().bookmark_markers.clone();
        assert_eq!(base.raw_xml, changed.raw_xml);
        f366_oracle_observe(
            "bookmark_projection_boundary_same_raw",
            base == changed,
            false,
        );
    }

    // Restricted fixture inventory, not an equality implementation. The
    // insertion-only fixture has paragraph revisions, legacy revisions and text.
    fn f366_fixture_paragraph_pairs(
        left: &CT_Revision,
        right: &CT_Revision,
    ) -> std::collections::BTreeSet<(usize, usize)> {
        let mut pairs = std::collections::BTreeSet::new();
        let mut visited = std::collections::BTreeSet::new();
        let mut pending = vec![(left, right)];
        while let Some((left, right)) = pending.pop() {
            if !visited.insert((
                left as *const CT_Revision as usize,
                right as *const CT_Revision as usize,
            )) {
                continue;
            }
            assert_eq!(left.kind(), right.kind());
            match (&left.content_paragraph, &right.content_paragraph) {
                (Some(a), Some(b)) => {
                    pairs.insert((Arc::as_ptr(a) as usize, Arc::as_ptr(b) as usize));
                    assert!(a.content_controls.is_empty() && b.content_controls.is_empty());
                    assert_eq!(a.revisions.len(), b.revisions.len());
                    for ((_, _, a), (_, _, b)) in a.revisions.iter().zip(&b.revisions) {
                        pending.push((a, b));
                    }
                }
                (None, None) => {}
                _ => panic!("fixture paragraph shape mismatch"),
            }
            assert_eq!(left.nested_revisions.len(), right.nested_revisions.len());
            for ((a_slot, a), (b_slot, b)) in
                left.nested_revisions.iter().zip(&right.nested_revisions)
            {
                assert_eq!(a_slot, b_slot);
                pending.push((a, b));
            }
        }
        pairs
    }

    #[test]
    fn f366_current_work_compares_each_actual_paragraph_pair_once() {
        let raw = nested_insertions(8);
        assert_eq!(
            raw.windows(b"<w:ins".len())
                .filter(|part| *part == b"<w:ins")
                .count(),
            8
        );
        let left = CT_Revision::from_raw(raw, &revision_identity_context()).unwrap();
        let right = left.clone();
        let inventory = f366_fixture_paragraph_pairs(&left, &right);
        assert_eq!(
            inventory.len(),
            8,
            "eight actual typed paragraph-pair levels"
        );
        F366_PARAGRAPH_OPERAND_PAIRS.with(|state| *state.borrow_mut() = Some(Vec::new()));
        let actual = left == right;
        let entered = F366_PARAGRAPH_OPERAND_PAIRS.with(|state| state.borrow_mut().take().unwrap());
        assert!(
            actual,
            "actual original equality of cloned insertion fixture"
        );
        assert_eq!(
            entered
                .iter()
                .copied()
                .collect::<std::collections::BTreeSet<_>>(),
            inventory
        );
        eprintln!(
            "F366_CURRENT_WORK entered={} independent_pairs={}",
            entered.len(),
            inventory.len()
        );
        assert_eq!(
            entered.len(),
            inventory.len(),
            "each actual directional paragraph pair must execute its original operand once"
        );
    }

    fn f366_candidate_reset() {
        REVISION_COMPARISON_CONTEXT.with(|context| {
            assert_eq!(context.depth.get(), 0);
            assert_eq!(context.bypass.get(), 0);
            assert!(context.completed.borrow().is_empty());
        });
        REVISION_COMPARISON_TEST
            .with(|state| *state.borrow_mut() = RevisionComparisonTestObservation::default());
        REVISION_COMPARISON_NEXT_RESERVE.with(|value| value.set(None));
    }

    #[test]
    fn f366_candidate_scope_completed_directional_false_and_lifetime() {
        f366_candidate_reset();
        let left = Some(Arc::new(CT_P::new()));
        let equal = Some(Arc::new(CT_P::new()));
        let mut changed = CT_P::new();
        changed.runs.push(CT_R::new("different"));
        let different = Some(Arc::new(changed));
        {
            let scope = RevisionComparisonScope::enter();
            assert!(scope.active);
            assert!(scope.paragraphs_equal(&left, &equal));
            assert!(scope.paragraphs_equal(&left, &equal));
            assert!(scope.paragraphs_equal(&equal, &left));
            assert!(!scope.paragraphs_equal(&left, &different));
            assert!(!scope.paragraphs_equal(&left, &different));
            assert!(scope.paragraphs_equal(&left, &left));
            assert!(scope.paragraphs_equal(&None, &None));
            assert!(!scope.paragraphs_equal(&left, &None));
            let work = REVISION_COMPARISON_TEST.with(|state| *state.borrow());
            assert_eq!((work.full, work.hits, work.maximum_keys), (4, 2, 4));
        }
        REVISION_COMPARISON_CONTEXT.with(|context| assert!(context.completed.borrow().is_empty()));
        let mut unique = Some(Arc::new(CT_P::new()));
        let address = Arc::as_ptr(unique.as_ref().unwrap());
        {
            let scope = RevisionComparisonScope::enter();
            assert!(scope.paragraphs_equal(&unique, &equal));
        }
        Arc::get_mut(unique.as_mut().unwrap())
            .unwrap()
            .runs
            .push(CT_R::new("edited"));
        assert_eq!(address, Arc::as_ptr(unique.as_ref().unwrap()));
        {
            let scope = RevisionComparisonScope::enter();
            assert!(!scope.paragraphs_equal(&unique, &equal));
        }
        let mut cow = left.clone();
        Arc::make_mut(cow.as_mut().unwrap())
            .runs
            .push(CT_R::new("COW"));
        let scope = RevisionComparisonScope::enter();
        assert!(scope.paragraphs_equal(&left, &equal));
        assert!(!scope.paragraphs_equal(&cow, &equal));
    }

    #[test]
    fn f366_candidate_scope_unwind_threads_nested_and_borrow_fallback() {
        f366_candidate_reset();
        let caught = std::panic::catch_unwind(|| {
            let scope = RevisionComparisonScope::enter();
            let owner = Some(Arc::new(CT_P::new()));
            assert!(scope.paragraphs_equal(&owner, &owner));
            panic!("owned unwind discriminator");
        });
        assert!(caught.is_err());
        REVISION_COMPARISON_CONTEXT.with(|context| {
            assert_eq!(context.depth.get(), 0);
            assert!(context.completed.borrow().is_empty());
            let held = context.completed.borrow_mut();
            let inactive = RevisionComparisonScope::enter();
            assert!(!inactive.active);
            let owner = Some(Arc::new(CT_P::new()));
            assert!(inactive.paragraphs_equal(&owner, &owner));
            drop(held);
            // Descendants and the original inactive scope must not use a cache.
            let child = RevisionComparisonScope::enter();
            assert!(!child.active);
            drop(child);
            drop(inactive);
            assert_eq!(context.bypass.get(), 0);
        });
        let outer = RevisionComparisonScope::enter();
        let inner = RevisionComparisonScope::enter();
        assert!(outer.active && inner.active);
        std::thread::spawn(|| {
            f366_candidate_reset();
            let scope = RevisionComparisonScope::enter();
            let owner = Some(Arc::new(CT_P::new()));
            assert!(scope.paragraphs_equal(&owner, &owner));
            let work = REVISION_COMPARISON_TEST.with(|state| *state.borrow());
            assert_eq!((work.full, work.hits), (1, 0));
        })
        .join()
        .unwrap();
        drop(inner);
        drop(outer);
        let revision =
            CT_Revision::from_raw(nested_insertions(8), &revision_identity_context()).unwrap();
        assert!(revision == revision.clone());
        REVISION_COMPARISON_CONTEXT.with(|context| {
            assert_eq!(context.depth.get(), 0);
            assert!(context.completed.borrow().is_empty());
        });
    }

    #[test]
    fn f366_candidate_scope_actual_reserve_error_preserves_bool() {
        f366_candidate_reset();
        let left = Some(Arc::new(CT_P::new()));
        let mut paragraph = CT_P::new();
        paragraph.runs.push(CT_R::new("different"));
        let right = Some(Arc::new(paragraph));
        let scope = RevisionComparisonScope::enter();
        REVISION_COMPARISON_NEXT_RESERVE.with(|value| value.set(Some(usize::MAX)));
        assert!(!scope.paragraphs_equal(&left, &right));
        REVISION_COMPARISON_CONTEXT.with(|context| assert!(context.completed.borrow().is_empty()));
        let work = REVISION_COMPARISON_TEST.with(|state| *state.borrow());
        assert_eq!((work.full, work.hits, work.reserve_failures), (1, 0, 1));
        assert!(!scope.paragraphs_equal(&left, &right));
        assert!(!scope.paragraphs_equal(&left, &right));
        let work = REVISION_COMPARISON_TEST.with(|state| *state.borrow());
        assert_eq!((work.full, work.hits, work.reserve_failures), (2, 1, 1));
    }

    #[test]
    fn f366_candidate_scope_nested31_entered_work() {
        f366_candidate_reset();
        let raw = nested_insertions(31);
        assert_eq!(
            raw.windows(b"<w:ins".len())
                .filter(|piece| *piece == b"<w:ins")
                .count(),
            31
        );
        assert_eq!(
            raw.windows(b"visible".len())
                .filter(|piece| *piece == b"visible")
                .count(),
            1
        );
        let revision = CT_Revision::from_raw(raw, &revision_identity_context()).unwrap();
        let cloned = revision.clone();
        assert!(revision == cloned);
        let work = REVISION_COMPARISON_TEST.with(|state| *state.borrow());
        eprintln!(
            "F366_CANDIDATE_WORK depth=31 bytes={} full={} hits={} maximum_keys={} reserve_failures={}",
            revision.raw_xml.len(),
            work.full,
            work.hits,
            work.maximum_keys,
            work.reserve_failures
        );
        assert_eq!(work.full, 31);
        assert_eq!(work.maximum_keys, 31);
        assert!(work.hits > 0);
        assert_eq!(work.reserve_failures, 0);
        REVISION_COMPARISON_CONTEXT.with(|context| {
            assert_eq!(context.depth.get(), 0);
            assert!(context.completed.borrow().is_empty());
        });
    }

    #[test]
    fn f366_scope_true_reserve_error_recomputes_then_hits() {
        f366_candidate_reset();
        let mut a = CT_P::new();
        a.runs.push(CT_R::new("equal"));
        let mut b = CT_P::new();
        b.runs.push(CT_R::new("equal"));
        let left = Some(Arc::new(a));
        let right = Some(Arc::new(b));
        let scope = RevisionComparisonScope::enter();
        assert!(scope.active);
        REVISION_COMPARISON_NEXT_RESERVE.with(|value| value.set(Some(usize::MAX)));
        assert!(scope.paragraphs_equal(&left, &right));
        REVISION_COMPARISON_CONTEXT.with(|context| assert!(context.completed.borrow().is_empty()));
        let work = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
        assert_eq!(
            (
                work.full,
                work.hits,
                work.reserve_failures,
                work.maximum_keys
            ),
            (1, 0, 1, 0)
        );
        assert!(scope.paragraphs_equal(&left, &right));
        let work = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
        assert_eq!(
            (
                work.full,
                work.hits,
                work.reserve_failures,
                work.maximum_keys
            ),
            (2, 0, 1, 1)
        );
        assert!(scope.paragraphs_equal(&left, &right));
        let work = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
        assert_eq!((work.full, work.hits, work.reserve_failures), (2, 1, 1));
        drop(scope);
        REVISION_COMPARISON_CONTEXT.with(|context| {
            assert_eq!((context.depth.get(), context.bypass.get()), (0, 0));
            assert!(context.completed.borrow().is_empty());
        });
    }

    #[test]
    fn f366_scope_active_lookup_borrow_preserves_parent_cache() {
        f366_candidate_reset();
        let seed_left = Some(Arc::new(CT_P::new()));
        let seed_right = Some(Arc::new(CT_P::new()));
        let left_root =
            CT_Revision::from_raw(nested_insertions(3), &revision_identity_context()).unwrap();
        let right_root =
            CT_Revision::from_raw(nested_insertions(3), &revision_identity_context()).unwrap();
        let left = left_root.content_paragraph.clone();
        let right = right_root.content_paragraph.clone();
        assert!(left.is_some() && right.is_some());
        let scope = RevisionComparisonScope::enter();
        assert!(scope.paragraphs_equal(&seed_left, &seed_right));
        let before = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
        REVISION_COMPARISON_CONTEXT.with(|context| {
            let held = context.completed.borrow_mut();
            assert_eq!(held.len(), 1);
            assert!(scope.paragraphs_equal(&left, &right));
            let after = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
            assert!(after.full > before.full);
            assert_eq!(after.hits, before.hits);
            assert_eq!(held.len(), 1);
            assert_eq!((context.depth.get(), context.bypass.get()), (1, 0));
            drop(held);
        });
        let before = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
        assert!(scope.paragraphs_equal(&seed_left, &seed_right));
        let after = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
        assert_eq!((after.full, after.hits), (before.full, before.hits + 1));
        assert!(scope.paragraphs_equal(&left, &right));
        let before = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
        assert!(scope.paragraphs_equal(&left, &right));
        let after = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
        assert_eq!((after.full, after.hits), (before.full, before.hits + 1));
        drop(scope);
        REVISION_COMPARISON_CONTEXT.with(|context| {
            assert_eq!((context.depth.get(), context.bypass.get()), (0, 0));
            assert!(context.completed.borrow().is_empty());
        });
    }

    #[test]
    fn f366_scope_nested_unwind_and_thread_preserve_parent_root() {
        f366_candidate_reset();
        let left = Some(Arc::new(CT_P::new()));
        let mut changed = CT_P::new();
        changed.runs.push(CT_R::new("different"));
        let right = Some(Arc::new(changed));
        let inner_left = Some(Arc::new(CT_P::new()));
        let inner_right = Some(Arc::new(CT_P::new()));
        let outer = RevisionComparisonScope::enter();
        assert!(!outer.paragraphs_equal(&left, &right));
        let caught = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            let inner = RevisionComparisonScope::enter();
            assert!(inner.active);
            assert!(inner.paragraphs_equal(&inner_left, &inner_right));
            panic!("nested entered scope unwind");
        }));
        assert!(caught.is_err());
        REVISION_COMPARISON_CONTEXT.with(|context| {
            assert_eq!((context.depth.get(), context.bypass.get()), (1, 0));
            assert_eq!(context.completed.borrow().len(), 2);
        });
        let before = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
        assert!(!outer.paragraphs_equal(&left, &right));
        let after = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
        assert_eq!((after.full, after.hits), (before.full, before.hits + 1));
        std::thread::spawn(|| {
            f366_candidate_reset();
            let left = Some(Arc::new(CT_P::new()));
            let right = Some(Arc::new(CT_P::new()));
            let caught = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
                let outer = RevisionComparisonScope::enter();
                let inner = RevisionComparisonScope::enter();
                assert!(outer.paragraphs_equal(&left, &right));
                assert!(inner.paragraphs_equal(&left, &right));
                panic!("child nested scope unwind");
            }));
            assert!(caught.is_err());
            REVISION_COMPARISON_CONTEXT.with(|context| {
                assert_eq!((context.depth.get(), context.bypass.get()), (0, 0));
                assert!(context.completed.borrow().is_empty());
            });
        })
        .join()
        .unwrap();
        let before = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
        assert!(!outer.paragraphs_equal(&left, &right));
        let after = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
        assert_eq!((after.full, after.hits), (before.full, before.hits + 1));
        REVISION_COMPARISON_CONTEXT.with(|context| assert_eq!(context.depth.get(), 1));
        drop(outer);
        REVISION_COMPARISON_CONTEXT.with(|context| {
            assert_eq!((context.depth.get(), context.bypass.get()), (0, 0));
            assert!(context.completed.borrow().is_empty());
        });
        let scope = RevisionComparisonScope::enter();
        let before = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
        assert!(!scope.paragraphs_equal(&left, &right));
        let after = REVISION_COMPARISON_TEST.with(|value| *value.borrow());
        assert_eq!((after.full, after.hits), (before.full + 1, before.hits));
        drop(scope);
    }

    #[test]
    fn self_closing_revision_expands_cleanly_on_refresh() {
        let raw = format!(
            r#"<w:ins xmlns:w="{W_NS}" w:id="10" w:author="Author" w:date="2026-01-01T00:00:00Z"/>"#
        );
        let mut revision = CT_Revision::from_raw(raw.as_bytes().to_vec(), &[]).unwrap();
        let paragraph = revision.physical_content_paragraph_mut().unwrap().unwrap();
        assert!(paragraph.runs.is_empty());

        // Empty refresh preserves self-closing tag verbatim.
        revision.refresh_accepted_content().unwrap();
        let still_empty = std::str::from_utf8(revision.retained_xml()).unwrap();
        assert!(
            still_empty.ends_with("/>"),
            "expected self-closing tag, got: {still_empty}"
        );

        // Non-empty mutation expands <w:ins .../> into <w:ins ...>...</w:ins>.
        let paragraph = revision.physical_content_paragraph_mut().unwrap().unwrap();
        paragraph.add_run("Expanded");
        revision.refresh_accepted_content().unwrap();
        let expanded = std::str::from_utf8(revision.retained_xml())
            .unwrap()
            .to_owned();
        assert!(expanded.starts_with("<w:ins "), "{expanded}");
        assert!(expanded.ends_with("</w:ins>"), "{expanded}");
        assert!(expanded.contains("Expanded"), "{expanded}");

        let reopened = CT_Revision::from_raw(expanded.into_bytes(), &[]).unwrap();
        assert_eq!(reopened.content_paragraph().unwrap().text(), "Expanded");
    }
}
