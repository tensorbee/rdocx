//! Structured template parsing and JSON evaluation.

use std::borrow::Cow;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::sync::Arc;

use quick_xml::Reader;
use quick_xml::events::Event;
use rdocx_oxml::content_control::{CT_Sdt, SdtContent};
use rdocx_oxml::document::{ParagraphNamespaceTransform, WordNamespacePublicationBytes};
use rdocx_oxml::namespace::matches_local_name;
use rdocx_oxml::placeholder;
use rdocx_oxml::table::{CT_Row, CT_Tbl, CT_Tc, CellContent};
use rdocx_oxml::text::{CT_P, RunContent};
use serde_json::Value;

use crate::document::{
    Document, NativeProducerFailure, NativeProducerMetadataFailure, NativeProducerResult,
};
use crate::error::{Error, Result};
use crate::field::FragmentNoteObservation;
use crate::field::FragmentTemplateReference::{self, CommentMark, CommentStart, Note};

/// The explicitly selected stable template grammar.
pub const TEMPLATE_GRAMMAR_VERSION: u32 = 1;

#[cfg(test)]
thread_local! {
    pub(crate) static MAIN_SOURCE_FACTORY_CALLS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static SCOPED_INVENTORY_REPEATS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static INVENTORY_VALIDATIONS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static INVENTORY_TABLE_SELECTIONS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static NOTE_INVENTORY_BORROWS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static INVENTORY_SELECTIONS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    static SCALAR_DISCOVERIES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    static F339_REMOVE_LATE_FORMATTER_LOCATION: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
    static F339_DROP_REACHED_RELATED_SOURCE: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
    pub(crate) static F339_NOTE_IDENTITY_READS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    static F339_RAW_NOTE_SCANS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// Original physical paragraph and expanded scalar occurrence supplied to a formatter.
pub struct TemplateFormatContext<'a> {
    pub location: &'a crate::ContentLocation,
    pub path: &'a str,
    pub occurrence: usize,
}

// Source kind, source part, old id, destination part, new id.
type NoteCopy = (crate::StoryKind, String, i32, String, i32);

// Borrow the original document and the actual aligned input/current items.
// The complete replacement includes both control-marker items.
pub(crate) struct TemplateCommentSelection<'a> {
    pub original: &'a Document,
    pub original_main: &'a std::sync::Weak<Vec<u8>>,
    pub original_items: &'a [TemplateProgramItem],
    pub current_items: &'a [TemplateProgramItem],
    pub selected_items: std::ops::Range<usize>,
    pub original_cut: std::ops::Range<usize>,
    pub current_cut: std::ops::Range<usize>,
}

// Part name, original bytes, rendered bytes.
type PartRewrite = (String, Vec<u8>, Vec<u8>);
type ScopedPartRewrite = (
    String,
    Vec<u8>,
    rdocx_oxml::document::ScopedWordSource,
    Option<Arc<rdocx_oxml::document::ScopedWordSource>>,
);

#[derive(Clone)]
pub(crate) struct GeneratedBodyReplay {
    pub(crate) body: std::ops::Range<usize>,
    pub(crate) payload: std::ops::Range<usize>,
}

// Prepared grammar state for one operation, derived by the existing physical
// story inventory. Ranges remain original source coordinates, never authority
// for a later document or for an imported item's changed byte offsets.
pub(crate) type TemplateAliasSlots = Vec<(std::ops::Range<usize>, Vec<std::ops::Range<usize>>)>;

#[derive(Clone)]
pub(crate) struct TemplateProgram {
    pub story: crate::StoryId,
    pub part: String,
    pub ranges: Vec<std::ops::Range<usize>>,
    pub alias_slots: TemplateAliasSlots,
    pub content: TemplateInventoryBytes,
    // Only original ingress can bind this complete physical main-part owner.
    pub original_main: Option<std::sync::Weak<Vec<u8>>>,
    pub scope: BTreeMap<String, String>,
    pub required_paragraph: bool,
    pub table_rows: bool,
    pub items: Vec<TemplateProgramItem>,
    pub(crate) generated: Option<GeneratedBodyReplay>,
}

impl TemplateProgram {
    fn use_unchanged_body_copy(
        &mut self,
        copy: &Arc<rdocx_oxml::document::ScopedWordSource>,
    ) -> Result<()> {
        let TemplateInventoryBytes::Scoped { parent, range } = &self.content else {
            return Ok(());
        };
        if self.generated.is_some()
            || self.ranges.as_slice() != std::slice::from_ref(range)
            || self.content.bytes()? != copy.as_bytes()
            || !self.is_view_of_body_range(parent, range)
        {
            return Ok(());
        }
        self.move_body_views(copy, range.start);
        Ok(())
    }

    fn is_view_of_body_range(
        &self,
        parent: &Arc<rdocx_oxml::document::ScopedWordSource>,
        body: &std::ops::Range<usize>,
    ) -> bool {
        let inside = |range: &std::ops::Range<usize>| {
            body.start <= range.start && range.start <= range.end && range.end <= body.end
        };
        let is_scoped_view = |view: &TemplateInventoryBytes| {
            matches!(view, TemplateInventoryBytes::Scoped { parent: actual, range }
                if Arc::ptr_eq(actual, parent) && inside(range))
        };
        is_scoped_view(&self.content)
            && self.ranges.iter().all(inside)
            && self
                .alias_slots
                .iter()
                .all(|(primary, copies)| inside(primary) && copies.iter().all(inside))
            && self.items.iter().all(|item| {
                inside(&item.range)
                    && is_scoped_view(&item.raw)
                    && item
                        .children
                        .iter()
                        .all(|child| child.is_view_of_body_range(parent, body))
            })
    }

    // The checked inventory ranges already describe this exact Body. Move
    // their coordinates onto its materialized copy without recopying the XML.
    fn move_body_views(
        &mut self,
        copy: &Arc<rdocx_oxml::document::ScopedWordSource>,
        start: usize,
    ) {
        let shift = |range: &mut std::ops::Range<usize>| {
            range.start -= start;
            range.end -= start;
        };
        let rebind = |view: &mut TemplateInventoryBytes| {
            if let TemplateInventoryBytes::Scoped { parent, range } = view {
                *parent = Arc::clone(copy);
                shift(range);
            }
        };
        rebind(&mut self.content);
        self.ranges.iter_mut().for_each(shift);
        for (primary, copies) in &mut self.alias_slots {
            shift(primary);
            copies.iter_mut().for_each(shift);
        }
        for item in &mut self.items {
            shift(&mut item.range);
            rebind(&mut item.raw);
            for child in &mut item.children {
                child.move_body_views(copy, start);
            }
        }
    }
}

pub(crate) enum TemplateInventoryBytes {
    Scoped {
        parent: Arc<rdocx_oxml::document::ScopedWordSource>,
        range: std::ops::Range<usize>,
    },
    Unscoped(Vec<u8>),
    Ordinary(Box<rdocx_oxml::document::OrdinaryBodyPart<crate::document::BodyBlockScan>>),
    EmptyNamespaceMain(crate::document::EmptyNamespaceMainOutput),
}

impl Clone for TemplateInventoryBytes {
    fn clone(&self) -> Self {
        match self {
            Self::Scoped { parent, range } => Self::Scoped {
                parent: Arc::clone(parent),
                range: range.clone(),
            },
            Self::Unscoped(bytes) => Self::Unscoped(bytes.clone()),
            Self::Ordinary(part) => Self::Unscoped(part.as_bytes().to_vec()),
            Self::EmptyNamespaceMain(output) => Self::Unscoped(output.bytes().to_vec()),
        }
    }
}

impl TemplateInventoryBytes {
    pub(crate) fn into_owned_main(self) -> Result<Vec<u8>> {
        match self {
            Self::Unscoped(bytes) => Ok(bytes),
            Self::Ordinary(part) => Ok(part.into_plain()),
            Self::EmptyNamespaceMain(output) => Ok(output.into_plain()),
            Self::Scoped { .. } => Err(template_error(
                "owned main writer returned a borrowed inventory",
            )),
        }
    }

    pub(crate) fn bytes(&self) -> Result<&[u8]> {
        match self {
            Self::Scoped { parent, range } => parent
                .as_bytes()
                .get(range.clone())
                .ok_or_else(|| template_error("template inventory source range is invalid")),
            Self::Unscoped(bytes) => Ok(bytes.as_slice()),
            Self::Ordinary(part) => Ok(part.as_bytes()),
            Self::EmptyNamespaceMain(output) => Ok(output.bytes()),
        }
    }

    pub(crate) fn scoped_piece(
        &self,
        relative: std::ops::Range<usize>,
    ) -> Result<
        Option<(
            &rdocx_oxml::document::ScopedWordSource,
            std::ops::Range<usize>,
        )>,
    > {
        let Self::Scoped { parent, range } = self else {
            return Ok(None);
        };
        let view = parent
            .as_bytes()
            .get(range.clone())
            .ok_or_else(|| template_error("template inventory source range is invalid"))?;
        if relative.start > relative.end || relative.end > view.len() {
            return Err(template_error(
                "template inventory relative range escapes view",
            ));
        }
        let start = range
            .start
            .checked_add(relative.start)
            .ok_or_else(|| template_error("template inventory relative start overflow"))?;
        let end = range
            .start
            .checked_add(relative.end)
            .ok_or_else(|| template_error("template inventory relative end overflow"))?;
        if end > range.end || end > parent.as_bytes().len() {
            return Err(template_error(
                "template inventory relative range escapes parent",
            ));
        }
        Ok(Some((parent.as_ref(), start..end)))
    }

    #[cfg(test)]
    pub(crate) fn select(
        &self,
        operation: &mut rdocx_oxml::document::ScopedWordOperation<'_>,
        relative: std::ops::Range<usize>,
    ) -> Result<Option<rdocx_oxml::document::ScopedWordSource>> {
        self.select_with_producer_outcome(operation, relative)
            .map_err(NativeProducerFailure::into_ordinary)
    }

    pub(crate) fn select_with_producer_outcome(
        &self,
        operation: &mut rdocx_oxml::document::ScopedWordOperation<'_>,
        relative: std::ops::Range<usize>,
    ) -> NativeProducerResult<Option<rdocx_oxml::document::ScopedWordSource>> {
        let Some((parent, absolute)) = self.scoped_piece(relative)? else {
            return Ok(None);
        };
        #[cfg(test)]
        INVENTORY_SELECTIONS.set(INVENTORY_SELECTIONS.get() + 1);
        Ok(Some(NativeProducerFailure::lower(
            operation
                .compose_sources_with_retained_note_fields(&[(Some(parent), absolute, &[])], None),
        )?))
    }

    pub(crate) fn is_scoped(&self) -> bool {
        matches!(self, Self::Scoped { .. })
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum TemplateItemKind {
    Source(crate::StoryItemKind),
    TableRow,
}

#[derive(Clone)]
pub(crate) struct TemplateProgramItem {
    pub location: crate::ContentLocation,
    // Actual direct-body publication slot, never a callback location.
    pub body_slot: Option<usize>,
    // Physical direct-child axis from the existing scanner, not authority.
    pub direct_body_slot: Option<usize>,
    // Only the exact immutable-ingress parent may qualify original coordinates.
    pub original_body_slot: Option<usize>,
    pub range: std::ops::Range<usize>,
    pub kind: TemplateItemKind,
    pub field_owned: bool,
    pub marker_unsafe: bool,
    pub raw: TemplateInventoryBytes,
    pub scope: BTreeMap<String, String>,
    pub children: Vec<TemplateProgram>,
}

#[derive(Debug, Clone)]
enum PathStep {
    Key(String),
    Index(usize),
}

#[derive(Debug)]
enum Filter {
    Trim,
    Upper,
    Lower,
    Default(String),
    Join(String),
}

#[derive(Debug)]
struct Expression {
    spelling: String,
    path: Vec<PathStep>,
    filters: Vec<Filter>,
}

#[derive(Debug)]
enum ScalarValue {
    Expression(Expression),
    Literal(&'static str),
}

#[derive(Debug)]
struct ScalarToken {
    range: std::ops::Range<usize>,
    value: ScalarValue,
}

fn scalar_tokens(source: &str, versioned: bool) -> Result<Vec<ScalarToken>> {
    let mut tokens = Vec::new();
    let mut cursor = 0;
    while cursor < source.len() {
        if versioned {
            let escape = [
                ("{{{{", "{{"),
                ("{%{%", "{%"),
                ("}}}}", "}}"),
                ("%}%}", "%}"),
            ]
            .into_iter()
            .find(|(literal, _)| source[cursor..].starts_with(literal));
            if let Some((literal, value)) = escape {
                tokens.push(ScalarToken {
                    range: cursor..cursor + literal.len(),
                    value: ScalarValue::Literal(value),
                });
                cursor += literal.len();
                continue;
            }
        }
        if source[cursor..].starts_with("{{") {
            let start = cursor;
            cursor += 2;
            let inner_start = cursor;
            let mut quoted = false;
            let mut escaped = false;
            loop {
                let Some(character) = source[cursor..].chars().next() else {
                    return Err(template_error("unclosed scalar tag"));
                };
                if versioned && quoted {
                    if escaped {
                        escaped = false;
                    } else if character == '\\' {
                        escaped = true;
                    } else if character == '"' {
                        quoted = false;
                    }
                } else if versioned && character == '"' {
                    quoted = true;
                } else if source[cursor..].starts_with("}}") {
                    let inner = &source[inner_start..cursor];
                    let expression = if versioned {
                        parse_expression(inner)?
                    } else {
                        Expression {
                            spelling: inner.trim().into(),
                            path: parse_path(inner)?
                                .into_iter()
                                .map(|key| PathStep::Key(key.into()))
                                .collect(),
                            filters: Vec::new(),
                        }
                    };
                    cursor += 2;
                    tokens.push(ScalarToken {
                        range: start..cursor,
                        value: ScalarValue::Expression(expression),
                    });
                    break;
                } else if source[cursor..].starts_with("{{")
                    || source[cursor..].starts_with("{%")
                    || source[cursor..].starts_with("%}")
                {
                    return Err(template_error("nested or mismatched scalar tag"));
                }
                cursor += character.len_utf8();
            }
        } else if ["{%", "}}", "%}"]
            .iter()
            .any(|marker| source[cursor..].starts_with(marker))
        {
            return Err(template_error(
                "structural or unmatched delimiter in scalar text",
            ));
        } else {
            cursor += source[cursor..]
                .chars()
                .next()
                .expect("cursor is before end")
                .len_utf8();
        }
    }
    Ok(tokens)
}

enum TemplateGrammarRead<'source> {
    Unqualified,
    Original,
    OriginalContainer,
    OriginalRelated,
    Retained {
        original: &'source TemplateProgram,
        read: &'source rdocx_oxml::document::ScopedDocumentReadIdentity,
    },
}

struct ParsedProgram<'source> {
    source: &'source TemplateProgram,
    // Borrowed only from the actual pre-normalization root-program join.
    // Callback locations alone do not prove original XML byte coordinates.
    original: Option<&'source TemplateProgram>,
    original_related: bool,
    original_bare_main: bool,
    blocks: Vec<Block<usize>>,
    scalars: Vec<Vec<(usize, ScalarToken)>>,
    children: Vec<Vec<ParsedProgram<'source>>>,
    legacy_body_part: Option<std::sync::Weak<Vec<u8>>>,
    legacy_body: Vec<(
        usize,
        std::cell::RefCell<Vec<Arc<rdocx_oxml::document::ScopedLegacyBodyReceipt>>>,
    )>,
}

impl ParsedProgram<'_> {
    fn field_copy_scope<'a>(
        &self,
        current: &'a TemplateProgram,
    ) -> Option<crate::document::TemplateCopyScope<'a>> {
        use crate::document::TemplateCopyScope;
        if self.source.part != current.part {
            return None;
        }
        if self.original_related {
            Some(TemplateCopyScope::Related(&current.part))
        } else if self.original_bare_main {
            Some(TemplateCopyScope::Main)
        } else {
            None
        }
    }

    fn legacy_body_is_current(&self, candidate: &Document) -> bool {
        self.legacy_body_part.as_ref().is_some_and(|part| {
            candidate
                .package
                .get_part_shared(&self.source.part)
                .is_some_and(|stored| part.as_ptr() == Arc::as_ptr(stored))
        })
    }
}

// Stretch, token range, rendered text, formatting, actual borrowed operands,
// and the genuine callback delivery event carried through execution copies.
type PreparedTemplateScalar<'data> = (
    usize,
    std::ops::Range<usize>,
    String,
    Option<rdocx_oxml::properties::CT_RPr>,
    Vec<&'data Value>,
    Option<std::rc::Rc<TemplateCallbackEvent>>,
);

#[derive(Clone)]
struct ProgramExecution<'data> {
    blocks: Vec<ExecutedBlock<'data>>,
}

#[derive(Clone)]
enum ExecutedBlock<'data> {
    Item {
        index: usize,
        scalars: Vec<PreparedTemplateScalar<'data>>,
        children: Vec<ProgramExecution<'data>>,
    },
    Repeat {
        source_range: std::ops::Range<usize>,
        replacement_range: std::ops::Range<usize>,
        copies: Vec<Vec<ExecutedBlock<'data>>>,
        copy_scopes: Vec<Vec<Scope<'data>>>,
    },
}

impl<'data> ProgramExecution<'data> {
    fn checked_clone(
        &self,
        operation: &mut rdocx_oxml::document::ScopedWordOperation<'data>,
    ) -> NativeProducerResult<Self> {
        fn reserve<'data>(
            blocks: &[ExecutedBlock<'data>],
            operation: &mut rdocx_oxml::document::ScopedWordOperation<'data>,
        ) -> NativeProducerResult<()> {
            for block in blocks {
                match block {
                    ExecutedBlock::Item {
                        scalars, children, ..
                    } => {
                        for (_, _, text, _, _, callback) in scalars {
                            if let Some(event) = callback {
                                operation.register_template_callback_input(text, &event.copy)?;
                            }
                            NativeProducerFailure::lower(
                                operation.reserve_template_text_copy_with_work_outcome(text.len()),
                            )?;
                        }
                        for child in children {
                            reserve(&child.blocks, operation)?;
                        }
                    }
                    ExecutedBlock::Repeat { copies, .. } => {
                        for copy in copies {
                            reserve(copy, operation)?;
                        }
                    }
                }
            }
            Ok(())
        }
        reserve(&self.blocks, operation)?;
        Ok(self.clone())
    }
}

#[derive(Default)]
struct TemplateCallbackEvent {
    copy: std::cell::Cell<bool>,
    field: std::cell::Cell<bool>,
}

// Physical owner paths are captured from the actual staging clone input.
// The initial preparation traversal retains its existing order independently
// of those paths. No candidate addresses survive the clone producer.
#[derive(Clone, Debug, PartialEq, Eq, Hash)]
enum TemplateWordStep {
    Main,
    Footnote(usize),
    Comment(usize),
    Glossary(usize),
    Paragraph(usize),
    BodyItem(usize),
    TableRow(usize),
    TableControl(usize),
    RowCell(usize),
    RowControl(usize),
    CellItem(usize),
    ControlItem(usize),
    ParagraphControl(usize),
    ParagraphRevision(usize),
    ControlRevision(usize),
    RevisionParagraph,
    RevisionRun(usize),
    NestedRevision(usize),
}

enum TemplateParagraphOwner<'a> {
    Paragraph(&'a CT_P),
    Table(&'a CT_Tbl),
    Row(&'a CT_Row),
    Cell(&'a CT_Tc),
    Control(&'a CT_Sdt),
    Revision(&'a rdocx_oxml::revision::CT_Revision),
    Run(&'a rdocx_oxml::text::CT_R),
}

impl<'a> TemplateParagraphOwner<'a> {
    fn children(&self) -> Vec<(TemplateWordStep, Self)> {
        use TemplateWordStep as Step;
        let mut children = Vec::new();
        match self {
            Self::Paragraph(p) => {
                for (index, (_, _, revision)) in p.revisions.iter().enumerate() {
                    children.push((Step::ParagraphRevision(index), Self::Revision(revision)));
                }
                for (index, (_, _, _, control)) in p.content_controls.iter().enumerate() {
                    children.push((Step::ParagraphControl(index), Self::Control(control)));
                }
            }
            Self::Table(t) => {
                for (index, row) in t.rows.iter().enumerate() {
                    children.push((Step::TableRow(index), Self::Row(row)));
                }
                for (index, (_, _, control)) in t.content_controls.iter().enumerate() {
                    children.push((Step::TableControl(index), Self::Control(control)));
                }
            }
            Self::Row(r) => {
                for (index, cell) in r.cells.iter().enumerate() {
                    children.push((Step::RowCell(index), Self::Cell(cell)));
                }
                for (index, (_, _, control)) in r.content_controls.iter().enumerate() {
                    children.push((Step::RowControl(index), Self::Control(control)));
                }
            }
            Self::Cell(c) => {
                for (index, item) in c.content.iter().enumerate() {
                    let child = match item {
                        CellContent::Paragraph(p) => Self::Paragraph(p),
                        CellContent::Table(t) => Self::Table(t),
                        CellContent::ContentControl(c) => Self::Control(c),
                    };
                    children.push((Step::CellItem(index), child));
                }
            }
            Self::Control(c) => {
                for (index, (_, revision)) in c.revisions().iter().enumerate() {
                    children.push((Step::ControlRevision(index), Self::Revision(revision)));
                }
                for (index, item) in c.content.iter().enumerate() {
                    let child = match item {
                        SdtContent::Paragraph(p) => Self::Paragraph(p),
                        SdtContent::Table(t) => Self::Table(t),
                        SdtContent::Row(r) => Self::Row(r),
                        SdtContent::Cell(c) => Self::Cell(c),
                        SdtContent::ContentControl(c) => Self::Control(c),
                        SdtContent::Run(_) | SdtContent::RawXml(_) => continue,
                    };
                    children.push((Step::ControlItem(index), child));
                }
            }
            Self::Revision(revision) => {
                if let Some(paragraph) = revision.content_paragraph() {
                    children.push((Step::RevisionParagraph, Self::Paragraph(paragraph)));
                }
                if let rdocx_oxml::revision::RevisionContent::Runs(runs) = revision.content() {
                    for (index, run) in runs.iter().enumerate() {
                        children.push((Step::RevisionRun(index), Self::Run(run)));
                    }
                }
                for (index, (_, revision)) in revision.nested_revisions().iter().enumerate() {
                    children.push((Step::NestedRevision(index), Self::Revision(revision)));
                }
            }
            Self::Run(_) => {}
        }
        children
    }
}

// Borrowed producer pairs live only through one substantive writer call.
#[derive(Default)]
pub(crate) struct TemplateWordInputs<'current, 'frozen> {
    pub(crate) texts: Vec<(
        &'current rdocx_oxml::text::CT_Text,
        &'frozen rdocx_oxml::text::CT_Text,
    )>,
    pub(crate) fields: Vec<(
        &'current rdocx_oxml::text::Field,
        &'frozen rdocx_oxml::text::Field,
    )>,
    pub(crate) raw: Vec<(&'current [u8], &'frozen [u8])>,
}

impl<'current, 'frozen> TemplateWordInputs<'current, 'frozen> {
    fn run(
        &mut self,
        current: &'current rdocx_oxml::text::CT_R,
        frozen: &'frozen rdocx_oxml::text::CT_R,
    ) {
        for (current, frozen) in current.content.iter().zip(&frozen.content) {
            match (current, frozen) {
                (RunContent::Text(current), RunContent::Text(frozen))
                | (RunContent::DeletedText(current), RunContent::DeletedText(frozen)) => {
                    self.texts.push((current, frozen))
                }
                (RunContent::Field(current), RunContent::Field(frozen)) => {
                    self.fields.push((current, frozen))
                }
                (RunContent::Drawing(current), RunContent::Drawing(frozen)) => {
                    if let (Some(current), Some(frozen)) = (&current.inline, &frozen.inline)
                        && let (Some(current), Some(frozen)) = (&current.raw_xml, &frozen.raw_xml)
                    {
                        self.raw.push((current, frozen));
                    }
                    if let (Some(current), Some(frozen)) = (&current.anchor, &frozen.anchor)
                        && let (Some(current), Some(frozen)) = (&current.raw_xml, &frozen.raw_xml)
                    {
                        self.raw.push((current, frozen));
                    }
                }
                (RunContent::Ruby(current), RunContent::Ruby(frozen)) => {
                    for (current, frozen) in current.raw_xml().iter().zip(frozen.raw_xml()) {
                        self.raw.push((current, frozen));
                    }
                    for (current, frozen) in current.ruby_text().iter().zip(frozen.ruby_text()) {
                        self.run(current, frozen);
                    }
                    for (current, frozen) in current.base_runs().iter().zip(frozen.base_runs()) {
                        self.run(current, frozen);
                    }
                }
                _ => {}
            }
        }
        for (current, frozen) in current.extra_xml.iter().zip(&frozen.extra_xml) {
            self.raw.push((current, frozen));
        }
    }
}

// Text, Field and retained byte slices are three current instantiations.
fn dedup_template_pairs<T: ?Sized>(pairs: &mut Vec<(&T, &T)>) -> bool {
    let mut seen = HashMap::new();
    let mut valid = true;
    pairs.retain(|(current, frozen)| {
        let current = (
            std::ptr::from_ref(*current).cast::<()>() as usize,
            std::mem::size_of_val(*current),
        );
        let frozen = (
            std::ptr::from_ref(*frozen).cast::<()>() as usize,
            std::mem::size_of_val(*frozen),
        );
        if let Some(previous) = seen.insert(current, frozen) {
            valid &= previous == frozen;
            false
        } else {
            true
        }
    });
    valid
}

type TemplateParagraphPath<'a> = (Vec<TemplateWordStep>, &'a CT_P);

/// The structured physical path of every paragraph reached from `pending`.
/// Payloads below one root are owned, so an address names one paragraph
/// only within the roots given together.
fn physical_paragraphs<'a>(
    mut pending: Vec<(Vec<TemplateWordStep>, TemplateParagraphOwner<'a>)>,
) -> HashMap<*const CT_P, TemplateParagraphPath<'a>> {
    let mut physical = HashMap::new();
    while let Some((path, owner)) = pending.pop() {
        if let TemplateParagraphOwner::Paragraph(paragraph) = owner {
            physical.insert(std::ptr::from_ref(paragraph), (path.clone(), paragraph));
        }
        for (step, child) in owner.children() {
            let mut child_path = path.clone();
            child_path.push(step);
            pending.push((child_path, child));
        }
    }
    physical
}

/// Append the preparation record of each paragraph of one actual body root,
/// in visitor order. Two slots, or a main and a glossary body, can hold one
/// shared payload, so each actual slot scopes its own physical map and
/// keeps its real `BodyItem` index.
fn record_body_preparation<'a>(
    root: &[TemplateWordStep],
    content: &'a [Arc<rdocx_oxml::document::BodyContent>],
    preparation: &mut Vec<Option<TemplateParagraphPath<'a>>>,
) {
    use rdocx_oxml::document::BodyContent;
    for (slot, item) in content.iter().enumerate() {
        let owner = match item.as_ref() {
            BodyContent::Paragraph(p) => TemplateParagraphOwner::Paragraph(p),
            BodyContent::Table(t) => TemplateParagraphOwner::Table(t),
            BodyContent::ContentControl(c) => TemplateParagraphOwner::Control(c),
            BodyContent::RawXml(_) => continue,
        };
        let mut path = root.to_vec();
        path.push(TemplateWordStep::BodyItem(slot));
        let physical = physical_paragraphs(vec![(path, owner)]);
        crate::document::visit_body_paragraphs(
            std::slice::from_ref(item),
            false,
            &mut |paragraph| {
                preparation.push(physical.get(&std::ptr::from_ref(paragraph)).cloned());
            },
        );
    }
}

pub(crate) struct TemplateWordLineage<'a> {
    pub(crate) records: Option<&'a crate::document::TemplateWordRecordInputs>,
    original_document: &'a Document,
    pub(crate) occupied_form_names: Vec<String>,
    main_body: &'a [Arc<rdocx_oxml::document::BodyContent>],
    frozen_notes: &'a [rdocx_oxml::footnotes::CT_Footnote],
    frozen_comments: Option<&'a rdocx_oxml::comments::CT_Comments>,
    original_main_part: Option<(&'a str, usize)>,
    original_parts: Vec<(&'a str, &'a std::sync::Arc<Vec<u8>>)>,
    preparation: Vec<Option<TemplateParagraphPath<'a>>>,
    replaced_fields: HashSet<(
        Vec<TemplateWordStep>,
        rdocx_oxml::text::AcceptedRunPath,
        usize,
    )>,
    prepared: bool,
}

impl<'a> TemplateWordLineage<'a> {
    pub(crate) fn clone_for_staging(document: &'a Document) -> (Document, Self) {
        use TemplateParagraphOwner as Owner;
        use TemplateWordStep as Step;
        let mut pending = Vec::new();
        for (note, model) in document.footnotes.footnotes.iter().enumerate() {
            for (index, paragraph) in model.paragraphs.iter().enumerate() {
                pending.push((
                    vec![Step::Footnote(note), Step::Paragraph(index)],
                    Owner::Paragraph(paragraph),
                ));
            }
        }
        if let Some(comments) = &document.comments {
            for (comment, model) in comments.comments.iter().enumerate() {
                for (index, paragraph) in model.paragraphs.iter().enumerate() {
                    pending.push((
                        vec![Step::Comment(comment), Step::Paragraph(index)],
                        Owner::Paragraph(paragraph),
                    ));
                }
            }
        }
        let physical = physical_paragraphs(pending);
        let mut preparation = Vec::new();
        record_body_preparation(
            &[Step::Main],
            &document.document.body.content,
            &mut preparation,
        );
        for note in &document.footnotes.footnotes {
            for paragraph in &note.paragraphs {
                preparation.push(physical.get(&std::ptr::from_ref(paragraph)).cloned());
            }
        }
        if let Some(comments) = &document.comments {
            for comment in &comments.comments {
                for paragraph in &comment.paragraphs {
                    preparation.push(physical.get(&std::ptr::from_ref(paragraph)).cloned());
                }
            }
        }
        if let Some(glossary) = &document.glossary {
            for (index, part) in glossary.doc_parts.iter().enumerate() {
                record_body_preparation(
                    &[Step::Glossary(index)],
                    &part.body.content,
                    &mut preparation,
                );
            }
        }
        // This exact clone establishes the recorded path correspondence.
        let candidate = document.clone_for_staging();
        (
            candidate,
            Self {
                records: None,
                original_document: document,
                occupied_form_names: Vec::new(),
                main_body: &document.document.body.content,
                frozen_notes: &document.footnotes.footnotes,
                frozen_comments: document.comments.as_deref(),
                original_main_part: document
                    .package
                    .get_part(&document.doc_part_name)
                    .map(|bytes| (document.doc_part_name.as_str(), bytes.len())),
                original_parts: document
                    .package
                    .parts
                    .iter()
                    .map(|(name, bytes)| (name.as_str(), bytes))
                    .collect(),
                preparation,
                replaced_fields: HashSet::new(),
                prepared: false,
            },
        )
    }

    pub(crate) fn original_part_source(
        &self,
        operation: &mut rdocx_oxml::document::ScopedWordOperation<'a>,
        name: &str,
        bytes: &std::sync::Arc<Vec<u8>>,
    ) -> Result<Option<rdocx_oxml::document::ScopedWordSource>> {
        let Some((name, frozen)) = self.original_parts.iter().find(|(part, original)| {
            #[cfg(test)]
            crate::field::note_f380_suffix_work(|work| work.original_part_checks += 1);
            part.eq_ignore_ascii_case(name) && std::sync::Arc::ptr_eq(original, bytes)
        }) else {
            return Ok(None);
        };
        #[cfg(test)]
        crate::field::note_f380_suffix_work(|work| {
            work.original_source_names.push((*name).to_owned())
        });
        let source = operation.source_part(name, 0..frozen.len(), &Default::default())?;
        #[cfg(test)]
        crate::field::note_f380_suffix_work(|work| {
            work.original_source_completed.push((*name).to_owned())
        });
        Ok(Some(source))
    }

    pub(crate) fn original_note_part_name(
        &self,
        name: &str,
        current: &Arc<Vec<u8>>,
    ) -> Option<&'a str> {
        let original = self.original_document.footnotes_part_name.as_deref()?;
        (original.eq_ignore_ascii_case(name)
            && self
                .original_document
                .package
                .get_part_shared(original)
                .is_some_and(|frozen| Arc::ptr_eq(frozen, current)))
        .then_some(original)
    }

    pub(crate) fn original_main_storage_matches(&self, name: &str, current: &Arc<Vec<u8>>) -> bool {
        self.original_document.doc_part_name == name
            && self
                .original_document
                .package
                .get_part_shared(name)
                .is_some_and(|original| Arc::ptr_eq(original, current))
    }

    pub(crate) fn unchanged_main_paragraph(
        &self,
        slot: usize,
        current: &Arc<rdocx_oxml::document::BodyContent>,
    ) -> bool {
        matches!(
            current.as_ref(),
            rdocx_oxml::document::BodyContent::Paragraph(_)
        ) && self.unchanged_main_item(slot, current)
    }

    pub(crate) fn unchanged_main_table(
        &self,
        slot: usize,
        current: &Arc<rdocx_oxml::document::BodyContent>,
    ) -> bool {
        matches!(
            current.as_ref(),
            rdocx_oxml::document::BodyContent::Table(_)
        ) && self.unchanged_main_item(slot, current)
    }

    pub(crate) fn unchanged_main_item(
        &self,
        slot: usize,
        current: &Arc<rdocx_oxml::document::BodyContent>,
    ) -> bool {
        self.main_body
            .get(slot)
            .is_some_and(|original| Arc::ptr_eq(original, current))
    }

    pub(crate) fn initial_main_part(&self) -> Option<(&'a str, usize)> {
        (!self.prepared && self.replaced_fields.is_empty())
            .then_some(self.original_main_part)
            .flatten()
    }

    // Physical clone paths survive slot-only preparation. The actual caller
    // disables this mapping when a canonicalizer replaces the whole model.
    // Returned prepared Field roots carry their own operation-minted receipts.
    pub(crate) fn model_writer_inputs<'current>(
        &self,
        index: usize,
        item: &'current rdocx_oxml::document::BodyContent,
    ) -> Option<TemplateWordInputs<'current, 'a>> {
        use rdocx_oxml::document::BodyContent;
        let frozen = self.main_body.get(index)?.as_ref();
        let mut inputs = TemplateWordInputs::default();
        let owners = match (item, frozen) {
            (BodyContent::Paragraph(current), BodyContent::Paragraph(frozen)) => (
                TemplateParagraphOwner::Paragraph(current),
                TemplateParagraphOwner::Paragraph(frozen),
            ),
            (BodyContent::Table(current), BodyContent::Table(frozen)) => (
                TemplateParagraphOwner::Table(current),
                TemplateParagraphOwner::Table(frozen),
            ),
            (BodyContent::ContentControl(current), BodyContent::ContentControl(frozen)) => (
                TemplateParagraphOwner::Control(current),
                TemplateParagraphOwner::Control(frozen),
            ),
            (BodyContent::RawXml(current), BodyContent::RawXml(frozen)) => {
                inputs.raw.push((current.as_slice(), frozen.as_slice()));
                return Some(inputs);
            }
            _ => return None,
        };
        self.collect_writer_inputs(
            owners,
            vec![TemplateWordStep::Main, TemplateWordStep::BodyItem(index)],
        )
    }

    /// The clone pairs of every body slot of the actual current document,
    /// for the whole-document writer. One immutable current root can occupy
    /// two slots that also share one frozen root. Its identical pair group is
    /// then one membership fact and is registered once. Every other repeat,
    /// including one current owner related to two frozen identities, keeps
    /// its own group and so the old validator refusal.
    pub(crate) fn document_writer_inputs<'current>(
        &self,
        document: &'current rdocx_oxml::document::CT_Document,
    ) -> TemplateWordInputs<'current, 'a> {
        fn same<T: ?Sized>(left: &[(&T, &T)], right: &[(&T, &T)]) -> bool {
            left.len() == right.len()
                && left.iter().zip(right).all(|(left, right)| {
                    std::ptr::eq(left.0, right.0) && std::ptr::eq(left.1, right.1)
                })
        }
        let mut kept: Vec<(usize, TemplateWordInputs<'current, 'a>)> = Vec::new();
        for (index, item) in document.body.content.iter().enumerate() {
            let Some(inputs) = self.model_writer_inputs(index, item) else {
                continue;
            };
            let repeat = kept.iter().any(|(earlier, group)| {
                Arc::ptr_eq(&document.body.content[*earlier], item)
                    && self
                        .main_body
                        .get(*earlier)
                        .zip(self.main_body.get(index))
                        .is_some_and(|(left, right)| Arc::ptr_eq(left, right))
                    && same(&group.texts, &inputs.texts)
                    && same(&group.fields, &inputs.fields)
                    && same(&group.raw, &inputs.raw)
            });
            if !repeat {
                kept.push((index, inputs));
            }
        }
        let mut output = TemplateWordInputs::default();
        for (_, group) in kept {
            output.texts.extend(group.texts);
            output.fields.extend(group.fields);
            output.raw.extend(group.raw);
        }
        output
    }

    pub(crate) fn note_writer_inputs<'current>(
        &self,
        index: usize,
        note: &'current rdocx_oxml::footnotes::CT_Footnote,
    ) -> Option<TemplateWordInputs<'current, 'a>> {
        let frozen = self.frozen_notes.get(index)?;
        if note.paragraphs.len() != frozen.paragraphs.len() {
            return None;
        }
        let mut output = TemplateWordInputs::default();
        for (paragraph, (current, frozen)) in
            note.paragraphs.iter().zip(&frozen.paragraphs).enumerate()
        {
            let child = self.collect_writer_inputs(
                (
                    TemplateParagraphOwner::Paragraph(current),
                    TemplateParagraphOwner::Paragraph(frozen),
                ),
                vec![
                    TemplateWordStep::Footnote(index),
                    TemplateWordStep::Paragraph(paragraph),
                ],
            )?;
            output.texts.extend(child.texts);
            output.fields.extend(child.fields);
            output.raw.extend(child.raw);
        }
        Some(output)
    }

    pub(crate) fn comments_writer_inputs<'current>(
        &self,
        comments: &'current rdocx_oxml::comments::CT_Comments,
    ) -> Option<TemplateWordInputs<'current, 'a>> {
        let frozen = self.frozen_comments?;
        if comments.comments.len() != frozen.comments.len()
            || comments.extra_xml.len() != frozen.extra_xml.len()
        {
            return None;
        }
        let mut output = TemplateWordInputs::default();
        output.raw.extend(
            comments
                .extra_xml
                .iter()
                .zip(&frozen.extra_xml)
                .map(|(current, frozen)| (current.1.as_slice(), frozen.1.as_slice())),
        );
        for (comment_index, (comment, frozen)) in
            comments.comments.iter().zip(&frozen.comments).enumerate()
        {
            if comment.paragraphs.len() != frozen.paragraphs.len()
                || comment.extra_xml.len() != frozen.extra_xml.len()
            {
                return None;
            }
            output.raw.extend(
                comment
                    .extra_xml
                    .iter()
                    .zip(&frozen.extra_xml)
                    .map(|(current, frozen)| (current.1.as_slice(), frozen.1.as_slice())),
            );
            for (paragraph_index, (current, frozen)) in comment
                .paragraphs
                .iter()
                .zip(&frozen.paragraphs)
                .enumerate()
            {
                let child = self.collect_writer_inputs(
                    (
                        TemplateParagraphOwner::Paragraph(current),
                        TemplateParagraphOwner::Paragraph(frozen),
                    ),
                    vec![
                        TemplateWordStep::Comment(comment_index),
                        TemplateWordStep::Paragraph(paragraph_index),
                    ],
                )?;
                output.texts.extend(child.texts);
                output.fields.extend(child.fields);
                output.raw.extend(child.raw);
            }
        }
        Some(output)
    }

    fn collect_writer_inputs<'current>(
        &self,
        owners: (TemplateParagraphOwner<'current>, TemplateParagraphOwner<'a>),
        root_path: Vec<TemplateWordStep>,
    ) -> Option<TemplateWordInputs<'current, 'a>> {
        let mut inputs = TemplateWordInputs::default();
        let mut pending = vec![(
            owners.0,
            owners.1,
            root_path,
            None::<Vec<TemplateWordStep>>,
            Vec::<rdocx_oxml::text::AcceptedRunPathSegment>::new(),
        )];
        while let Some((current, frozen, physical, mut paragraph_root, mut accepted)) =
            pending.pop()
        {
            if matches!(current, TemplateParagraphOwner::Paragraph(_))
                && !matches!(physical.last(), Some(TemplateWordStep::RevisionParagraph))
            {
                paragraph_root = Some(physical.clone());
                accepted.clear();
            }
            match (&current, &frozen) {
                (
                    TemplateParagraphOwner::Paragraph(current),
                    TemplateParagraphOwner::Paragraph(frozen),
                ) => {
                    // These direct slots remain actual clone/preparation
                    // handbacks even when another retained owner is opaque.
                    for (current, frozen) in current.runs.iter().zip(&frozen.runs) {
                        inputs.run(current, frozen);
                    }
                    for ((_, current), (_, frozen)) in
                        current.extra_xml.iter().zip(&frozen.extra_xml)
                    {
                        inputs.raw.push((current, frozen));
                    }
                }
                (
                    TemplateParagraphOwner::Control(current),
                    TemplateParagraphOwner::Control(frozen),
                ) => {
                    for ((current_index, current), (frozen_index, frozen)) in current
                        .retained_resource_run_xml()
                        .zip(frozen.retained_resource_run_xml())
                    {
                        if current_index != frozen_index {
                            return None;
                        }
                        inputs.raw.push((current, frozen));
                    }
                    for (current, frozen) in current
                        .original_resource_runs()
                        .zip(frozen.original_resource_runs())
                    {
                        inputs.run(current, frozen);
                    }
                    for (current, frozen) in current.content.iter().zip(&frozen.content) {
                        match (current, frozen) {
                            (SdtContent::Run(current), SdtContent::Run(frozen)) => {
                                inputs.run(current, frozen);
                            }
                            (SdtContent::RawXml(current), SdtContent::RawXml(frozen)) => {
                                inputs.raw.push((current, frozen))
                            }
                            _ => {}
                        }
                    }
                }
                (
                    TemplateParagraphOwner::Revision(current),
                    TemplateParagraphOwner::Revision(frozen),
                ) => {
                    inputs
                        .raw
                        .push((current.retained_xml(), frozen.retained_xml()));
                }
                (TemplateParagraphOwner::Run(current), TemplateParagraphOwner::Run(frozen)) => {
                    inputs.run(current, frozen)
                }
                (TemplateParagraphOwner::Table(current), TemplateParagraphOwner::Table(frozen)) => {
                    for ((_, current), (_, frozen)) in
                        current.extra_xml.iter().zip(&frozen.extra_xml)
                    {
                        inputs.raw.push((current, frozen));
                    }
                }
                (TemplateParagraphOwner::Row(current), TemplateParagraphOwner::Row(frozen)) => {
                    for ((_, current), (_, frozen)) in
                        current.extra_xml.iter().zip(&frozen.extra_xml)
                    {
                        inputs.raw.push((current, frozen));
                    }
                    if let (Some(current), Some(frozen)) = (
                        current.table_property_exception.as_deref(),
                        frozen.table_property_exception.as_deref(),
                    ) {
                        inputs.raw.push((current, frozen));
                    }
                }
                (TemplateParagraphOwner::Cell(current), TemplateParagraphOwner::Cell(frozen)) => {
                    for ((_, current), (_, frozen)) in
                        current.extra_xml.iter().zip(&frozen.extra_xml)
                    {
                        inputs.raw.push((current, frozen));
                    }
                }
                _ => {}
            }
            // These edges were established by the clone itself, before any
            // candidate mutation. Step matching checks the structured path,
            // never the content value, pointer or serialized bytes.
            let left = current.children();
            let right = frozen.children();
            if left.len() != right.len() {
                return None;
            }
            for ((step, current), (frozen_step, frozen)) in left.into_iter().zip(right) {
                if step != frozen_step {
                    return None;
                }
                let mut path = physical.clone();
                path.push(step.clone());
                let mut prefix = accepted.clone();
                use rdocx_oxml::text::AcceptedRunPathSegment as A;
                match step {
                    TemplateWordStep::ParagraphRevision(index)
                    | TemplateWordStep::ControlRevision(index) => prefix.push(A::Revision(index)),
                    TemplateWordStep::ParagraphControl(index)
                    | TemplateWordStep::ControlItem(index) => prefix.push(A::ContentControl(index)),
                    _ => {}
                }
                if matches!(current, TemplateParagraphOwner::Revision(_))
                    && self.replaced_fields.iter().any(|(owner, changed, _)| {
                        paragraph_root.as_ref() == Some(owner)
                            && changed.segments().starts_with(&prefix)
                    })
                {
                    // This actual changed subtree has its own scoped reader
                    // companion. Unchanged sibling revisions keep clone pairs.
                    continue;
                }
                pending.push((current, frozen, path, paragraph_root.clone(), prefix));
            }
        }
        // Private Arc-backed views can reach the same real payload twice.
        // Deduplicate actual borrowed pairs, never discover origins by address.
        if !dedup_template_pairs(&mut inputs.texts)
            || !dedup_template_pairs(&mut inputs.fields)
            || !dedup_template_pairs(&mut inputs.raw)
        {
            return None;
        }
        Some(inputs)
    }

    pub(crate) fn initial_field(
        &self,
        paragraph: usize,
        path: &rdocx_oxml::text::AcceptedRunPath,
        slot: usize,
    ) -> Option<&'a rdocx_oxml::text::Field> {
        if self.prepared {
            return None;
        }
        let (owner, frozen) = self.preparation.get(paragraph)?.as_ref()?;
        let frozen = *frozen;
        if self
            .replaced_fields
            .contains(&(owner.clone(), path.clone(), slot))
        {
            return None;
        }
        match frozen.accepted_run(path)?.content.get(slot)? {
            RunContent::Field(field) => Some(field),
            _ => None,
        }
    }

    pub(crate) fn initial_paragraph(&self, paragraph: usize) -> Option<&'a CT_P> {
        if self.prepared {
            return None;
        }
        self.preparation
            .get(paragraph)?
            .as_ref()
            .map(|(_, frozen)| *frozen)
    }

    pub(crate) fn installed_field(
        &mut self,
        paragraph: usize,
        path: &rdocx_oxml::text::AcceptedRunPath,
        slot: usize,
    ) {
        if let Some(Some((owner, _))) = self.preparation.get(paragraph) {
            self.replaced_fields
                .insert((owner.clone(), path.clone(), slot));
        }
    }

    pub(crate) fn finish_preparation(&mut self) {
        self.prepared = true;
    }
}

pub(crate) struct TemplateEvaluation<'data, 'formatter> {
    data: &'data Value,
    pub(crate) operation: rdocx_oxml::document::ScopedWordOperation<'data>,
    pub(crate) lineage: TemplateWordLineage<'data>,
    pub(crate) sources: crate::document::TemplateMainSources,
    versioned: bool,
    occurrence: usize,
    callback_locations: Option<HashMap<crate::ContentLocation, crate::ContentLocation>>,
    /// The identity state every repeated copy of this render draws from.
    pub(crate) identity_state: Option<crate::field::BodyIdentityState>,
    note_routing: Option<TemplateNoteRouting<'data>>,
    // The callback lifetime stays on this field. A type alias would force 'static.
    #[allow(clippy::type_complexity)]
    formatter: Option<
        &'formatter mut dyn FnMut(
            &TemplateFormatContext<'_>,
            &mut crate::MailMergeFormattedText,
        ) -> Result<()>,
    >,
}

fn program_marker(sources: &[String], versioned: bool) -> Result<Option<Control>> {
    if !versioned {
        return marker_from_sources(sources);
    }
    let controls = sources
        .iter()
        .filter(|source| {
            source.trim_start().starts_with("{%") && !source.trim_start().starts_with("{%{%")
        })
        .collect::<Vec<_>>();
    if controls.is_empty() {
        return Ok(None);
    }
    if controls.len() != 1
        || sources
            .iter()
            .filter(|source| !source.trim().is_empty())
            .count()
            != 1
    {
        return Err(template_error(
            "a control marker must occupy one sibling paragraph or row",
        ));
    }
    let text = controls[0].trim();
    let inner = text
        .strip_prefix("{%")
        .and_then(|text| text.strip_suffix("%}"))
        .ok_or_else(|| template_error("malformed control marker"))?
        .trim();
    if inner == "endfor" {
        return Ok(Some(Control::End(EndKind::For)));
    }
    if inner == "endif" {
        return Ok(Some(Control::End(EndKind::If)));
    }
    let (name, path, is_loop) = if let Some(path) = inner.strip_prefix("if ") {
        ("", path, false)
    } else if let Some(rest) = inner.strip_prefix("for ") {
        let (name, path) = rest
            .split_once(" in ")
            .ok_or_else(|| template_error("for requires a variable and path"))?;
        validate_scope_name(name.trim())?;
        (name.trim(), path, true)
    } else {
        return Err(template_error("unsupported control marker"));
    };
    let expression = parse_expression(path)?;
    if !expression.filters.is_empty() {
        return Err(template_error(
            "structural controls require a path without scalar filters",
        ));
    }
    Ok(Some(if is_loop {
        Control::For {
            name: name.into(),
            path: vec![expression.spelling],
        }
    } else {
        Control::If {
            path: vec![expression.spelling],
        }
    }))
}

fn parse_program<'program>(
    source: &'program TemplateProgram,
    versioned: bool,
    inherited_field: bool,
    scoped: &mut Option<(
        &mut rdocx_oxml::document::ScopedWordOperation<'_>,
        &rdocx_oxml::document::ScopedWordSource,
    )>,
    capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>,
) -> NativeProducerResult<ParsedProgram<'program>> {
    parse_program_with_original_read(
        source,
        versioned,
        inherited_field,
        scoped,
        capture,
        TemplateGrammarRead::Unqualified,
        None,
    )
}

type ParagraphTemplateGrammar = (Option<Control>, Vec<(usize, ScalarToken)>);

fn paragraph_template_grammar(
    texts: &[String],
    versioned: bool,
    field_owned: bool,
) -> Result<ParagraphTemplateGrammar> {
    let marker = program_marker(texts, versioned)?;
    if marker.is_some() && field_owned {
        return Err(template_error(
            "structural marker overlaps a physical field owner",
        ));
    }
    let mut tokens = Vec::new();
    if marker.is_none() {
        for (stretch, text) in texts.iter().enumerate() {
            tokens.extend(
                scalar_tokens(text, versioned)?
                    .into_iter()
                    .map(|token| (stretch, token)),
            );
        }
    }
    Ok((marker, tokens))
}

fn parse_program_with_original_read<'program>(
    source: &'program TemplateProgram,
    versioned: bool,
    inherited_field: bool,
    scoped: &mut Option<(
        &mut rdocx_oxml::document::ScopedWordOperation<'_>,
        &rdocx_oxml::document::ScopedWordSource,
    )>,
    capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>,
    legacy_grammar: TemplateGrammarRead<'_>,
    mut occupied: Option<&mut Vec<String>>,
) -> NativeProducerResult<ParsedProgram<'program>> {
    let mut markers = Vec::new();
    let mut scalars = Vec::new();
    let mut children = Vec::new();
    let mut legacy_body = Vec::new();
    for (index, item) in source.items.iter().enumerate() {
        let mut tokens = Vec::new();
        let marker = if item.kind == TemplateItemKind::Source(crate::StoryItemKind::Paragraph) {
            let field_owned = item.field_owned || inherited_field;
            let mut grammar = None;
            let texts = if let Some((operation, parent)) = scoped {
                let retained = match &legacy_grammar {
                    TemplateGrammarRead::Retained { original, read }
                        if item.direct_body_slot == Some(index) =>
                    {
                        original
                            .items
                            .get(index)
                            .filter(|before| {
                                before.original_body_slot == Some(index)
                                    && before.kind == item.kind
                                    && before.scope.iter().all(|(prefix, namespace)| {
                                        item.scope.get(prefix) == Some(namespace)
                                    })
                            })
                            .and_then(|before| {
                                let start = original.ranges.first()?.start;
                                original
                                    .content
                                    .scoped_piece(
                                        before.range.start.checked_sub(start)?
                                            ..before.range.end.checked_sub(start)?,
                                    )
                                    .ok()
                                    .flatten()
                                    .filter(|(_, range)| range == &before.range)
                                    .map(|(parent, range)| (parent, range, *read))
                            })
                    }
                    _ => None,
                };
                if matches!(legacy_grammar, TemplateGrammarRead::OriginalRelated)
                    && let Some((actual, selected)) =
                        item.raw.scoped_piece(0..item.raw.bytes()?.len())?
                    && std::ptr::eq(actual, *parent)
                    && selected == item.range
                {
                    NativeProducerFailure::lower(
                        operation.read_original_template_related_paragraph(
                            parent,
                            selected,
                            &item.scope,
                            occupied.as_deref_mut(),
                            |texts| {
                                let result =
                                    paragraph_template_grammar(texts, versioned, field_owned);
                                let qualifies = result.as_ref().is_ok_and(|(marker, tokens)| {
                                    marker.is_none() && !tokens.is_empty()
                                });
                                grammar = Some(result);
                                qualifies
                            },
                        ),
                    )?
                } else if (matches!(legacy_grammar, TemplateGrammarRead::Original)
                    && item.original_body_slot == Some(index)
                    || matches!(legacy_grammar, TemplateGrammarRead::OriginalContainer)
                    || retained.is_some())
                    && let Some((actual, selected)) = source.content.scoped_piece(
                        item.range.start - source.ranges[0].start
                            ..item.range.end - source.ranges[0].start,
                    )?
                    && std::ptr::eq(actual, *parent)
                    && selected == item.range
                {
                    let (texts, receipts) = operation.read_original_legacy_body_paragraph(
                        parent,
                        selected,
                        &item.scope,
                        occupied.as_deref_mut(),
                        retained,
                    )?;
                    if !receipts.is_empty() {
                        legacy_body.push((
                            index,
                            std::cell::RefCell::new(receipts.into_iter().map(Arc::new).collect()),
                        ));
                    }
                    texts
                } else {
                    let selected = NativeProducerFailure::lower(
                        operation.compose_sources_with_retained_note_fields(
                            &[(Some(*parent), item.range.clone(), &[])],
                            None,
                        ),
                    )?;
                    let closed = NativeProducerFailure::lower(
                        operation.close_source_namespaces_with_work_outcome(selected, &item.scope),
                    )?;
                    match occupied.as_deref_mut() {
                        Some(names) => operation
                            .template_replaceable_texts_with_form_occupancy(&closed, names)?,
                        None => NativeProducerFailure::lower(
                            operation.template_replaceable_texts_with_work_outcome(&closed),
                        )?,
                    }
                }
            } else {
                let closed = crate::document::close_content_fragment_namespaces_in(
                    item.raw.bytes()?,
                    &item.scope,
                    capture,
                )?;
                let paragraph = (match capture {
                    Some(work) => CT_P::from_xml_fragment_with_body_work(&closed, work),
                    None => CT_P::from_xml_fragment(&closed),
                })?;
                if let Some(names) = occupied.as_deref_mut() {
                    paragraph.collect_accepted_form_names(names);
                }
                placeholder::replaceable_texts(&paragraph)
            };
            let (marker, paragraph_tokens) = grammar
                .unwrap_or_else(|| paragraph_template_grammar(&texts, versioned, field_owned))?;
            tokens = paragraph_tokens;
            marker
        } else if item.kind == TemplateItemKind::TableRow {
            let (direct, all, preserved_siblings) = if let Some((operation, parent)) = scoped {
                let selected = NativeProducerFailure::lower(
                    operation.compose_sources_with_retained_note_fields(
                        &[(Some(*parent), item.range.clone(), &[])],
                        None,
                    ),
                )?;
                let closed = NativeProducerFailure::lower(
                    operation.close_source_namespaces_with_work_outcome(selected, &item.scope),
                )?;
                let (buffers, direct, all, hazard) = NativeProducerFailure::lower(
                    operation.template_row_replaceable_texts_with_work_outcome(&closed),
                )?;
                (
                    direct
                        .into_iter()
                        .map(|index| {
                            NativeProducerFailure::lower(
                                operation.reserve_template_text_copy_with_work_outcome(
                                    buffers[index].len(),
                                ),
                            )?;
                            Ok(buffers[index].clone())
                        })
                        .collect::<NativeProducerResult<Vec<_>>>()?,
                    all.into_iter()
                        .map(|index| {
                            NativeProducerFailure::lower(
                                operation.reserve_template_text_copy_with_work_outcome(
                                    buffers[index].len(),
                                ),
                            )?;
                            Ok(buffers[index].clone())
                        })
                        .collect::<NativeProducerResult<Vec<_>>>()?,
                    hazard,
                )
            } else {
                let mut wrapped = crate::document::word_fragment_opening("w:tbl", capture)?;
                wrapped.extend(crate::document::close_content_fragment_namespaces_in(
                    item.raw.bytes()?,
                    &item.scope,
                    capture,
                )?);
                wrapped.extend_from_slice(b"</w:tbl>");
                let table = CT_Tbl::from_xml_fragment_checked_with_work(&wrapped, capture)?;
                let row = table
                    .rows
                    .first()
                    .ok_or_else(|| template_error("prepared row source disappeared"))?;
                let mut direct = Vec::new();
                collect_row_marker_sources(row, &mut direct);
                let mut all = Vec::new();
                collect_row(row, &mut all);
                let hazard = row
                    .extra_xml
                    .iter()
                    .any(|(position, raw)| !CT_Row::raw_is_root_attributes(*position, raw))
                    || !row.content_controls.is_empty();
                (direct, all, hazard)
            };
            let marker = if direct.iter().filter(|text| !text.trim().is_empty()).count() == 1
                && program_marker(&direct, versioned)?.is_some()
            {
                program_marker(&all, versioned)?
            } else {
                None
            };
            if marker.is_some()
                && (item.marker_unsafe || item.field_owned || inherited_field || preserved_siblings)
            {
                return Err(template_error(
                    "a marker row cannot carry preserved siblings or ambiguous field ownership",
                )
                .into());
            }
            marker
        } else {
            None
        };
        markers.push(marker.clone());
        scalars.push(tokens);
        children.push(
            item.children
                .iter()
                .map(|child| {
                    if marker.is_some() && item.kind == TemplateItemKind::TableRow {
                        Ok(ParsedProgram {
                            source: child,
                            original: None,
                            original_related: false,
                            original_bare_main: false,
                            blocks: Vec::new(),
                            scalars: Vec::new(),
                            children: Vec::new(),
                            legacy_body_part: None,
                            legacy_body: Vec::new(),
                        })
                    } else {
                        parse_program_with_original_read(
                            child,
                            versioned,
                            inherited_field || item.field_owned,
                            scoped,
                            capture,
                            match legacy_grammar {
                                TemplateGrammarRead::Original
                                | TemplateGrammarRead::OriginalContainer => {
                                    TemplateGrammarRead::OriginalContainer
                                }
                                TemplateGrammarRead::OriginalRelated => {
                                    TemplateGrammarRead::OriginalRelated
                                }
                                _ => TemplateGrammarRead::Unqualified,
                            },
                            occupied.as_deref_mut(),
                        )
                    }
                })
                .collect::<NativeProducerResult<Vec<_>>>()?,
        );
    }
    let indices = (0..source.items.len()).collect::<Vec<_>>();
    let blocks = parse_blocks(&indices, |index| Ok(markers[*index].clone()))?;
    Ok(ParsedProgram {
        source,
        original: None,
        original_related: matches!(legacy_grammar, TemplateGrammarRead::OriginalRelated),
        original_bare_main: matches!(
            legacy_grammar,
            TemplateGrammarRead::Original
                | TemplateGrammarRead::OriginalContainer
                | TemplateGrammarRead::Retained { .. }
        ),
        blocks,
        scalars,
        children,
        legacy_body_part: None,
        legacy_body,
    })
}

fn deferred_expression(expression: &Expression, root: &Value, scopes: &[Scope]) -> bool {
    let Some(PathStep::Key(key)) = expression.path.first() else {
        return false;
    };
    if let Some(scope) = scopes.iter().rev().find(|scope| scope.name == *key) {
        return scope.deferred;
    }
    // An empty item cannot supply implicit properties yet. Known outer/root
    // properties must still be evaluated, including invalid intermediate kinds.
    scopes.iter().any(|scope| scope.deferred)
        && !root
            .as_object()
            .is_some_and(|value| value.contains_key(key))
        && !scopes.iter().any(|scope| {
            !scope.deferred
                && scope
                    .value
                    .and_then(Value::as_object)
                    .is_some_and(|value| value.contains_key(key))
        })
}

fn program_path_value<'a>(
    path: &[String],
    evaluation: &mut TemplateEvaluation<'a, '_>,
    scopes: &[Scope<'a>],
) -> Result<ResolvedValue<'a>> {
    if !evaluation.versioned {
        return resolve_value(evaluation.data, scopes, path, &mut evaluation.operation);
    }
    let expression = parse_expression(&path[0])?;
    if deferred_expression(&expression, evaluation.data, scopes) {
        return Ok(ResolvedValue::Deferred);
    }
    expression_value(
        &expression,
        evaluation.data,
        scopes,
        &mut evaluation.operation,
    )?
    .map(ResolvedValue::Value)
    .ok_or_else(|| template_error("missing structural template path"))
}

fn evaluate_program_blocks<'data>(
    program: &ParsedProgram<'_>,
    blocks: &[Block<usize>],
    scopes: &mut Vec<Scope<'data>>,
    evaluation: &mut TemplateEvaluation<'data, '_>,
    emit: bool,
    note_owner: bool,
) -> NativeProducerResult<Vec<ExecutedBlock<'data>>> {
    let mut output = Vec::new();
    for block in blocks {
        match block {
            Block::Item { value: index, .. } => {
                let mut scalars = Vec::new();
                for (stretch, token) in &program.scalars[*index] {
                    let mut dependencies = Vec::new();
                    let (text, properties) = match &token.value {
                        ScalarValue::Literal(text) => {
                            if !emit {
                                continue;
                            }
                            NativeProducerFailure::lower(
                                evaluation
                                    .operation
                                    .reserve_template_text_copy_with_work_outcome(text.len()),
                            )?;
                            ((*text).to_owned(), None)
                        }
                        ScalarValue::Expression(expression)
                            if deferred_expression(expression, evaluation.data, scopes) =>
                        {
                            if !emit || !note_owner {
                                continue;
                            }
                            (String::new(), None)
                        }
                        ScalarValue::Expression(expression) => {
                            if !emit && evaluation.versioned {
                                evaluate_expression(
                                    expression,
                                    evaluation.data,
                                    scopes,
                                    &mut evaluation.operation,
                                    None,
                                    false,
                                )?;
                                continue;
                            }
                            let text = if evaluation.versioned {
                                expression_text_in(
                                    expression,
                                    evaluation.data,
                                    scopes,
                                    &mut evaluation.operation,
                                    Some(&mut dependencies),
                                )?
                            } else {
                                let path = expression
                                    .path
                                    .iter()
                                    .map(|step| match step {
                                        PathStep::Key(key) => key.clone(),
                                        PathStep::Index(_) => {
                                            unreachable!("legacy path has only keys")
                                        }
                                    })
                                    .collect::<Vec<_>>();
                                match resolve_value(
                                    evaluation.data,
                                    scopes,
                                    &path,
                                    &mut evaluation.operation,
                                )? {
                                    ResolvedValue::Value(value) => {
                                        if !emit {
                                            require_scalar(value, &path)?;
                                            validate_expression_text(
                                                ValidationText::Scalar(value),
                                                &[],
                                            )?;
                                            continue;
                                        }
                                        dependencies.push(value);
                                        scalar_text(value, &path, &mut evaluation.operation)?
                                    }
                                    ResolvedValue::Deferred => continue,
                                }
                            };
                            oxml_core::xml::reject_non_xml_characters(
                                "template replacement",
                                &text,
                            )?;
                            (text, None)
                        }
                    };
                    if emit {
                        scalars.push((
                            *stretch,
                            token.range.clone(),
                            text,
                            properties,
                            dependencies,
                            None,
                        ));
                    }
                }
                let children = program.children[*index]
                    .iter()
                    .map(|child| {
                        evaluate_program_blocks(
                            child,
                            &child.blocks,
                            scopes,
                            evaluation,
                            emit,
                            note_owner,
                        )
                        .map(|blocks| ProgramExecution { blocks })
                    })
                    .collect::<NativeProducerResult<Vec<_>>>()?;
                if emit {
                    output.push(ExecutedBlock::Item {
                        index: *index,
                        scalars,
                        children,
                    });
                }
            }
            Block::For {
                name,
                path,
                source_range,
                replacement_range,
                body,
            } => {
                let array = match program_path_value(path, evaluation, scopes)? {
                    ResolvedValue::Value(value @ Value::Array(_)) => Some(value),
                    ResolvedValue::Deferred => None,
                    _ => return Err(template_error("loop path must resolve to an array").into()),
                };
                let values = array
                    .and_then(Value::as_array)
                    .map_or(&[][..], Vec::as_slice);
                if values.is_empty() {
                    scopes.push(Scope {
                        name: name.clone(),
                        value: None,
                        deferred: true,
                    });
                    evaluate_program_blocks(program, body, scopes, evaluation, false, note_owner)?;
                    scopes.pop();
                }
                let mut copies = Vec::new();
                let mut copy_scopes = Vec::new();
                for index in 0..values.len() {
                    let value = evaluation
                        .operation
                        .template_datum_index(
                            array.expect("nonempty loop has an actual input array"),
                            index,
                        )?
                        .expect("index belongs to the immutable selected array");
                    scopes.push(Scope {
                        name: name.clone(),
                        value: Some(value),
                        deferred: false,
                    });
                    let blocks = evaluate_program_blocks(
                        program, body, scopes, evaluation, emit, note_owner,
                    )?;
                    if emit {
                        copies.push(blocks);
                        copy_scopes.push(scopes.clone());
                    }
                    scopes.pop();
                }
                if emit {
                    output.push(ExecutedBlock::Repeat {
                        source_range: source_range.clone(),
                        replacement_range: replacement_range.clone(),
                        copies,
                        copy_scopes,
                    });
                }
            }
            Block::If { path, body } => {
                let enabled = matches!(program_path_value(path, evaluation, scopes)?, ResolvedValue::Value(value) if is_truthy(value));
                let blocks = evaluate_program_blocks(
                    program,
                    body,
                    scopes,
                    evaluation,
                    emit && enabled,
                    note_owner,
                )?;
                if emit && enabled {
                    output.extend(blocks);
                }
            }
        }
    }
    Ok(output)
}

fn validate_paragraph_numbering(
    paragraph: &CT_P,
    document: &Document,
    repeated: bool,
) -> Result<()> {
    if !repeated {
        return Ok(());
    }
    let Some(properties) = &paragraph.properties else {
        return Ok(());
    };
    let (num_id, level) = match (properties.num_id, properties.num_ilvl) {
        (Some(num_id), level) => (num_id, level.unwrap_or(0)),
        // A `w:ilvl` without a `w:numId` takes the instance of the paragraph
        // style chain, as Word does, and numbers nothing without one.
        (None, Some(level)) => match crate::style::resolve_paragraph_properties(
            properties.style_id.as_deref(),
            &document.styles,
        )
        .num_id
        {
            Some(num_id) if num_id != 0 => (num_id, level),
            _ => return Ok(()),
        },
        (None, None) => return Ok(()),
    };
    if !document.template_numbering_reference_exists(num_id, level) {
        return Err(template_error(&format!(
            "a repeated paragraph references missing numbering numId {num_id} level {level}"
        )));
    }
    Ok(())
}

fn validate_program_numbering(
    program: &ParsedProgram<'_>,
    blocks: &[Block<usize>],
    document: &Document,
    repeated: bool,
    scoped: &mut Option<(
        &mut rdocx_oxml::document::ScopedWordOperation<'_>,
        &rdocx_oxml::document::ScopedWordSource,
    )>,
    capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>,
) -> NativeProducerResult<()> {
    for block in blocks {
        match block {
            Block::Item { value: index, .. } => {
                let item = &program.source.items[*index];
                if repeated
                    && item.kind == TemplateItemKind::Source(crate::StoryItemKind::Paragraph)
                {
                    let paragraph = if let Some((operation, parent)) = scoped {
                        let selected = NativeProducerFailure::lower(
                            operation.compose_sources_with_retained_note_fields(
                                &[(Some(*parent), item.range.clone(), &[])],
                                None,
                            ),
                        )?;
                        let closed = NativeProducerFailure::lower(
                            operation
                                .close_source_namespaces_with_work_outcome(selected, &item.scope),
                        )?;
                        NativeProducerFailure::lower(
                            operation.source_paragraph_with_work_outcome(&closed),
                        )?
                    } else {
                        let closed = crate::document::close_content_fragment_namespaces_in(
                            item.raw.bytes()?,
                            &item.scope,
                            capture,
                        )?;
                        (match capture {
                            Some(work) => CT_P::from_xml_fragment_with_body_work(&closed, work),
                            None => CT_P::from_xml_fragment(&closed),
                        })?
                    };
                    validate_paragraph_numbering(&paragraph, document, true)?;
                }
                for child in &program.children[*index] {
                    validate_program_numbering(
                        child,
                        &child.blocks,
                        document,
                        repeated,
                        scoped,
                        capture,
                    )?;
                }
            }
            Block::For { body, .. } => {
                validate_program_numbering(program, body, document, true, scoped, capture)?
            }
            Block::If { body, .. } => {
                validate_program_numbering(program, body, document, repeated, scoped, capture)?
            }
        }
    }
    Ok(())
}

fn flattened_execution_items<'borrow, 'data>(
    blocks: &'borrow [ExecutedBlock<'data>],
) -> Vec<&'borrow ExecutedBlock<'data>> {
    let mut items = Vec::new();
    for block in blocks {
        match block {
            ExecutedBlock::Item { .. } => items.push(block),
            ExecutedBlock::Repeat { copies, .. } => {
                for copy in copies {
                    items.extend(flattened_execution_items(copy));
                }
            }
        }
    }
    items
}

fn check_template_formatter_binding(
    program: &ParsedProgram<'_>,
    blocks: &[ExecutedBlock<'_>],
    current: &TemplateProgram,
    locations: Option<&HashMap<crate::ContentLocation, crate::ContentLocation>>,
) -> Result<()> {
    if program.source.story.kind() != current.story.kind()
        || program.source.table_rows != current.table_rows
        || program.source.ranges.len() != current.ranges.len()
    {
        return Err(template_error(
            "expanded template formatter owner correspondence changed",
        ));
    }
    let items = flattened_execution_items(blocks);
    if items.is_empty() && current.required_paragraph && !current.items.is_empty() {
        let [item] = current.items.as_slice() else {
            return Err(template_error(
                "expanded empty template cell has no required paragraph",
            ));
        };
        if item.kind == TemplateItemKind::Source(crate::StoryItemKind::Paragraph)
            && item.children.is_empty()
        {
            return Ok(());
        }
        return Err(template_error(
            "expanded empty template cell has a different owner shape",
        ));
    }
    if items.len() != current.items.len() {
        return Err(template_error(
            "expanded template formatter item correspondence changed",
        ));
    }
    for (item, actual) in items.into_iter().zip(&current.items) {
        let ExecutedBlock::Item {
            index,
            scalars,
            children,
        } = item
        else {
            unreachable!("flattened prepared template contains only concrete items");
        };
        let original = &program.source.items[*index];
        if original.kind != actual.kind
            || children.len() != actual.children.len()
            || children.len() != program.children[*index].len()
            || scalars.len() != program.scalars[*index].len()
        {
            return Err(template_error(
                "expanded template formatter owner correspondence changed",
            ));
        }
        if let Some(locations) = locations
            && program.scalars[*index]
                .iter()
                .any(|(_, scalar)| matches!(scalar.value, ScalarValue::Expression(_)))
            && !locations.contains_key(&original.location)
        {
            return Err(template_error(
                "expanded template has no original scalar formatter location",
            ));
        }
        for ((expected, actual), child) in program.children[*index]
            .iter()
            .zip(&actual.children)
            .zip(children)
        {
            check_template_formatter_binding(expected, &child.blocks, actual, locations)?;
        }
    }
    Ok(())
}

fn format_program_execution<'data>(
    program: &ParsedProgram<'_>,
    blocks: &mut [ExecutedBlock<'data>],
    current: &TemplateProgram,
    position: &mut usize,
    evaluation: &mut TemplateEvaluation<'data, '_>,
) -> NativeProducerResult<()> {
    for block in blocks {
        match block {
            ExecutedBlock::Repeat { copies, .. } => {
                for copy in copies {
                    format_program_execution(program, copy, current, position, evaluation)?;
                }
            }
            ExecutedBlock::Item {
                index,
                scalars,
                children,
            } => {
                let actual = current
                    .items
                    .get(*position)
                    .ok_or_else(|| template_error("expanded template source is missing"))?;
                *position += 1;
                if actual.kind != program.source.items[*index].kind
                    || scalars.len() != program.scalars[*index].len()
                    || children.len() != actual.children.len()
                {
                    return Err(
                        template_error("expanded template source correspondence changed").into(),
                    );
                }
                for (prepared, (_, token)) in scalars.iter_mut().zip(&program.scalars[*index]) {
                    let ScalarValue::Expression(expression) = &token.value else {
                        continue;
                    };
                    if let Some(event) = &prepared.5 {
                        evaluation
                            .operation
                            .register_template_callback_input(&prepared.2, &event.copy)?;
                    }
                    NativeProducerFailure::lower(
                        evaluation
                            .operation
                            .reserve_template_text_copy_with_work_outcome(prepared.2.len()),
                    )?;
                    let mut formatted = crate::MailMergeFormattedText {
                        text: prepared.2.clone(),
                        run_properties: prepared.3.clone(),
                    };
                    if let Some(callback) = evaluation.formatter.as_deref_mut() {
                        let original = evaluation
                            .callback_locations
                            .as_ref()
                            .and_then(|locations| {
                                locations.get(&program.source.items[*index].location)
                            })
                            .ok_or_else(|| {
                                template_error("formatter has no checked public original location")
                            })?;
                        callback(
                            &TemplateFormatContext {
                                location: original,
                                path: &expression.spelling,
                                occurrence: evaluation.occurrence,
                            },
                            &mut formatted,
                        )?;
                    }
                    evaluation.occurrence += 1;
                    oxml_core::xml::reject_non_xml_characters(
                        "template replacement",
                        &formatted.text,
                    )?;
                    if formatted.run_properties.is_some() {
                        let mut paragraph = CT_P::new();
                        let mut run = rdocx_oxml::text::CT_R::new(&formatted.text);
                        run.properties = formatted.run_properties.clone();
                        paragraph.runs.push(run);
                        let mut writer = quick_xml::Writer::new(Vec::new());
                        paragraph.to_xml_with_body_work(
                            &mut writer,
                            &evaluation.operation.body_capture_work(),
                        )?;
                        let closed = crate::document::close_content_fragment_namespaces_in(
                            &writer.into_inner(),
                            &program.source.items[*index].scope,
                            Some(&evaluation.operation.body_capture_work()),
                        )?;
                        CT_P::from_xml_fragment_checked(&closed)?;
                    }
                    if evaluation.formatter.is_some() {
                        prepared.4.clear();
                        prepared.5 = Some(std::rc::Rc::new(TemplateCallbackEvent::default()));
                    }
                    prepared.2 = formatted.text;
                    prepared.3 = formatted.run_properties;
                }
                for ((source, execution), child) in program.children[*index]
                    .iter()
                    .zip(children)
                    .zip(&actual.children)
                {
                    let mut child_position = 0;
                    format_program_execution(
                        source,
                        &mut execution.blocks,
                        child,
                        &mut child_position,
                        evaluation,
                    )?;
                    if child_position != child.items.len()
                        && !(child_position == 0 && child.required_paragraph)
                    {
                        return Err(template_error(
                            "expanded child template source has extra items",
                        )
                        .into());
                    }
                }
            }
        }
    }
    Ok(())
}

#[derive(Clone, Default)]
struct ReplayFacts {
    generated: Option<GeneratedBodyReplay>,
    retained: Option<bool>,
}

impl ReplayFacts {
    fn after_splice(
        &self,
        range: &std::ops::Range<usize>,
        output_len: usize,
        output_retained: Option<bool>,
    ) -> Self {
        let Some(owner) = &self.generated else {
            return Self::default();
        };
        if range.start < owner.payload.start
            || range.end > owner.payload.end
            || range.start > range.end
        {
            return Self::default();
        }
        let Some(removed) = range.end.checked_sub(range.start) else {
            return Self::default();
        };
        let Some(payload_end) = owner
            .payload
            .end
            .checked_sub(removed)
            .and_then(|n| n.checked_add(output_len))
        else {
            return Self::default();
        };
        let Some(body_end) = owner
            .body
            .end
            .checked_sub(removed)
            .and_then(|n| n.checked_add(output_len))
        else {
            return Self::default();
        };
        let retained = if range.start > owner.payload.start || range.end < owner.payload.end {
            Some(true)
        } else {
            output_retained
        };
        Self {
            generated: Some(GeneratedBodyReplay {
                body: owner.body.start..body_end,
                payload: owner.payload.start..payload_end,
            }),
            retained,
        }
    }

    fn after_opening(&self, before: usize, after: usize) -> Self {
        let Some(owner) = &self.generated else {
            return Self::default();
        };
        if owner.body.start != 0 || before > owner.payload.start {
            return Self::default();
        }
        let shift = |offset: usize| offset.checked_sub(before)?.checked_add(after);
        let Some(payload_start) = shift(owner.payload.start) else {
            return Self::default();
        };
        let Some(payload_end) = shift(owner.payload.end) else {
            return Self::default();
        };
        let Some(body_end) = shift(owner.body.end) else {
            return Self::default();
        };
        Self {
            generated: Some(GeneratedBodyReplay {
                body: 0..body_end,
                payload: payload_start..payload_end,
            }),
            retained: self.retained,
        }
    }
}

#[expect(
    clippy::large_enum_variant,
    reason = "Keep the operation-produced Source inline without a new heap allocation per replay carrier"
)]
enum TemplateReplay {
    Scoped {
        source: rdocx_oxml::document::ScopedWordSource,
        facts: ReplayFacts,
    },
    Unscoped {
        bytes: WordNamespacePublicationBytes,
        facts: ReplayFacts,
    },
}

impl TemplateReplay {
    fn facts(&self) -> &ReplayFacts {
        match self {
            Self::Scoped { facts, .. } | Self::Unscoped { facts, .. } => facts,
        }
    }

    fn bytes(&self) -> &[u8] {
        match self {
            Self::Scoped { source, .. } => source.as_bytes(),
            Self::Unscoped { bytes, .. } => bytes.as_bytes(),
        }
    }

    fn into_publication(
        self,
        operation: &mut rdocx_oxml::document::ScopedWordOperation<'_>,
    ) -> NativeProducerResult<WordNamespacePublicationBytes> {
        match self {
            Self::Scoped { source, .. } => Ok(NativeProducerFailure::lower(
                operation.finish_source_with_namespace_publication_with_work_outcome(source),
            )?),
            Self::Unscoped { bytes, .. } => Ok(bytes),
        }
    }

    #[cfg(test)]
    fn into_bytes(
        self,
        operation: &mut rdocx_oxml::document::ScopedWordOperation<'_>,
    ) -> Result<Vec<u8>> {
        Ok(self
            .into_publication(operation)
            .map_err(NativeProducerFailure::into_ordinary)?
            .into_bytes())
    }

    fn append_range(
        &self,
        destination: &mut WordNamespacePublicationBytes,
        range: std::ops::Range<usize>,
    ) -> Result<()> {
        match self {
            Self::Scoped { source, .. } => destination.append_source_range(source, range)?,
            Self::Unscoped { bytes, .. } => {
                destination.append_pieces(&[(Some(bytes), range, &[])])?
            }
        }
        Ok(())
    }
}

#[allow(
    clippy::large_enum_variant,
    reason = "The related owner holds checked operation maps and the original emitted carrier inline"
)]
enum TemplateProgramReplay {
    Complete(TemplateReplay),
    PendingRelated(rdocx_oxml::document::PendingRelatedTemplateOwner),
}

fn replay_item_gap<'source>(
    current: &'source TemplateProgram,
    item: &TemplateProgramItem,
    local: usize,
) -> Result<(std::ops::Range<usize>, &'source [u8])> {
    let gap_start = if local == 0 {
        item.range.start
    } else {
        current.items[local - 1].range.end
    };
    let owner_start = current.ranges[0].start;
    let range = gap_start - owner_start..item.range.start - owner_start;
    let gap = current
        .content
        .bytes()?
        .get(range.clone())
        .ok_or_else(|| template_error("template source gap is stale"))?;
    Ok((range, gap))
}

fn held_original_containers(
    programs: &[ParsedProgram<'_>],
    executions: &[ProgramExecution<'_>],
    receipts: &mut Vec<Arc<rdocx_oxml::document::ScopedLegacyBodyReceipt>>,
) -> Option<()> {
    if programs.len() != executions.len() {
        return None;
    }
    for (program, execution) in programs.iter().zip(executions) {
        if execution.blocks.len() != program.source.items.len() || program.source.ranges.len() != 1
        {
            return None;
        }
        for (slot, block) in execution.blocks.iter().enumerate() {
            let ExecutedBlock::Item {
                index,
                scalars,
                children,
            } = block
            else {
                return None;
            };
            if *index != slot || !scalars.is_empty() {
                return None;
            }
            if let Ok(at) = program
                .legacy_body
                .binary_search_by_key(&slot, |(index, _)| *index)
            {
                let batch = program.legacy_body[at].1.borrow();
                receipts.try_reserve_exact(batch.len()).ok()?;
                receipts.extend(batch.iter().cloned());
            }
            held_original_containers(&program.children[slot], children, receipts)?;
        }
    }
    Some(())
}

type HeldContainerScope<'a> = (
    &'a rdocx_oxml::document::ScopedWordSource,
    std::ops::Range<usize>,
);

#[allow(clippy::type_complexity)]
fn compose_replay_sources(
    evaluation: &mut TemplateEvaluation<'_, '_>,
    candidate: &Document,
    pieces: &[(
        Option<&rdocx_oxml::document::ScopedWordSource>,
        std::ops::Range<usize>,
        Option<&WordNamespacePublicationBytes>,
        &[u8],
    )],
    held: Option<&HeldContainerScope<'_>>,
    related: Option<crate::document::TemplateCopyScope<'_>>,
) -> NativeProducerResult<rdocx_oxml::document::ScopedWordSource> {
    if let Some((parent, range)) = held
        && let Some(read) = candidate.installed_template_main_read(&evaluation.sources, parent)
    {
        Ok(evaluation
            .operation
            .compose_sources_with_held_namespace_publication(pieces, parent, range, read)?)
    } else if let Some(part) = related
        && pieces.iter().all(|piece| piece.2.is_none())
        && pieces.iter().any(|(source, _, _, _)| {
            source.is_some_and(|source| source.has_paid_template_related_fields())
        })
    {
        let selected = pieces
            .iter()
            .map(|(source, range, _, bytes)| (*source, range.clone(), *bytes))
            .collect::<Vec<_>>();
        crate::document::compose_template_copy_sources(
            &mut evaluation.operation,
            &selected,
            Some(part),
        )
    } else {
        NativeProducerFailure::lower(
            evaluation
                .operation
                .compose_sources_with_namespace_publication_with_work_outcome(pieces),
        )
    }
}

#[allow(clippy::too_many_arguments)]
fn replay_program_blocks<'data>(
    program: &ParsedProgram<'_>,
    blocks: &[ExecutedBlock<'data>],
    current: &TemplateProgram,
    offset: usize,
    candidate: &mut Document,
    mut note_copies: Option<&mut Vec<NoteCopy>>,
    pending_drawings: &mut HashSet<u32>,
    evaluation: &mut TemplateEvaluation<'data, '_>,
    related_scalar: bool,
    related_witness: Option<&rdocx_oxml::document::ScopedWordSource>,
    held_scope: Option<&HeldContainerScope<'_>>,
) -> NativeProducerResult<TemplateProgramReplay> {
    let mut output = WordNamespacePublicationBytes::untracked(Vec::new());
    let mut output_sources = Vec::<TemplateReplay>::new();
    let mut retained = Some(false);
    let structural = note_copies.is_some();
    let related = program.field_copy_scope(current);
    let late_scalar_replay = related_scalar && !structural;
    let related_scalar = late_scalar_replay
        && matches!(
            current.story.kind(),
            crate::StoryKind::Header | crate::StoryKind::Footer
        )
        && current.story.owner_index() == 0
        && !current.required_paragraph
        && !current.table_rows
        && current.ranges.len() == 1
        && current.content.is_scoped()
        && matches!(program.blocks.as_slice(), [Block::Item { value: 0 }])
        && matches!(blocks, [ExecutedBlock::Item { index: 0, scalars, children }]
            if !scalars.is_empty() && children.is_empty())
        && matches!(current.items.as_slice(), [item]
            if item.kind == TemplateItemKind::Source(crate::StoryItemKind::Paragraph)
                && item.children.is_empty()
                && item.location.story() == &current.story);
    let mut position = 0;
    let blocks = if structural {
        blocks.iter().collect::<Vec<_>>()
    } else {
        flattened_execution_items(blocks)
    };
    for block in blocks {
        match block {
            ExecutedBlock::Item {
                index,
                scalars,
                children,
            } => {
                let local = if structural {
                    index.checked_sub(offset).ok_or_else(|| {
                        template_error("imported template item escaped its original range")
                    })?
                } else {
                    let index = position;
                    position += 1;
                    index
                };
                let item = current
                    .items
                    .get(local)
                    .ok_or_else(|| template_error("imported template item is missing"))?;
                if item.kind != program.source.items[*index].kind
                    || children.len() != program.children[*index].len()
                    || children.len() != item.children.len()
                {
                    return Err(template_error("import changed template source topology").into());
                }
                let owner_start = current.ranges[0].start;
                let childless = children.is_empty();
                let mut paid_scope = None;
                let mut raw = if let Some((parent, absolute)) = current
                    .content
                    .scoped_piece(item.range.start - owner_start..item.range.end - owner_start)?
                {
                    let within_held = held_scope.is_some_and(|(owner, range)| {
                        std::ptr::eq(*owner, parent)
                            && range.start <= absolute.start
                            && absolute.end <= range.end
                    });
                    let enters_held = late_scalar_replay
                        && current.story.kind() == crate::StoryKind::Body
                        && matches!(
                            item.kind,
                            TemplateItemKind::Source(
                                crate::StoryItemKind::Table | crate::StoryItemKind::ContentControl
                            )
                        );
                    let mut held = Vec::new();
                    if within_held
                        && let Ok(at) = program
                            .legacy_body
                            .binary_search_by_key(index, |(slot, _)| *slot)
                    {
                        held.extend(program.legacy_body[at].1.borrow().iter().cloned());
                    }
                    let source = if (enters_held || within_held)
                        && current.part == candidate.doc_part_name
                        && scalars.is_empty()
                        && let Some(original) = program.source.items.get(*index)
                        && (within_held || original.direct_body_slot.is_some())
                        && let TemplateInventoryBytes::Scoped {
                            parent: original_parent,
                            range: original_range,
                        } = &original.raw
                        && original.range == *original_range
                        && let Some(read) =
                            candidate.installed_template_main_read(&evaluation.sources, parent)
                        && held_original_containers(&program.children[*index], children, &mut held)
                            .is_some()
                        && !held.is_empty()
                    {
                        let (source, paid) = evaluation.operation.compose_paid_legacy_container(
                            parent,
                            absolute.clone(),
                            read,
                            (original_parent, original_range.clone()),
                            held,
                            childless,
                        )?;
                        if paid {
                            paid_scope = Some((parent, absolute));
                        }
                        source
                    } else if !childless
                        && related.is_some()
                        && parent.has_paid_template_related_fields()
                    {
                        crate::document::compose_template_copy_sources(
                            &mut evaluation.operation,
                            &[(Some(parent), absolute, &[])],
                            related,
                        )?
                    } else if childless {
                        let original_program = if program.source.original_main.is_some() {
                            program.source
                        } else {
                            program.original.unwrap_or(program.source)
                        };
                        if late_scalar_replay
                            && current.story.kind() == crate::StoryKind::Body
                            && current.part == candidate.doc_part_name
                            && original_program.story.kind() == crate::StoryKind::Body
                            && original_program.part == current.part
                            && let Some(original) = original_program.items.get(*index)
                            && original.original_body_slot == Some(*index)
                            && let [owner] = original_program.ranges.as_slice()
                            && let Some((original_parent, original_range)) =
                                original_program.content.scoped_piece(
                                    original.range.start - owner.start
                                        ..original.range.end - owner.start,
                                )?
                            && original_range == original.range
                            && let Some(stored) = candidate.package.get_part_shared(&current.part)
                            && let Some(read) =
                                evaluation.sources.installed_body_read(parent, stored)
                            && let Ok(slot) = program
                                .legacy_body
                                .binary_search_by_key(index, |(slot, _)| *slot)
                        {
                            evaluation.operation.observe_held_legacy_forms(
                                Some((original_parent, original_range)),
                                parent,
                                absolute.clone(),
                                read,
                                program.legacy_body[slot].1.take(),
                            );
                        } else if structural
                            && std::ptr::eq(program.source, current)
                            && current.story.kind() == crate::StoryKind::Body
                            && current.part == candidate.doc_part_name
                            && item.direct_body_slot == Some(*index)
                            && program.legacy_body_is_current(candidate)
                            && let Some(read) =
                                candidate.installed_template_main_read(&evaluation.sources, parent)
                            && let Ok(slot) = program
                                .legacy_body
                                .binary_search_by_key(index, |(slot, _)| *slot)
                        {
                            evaluation.operation.observe_held_legacy_forms(
                                None,
                                parent,
                                absolute.clone(),
                                read,
                                program.legacy_body[slot].1.borrow().clone(),
                            );
                        }
                        NativeProducerFailure::lower(
                            evaluation
                                .operation
                                .compose_childless_template_item_with_work_outcome(
                                    parent, absolute,
                                ),
                        )?
                    } else {
                        NativeProducerFailure::lower(
                            evaluation
                                .operation
                                .compose_sources_with_retained_note_fields(
                                    &[(Some(parent), absolute, &[])],
                                    None,
                                ),
                        )?
                    };
                    TemplateReplay::Scoped {
                        source,
                        facts: ReplayFacts::default(),
                    }
                } else {
                    TemplateReplay::Unscoped {
                        bytes: WordNamespacePublicationBytes::untracked(item.raw.bytes()?.to_vec()),
                        facts: ReplayFacts::default(),
                    }
                };
                let alias_offsets = item.children.iter().flat_map(|child| {
                    child
                        .ranges
                        .iter()
                        .skip(1)
                        .filter_map(|range| range.start.checked_sub(item.range.start))
                });
                let mut alias_scopes =
                    crate::document::story_namespace_scopes_at(raw.bytes(), alias_offsets)?;
                let mut nested = Vec::new();
                for ((source, execution), actual) in program.children[*index]
                    .iter()
                    .zip(children)
                    .zip(&item.children)
                {
                    if source.source.story.kind() != actual.story.kind()
                        || source.source.ranges.len() != actual.ranges.len()
                    {
                        return Err(
                            template_error("import changed template child ownership").into()
                        );
                    }
                    for (alias, range) in actual.ranges.iter().enumerate() {
                        let relative =
                            range.start.checked_sub(item.range.start).ok_or_else(|| {
                                template_error("template child begins outside its item")
                            })?
                                ..range.end.checked_sub(item.range.start).ok_or_else(|| {
                                    template_error("template child ends outside its item")
                                })?;
                        let alias_source;
                        let original_alias;
                        let selected = if alias == 0 {
                            original_alias = None;
                            actual
                        } else {
                            let source_bytes =
                                raw.bytes().get(relative.clone()).ok_or_else(|| {
                                    template_error("paired template child source is stale")
                                })?;
                            original_alias = Some(relative.clone());
                            let mut physical_scope = item.scope.clone();
                            let inherited =
                                alias_scopes.remove(&relative.start).ok_or_else(|| {
                                    template_error(
                                        "paired template child lacks its physical parent scope",
                                    )
                                })?;
                            physical_scope.extend(inherited);
                            alias_source =
                                if let TemplateReplay::Scoped { source: parent, .. } = &raw {
                                    let selected = crate::document::compose_template_copy_sources(
                                        &mut evaluation.operation,
                                        &[(Some(parent), relative.clone(), &[])],
                                        related,
                                    )?;
                                    Document::template_fragment_program_from_source(
                                        &current.part,
                                        selected,
                                        &physical_scope,
                                        actual.story.kind(),
                                        &mut evaluation.operation,
                                        related,
                                    )?
                                } else {
                                    Document::template_fragment_program(
                                        &current.part,
                                        source_bytes,
                                        &physical_scope,
                                        actual.story.kind(),
                                        Some(&evaluation.operation.body_capture_work()),
                                    )?
                                };
                            &alias_source
                        };
                        let nested_scope = (alias == 0)
                            .then(|| paid_scope.as_ref().or(held_scope))
                            .flatten();
                        let mut replacement = match replay_program_in(
                            source,
                            &execution.blocks,
                            selected,
                            0,
                            candidate,
                            note_copies.as_deref_mut(),
                            pending_drawings,
                            false,
                            evaluation,
                            false,
                            related_witness,
                            nested_scope,
                        )? {
                            TemplateProgramReplay::Complete(output) => output,
                            TemplateProgramReplay::PendingRelated(_) => {
                                unreachable!("nested replay cannot defer")
                            }
                        };
                        if let Some(alias_range) = original_alias {
                            replacement = restore_paired_copy_root(
                                &raw,
                                alias_range,
                                replacement,
                                &mut evaluation.operation,
                                related,
                            )?;
                        }
                        nested.push((relative, replacement));
                    }
                }
                nested.sort_by_key(|(range, _)| range.start);
                if nested
                    .windows(2)
                    .any(|pair| pair[0].0.end > pair[1].0.start)
                {
                    return Err(template_error("template child sources overlap").into());
                }
                let mut nested_facts = raw.facts().clone();
                for (range, replacement) in nested.iter().rev() {
                    nested_facts = nested_facts.after_splice(
                        range,
                        replacement.bytes().len(),
                        replacement.facts().retained,
                    );
                }
                raw = match raw {
                    TemplateReplay::Scoped { source, facts } if childless => {
                        TemplateReplay::Scoped { source, facts }
                    }
                    TemplateReplay::Scoped { source, .. } => {
                        let mut pieces = Vec::new();
                        let mut at = 0;
                        for (range, replacement) in &nested {
                            pieces.push((Some(&source), at..range.start, None, &[][..]));
                            match replacement {
                                TemplateReplay::Scoped { source: child, .. } => pieces.push((
                                    Some(child),
                                    0..child.as_bytes().len(),
                                    None,
                                    &[][..],
                                )),
                                TemplateReplay::Unscoped { bytes, .. } => pieces.push((
                                    None,
                                    0..bytes.as_bytes().len(),
                                    Some(bytes),
                                    &[][..],
                                )),
                            }
                            at = range.end;
                        }
                        pieces.push((Some(&source), at..source.as_bytes().len(), None, &[][..]));
                        TemplateReplay::Scoped {
                            source: compose_replay_sources(
                                evaluation,
                                candidate,
                                &pieces,
                                paid_scope.as_ref().or(held_scope),
                                related,
                            )?,
                            facts: nested_facts,
                        }
                    }
                    TemplateReplay::Unscoped { mut bytes, .. } => {
                        for (range, replacement) in nested.into_iter().rev() {
                            bytes.replace_range(
                                range,
                                replacement.into_publication(&mut evaluation.operation)?,
                            )?;
                        }
                        TemplateReplay::Unscoped {
                            bytes,
                            facts: nested_facts,
                        }
                    }
                };
                if !structural && !scalars.is_empty() {
                    raw = match raw {
                        TemplateReplay::Scoped {
                            source: selected, ..
                        } => {
                            let selected = crate::document::close_template_copy_namespaces(
                                &mut evaluation.operation,
                                selected,
                                &item.scope,
                                related,
                            )?;
                            for (_, _, text, _, _, callback) in scalars {
                                if let Some(event) = callback {
                                    evaluation
                                        .operation
                                        .register_template_callback_input(text, &event.copy)?;
                                }
                            }
                            let operands = scalars
                                .iter()
                                .map(
                                    |(stretch, range, text, properties, dependencies, callback)| {
                                        (
                                            *stretch,
                                            range.clone(),
                                            text.as_str(),
                                            properties.as_ref(),
                                            callback.as_ref().map(|event| &event.field),
                                            dependencies.as_slice(),
                                        )
                                    },
                                )
                                .collect::<Vec<_>>();
                            if related_scalar {
                                match NativeProducerFailure::lower(
                                    evaluation
                                        .operation
                                        .format_related_template_paragraph_with_work_outcome(
                                            selected, &operands,
                                        ),
                                )? {
                                    rdocx_oxml::document::RelatedTemplateParagraph::Eager(
                                        source,
                                    ) => TemplateReplay::Scoped {
                                        source,
                                        facts: ReplayFacts {
                                            generated: None,
                                            retained: Some(true),
                                        },
                                    },
                                    rdocx_oxml::document::RelatedTemplateParagraph::Pending(
                                        paragraph,
                                    ) => {
                                        // This is the same checked gap as the ordinary replay
                                        // below. The sole direct Item is at local position zero.
                                        let (gap, _) = replay_item_gap(current, item, local)?;
                                        let gap = current
                                            .content
                                            .select_with_producer_outcome(
                                                &mut evaluation.operation,
                                                gap,
                                            )?
                                            .expect("checked scoped related owner");
                                        let owner = Arc::new(
                                            current
                                                .content
                                                .select_with_producer_outcome(
                                                    &mut evaluation.operation,
                                                    0..current.content.bytes()?.len(),
                                                )?
                                                .expect("checked scoped related owner"),
                                        );
                                        let owner_start = current.ranges[0].start;
                                        let replaced = item.range.start - owner_start
                                            ..item.range.end - owner_start;
                                        let owner = NativeProducerFailure::lower(evaluation
                                            .operation
                                            .compose_pending_related_template_owner_with_work_outcome(
                                                &gap, paragraph, owner, replaced,
                                            ))?;
                                        return Ok(TemplateProgramReplay::PendingRelated(owner));
                                    }
                                }
                            } else {
                                let local =
                                    related.filter(|_| selected.has_paid_template_related_fields());
                                let formatted = crate::document::related_template_copy_outcome(
                                    NativeProducerFailure::lower(
                                        if let Some(witness) = related_witness {
                                            evaluation
                                            .operation
                                            .format_paragraph_from_related_copy_with_work_outcome(
                                                selected, witness, &operands,
                                            )
                                        } else {
                                            evaluation.operation.format_paragraph_with_work_outcome(
                                                selected,
                                                Vec::new(),
                                                &operands,
                                            )
                                        },
                                    ),
                                    local
                                        .and_then(crate::document::TemplateCopyScope::related_part),
                                )?;
                                let formatted = if current.story.kind() == crate::StoryKind::TextBox
                                {
                                    crate::document::place_template_text_box_paragraph(
                                        item.raw.bytes()?,
                                        &item.scope,
                                        formatted,
                                        &mut evaluation.operation,
                                        related,
                                    )?
                                } else {
                                    formatted
                                };
                                TemplateReplay::Scoped {
                                    source: formatted,
                                    facts: ReplayFacts {
                                        generated: None,
                                        retained: Some(true),
                                    },
                                }
                            }
                        }
                        TemplateReplay::Unscoped { bytes, .. } => {
                            let body = evaluation.operation.body_capture_work();
                            let closed = crate::document::FragmentInput::Publication(&bytes, &body)
                                .close(0..bytes.as_bytes().len(), &item.scope)?;
                            let mut paragraph =
                                ParagraphNamespaceTransform::from_fragment(closed, &body)?;
                            for (_, _, text, _, _, callback) in scalars {
                                if let Some(event) = callback {
                                    evaluation
                                        .operation
                                        .register_template_callback_input(text, &event.copy)?;
                                }
                                NativeProducerFailure::lower(
                                    evaluation
                                        .operation
                                        .reserve_template_text_copy_with_work_outcome(text.len()),
                                )?;
                            }
                            let legacy = scalars
                                .iter()
                                .map(|(stretch, range, text, properties, _, _)| {
                                    (*stretch, range.clone(), text.clone(), properties.clone())
                                })
                                .collect::<Vec<_>>();
                            paragraph.replace_prepared_occurrences(&legacy)?;
                            TemplateReplay::Unscoped {
                                bytes: paragraph.finish()?,
                                facts: ReplayFacts {
                                    generated: None,
                                    retained: Some(true),
                                },
                            }
                        }
                    };
                }
                let (range, gap) = replay_item_gap(current, item, local)?;
                if let Some(gap_source) = current
                    .content
                    .select_with_producer_outcome(&mut evaluation.operation, range)?
                {
                    output_sources.push(TemplateReplay::Scoped {
                        source: gap_source,
                        facts: ReplayFacts::default(),
                    });
                    output_sources.push(raw);
                } else {
                    output.append_pieces(&[(None, 0..0, gap)])?;
                    output.append(raw.into_publication(&mut evaluation.operation)?)?;
                }
                retained = Some(true);
            }
            ExecutedBlock::Repeat {
                source_range,
                replacement_range,
                copies,
                copy_scopes,
            } => {
                if copies.len() != copy_scopes.len() {
                    return Err(template_error(
                        "repeat copy and lexical scope correspondence changed",
                    )
                    .into());
                }
                if source_range.is_empty() {
                    continue;
                }
                let first = source_range
                    .start
                    .checked_sub(offset)
                    .ok_or_else(|| template_error("repeated source escaped imported range"))?;
                let end = source_range
                    .end
                    .checked_sub(offset)
                    .ok_or_else(|| template_error("repeated source escaped imported range"))?;
                let selected = current
                    .items
                    .get(first..end)
                    .ok_or_else(|| template_error("repeated source items are missing"))?;
                let local_related = related.filter(|_| copies.iter().any(|copy| !copy.is_empty()));
                let mut fragment_sources = Vec::new();
                let mut live_legacy_body = Vec::new();
                if current.content.is_scoped() {
                    for (position, item) in selected.iter().enumerate() {
                        if position > 0 {
                            let start = selected[position - 1].range.end - current.ranges[0].start;
                            let end = item.range.start - current.ranges[0].start;
                            fragment_sources.push(
                                current
                                    .content
                                    .select_with_producer_outcome(
                                        &mut evaluation.operation,
                                        start..end,
                                    )?
                                    .expect("scoped template program"),
                            );
                        }
                        let relative = item.range.start - current.ranges[0].start
                            ..item.range.end - current.ranges[0].start;
                        let index = first + position;
                        let receipt = if std::ptr::eq(program.source, current)
                            && item.direct_body_slot == Some(index)
                            && program.legacy_body_is_current(candidate)
                            && let Some((parent, range)) =
                                current.content.scoped_piece(relative.clone())?
                            && let Ok(slot) = program
                                .legacy_body
                                .binary_search_by_key(&index, |(slot, _)| *slot)
                        {
                            let receipts = program.legacy_body[slot].1.take();
                            (!receipts.is_empty()).then_some((parent, range, receipts))
                        } else {
                            None
                        };
                        let selected = if let Some((parent, range, receipts)) = receipt {
                            let selected = evaluation
                                .operation
                                .compose_original_legacy_body_item(parent, range, &receipts)?;
                            live_legacy_body.extend(receipts);
                            selected
                        } else if let Some(part) = local_related {
                            let (parent, range) = current
                                .content
                                .scoped_piece(relative)?
                                .expect("scoped template program");
                            if std::ptr::eq(program.source, current)
                                && let Some((actual, selected)) =
                                    item.raw.scoped_piece(0..item.raw.bytes()?.len())?
                                && std::ptr::eq(parent, actual)
                                && selected == range
                                && selected == item.range
                            {
                                crate::document::related_template_copy_outcome(
                                    NativeProducerFailure::lower(
                                        evaluation
                                            .operation
                                            .compose_original_local_template_item_with_work_outcome(
                                                parent, range,
                                            ),
                                    ),
                                    part.related_part(),
                                )?
                            } else {
                                crate::document::compose_template_copy_sources(
                                    &mut evaluation.operation,
                                    &[(Some(parent), range, &[])],
                                    Some(part),
                                )?
                            }
                        } else {
                            current
                                .content
                                .select_with_producer_outcome(&mut evaluation.operation, relative)?
                                .expect("scoped template program")
                        };
                        fragment_sources.push(crate::document::close_template_copy_namespaces(
                            &mut evaluation.operation,
                            selected,
                            &item.scope,
                            local_related,
                        )?);
                    }
                }
                let fragment_source = if current.content.is_scoped() {
                    let pieces = fragment_sources
                        .iter()
                        .map(|source| (Some(source), 0..source.as_bytes().len(), &[][..]))
                        .collect::<Vec<_>>();
                    Some(crate::document::compose_template_copy_sources(
                        &mut evaluation.operation,
                        &pieces,
                        local_related,
                    )?)
                } else {
                    None
                };
                let mut fragment = Vec::new();
                if fragment_source.is_none() {
                    let current_bytes = current.content.bytes()?;
                    for (position, item) in selected.iter().enumerate() {
                        if position > 0 {
                            let start = selected[position - 1].range.end - current.ranges[0].start;
                            let end = item.range.start - current.ranges[0].start;
                            fragment.extend_from_slice(&current_bytes[start..end]);
                        }
                        fragment.extend(crate::document::close_content_fragment_namespaces_in(
                            item.raw.bytes()?,
                            &item.scope,
                            Some(&evaluation.operation.body_capture_work()),
                        )?);
                    }
                }
                // The first copy keeps the range's bookmark names, so
                // references from outside the range resolve to it.
                let mut first_copy = true;
                for (copy, bound_scopes) in copies.iter().zip(copy_scopes) {
                    if copy.is_empty() {
                        continue;
                    }
                    let selection = if let Some(source) = &fragment_source {
                        #[cfg(test)]
                        f393_replay_carrier_attempt(4, source);
                        let repeated = crate::document::repeat_template_copy_source(
                            &mut evaluation.operation,
                            source,
                            local_related,
                        );
                        #[cfg(test)]
                        f393_replay_carrier_repeat_result(4, repeated.is_ok());
                        let repeated = repeated?;
                        #[cfg(test)]
                        f393_replay_carrier_finish_result(4, source, Ok(repeated.as_bytes()));
                        crate::document::TemplateFragmentSelection::Source(Box::new(repeated))
                    } else {
                        crate::document::TemplateFragmentSelection::Bytes(fragment.clone())
                    };
                    let comment_selection = if offset == 0
                        && std::ptr::eq(current, program.source)
                        && current.story.kind() == crate::StoryKind::Body
                        && !current.table_rows
                        && current.part == evaluation.lineage.original_document.doc_part_name
                    {
                        program.original.and_then(|original| {
                            let [body] = original.ranges.as_slice() else {
                                return None;
                            };
                            let [current_body] = current.ranges.as_slice() else {
                                return None;
                            };
                            if original.story.kind() != crate::StoryKind::Body
                                || original.story.owner_index() != current.story.owner_index()
                                || original.table_rows
                                || original.part != current.part
                            {
                                return None;
                            }
                            let replacement = original.items.get(replacement_range.clone())?;
                            let current_replacement =
                                current.items.get(replacement_range.clone())?;
                            let start = replacement.first()?.range.start;
                            let end = replacement.last()?.range.end;
                            let current_start = current_replacement.first()?.range.start;
                            let current_end = current_replacement.last()?.range.end;
                            if start < body.start
                                || end > body.end
                                || start >= end
                                || current_start < current_body.start
                                || current_end > current_body.end
                                || current_start >= current_end
                            {
                                return None;
                            }
                            Some(TemplateCommentSelection {
                                original: evaluation.lineage.original_document,
                                original_main: original.original_main.as_ref()?,
                                original_items: &original.items,
                                current_items: &current.items,
                                selected_items: source_range.clone(),
                                original_cut: start..end,
                                current_cut: current_start..current_end,
                            })
                        })
                    } else {
                        None
                    };
                    let rows = note_copies.as_deref_mut().expect("structural import");
                    let first_row = rows.len();
                    let mut trace = evaluation
                        .note_routing
                        .is_some()
                        .then(crate::field::FragmentTemplateNotes::default);
                    let imported = candidate.template_import_repeated_blocks(
                        current,
                        selection,
                        std::mem::take(&mut first_copy),
                        rows,
                        pending_drawings,
                        evaluation,
                        comment_selection,
                        local_related,
                        trace.as_mut(),
                    )?;
                    if imported.items.len() != source_range.len()
                        || imported
                            .items
                            .iter()
                            .zip(selected)
                            .any(|(a, b)| a.kind != b.kind)
                    {
                        return Err(template_error(
                            "whole-range importer changed direct item correspondence",
                        )
                        .into());
                    }
                    if let Some(trace) = trace
                        && rows[first_row..]
                            .iter()
                            .any(|(kind, ..)| is_template_normal_note(*kind))
                    {
                        let body =
                            template_repeat_body(&program.blocks, source_range, replacement_range)
                                .ok_or_else(|| {
                                    template_error(
                                        "selected import has no original lexical For site",
                                    )
                                })?;
                        let mut sites = Vec::new();
                        template_note_sites(
                            program,
                            current,
                            body,
                            offset,
                            &mut Vec::new(),
                            &mut Vec::new(),
                            FragmentNoteObservation::Strict,
                            &mut sites,
                        )?;
                        evaluation
                            .note_routing
                            .as_mut()
                            .expect("trace has a routing owner")
                            .imported(&rows[first_row..], &trace, sites, bound_scopes)?;
                    }
                    let rendered = replay_program(
                        program,
                        copy,
                        &imported,
                        source_range.start,
                        candidate,
                        note_copies.as_deref_mut(),
                        pending_drawings,
                        false,
                        evaluation,
                    )?;
                    if current.table_rows {
                        let first = imported
                            .items
                            .first()
                            .ok_or_else(|| template_error("imported row range is empty"))?;
                        let last = imported.items.last().unwrap();
                        let start = first.range.start - imported.ranges[0].start;
                        let suffix = imported.content.bytes()?.len()
                            - (last.range.end - imported.ranges[0].start);
                        let range = start..rendered.bytes().len() - suffix;
                        let row_nonempty = !range.is_empty();
                        if current.content.is_scoped() {
                            output_sources.push(match rendered {
                                TemplateReplay::Scoped { source, .. } => TemplateReplay::Scoped {
                                    source: crate::document::compose_template_copy_sources(
                                        &mut evaluation.operation, &[(Some(&source), range, &[])], local_related,
                                    )?,
                                    facts: ReplayFacts::default(),
                                },
                                TemplateReplay::Unscoped { bytes, .. } => {
                                    TemplateReplay::Unscoped {
                                        bytes: { let mut selected = WordNamespacePublicationBytes::untracked(Vec::new()); selected.append_pieces(&[(Some(&bytes), range, &[])])?; selected },
                                        facts: ReplayFacts::default(),
                                    }
                                }
                            });
                        } else {
                            rendered.append_range(&mut output, range)?;
                        }
                        if row_nonempty {
                            retained = Some(true);
                        }
                        continue;
                    }
                    let open = crate::document::word_fragment_opening(
                        "w:document",
                        Some(&evaluation.operation.body_capture_work()),
                    )?;
                    let optional_body = rendered
                        .facts()
                        .generated
                        .as_ref()
                        .zip(rendered.facts().retained)
                        .and_then(|(owner, retained_contribution)| {
                            let shift = |range: &std::ops::Range<usize>| {
                                Some(
                                    range.start.checked_add(open.len())?
                                        ..range.end.checked_add(open.len())?,
                                )
                            };
                            Some((
                                shift(&owner.body)?,
                                shift(&owner.payload)?,
                                retained_contribution,
                            ))
                        });
                    if let TemplateReplay::Scoped { source, .. } = rendered {
                        let wrapped = crate::document::compose_template_copy_sources(
                            &mut evaluation.operation,
                            &[
                                (None, 0..0, open.as_slice()),
                                (Some(&source), 0..source.as_bytes().len(), &[]),
                                (None, 0..0, b"</w:document>"),
                            ],
                            local_related,
                        )?;
                        let fragment = if let Some((
                            generated_body,
                            generated_payload,
                            retained_contribution,
                        )) = optional_body
                        {
                            crate::document::package_template_body_source(
                                &mut evaluation.operation,
                                &wrapped,
                                generated_body,
                                generated_payload,
                                retained_contribution,
                                local_related,
                            )?
                        } else {
                            Some(crate::document::package_authoritative_body_source(
                                &mut evaluation.operation,
                                &wrapped,
                                false,
                                &BTreeMap::new(),
                                local_related,
                            )?)
                        };
                        if let Some(fragment) = fragment {
                            output_sources.push(TemplateReplay::Scoped {
                                source: fragment,
                                facts: ReplayFacts {
                                    generated: None,
                                    retained: Some(true),
                                },
                            });
                            retained = Some(true);
                        }
                    } else {
                        let mut wrapped = WordNamespacePublicationBytes::untracked(open);
                        wrapped.append(rendered.into_publication(&mut evaluation.operation)?)?;
                        wrapped.append_pieces(&[(None, 0..0, b"</w:document>")])?;
                        let body = evaluation.operation.body_capture_work();
                        let input = crate::document::FragmentInput::Publication(&wrapped, &body);
                        let fragment = if let Some((
                            generated_body,
                            generated_payload,
                            retained_contribution,
                        )) = optional_body
                        {
                            input.package_template(
                                generated_body,
                                generated_payload,
                                retained_contribution,
                            )?
                        } else {
                            Some(input.package_authoritative(false, &BTreeMap::new())?)
                        };
                        if let Some(fragment) = fragment {
                            if current.content.is_scoped() {
                                output_sources.push(TemplateReplay::Unscoped {
                                    bytes: fragment,
                                    facts: ReplayFacts {
                                        generated: None,
                                        retained: Some(true),
                                    },
                                });
                            } else {
                                output.append(fragment)?;
                            }
                            retained = Some(true);
                        }
                    }
                }
            }
        }
    }
    if current.content.is_scoped() {
        let pieces = output_sources
            .iter()
            .map(|piece| match piece {
                TemplateReplay::Scoped { source, .. } => {
                    (Some(source), 0..source.as_bytes().len(), None, &[][..])
                }
                TemplateReplay::Unscoped { bytes, .. } => {
                    (None, 0..bytes.as_bytes().len(), Some(bytes), &[][..])
                }
            })
            .collect::<Vec<_>>();
        let source = compose_replay_sources(evaluation, candidate, &pieces, held_scope, related)?;
        Ok(TemplateProgramReplay::Complete(TemplateReplay::Scoped {
            source,
            facts: ReplayFacts {
                generated: None,
                retained,
            },
        }))
    } else {
        Ok(TemplateProgramReplay::Complete(TemplateReplay::Unscoped {
            bytes: output,
            facts: ReplayFacts {
                generated: None,
                retained,
            },
        }))
    }
}

// Run only after the existing child replay. The range routes an actual parent,
// while the owned child retains its own genuine producer and operation.
fn restore_paired_copy_root(
    parent: &TemplateReplay,
    relative: std::ops::Range<usize>,
    child: TemplateReplay,
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'_>,
    related: Option<crate::document::TemplateCopyScope<'_>>,
) -> NativeProducerResult<TemplateReplay> {
    let original_alias = parent
        .bytes()
        .get(relative.clone())
        .ok_or_else(|| template_error("paired template child source is stale"))?;
    match (parent, child) {
        (
            TemplateReplay::Scoped { source: parent, .. },
            TemplateReplay::Scoped {
                source: rendered,
                facts,
            },
        ) => {
            let original_end = fragment_root_start_tag_end(original_alias)?;
            let rendered_end = fragment_root_start_tag_end(rendered.as_bytes())?;
            let facts = facts.after_opening(rendered_end, original_end);
            Ok(TemplateReplay::Scoped {
                source: crate::document::compose_template_copy_sources(
                    operation,
                    &[
                        (
                            Some(parent),
                            relative.start..relative.start + original_end,
                            &[],
                        ),
                        (
                            Some(&rendered),
                            rendered_end..rendered.as_bytes().len(),
                            &[],
                        ),
                    ],
                    related,
                )?,
                facts,
            })
        }
        (_, rendered) => {
            let original_end = fragment_root_start_tag_end(original_alias)?;
            let prior_facts = rendered.facts().clone();
            let rendered = rendered.into_publication(operation)?;
            let rendered_end = fragment_root_start_tag_end(rendered.as_bytes())?;
            let facts = prior_facts.after_opening(rendered_end, original_end);
            let mut restored = WordNamespacePublicationBytes::untracked(Vec::with_capacity(
                original_end + rendered.as_bytes().len().saturating_sub(rendered_end),
            ));
            parent.append_range(&mut restored, relative.start..relative.start + original_end)?;
            restored.append_pieces(&[(
                Some(&rendered),
                rendered_end..rendered.as_bytes().len(),
                &[],
            )])?;
            Ok(TemplateReplay::Unscoped {
                bytes: restored,
                facts,
            })
        }
    }
}

fn fragment_root_start_tag_end(xml: &[u8]) -> Result<usize> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(_) | Event::Empty(_)) => return Ok(reader.buffer_position() as usize),
            Ok(Event::Eof) => {
                return Err(template_error("paired template copy has no root element"));
            }
            Ok(_) => {}
            Err(error) => return Err(template_xml_error(error)),
        }
        buffer.clear();
    }
}

fn replay_program<'data>(
    program: &ParsedProgram<'_>,
    blocks: &[ExecutedBlock<'data>],
    current: &TemplateProgram,
    offset: usize,
    candidate: &mut Document,
    note_copies: Option<&mut Vec<NoteCopy>>,
    pending_drawings: &mut HashSet<u32>,
    refresh_root: bool,
    evaluation: &mut TemplateEvaluation<'data, '_>,
) -> NativeProducerResult<TemplateReplay> {
    match replay_program_in(
        program,
        blocks,
        current,
        offset,
        candidate,
        note_copies,
        pending_drawings,
        refresh_root,
        evaluation,
        false,
        None,
        None,
    )? {
        TemplateProgramReplay::Complete(source) => Ok(source),
        TemplateProgramReplay::PendingRelated(_) => unreachable!("ordinary replay cannot defer"),
    }
}

#[allow(clippy::too_many_arguments)]
fn replay_program_in<'data>(
    program: &ParsedProgram<'_>,
    blocks: &[ExecutedBlock<'data>],
    current: &TemplateProgram,
    offset: usize,
    candidate: &mut Document,
    note_copies: Option<&mut Vec<NoteCopy>>,
    pending_drawings: &mut HashSet<u32>,
    refresh_root: bool,
    evaluation: &mut TemplateEvaluation<'data, '_>,
    related_scalar: bool,
    related_witness: Option<&rdocx_oxml::document::ScopedWordSource>,
    held_scope: Option<&HeldContainerScope<'_>>,
) -> NativeProducerResult<TemplateProgramReplay> {
    if current.items.is_empty()
        || (note_copies.is_none()
            && current.required_paragraph
            && flattened_execution_items(blocks).is_empty())
    {
        let facts = if current.required_paragraph {
            ReplayFacts::default()
        } else {
            ReplayFacts {
                generated: current.generated.clone(),
                retained: current
                    .generated
                    .as_ref()
                    .and_then(|owner| (!owner.payload.is_empty()).then_some(true)),
            }
        };
        return if let Some((parent, absolute)) = current
            .content
            .scoped_piece(0..current.content.bytes()?.len())?
        {
            #[cfg(test)]
            f393_replay_carrier_attempt(5, parent);
            let produced = NativeProducerFailure::lower(
                evaluation
                    .operation
                    .compose_sources_with_retained_note_fields(
                        &[(Some(parent), absolute, &[])],
                        None,
                    ),
            );
            #[cfg(test)]
            f393_replay_carrier_repeat_result(5, produced.is_ok());
            let produced = produced?;
            #[cfg(test)]
            f393_replay_carrier_finish_result(5, parent, Ok(produced.as_bytes()));
            Ok(TemplateProgramReplay::Complete(TemplateReplay::Scoped {
                source: produced,
                facts,
            }))
        } else {
            Ok(TemplateProgramReplay::Complete(TemplateReplay::Unscoped {
                bytes: WordNamespacePublicationBytes::untracked(current.content.bytes()?.to_vec()),
                facts,
            }))
        };
    }
    let output = match replay_program_blocks(
        program,
        blocks,
        current,
        offset,
        candidate,
        note_copies,
        pending_drawings,
        evaluation,
        related_scalar && !refresh_root,
        related_witness,
        held_scope,
    )? {
        TemplateProgramReplay::Complete(output) => output,
        pending @ TemplateProgramReplay::PendingRelated(_) => return Ok(pending),
    };
    let output_len = output.bytes().len();
    let output_retained = output.facts().retained;
    // Allocation canonicalizes bookmarks and relationships before publication.
    // Splice the prepared expansion into that fresh owner, preserving the
    // original callback locations already paired onto the root program.
    let base = if refresh_root {
        Cow::Owned(canonical_root_base(
            candidate,
            current,
            pending_drawings,
            evaluation,
        )?)
    } else {
        Cow::Borrowed(current)
    };
    let start = base.items.first().expect("nonempty source").range.start - base.ranges[0].start;
    let end = base.items.last().expect("nonempty source").range.end - base.ranges[0].start;
    let facts = if current.required_paragraph {
        ReplayFacts::default()
    } else {
        ReplayFacts {
            generated: base.generated.clone(),
            retained: None,
        }
        .after_splice(&(start..end), output_len, output_retained)
    };
    let base_len = base.content.bytes()?.len();
    if let Some((parent, prefix)) = base.content.scoped_piece(0..start)? {
        let (_, suffix) = base
            .content
            .scoped_piece(end..base_len)?
            .expect("scoped template program");
        let mut pieces = vec![(Some(parent), prefix, None, &[][..])];
        match &output {
            TemplateReplay::Scoped {
                source: rendered, ..
            } => pieces.push((Some(rendered), 0..rendered.as_bytes().len(), None, &[][..])),
            TemplateReplay::Unscoped { bytes, .. } => {
                pieces.push((None, 0..bytes.as_bytes().len(), Some(bytes), &[][..]))
            }
        }
        pieces.push((Some(parent), suffix, None, &[][..]));
        let held = held_scope.filter(|(installed, _)| std::ptr::eq(*installed, parent));
        let source = compose_replay_sources(
            evaluation,
            candidate,
            &pieces,
            held,
            program.field_copy_scope(current),
        )?;
        let source = if current.required_paragraph {
            let held = held.and_then(|(parent, range)| {
                candidate
                    .installed_template_main_read(&evaluation.sources, parent)
                    .map(|read| (*parent, range, read))
            });
            candidate.template_require_cell_source(
                source,
                &current.scope,
                &mut evaluation.operation,
                program.field_copy_scope(current),
                held,
            )?
        } else {
            source
        };
        Ok(TemplateProgramReplay::Complete(TemplateReplay::Scoped {
            source,
            facts,
        }))
    } else {
        let mut raw = WordNamespacePublicationBytes::untracked(base.content.bytes()?.to_vec());
        raw.replace_range(
            start..end,
            output.into_publication(&mut evaluation.operation)?,
        )?;
        if current.required_paragraph {
            candidate.template_require_cell_paragraph(
                &mut raw,
                &current.scope,
                &evaluation.operation.body_capture_work(),
            )?;
        }
        Ok(TemplateProgramReplay::Complete(TemplateReplay::Unscoped {
            bytes: raw,
            facts,
        }))
    }
}

// Chart text has no authentic Word paragraph location. Prepare built-ins from
// original text operands, and refuse formatter mode before any callback.
fn prepare_chart_edits<'a>(
    document: &Document,
    data: &'a Value,
    versioned: bool,
    has_formatter: bool,
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'a>,
) -> NativeProducerResult<(Vec<PartRewrite>, usize)> {
    let mut edits = Vec::new();
    let mut count = 0;
    for (part, original) in document.template_chart_parts() {
        let mut reader = Reader::from_reader(original.as_slice());
        let mut replacements = Vec::new();
        loop {
            match reader.read_event() {
                Ok(Event::Start(element))
                    if matches_local_name(element.name().as_ref(), b"t")
                        || matches_local_name(element.name().as_ref(), b"v") =>
                {
                    let start = reader.buffer_position() as usize;
                    let text = oxml_core::xml_text::read_element_text(&mut reader, element.name());
                    let end = reader.buffer_position() as usize;
                    let closing = original[start..end]
                        .iter()
                        .rposition(|byte| *byte == b'<')
                        .ok_or_else(|| template_error("chart text closing source is missing"))?
                        + start;
                    let tokens = scalar_tokens(&text, versioned)?;
                    if tokens.is_empty() {
                        continue;
                    }
                    let mut rendered = text;
                    for token in tokens.into_iter().rev() {
                        let value = match token.value {
                            ScalarValue::Literal(value) => value.to_owned(),
                            ScalarValue::Expression(expression) => {
                                if has_formatter {
                                    return Err(template_error(&format!(
                                        "chart scalar in {part} has no original Word paragraph context for a formatter; use render_template_versioned"
                                    )).into());
                                }
                                count += 1;
                                if versioned {
                                    expression_text_in(&expression, data, &[], operation, None)?
                                } else {
                                    let path = expression
                                        .path
                                        .iter()
                                        .map(|step| match step {
                                            PathStep::Key(key) => key.clone(),
                                            PathStep::Index(_) => unreachable!(),
                                        })
                                        .collect::<Vec<_>>();
                                    match resolve_value(data, &[], &path, operation)? {
                                        ResolvedValue::Value(value) => {
                                            scalar_text(value, &path, operation)?
                                        }
                                        ResolvedValue::Deferred => unreachable!(),
                                    }
                                }
                            }
                        };
                        oxml_core::xml::reject_non_xml_characters(
                            "chart template replacement",
                            &value,
                        )?;
                        rendered.replace_range(token.range, &value);
                    }
                    replacements.push((
                        start..closing,
                        quick_xml::escape::escape(&rendered)
                            .into_owned()
                            .into_bytes(),
                    ));
                }
                Ok(Event::Eof) => break,
                Ok(_) => {}
                Err(error) => return Err(template_xml_error(error).into()),
            }
        }
        let mut rendered = original.clone();
        for (range, value) in replacements.into_iter().rev() {
            rendered.splice(range, value);
        }
        if rendered != original {
            edits.push((part, original, rendered));
        }
    }
    Ok((edits, count))
}

/// Whether this program or a child contains a scalar or structural template tag.
fn holds_template_syntax(program: &ParsedProgram<'_>) -> bool {
    program.scalars.iter().any(|tokens| !tokens.is_empty())
        || program
            .blocks
            .iter()
            .any(|block| !matches!(block, Block::Item { .. }))
        || program.children.iter().flatten().any(holds_template_syntax)
}

/// A copied program may publish a scalar beside a field only when the
/// actual direct Header item carries the matching paid REF copy.
fn holds_scalar_beside_unpaid_field(
    program: &ParsedProgram<'_>,
    header: Option<&rdocx_oxml::document::ScopedWordSource>,
) -> NativeProducerResult<bool> {
    for (index, item) in program.source.items.iter().enumerate() {
        if program
            .scalars
            .get(index)
            .is_some_and(|tokens| !tokens.is_empty())
        {
            let raw = item.raw.bytes()?;
            let checked = match header {
                Some(header) => item
                    .raw
                    .scoped_piece(0..raw.len())?
                    .filter(|(parent, range)| {
                        std::ptr::eq(*parent, header) && *range == item.range
                    }),
                None => None,
            };
            if holds_unpaid_field_element(raw, &item.scope, |position, marker| {
                checked.as_ref().is_some_and(|(source, range)| {
                    range
                        .start
                        .checked_add(position)
                        .is_some_and(|position| match marker {
                            RelatedFieldMarker::Simple => {
                                source.paid_related_field_at(position, true)
                            }
                            RelatedFieldMarker::Begin => {
                                source.paid_related_complex_begin_at(position)
                            }
                            RelatedFieldMarker::Instruction => {
                                source.paid_related_field_at(position, false)
                            }
                        })
                })
            }) {
                return Ok(true);
            }
        }
        for child in program.children.get(index).into_iter().flatten() {
            if holds_scalar_beside_unpaid_field(child, header)? {
                return Ok(true);
            }
        }
    }
    Ok(false)
}

enum RelatedFieldMarker {
    Simple,
    Begin,
    Instruction,
}

/// Whether `raw` holds a Word `fldSimple` or `instrText` element, found by
/// qualified name. A prefix resolves through every declaration in `raw` that
/// is in scope at the element, the element's own and its ancestors', and
/// then through `scope`. A prefix that stays unresolved is read by local
/// name. Text that merely spells those names does not count. A Word
/// `txbxContent` subtree is skipped, because its paragraphs are child
/// programs that are checked beside their own scalars.
fn holds_unpaid_field_element(
    raw: &[u8],
    scope: &BTreeMap<String, String>,
    paid_field: impl Fn(usize, RelatedFieldMarker) -> bool,
) -> bool {
    // A bound namespace must be Word. An unresolved prefix is read by local
    // name, prefix-tolerant.
    let word = |namespace: &quick_xml::name::ResolveResult<'_>| {
        let namespace = match namespace {
            quick_xml::name::ResolveResult::Bound(namespace) => {
                Some(String::from_utf8_lossy(namespace.as_ref()).into_owned())
            }
            quick_xml::name::ResolveResult::Unbound => scope.get("").cloned(),
            quick_xml::name::ResolveResult::Unknown(prefix) => {
                scope.get(&*String::from_utf8_lossy(prefix)).cloned()
            }
        };
        namespace
            .as_deref()
            .is_none_or(|uri| uri == rdocx_oxml::namespace::W_NS)
    };
    let mut reader = quick_xml::reader::NsReader::from_reader(raw);
    let mut instruction_fields = Vec::new();
    loop {
        let position = reader.buffer_position();
        let (element, start) = match reader.read_resolved_event() {
            Ok((namespace, Event::Start(element))) if word(&namespace) => (element, true),
            Ok((namespace, Event::Empty(element))) if word(&namespace) => (element, false),
            Ok((_, Event::Eof)) | Err(_) => return false,
            Ok(_) => continue,
        };
        let paid = |marker| usize::try_from(position).is_ok_and(|at| paid_field(at, marker));
        match element.local_name().as_ref() {
            b"fldSimple" if !paid(RelatedFieldMarker::Simple) => return true,
            b"fldChar" => {
                for attribute in element.attributes().flatten() {
                    let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
                    if local.as_ref() != b"fldCharType" || !word(&namespace) {
                        continue;
                    }
                    let Ok(value) = attribute.decoded_and_normalized_value(
                        quick_xml::XmlVersion::Implicit1_0,
                        element.decoder(),
                    ) else {
                        return true;
                    };
                    match value.as_ref() {
                        "begin" => instruction_fields.push(paid(RelatedFieldMarker::Begin)),
                        "separate" => {
                            if let Some(instruction) = instruction_fields.last_mut() {
                                *instruction = false;
                            }
                        }
                        "end" => {
                            instruction_fields.pop();
                        }
                        _ => {}
                    }
                    break;
                }
            }
            b"instrText"
                if instruction_fields.last() != Some(&true)
                    || !paid(RelatedFieldMarker::Instruction) =>
            {
                return true;
            }
            b"txbxContent" if start => {
                // A malformed subtree ends the read, and the next event
                // reports it.
                let _skipped = reader.read_to_end(element.name());
            }
            _ => {}
        }
    }
}

fn canonical_root_base(
    candidate: &mut Document,
    current: &TemplateProgram,
    pending_drawings: &HashSet<u32>,
    evaluation: &mut TemplateEvaluation<'_, '_>,
) -> NativeProducerResult<TemplateProgram> {
    // Dependency allocation changes identifier occupancy. Canonicalize before
    // reading the owner that publication will check again.
    candidate.prepare_staged_template_package(
        &mut evaluation.operation,
        &mut evaluation.lineage,
        &mut evaluation.sources,
    )?;
    // That prepare keeps only drawings already in the package. Repeated copies
    // still live in the unpublished replacement, so their ids stay reserved.
    candidate.retain_pending_drawing_ids(pending_drawings);
    let mut fresh = candidate
        .template_programs_scoped(
            &mut evaluation.operation,
            &evaluation.lineage,
            &mut evaluation.sources,
        )?
        .into_iter()
        .find(|program| {
            program.part == current.part
                && program.story.kind() == current.story.kind()
                && program.story.owner_index() == current.story.owner_index()
        })
        .ok_or_else(|| template_error("template physical owner disappeared during staging"))?;
    retain_original_template_locations(current, &mut fresh)?;
    Ok(fresh)
}

fn retain_original_template_locations(
    original: &TemplateProgram,
    current: &mut TemplateProgram,
) -> Result<()> {
    if original.part != current.part
        || original.story.kind() != current.story.kind()
        || original.ranges.len() != current.ranges.len()
        || original.table_rows != current.table_rows
        || original.items.len() != current.items.len()
    {
        return Err(template_error(
            "source normalization changed template owner correspondence",
        ));
    }
    for (before, after) in original.items.iter().zip(&mut current.items) {
        if before.kind != after.kind || before.children.len() != after.children.len() {
            return Err(template_error(
                "source normalization changed template item correspondence",
            ));
        }
        after.location = before.location.clone();
        for (before, after) in before.children.iter().zip(&mut after.children) {
            retain_original_template_locations(before, after)?;
        }
    }
    Ok(())
}

fn inherit_template_callback_locations(
    original: &TemplateProgram,
    copied: &TemplateProgram,
    locations: &mut HashMap<crate::ContentLocation, crate::ContentLocation>,
) -> Result<()> {
    fn pairs(
        original: &TemplateProgram,
        copied: &TemplateProgram,
        locations: &HashMap<crate::ContentLocation, crate::ContentLocation>,
        pending: &mut Vec<(crate::ContentLocation, crate::ContentLocation)>,
    ) -> Result<()> {
        if original.story.kind() != copied.story.kind()
            || original.story.owner_index() != copied.story.owner_index()
            || original.ranges.len() != copied.ranges.len()
            || original.table_rows != copied.table_rows
            || original.items.len() != copied.items.len()
        {
            return Err(template_error(
                "copied callback owner correspondence changed",
            ));
        }
        for (a, b) in original.items.iter().zip(&copied.items) {
            if a.kind != b.kind || a.children.len() != b.children.len() {
                return Err(template_error(
                    "copied callback item correspondence changed",
                ));
            }
            if a.kind == TemplateItemKind::Source(crate::StoryItemKind::Paragraph) {
                let public = locations.get(&a.location).ok_or_else(|| {
                    template_error("copied callback has no actual original public identity")
                })?;
                pending.push((b.location.clone(), public.clone()));
            }
            for (a, b) in a.children.iter().zip(&b.children) {
                pairs(a, b, locations, pending)?;
            }
        }
        Ok(())
    }
    // The caller selects these programs only from the actual allocation origin.
    let mut pending = Vec::new();
    pairs(original, copied, locations, &mut pending)?;
    for (key, value) in &pending {
        if locations.get(key).is_some_and(|previous| previous != value) {
            return Err(template_error(
                "copied callback identity conflicts with its origin",
            ));
        }
    }
    for (key, value) in pending {
        locations.insert(key, value);
    }
    Ok(())
}

type CheckedTextBoxParts = (
    BTreeMap<String, HashSet<usize>>,
    BTreeMap<String, Option<crate::StoryKind>>,
);

fn collect_checked_text_boxes(programs: &[TemplateProgram]) -> Result<CheckedTextBoxParts> {
    fn visit(
        program: &TemplateProgram,
        parts: &mut BTreeMap<String, HashSet<usize>>,
        roots: &mut BTreeMap<String, Option<crate::StoryKind>>,
    ) -> Result<()> {
        let kind = program.story.kind();
        if !matches!(
            kind,
            crate::StoryKind::TextBox | crate::StoryKind::TableCell
        ) {
            roots
                .entry(program.part.clone())
                .and_modify(|known| {
                    if *known != Some(kind) {
                        *known = None;
                    }
                })
                .or_insert(Some(kind));
        }
        let physical_textbox = kind == crate::StoryKind::TextBox
            && matches!(
                Reader::from_reader(program.content.bytes()?).read_event(),
                Ok(Event::Start(ref start) | Event::Empty(ref start))
                    if matches_local_name(start.name().as_ref(), b"txbxContent")
            );
        if physical_textbox {
            parts
                .entry(program.part.clone())
                .or_default()
                .insert(program.story.owner_index());
        }
        for item in &program.items {
            for child in &item.children {
                visit(child, parts, roots)?;
            }
        }
        Ok(())
    }
    let mut checked = BTreeMap::new();
    let mut roots = BTreeMap::new();
    for program in programs {
        visit(program, &mut checked, &mut roots)?;
    }
    Ok((checked, roots))
}

fn prepare_unowned_textbox_edits<'a>(
    document: &Document,
    programs: &[TemplateProgram],
    data: &'a Value,
    versioned: bool,
    has_formatter: bool,
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'a>,
    lineage: &TemplateWordLineage<'a>,
    main_sources: &mut crate::document::TemplateMainSources,
) -> NativeProducerResult<(Vec<ScopedPartRewrite>, usize)> {
    let (checked, roots) = collect_checked_text_boxes(programs)?;
    let ranges_for = |part: &str, bytes: &[u8]| -> Result<Vec<std::ops::Range<usize>>> {
        if let Some(indices) = checked.get(part) {
            let root = roots.get(part).copied().flatten().ok_or_else(|| {
                template_error("checked text-box root correspondence is missing or ambiguous")
            })?;
            crate::document::template_text_box_ranges(bytes, root, indices)
        } else {
            Ok(Vec::new())
        }
    };
    let mut terminal = None;
    let raw_parts = document.raw_text_bearing_part_names();
    if raw_parts.len() == 1
        && raw_parts[0].0 == document.doc_part_name
        && let Some((source, identity)) = main_sources.active_reader_continuity(document)
        && operation.document_read_identity_is_current(source, identity)?
    {
        let ranges = ranges_for(&document.doc_part_name, source.as_bytes())?;
        if let Some(texts) = NativeProducerFailure::lower(
            operation.discover_original_template_textboxes_from_read_with_work_outcome(
                &document.document,
                source,
                identity,
                &ranges,
            ),
        )? {
            #[cfg(test)]
            SCALAR_DISCOVERIES.set(SCALAR_DISCOVERIES.get() + 1);
            if texts.is_empty() {
                return Ok((Vec::new(), 0));
            }
            terminal = Some((Arc::clone(source), ranges, texts));
        }
    }
    let mut edits = Vec::new();
    let mut count = 0;
    let (parts, mut terminal_texts) = if let Some((source, ranges, texts)) = terminal {
        (
            vec![(document.doc_part_name.clone(), source)],
            Some((ranges, texts)),
        )
    } else {
        (
            document.template_raw_sources_scoped(operation, lineage, main_sources)?,
            None,
        )
    };
    for (part, original) in parts {
        let (ranges, discovered, sources) = if let Some((ranges, texts)) = terminal_texts.take() {
            (ranges, None, texts)
        } else {
            let ranges = ranges_for(&part, original.as_bytes())?;
            let (discovered, _, texts) = NativeProducerFailure::lower(
                operation.replace_original_template_literals_with_work_outcome(
                    &original,
                    &ranges,
                    &[],
                ),
            )?;
            (ranges, Some(discovered), texts)
        };
        let mut operands = BTreeMap::<String, (String, Vec<&'a Value>)>::new();
        for source in sources {
            for token in scalar_tokens(&source, versioned)? {
                let mut dependencies = Vec::new();
                let value = match token.value {
                    ScalarValue::Literal(value) => value.to_owned(),
                    ScalarValue::Expression(expression) => {
                        if has_formatter {
                            return Err(template_error(&format!(
                                "raw textbox scalar in {part} has no checked original Word paragraph context for a formatter; use render_template_versioned"
                            )).into());
                        }
                        count += 1;
                        if versioned {
                            expression_text_in(
                                &expression,
                                data,
                                &[],
                                operation,
                                Some(&mut dependencies),
                            )?
                        } else {
                            let path = expression
                                .path
                                .iter()
                                .map(|step| match step {
                                    PathStep::Key(key) => key.clone(),
                                    PathStep::Index(_) => unreachable!(),
                                })
                                .collect::<Vec<_>>();
                            match resolve_value(data, &[], &path, operation)? {
                                ResolvedValue::Value(value) => {
                                    dependencies.push(value);
                                    scalar_text(value, &path, operation)?
                                }
                                ResolvedValue::Deferred => unreachable!(),
                            }
                        }
                    }
                };
                oxml_core::xml::reject_non_xml_characters(
                    "raw textbox template replacement",
                    &value,
                )?;
                operands.insert(source[token.range].to_owned(), (value, dependencies));
            }
        }
        if operands.is_empty() {
            if let Some(discovered) = discovered {
                if programs.iter().any(|program| {
                    matches!(
                        program.story.kind(),
                        crate::StoryKind::Header | crate::StoryKind::Footer
                    ) && program.part == part
                }) {
                    // Discovery made no edits. Keep the exact original
                    // Header Source already retained by the grammar inventory.
                    document.template_retain_raw_source(&part, original, main_sources)?;
                } else {
                    document.template_retain_raw_source(&part, discovered, main_sources)?;
                }
            }
            continue;
        }
        let operands = operands
            .iter()
            .map(|(key, (value, dependencies))| {
                (key.as_str(), value.as_str(), dependencies.as_slice())
            })
            .collect::<Vec<_>>();
        let (rendered, _, _) = NativeProducerFailure::lower(
            operation.replace_original_template_literals_with_work_outcome(
                discovered.as_ref().unwrap_or(&original),
                &ranges,
                &operands,
            ),
        )?;
        if rendered.as_bytes() != original.as_bytes() {
            let current = (part == document.doc_part_name
                && document.template_original_main_source_is_live(main_sources, &original))
            .then(|| Arc::clone(&original));
            let retained =
                NativeProducerFailure::lower(operation.repeat_source_with_work_outcome(&original))?;
            let original =
                NativeProducerFailure::lower(operation.finish_source_with_work_outcome(retained))?;
            edits.push((part, original, rendered, current));
        } else {
            document.template_retain_raw_source(&part, rendered, main_sources)?;
        }
    }
    Ok((edits, count))
}

pub(crate) fn template_operation<'a>(
    document: &'a Document,
    records: &'a crate::document::TemplateWordRecordInputs,
    input: rdocx_oxml::document::TemplateBodyInput<'a>,
) -> Result<rdocx_oxml::document::ScopedWordOperation<'a>> {
    let mut current_paragraphs = Vec::new();
    crate::document::visit_body_paragraphs(
        &document.document.body.content,
        false,
        &mut |paragraph| {
            current_paragraphs.push(paragraph);
        },
    );
    for note in &document.footnotes.footnotes {
        for paragraph in &note.paragraphs {
            crate::document::visit_paragraph(paragraph, false, &mut |paragraph| {
                current_paragraphs.push(paragraph);
            });
        }
    }
    if let Some(glossary) = &document.glossary {
        for part in &glossary.doc_parts {
            crate::document::visit_body_paragraphs(&part.body.content, false, &mut |paragraph| {
                current_paragraphs.push(paragraph);
            });
        }
    }
    if let Some(comments) = &document.comments {
        for comment in &comments.comments {
            current_paragraphs.extend(comment.paragraphs.iter());
        }
    }
    let mut current_bodies = vec![&document.document.body];
    let mut current_word_sources = Vec::new();
    if let Some(glossary) = &document.glossary {
        current_word_sources.push(glossary.retained_xml());
        for part in &glossary.doc_parts {
            current_bodies.push(&part.body);
            current_word_sources.push(part.retained_xml());
        }
    }
    if let Some(comments) = &document.comments {
        current_word_sources.extend(comments.extra_xml.iter().map(|(_, raw)| raw.as_slice()));
        for comment in &comments.comments {
            current_word_sources.extend(comment.extra_xml.iter().map(|(_, raw)| raw.as_slice()));
        }
    }
    current_word_sources.extend(records.records());
    Ok(
        rdocx_oxml::document::ScopedWordOperation::with_template_word_inputs_with_body_work(
            document
                .package
                .parts
                .iter()
                .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
                .collect(),
            current_paragraphs,
            current_bodies,
            Vec::new(),
            Vec::new(),
            current_word_sources,
            input,
        )?,
    )
}

struct TemplateNoteSourceBytes {
    package: std::sync::Weak<Vec<u8>>,
    source: std::sync::Weak<rdocx_oxml::document::ScopedWordSource>,
    unchanged: bool,
}

/// Keep an original Note's genuine installed bytes if the execution has no work for it.
fn keep_installed_template_note(
    candidate: &Document,
    sources: &crate::document::TemplateMainSources,
    original: &TemplateProgram,
    current: &TemplateProgram,
    blocks: &[ExecutedBlock<'_>],
    checked_parts: &mut HashMap<String, TemplateNoteSourceBytes>,
) -> Result<bool> {
    if matches!(
        current.story.kind(),
        crate::StoryKind::Footnote | crate::StoryKind::Endnote
    ) && current.story.kind() == original.story.kind()
        && current.story.owner_index() == original.story.owner_index()
        && current.part == original.part
        && !current.required_paragraph
        && !current.table_rows
        && blocks.len() == current.items.len()
        && blocks.iter().enumerate().all(|(position, block)| {
            matches!(block, ExecutedBlock::Item { index, children, scalars }
                if *index == position && children.is_empty() && scalars.is_empty())
        })
        && let [range] = current.ranges.as_slice()
        && let Some((parent, exact)) = current.content.scoped_piece(0..range.len())?
        && exact == *range
        && let Some(stored) = candidate.package.get_part_shared(&current.part)
        && let Some(installed) = sources.related_source(&current.part, stored)
        && std::ptr::eq(parent, installed.as_ref())
    {
        let package = Arc::downgrade(stored);
        let source = Arc::downgrade(installed);
        let unchanged = if let Some(prior) = checked_parts.get(&current.part)
            && prior.package.ptr_eq(&package)
            && prior.source.ptr_eq(&source)
        {
            prior.unchanged
        } else {
            let unchanged = parent.as_bytes() == stored.as_slice();
            checked_parts.insert(
                current.part.clone(),
                TemplateNoteSourceBytes {
                    package,
                    source,
                    unchanged,
                },
            );
            unchanged
        };
        return Ok(unchanged && original.content.bytes()? == current.content.bytes()?);
    }
    Ok(false)
}

#[allow(clippy::type_complexity)] // Same non-static formatter contract as the evaluation field.
pub(crate) fn render_grammar(
    document: &mut Document,
    data: &Value,
    versioned: bool,
    formatter: Option<
        &mut dyn FnMut(
            &TemplateFormatContext<'_>,
            &mut crate::MailMergeFormattedText,
        ) -> Result<()>,
    >,
) -> Result<usize> {
    render_grammar_with_producer_outcome(document, data, versioned, formatter).map_err(|failure| {
        match failure {
            NativeProducerFailure::Ordinary(error) => error,
            NativeProducerFailure::NormalizedWork(_) => {
                template_error("a rendered field needs more work than the template admitted")
            }
        }
    })
}

type TemplateOwnerKey = (crate::StoryKind, String, usize);
type TemplateNoteKey = (crate::StoryKind, String, i32);

#[derive(Clone)]
struct TemplateNoteSite {
    target: FragmentTemplateReference,
    order: Vec<usize>,
    remaining: Vec<String>,
    begins_in_related_root: bool,
}

impl TemplateNoteSite {
    fn copy_with_prefix(&self, prefix: &[usize]) -> Result<Self> {
        let count = self
            .order
            .len()
            .checked_add(prefix.len())
            .ok_or_else(|| template_error("template note site order exceeds address space"))?;
        let mut order = Vec::new();
        order
            .try_reserve_exact(count)
            .map_err(template_note_graph_allocation)?;
        order.extend_from_slice(prefix);
        order.extend_from_slice(&self.order);
        Ok(Self {
            target: self.target,
            order,
            remaining: copy_template_note_names(&self.remaining)?,
            begins_in_related_root: self.begins_in_related_root,
        })
    }
}

struct TemplateNoteRoute {
    remaining: Vec<String>,
    begins_in_related_root: bool,
}

struct TemplateRelatedNoteSites {
    owner: crate::StoryId,
    ranges: Vec<std::ops::Range<usize>>,
    source: std::sync::Weak<rdocx_oxml::document::ScopedWordSource>,
    sites: Vec<TemplateNoteSite>,
}

struct CopiedRelatedNoteSites {
    origin: TemplateOwnerKey,
    package: std::sync::Weak<Vec<u8>>,
    source: std::sync::Weak<rdocx_oxml::document::ScopedWordSource>,
    targets: Vec<FragmentTemplateReference>,
}

#[derive(Default)]
struct TemplateNoteRouting<'data> {
    sources: HashMap<TemplateNoteKey, Vec<TemplateNoteSite>>,
    related_sources: HashMap<TemplateOwnerKey, TemplateRelatedNoteSites>,
    copied_related_sources: HashMap<TemplateOwnerKey, CopiedRelatedNoteSites>,
    pending: HashMap<TemplateNoteKey, Vec<Scope<'data>>>,
}

struct TemplateNoteEdge {
    ordinal: usize,
    target: usize,
    site: TemplateNoteSite,
}

struct TemplateNoteGraph {
    edges: Vec<Vec<TemplateNoteEdge>>,
    incoming: Vec<Vec<(usize, usize)>>,
}

#[cfg(test)]
#[derive(Debug, Default)]
struct TemplateNoteGraphWork {
    searches: usize,
    distance_slot_reads: usize,
    settled: usize,
    incoming_edges: usize,
    candidate_routes: usize,
    reachability_pops: usize,
    blocked_path_revisits: usize,
    maximum_vertices: usize,
    maximum_edges: usize,
    maximum_adjacency_slots: usize,
    maximum_distance_slots: usize,
    maximum_frontier: usize,
    maximum_frontier_slots: usize,
    maximum_sets_slots: usize,
}

#[cfg(test)]
thread_local! {
    static F339_NOTE_GRAPH_WORK: std::cell::RefCell<Option<TemplateNoteGraphWork>> = const { std::cell::RefCell::new(None) };
}

#[cfg(test)]
fn observe_template_note_graph_work(record: impl FnOnce(&mut TemplateNoteGraphWork)) {
    F339_NOTE_GRAPH_WORK.with(|slot| {
        if let Some(work) = slot.borrow_mut().as_mut() {
            record(work);
        }
    });
}

fn template_note_graph_allocation(error: std::collections::TryReserveError) -> Error {
    template_error(&format!(
        "template note route storage allocation failed: {error}"
    ))
}

impl TemplateNoteGraph {
    fn new(notes: usize, comments: usize) -> Result<Self> {
        let nodes = notes
            .checked_add(comments)
            .and_then(|total| total.checked_add(1))
            .ok_or_else(|| {
                template_error("template note route vertex count exceeds address space")
            })?;
        let mut edges = Vec::new();
        edges
            .try_reserve_exact(nodes)
            .map_err(template_note_graph_allocation)?;
        edges.resize_with(nodes, Vec::new);
        let mut incoming = Vec::new();
        incoming
            .try_reserve_exact(nodes)
            .map_err(template_note_graph_allocation)?;
        incoming.resize_with(nodes, Vec::new);
        Ok(Self { edges, incoming })
    }

    fn add(&mut self, from: usize, target: usize, site: TemplateNoteSite) -> Result<()> {
        self.incoming[target]
            .try_reserve(1)
            .map_err(template_note_graph_allocation)?;
        self.edges[from]
            .try_reserve(1)
            .map_err(template_note_graph_allocation)?;
        self.incoming[target].push((from, site.remaining.len()));
        let ordinal = self.edges[from].len();
        self.edges[from].push(TemplateNoteEdge {
            ordinal,
            target,
            site,
        });
        Ok(())
    }

    fn order(&mut self) {
        for edges in &mut self.edges {
            edges.sort_unstable_by(|left, right| {
                left.site
                    .order
                    .cmp(&right.site.order)
                    .then(left.ordinal.cmp(&right.ordinal))
            });
        }
    }

    fn choose(&self, target: usize) -> Result<Option<TemplateNoteRoute>> {
        #[cfg(test)]
        observe_template_note_graph_work(|work| {
            work.searches += 1;
            work.maximum_vertices = work.maximum_vertices.max(self.edges.len());
            work.maximum_edges = work
                .maximum_edges
                .max(self.edges.iter().map(Vec::len).sum());
            let slots = self.edges.iter().map(Vec::capacity).sum::<usize>()
                + self.incoming.iter().map(Vec::capacity).sum::<usize>();
            work.maximum_adjacency_slots = work.maximum_adjacency_slots.max(slots);
        });
        let mut distance = Vec::new();
        distance
            .try_reserve_exact(self.edges.len())
            .map_err(template_note_graph_allocation)?;
        distance.resize(self.edges.len(), None);
        let mut settled = HashSet::new();
        settled
            .try_reserve(self.edges.len())
            .map_err(template_note_graph_allocation)?;
        distance[target] = Some(0usize);
        while let Some((node, weight)) = distance
            .iter()
            .enumerate()
            .filter_map(|(node, weight)| {
                #[cfg(test)]
                observe_template_note_graph_work(|work| work.distance_slot_reads += 1);
                (!settled.contains(&node)).then_some((node, (*weight)?))
            })
            .min_by_key(|(node, weight)| (*weight, *node))
        {
            settled.insert(node);
            #[cfg(test)]
            observe_template_note_graph_work(|work| work.settled += 1);
            for &(from, cost) in &self.incoming[node] {
                #[cfg(test)]
                observe_template_note_graph_work(|work| work.incoming_edges += 1);
                let next = weight
                    .checked_add(cost)
                    .ok_or_else(|| template_error("note reference depth exceeds address space"))?;
                if distance[from].is_none_or(|prior| next < prior) {
                    distance[from] = Some(next);
                }
            }
        }
        if distance[0].is_none() {
            return Ok(None);
        }
        let tight = |from, edge: &TemplateNoteEdge| {
            distance[edge.target]
                .and_then(|value| value.checked_add(edge.site.remaining.len()))
                .is_some_and(|value| Some(value) == distance[from])
        };
        let mut node = 0;
        let mut remaining = Vec::new();
        let mut begins_in_related_root = false;
        let mut visited = HashSet::new();
        visited
            .try_reserve(self.edges.len())
            .map_err(template_note_graph_allocation)?;
        visited.insert(0);
        let mut reachable = HashSet::new();
        reachable
            .try_reserve(self.edges.len())
            .map_err(template_note_graph_allocation)?;
        let mut queue = Vec::new();
        #[cfg(test)]
        observe_template_note_graph_work(|work| {
            work.maximum_sets_slots = work
                .maximum_sets_slots
                .max(settled.capacity() + visited.capacity() + reachable.capacity());
            work.maximum_distance_slots = work.maximum_distance_slots.max(distance.capacity());
        });
        while node != target {
            let mut selected = None;
            for edge in self.edges[node]
                .iter()
                .filter(|edge| !visited.contains(&edge.target) && tight(node, edge))
            {
                queue.clear();
                queue
                    .try_reserve(1)
                    .map_err(template_note_graph_allocation)?;
                queue.push(edge.target);
                reachable.clear();
                reachable.extend(visited.iter().copied());
                #[cfg(test)]
                observe_template_note_graph_work(|work| {
                    work.candidate_routes += 1;
                    work.maximum_frontier = work.maximum_frontier.max(queue.len());
                    work.maximum_frontier_slots = work.maximum_frontier_slots.max(queue.capacity());
                });
                while let Some(candidate) = queue.pop() {
                    #[cfg(test)]
                    observe_template_note_graph_work(|work| {
                        work.reachability_pops += 1;
                        work.blocked_path_revisits += usize::from(visited.contains(&candidate));
                    });
                    if candidate == target {
                        selected = Some(edge);
                        break;
                    }
                    if reachable.insert(candidate) {
                        for outgoing in self.edges[candidate]
                            .iter()
                            .filter(|edge| tight(candidate, edge))
                        {
                            queue
                                .try_reserve(1)
                                .map_err(template_note_graph_allocation)?;
                            queue.push(outgoing.target);
                        }
                        #[cfg(test)]
                        observe_template_note_graph_work(|work| {
                            work.maximum_frontier = work.maximum_frontier.max(queue.len());
                            work.maximum_frontier_slots =
                                work.maximum_frontier_slots.max(queue.capacity());
                        });
                    }
                }
                if selected.is_some() {
                    break;
                }
            }
            let edge = selected
                .ok_or_else(|| template_error("selected note reference has no simple route"))?;
            remaining
                .try_reserve(edge.site.remaining.len())
                .map_err(template_note_graph_allocation)?;
            for name in &edge.site.remaining {
                remaining.push(copy_template_note_name(name)?);
            }
            if node == 0 {
                begins_in_related_root = edge.site.begins_in_related_root;
            }
            node = edge.target;
            visited.insert(node);
        }
        Ok(Some(TemplateNoteRoute {
            remaining,
            begins_in_related_root,
        }))
    }
}

fn copy_template_note_name(name: &str) -> Result<String> {
    let mut copy = String::new();
    copy.try_reserve_exact(name.len())
        .map_err(template_note_graph_allocation)?;
    copy.push_str(name);
    Ok(copy)
}

fn copy_template_note_names(names: &[String]) -> Result<Vec<String>> {
    let mut copy = Vec::new();
    copy.try_reserve_exact(names.len())
        .map_err(template_note_graph_allocation)?;
    for name in names {
        copy.push(copy_template_note_name(name)?);
    }
    Ok(copy)
}

fn note_scopes<'data>(bound: &[Scope<'data>], remaining: Vec<String>) -> Result<Vec<Scope<'data>>> {
    let count = bound
        .len()
        .checked_add(remaining.len())
        .ok_or_else(|| template_error("template note scope count exceeds address space"))?;
    let mut scopes = Vec::new();
    scopes
        .try_reserve_exact(count)
        .map_err(template_note_graph_allocation)?;
    for scope in bound {
        scopes.push(Scope {
            name: copy_template_note_name(&scope.name)?,
            value: scope.value,
            deferred: scope.deferred,
        });
    }
    scopes.extend(remaining.into_iter().map(|name| Scope {
        name,
        value: None,
        deferred: true,
    }));
    Ok(scopes)
}

struct PhysicalTemplateNoteOccurrence {
    at: usize,
    target: FragmentTemplateReference,
    site: Option<TemplateNoteSite>,
}

pub(crate) fn template_note_tokens_present(bytes: &[u8]) -> bool {
    [
        b"footnoteReference".as_slice(),
        b"endnoteReference",
        b"commentRangeStart",
        b"commentReference",
    ]
    .into_iter()
    .any(|name| {
        bytes.windows(name.len() + 2).any(|word| {
            matches!(word[0], b'<' | b':')
                && &word[1..=name.len()] == name
                && (word[name.len() + 1].is_ascii_whitespace()
                    || matches!(word[name.len() + 1], b'/' | b'>'))
        })
    })
}

fn template_item_note_occurrences(
    item: &TemplateProgramItem,
    observation: FragmentNoteObservation,
) -> Result<Vec<PhysicalTemplateNoteOccurrence>> {
    let bytes = item.raw.bytes()?;
    if !template_note_tokens_present(bytes) {
        return Ok(Vec::new());
    }
    if bytes.len() != item.range.len() {
        return Err(template_error(
            "template note reference item is outside its physical frame",
        ));
    }
    // Resolve names against the checked source scope and keep raw offsets.
    // This is metadata observation and has no namespace materialization debit.
    #[cfg(test)]
    F339_RAW_NOTE_SCANS.set(F339_RAW_NOTE_SCANS.get() + 1);
    let positions = crate::field::fragment_note_occurrences(bytes, &item.scope, observation)?;
    let mut physical = Vec::new();
    physical
        .try_reserve_exact(positions.len())
        .map_err(template_note_graph_allocation)?;
    for (position, target) in positions {
        let at = item
            .range
            .start
            .checked_add(position)
            .filter(|&at| item.range.contains(&at))
            .ok_or_else(|| {
                template_error("template note reference escaped its physical source range")
            })?;
        physical.push(PhysicalTemplateNoteOccurrence {
            at,
            target,
            site: None,
        });
    }
    Ok(physical)
}

fn template_note_item_ranges<'a>(
    primary: &'a std::ops::Range<usize>,
    aliases: &'a TemplateAliasSlots,
) -> impl Iterator<Item = &'a std::ops::Range<usize>> {
    let key = (primary.start, primary.end);
    let index = aliases.partition_point(|(range, _)| (range.start, range.end) < key);
    let copies = aliases
        .get(index)
        .filter(|(original, _)| original == primary)
        .map(|(_, copies)| copies.as_slice())
        .unwrap_or_default();
    std::iter::once(primary).chain(copies)
}

fn template_note_positions_in<'a>(
    physical: &'a mut [PhysicalTemplateNoteOccurrence],
    range: &std::ops::Range<usize>,
) -> &'a mut [PhysicalTemplateNoteOccurrence] {
    // The raw XML reader emits positions in ascending physical order.
    let start = physical.partition_point(|occurrence| occurrence.at < range.start);
    let remaining = &mut physical[start..];
    let end = remaining.partition_point(|occurrence| occurrence.at < range.end);
    &mut remaining[..end]
}

#[allow(clippy::too_many_arguments)]
fn bind_template_note_sites(
    program: &ParsedProgram<'_>,
    current: &TemplateProgram,
    blocks: &[Block<usize>],
    offset: usize,
    order: &mut Vec<usize>,
    remaining: &mut Vec<String>,
    aliases: &TemplateAliasSlots,
    physical: &mut [PhysicalTemplateNoteOccurrence],
) -> Result<()> {
    let aliases = if current.alias_slots.is_empty() {
        aliases
    } else {
        &current.alias_slots
    };
    for (position, block) in blocks.iter().enumerate() {
        order
            .try_reserve(1)
            .map_err(template_note_graph_allocation)?;
        order.push(position);
        match block {
            Block::Item { value, .. } => {
                let actual = value
                    .checked_sub(offset)
                    .and_then(|index| current.items.get(index))
                    .ok_or_else(|| {
                        template_error("note reference site escaped its selected items")
                    })?;
                let children = &program.children[*value];
                if actual.kind != program.source.items[*value].kind
                    || actual.children.len() != children.len()
                {
                    return Err(template_error(
                        "note reference child correspondence changed",
                    ));
                }
                for range in template_note_item_ranges(&actual.range, aliases) {
                    for reference in template_note_positions_in(physical, range) {
                        let count = order.len().checked_add(1).ok_or_else(|| {
                            template_error("physical note site order exceeds address space")
                        })?;
                        let mut physical_order = Vec::new();
                        physical_order
                            .try_reserve_exact(count)
                            .map_err(template_note_graph_allocation)?;
                        physical_order.push(reference.at);
                        physical_order.extend_from_slice(order);
                        reference.site = Some(TemplateNoteSite {
                            target: reference.target,
                            order: physical_order,
                            remaining: copy_template_note_names(remaining)?,
                            begins_in_related_root: false,
                        });
                    }
                }
                for (index, (child, actual)) in children.iter().zip(&actual.children).enumerate() {
                    for range in actual
                        .ranges
                        .iter()
                        .flat_map(|range| template_note_item_ranges(range, aliases))
                    {
                        for reference in template_note_positions_in(physical, range) {
                            // The checked child supplies this occurrence's grammar.
                            reference.site = None;
                        }
                    }
                    order
                        .try_reserve(1)
                        .map_err(template_note_graph_allocation)?;
                    order.push(index);
                    bind_template_note_sites(
                        child,
                        actual,
                        &child.blocks,
                        0,
                        order,
                        remaining,
                        aliases,
                        physical,
                    )?;
                    order.pop();
                }
            }
            Block::For { name, body, .. } => {
                remaining
                    .try_reserve(1)
                    .map_err(template_note_graph_allocation)?;
                remaining.push(copy_template_note_name(name)?);
                bind_template_note_sites(
                    program, current, body, offset, order, remaining, aliases, physical,
                )?;
                remaining.pop();
            }
            Block::If { body, .. } => {
                bind_template_note_sites(
                    program, current, body, offset, order, remaining, aliases, physical,
                )?;
            }
        }
        order.pop();
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn template_note_sites(
    program: &ParsedProgram<'_>,
    current: &TemplateProgram,
    blocks: &[Block<usize>],
    offset: usize,
    order: &mut Vec<usize>,
    remaining: &mut Vec<String>,
    observation: FragmentNoteObservation,
    sites: &mut Vec<TemplateNoteSite>,
) -> Result<()> {
    for (position, block) in blocks.iter().enumerate() {
        match block {
            Block::Item { value, .. } => {
                let item = value
                    .checked_sub(offset)
                    .and_then(|index| current.items.get(index))
                    .ok_or_else(|| {
                        template_error("note reference site escaped its selected items")
                    })?;
                let mut physical = template_item_note_occurrences(item, observation)?;
                if physical.is_empty() {
                    continue;
                }
                order
                    .try_reserve(1)
                    .map_err(template_note_graph_allocation)?;
                order.push(position);
                bind_template_note_sites(
                    program,
                    current,
                    std::slice::from_ref(block),
                    offset,
                    order,
                    remaining,
                    &current.alias_slots,
                    &mut physical,
                )?;
                order.pop();
                sites
                    .try_reserve(physical.len())
                    .map_err(template_note_graph_allocation)?;
                for reference in physical {
                    sites.push(reference.site.ok_or_else(|| {
                        template_error("physical note reference has no checked template item")
                    })?);
                }
            }
            Block::For { name, body, .. } => {
                remaining
                    .try_reserve(1)
                    .map_err(template_note_graph_allocation)?;
                remaining.push(copy_template_note_name(name)?);
                order
                    .try_reserve(1)
                    .map_err(template_note_graph_allocation)?;
                order.push(position);
                template_note_sites(
                    program,
                    current,
                    body,
                    offset,
                    order,
                    remaining,
                    observation,
                    sites,
                )?;
                order.pop();
                remaining.pop();
            }
            Block::If { body, .. } => {
                order
                    .try_reserve(1)
                    .map_err(template_note_graph_allocation)?;
                order.push(position);
                template_note_sites(
                    program,
                    current,
                    body,
                    offset,
                    order,
                    remaining,
                    observation,
                    sites,
                )?;
                order.pop();
            }
        }
    }
    Ok(())
}

fn template_repeat_body<'p>(
    blocks: &'p [Block<usize>],
    selected: &std::ops::Range<usize>,
    replaced: &std::ops::Range<usize>,
) -> Option<&'p [Block<usize>]> {
    blocks.iter().find_map(|block| match block {
        Block::For {
            source_range,
            replacement_range,
            body,
            ..
        } => {
            if source_range == selected && replacement_range == replaced {
                Some(body.as_slice())
            } else {
                template_repeat_body(body, selected, replaced)
            }
        }
        Block::If { body, .. } => template_repeat_body(body, selected, replaced),
        Block::Item { .. } => None,
    })
}

fn template_comment_anchor(reference: FragmentTemplateReference) -> Option<i32> {
    match reference {
        CommentStart(id) | CommentMark(id) => Some(id),
        Note(..) => None,
    }
}

fn template_reference_edges(
    graph: &mut TemplateNoteGraph,
    root: usize,
    sites: impl IntoIterator<Item = Result<TemplateNoteSite>>,
    note_nodes: &HashMap<(crate::StoryKind, i32), usize>,
    comment_nodes: &HashMap<i32, usize>,
    root_comment_scope: bool,
) -> Result<()> {
    let mut selected_sites = Vec::new();
    for site in sites {
        selected_sites
            .try_reserve(1)
            .map_err(template_note_graph_allocation)?;
        selected_sites.push(site?);
    }
    // The admitted paired range uses its start as the anchor. A reference
    // marker without a paired range is itself a physical anchor.
    let mut paired = HashSet::new();
    for site in &selected_sites {
        if let CommentStart(id) = site.target {
            paired
                .try_reserve(1)
                .map_err(template_note_graph_allocation)?;
            paired.insert(id);
        }
    }
    for mut site in selected_sites {
        let target = match site.target {
            Note(kind, id) => note_nodes.get(&(kind, id)),
            CommentStart(id) => comment_nodes.get(&id),
            CommentMark(id) if !paired.contains(&id) => comment_nodes.get(&id),
            _ => None,
        };
        let Some(&target) = target else {
            continue;
        };
        let from = if root_comment_scope && template_comment_anchor(site.target).is_some() {
            site.remaining.clear();
            0
        } else {
            root
        };
        graph.add(from, target, site)?;
    }
    Ok(())
}

fn template_comment_note_site(
    target: FragmentTemplateReference,
    position: [usize; 2],
) -> Result<TemplateNoteSite> {
    let mut order = Vec::new();
    order
        .try_reserve_exact(position.len())
        .map_err(template_note_graph_allocation)?;
    order.extend(position);
    Ok(TemplateNoteSite {
        target,
        order,
        remaining: Vec::new(),
        begins_in_related_root: false,
    })
}

fn template_comment_vertices(
    graph: &TemplateNoteGraph,
    notes: usize,
    comments: &crate::field::FragmentTemplateComments,
) -> Result<HashMap<i32, usize>> {
    let mut vertices = HashMap::new();
    vertices
        .try_reserve(comments.owners.len())
        .map_err(template_note_graph_allocation)?;
    // `TemplateNoteGraph::new` checked root + notes + comments as one count.
    for ((id, _), vertex) in comments.owners.iter().zip(notes + 1..graph.edges.len()) {
        vertices.insert(*id, vertex);
    }
    Ok(vertices)
}

fn template_comment_edges(
    graph: &mut TemplateNoteGraph,
    comments: &crate::field::FragmentTemplateComments,
    notes: &HashMap<(crate::StoryKind, i32), usize>,
    comment_nodes: &HashMap<i32, usize>,
) -> Result<()> {
    for &(parent, reply, ordinal) in &comments.replies {
        if let (Some(&from), Some(&target)) =
            (comment_nodes.get(&parent), comment_nodes.get(&reply))
        {
            graph.add(
                from,
                target,
                template_comment_note_site(CommentMark(reply), [1, ordinal])?,
            )?;
        }
    }
    for (id, occurrences) in &comments.owners {
        template_reference_edges(
            graph,
            comment_nodes[id],
            occurrences
                .rows
                .iter()
                .copied()
                .enumerate()
                .map(|(ordinal, target)| template_comment_note_site(target, [0, ordinal])),
            notes,
            comment_nodes,
            false,
        )?;
    }
    Ok(())
}

impl<'data> TemplateNoteRouting<'data> {
    fn originals(
        &mut self,
        programs: &[ParsedProgram<'_>],
        identities: &[(crate::StoryKind, String, i32, usize)],
        document: &Document,
    ) -> Result<HashMap<TemplateOwnerKey, Vec<Scope<'data>>>> {
        if identities.is_empty() {
            return Ok(HashMap::new());
        }
        let mut targets = HashMap::new();
        let mut owners = HashMap::new();
        targets
            .try_reserve(identities.len())
            .map_err(template_note_graph_allocation)?;
        owners
            .try_reserve(identities.len())
            .map_err(template_note_graph_allocation)?;
        for (node, (kind, part, id, owner)) in identities.iter().enumerate() {
            let node = node + 1;
            if targets.insert((*kind, *id), node).is_some() {
                return Err(template_error(
                    "original note reference has multiple owning parts",
                ));
            }
            owners.insert(
                (*kind, copy_template_note_name(part)?, *owner),
                (node, (*kind, copy_template_note_name(part)?, *id)),
            );
        }
        let mut all_sites = Vec::new();
        all_sites
            .try_reserve_exact(programs.len())
            .map_err(template_note_graph_allocation)?;
        for (root, program) in programs.iter().enumerate() {
            let mut sites = Vec::new();
            template_note_sites(
                program,
                program.source,
                &program.blocks,
                0,
                &mut vec![root],
                &mut Vec::new(),
                FragmentNoteObservation::OriginalGraph,
                &mut sites,
            )?;
            for site in &mut sites {
                site.order
                    .try_reserve(1)
                    .map_err(template_note_graph_allocation)?;
                site.order.insert(0, root);
            }
            all_sites.push((program.source, sites));
        }
        let mut anchor_ids = Vec::new();
        for id in all_sites
            .iter()
            .flat_map(|(_, sites)| sites.iter())
            .filter_map(|site| template_comment_anchor(site.target))
        {
            anchor_ids
                .try_reserve(1)
                .map_err(template_note_graph_allocation)?;
            anchor_ids.push(id);
        }
        let comments = crate::field::original_template_comment_dependencies(document, &anchor_ids)?;
        let mut graph = TemplateNoteGraph::new(identities.len(), comments.owners.len())?;
        let comment_nodes = template_comment_vertices(&graph, identities.len(), &comments)?;
        template_comment_edges(&mut graph, &comments, &targets, &comment_nodes)?;
        for (program, sites) in all_sites {
            let key = template_owner_key(program);
            let owner = owners.get(&key);
            template_reference_edges(
                &mut graph,
                owner.map_or(0, |(node, _)| *node),
                sites.iter().map(|site| site.copy_with_prefix(&[])),
                &targets,
                &comment_nodes,
                true,
            )?;
            if let Some((_, key)) = owner {
                self.sources
                    .try_reserve(1)
                    .map_err(template_note_graph_allocation)?;
                self.sources
                    .insert((key.0, copy_template_note_name(&key.1)?, key.2), sites);
            } else if is_template_header_footer(key.0)
                && let TemplateInventoryBytes::Scoped { parent, .. } = &program.content
            {
                self.related_sources
                    .try_reserve(1)
                    .map_err(template_note_graph_allocation)?;
                self.related_sources.insert(
                    key,
                    TemplateRelatedNoteSites {
                        owner: program.story.clone(),
                        ranges: program.ranges.clone(),
                        source: Arc::downgrade(parent),
                        sites,
                    },
                );
            }
        }
        graph.order();
        let mut scopes = HashMap::new();
        scopes
            .try_reserve(owners.len())
            .map_err(template_note_graph_allocation)?;
        for (owner, (node, _)) in owners {
            if let Some(route) = graph.choose(node)? {
                scopes.insert(owner, note_scopes(&[], route.remaining)?);
            }
        }
        Ok(scopes)
    }

    fn imported(
        &mut self,
        rows: &[NoteCopy],
        trace: &crate::field::FragmentTemplateNotes,
        direct: Vec<TemplateNoteSite>,
        bound: &[Scope<'data>],
    ) -> Result<()> {
        if trace.refused
            || trace.selected.refused
            || trace.dependencies.iter().any(|(_, row)| row.refused)
            || trace.related.iter().any(|root| root.occurrences.refused)
            || trace.comments.owners.iter().any(|(_, row)| row.refused)
        {
            return Err(template_error(
                "template note reference inventory allocation failed",
            ));
        }
        if !direct
            .iter()
            .map(|site| site.target)
            .eq(trace.selected.rows.iter().copied())
        {
            return Err(template_error(
                "selected note reference occurrence correspondence changed",
            ));
        }
        let mut targets = HashMap::new();
        let mut nodes = HashMap::new();
        let mut notes = Vec::new();
        for row in rows
            .iter()
            .filter(|(kind, ..)| is_template_normal_note(*kind))
        {
            notes
                .try_reserve(1)
                .map_err(template_note_graph_allocation)?;
            notes.push(row);
        }
        let mut graph = TemplateNoteGraph::new(notes.len(), trace.comments.owners.len())?;
        let comment_nodes = template_comment_vertices(&graph, notes.len(), &trace.comments)?;
        targets
            .try_reserve(notes.len())
            .map_err(template_note_graph_allocation)?;
        nodes
            .try_reserve(notes.len())
            .map_err(template_note_graph_allocation)?;
        self.sources
            .try_reserve(notes.len())
            .map_err(template_note_graph_allocation)?;
        self.pending
            .try_reserve(notes.len())
            .map_err(template_note_graph_allocation)?;
        for (index, (kind, source, old, _, _)) in notes.iter().copied().enumerate() {
            let (kind, old) = (*kind, *old);
            let node = index + 1;
            if targets.insert((kind, old), node).is_some() {
                return Err(template_error(
                    "selected note reference has multiple owning parts",
                ));
            }
            nodes.insert((kind, copy_template_note_name(source)?, old), node);
        }
        template_reference_edges(
            &mut graph,
            0,
            direct.into_iter().map(|mut site| {
                site.order
                    .try_reserve(1)
                    .map_err(template_note_graph_allocation)?;
                site.order.insert(0, 0);
                Ok(site)
            }),
            &targets,
            &comment_nodes,
            false,
        )?;
        for related in &trace.related {
            let owner = &related.owner;
            let key = (
                owner.kind(),
                copy_template_note_name(owner.part_name())?,
                owner.owner_index(),
            );
            let reached = related.source.as_ref();
            #[cfg(test)]
            let reached = if F339_DROP_REACHED_RELATED_SOURCE.replace(false) {
                assert!(reached.and_then(std::sync::Weak::upgrade).is_some());
                None
            } else {
                reached
            };
            let reached = reached.ok_or_else(|| {
                template_error("selected related note dependency has no checked grammar owner")
            })?;
            let (sites, copied_targets) = if let Some(prepared) = self.related_sources.get(&key) {
                if prepared.owner != *owner
                    || prepared.ranges.as_slice() != std::slice::from_ref(&related.range)
                    || !std::sync::Weak::ptr_eq(&prepared.source, reached)
                {
                    return Err(template_error(
                        "selected related note dependency has no checked grammar owner",
                    ));
                }
                (prepared.sites.as_slice(), None)
            } else {
                let copied = self
                    .copied_related_sources
                    .get(&key)
                    .filter(|copied| {
                        related.whole_owner
                            && related.retained_package.as_ref().is_some_and(|package| {
                                std::sync::Weak::ptr_eq(&copied.package, package)
                            })
                            && std::sync::Weak::ptr_eq(&copied.source, reached)
                    })
                    .ok_or_else(|| {
                        template_error(
                            "selected related note dependency has no checked grammar owner",
                        )
                    })?;
                let original = self.related_sources.get(&copied.origin).ok_or_else(|| {
                    template_error("copied related note grammar origin disappeared")
                })?;
                (original.sites.as_slice(), Some(copied.targets.as_slice()))
            };
            if sites.len() != related.occurrences.rows.len()
                || copied_targets.map_or_else(
                    || {
                        sites.iter().map(|site| site.target).ne(related
                            .occurrences
                            .rows
                            .iter()
                            .copied())
                    },
                    |targets| targets != related.occurrences.rows.as_slice(),
                )
            {
                return Err(template_error(
                    "selected related note occurrence correspondence changed",
                ));
            }
            let selected = sites
                .iter()
                .zip(related.occurrences.rows.iter().copied())
                .map(|(site, target)| {
                    let mut site = site.copy_with_prefix(&[1, related.order])?;
                    site.target = target;
                    site.begins_in_related_root = true;
                    Ok(site)
                });
            template_reference_edges(&mut graph, 0, selected, &targets, &comment_nodes, false)?;
        }
        template_comment_edges(&mut graph, &trace.comments, &targets, &comment_nodes)?;
        for (key, actual) in &trace.dependencies {
            let Some(&node) = nodes.get(key) else {
                continue;
            };
            let examples = self.sources.get(key).map_or(&[][..], Vec::as_slice);
            let same_role = |expected, actual| match (expected, actual) {
                (Note(left, _), Note(right, _)) => left == right,
                (CommentStart(_), CommentStart(_)) | (CommentMark(_), CommentMark(_)) => true,
                _ => false,
            };
            if examples.len() != actual.rows.len()
                || examples
                    .iter()
                    .zip(&actual.rows)
                    .any(|(site, actual)| !same_role(site.target, *actual))
            {
                return Err(template_error(
                    "resolved note dependency occurrence correspondence changed",
                ));
            }
            let sites = examples
                .iter()
                .zip(actual.rows.iter().copied())
                .map(|(site, actual)| {
                    let mut site = site.copy_with_prefix(&[])?;
                    site.target = actual;
                    Ok(site)
                });
            template_reference_edges(&mut graph, node, sites, &targets, &comment_nodes, false)?;
        }
        graph.order();
        for (index, (kind, source, old, destination, new)) in notes.iter().copied().enumerate() {
            let (kind, old, new) = (*kind, *old, *new);
            let Some(route) = graph.choose(index + 1)? else {
                return Err(template_error(
                    "allocated note has no checked lexical import route",
                ));
            };
            let source_key = (kind, copy_template_note_name(source)?, old);
            let destination_key = (kind, copy_template_note_name(destination)?, new);
            let original_sites = self.sources.get(&source_key).map_or(&[][..], Vec::as_slice);
            let mut sites = Vec::new();
            sites
                .try_reserve_exact(original_sites.len())
                .map_err(template_note_graph_allocation)?;
            for original in original_sites {
                let mut site = original.copy_with_prefix(&[])?;
                site.target = match site.target {
                    Note(kind, id) => Note(
                        kind,
                        targets
                            .get(&(kind, id))
                            .map_or(id, |node| notes[node - 1].4),
                    ),
                    CommentStart(id) => {
                        CommentStart(trace.comments.remapped.get(&id).copied().unwrap_or(id))
                    }
                    CommentMark(id) => {
                        CommentMark(trace.comments.remapped.get(&id).copied().unwrap_or(id))
                    }
                };
                sites.push(site);
            }
            self.sources
                .insert((kind, copy_template_note_name(destination)?, new), sites);
            if self
                .pending
                .insert(
                    destination_key,
                    note_scopes(
                        if route.begins_in_related_root {
                            &[]
                        } else {
                            bound
                        },
                        route.remaining,
                    )?,
                )
                .is_some()
            {
                return Err(template_error(
                    "allocated note resolved its lexical scope twice",
                ));
            }
        }
        if trace.copied_related_refused {
            return Err(template_error(
                "copied related note owner allocation failed",
            ));
        }
        // Register actual companion copies after the existing lexical
        // graph has validated every owner and dependency.
        for copied in &trace.copied_related {
            let related = &trace.related[copied.input_index];
            let owner = &related.owner;
            let key = (
                owner.kind(),
                copy_template_note_name(owner.part_name())?,
                owner.owner_index(),
            );
            let origin = self
                .copied_related_sources
                .get(&key)
                .map_or(&key, |previous| &previous.origin);
            let mut translated = Vec::new();
            translated
                .try_reserve_exact(related.occurrences.rows.len())
                .map_err(|_| template_error("copied related note occurrence allocation failed"))?;
            for reference in &related.occurrences.rows {
                translated.push(match *reference {
                    Note(kind, id) => match targets.get(&(kind, id)) {
                        Some(index) => Note(kind, notes[*index - 1].4),
                        None => Note(kind, id),
                    },
                    CommentStart(id) => {
                        CommentStart(trace.comments.remapped.get(&id).copied().unwrap_or(id))
                    }
                    CommentMark(id) => {
                        CommentMark(trace.comments.remapped.get(&id).copied().unwrap_or(id))
                    }
                });
            }
            let destination = (
                owner.kind(),
                copy_template_note_name(&copied.destination)?,
                owner.owner_index(),
            );
            if let Some(prior) = self.copied_related_sources.get(&destination) {
                if prior.origin != *origin
                    || !std::sync::Weak::ptr_eq(&prior.package, &copied.package)
                    || !std::sync::Weak::ptr_eq(&prior.source, &copied.source)
                    || prior.targets != translated
                {
                    return Err(template_error(
                        "copied related note owner has conflicting provenance",
                    ));
                }
                continue;
            }
            let origin = (origin.0, copy_template_note_name(&origin.1)?, origin.2);
            self.copied_related_sources
                .try_reserve(1)
                .map_err(|_| template_error("copied related note owner allocation failed"))?;
            self.copied_related_sources.insert(
                destination,
                CopiedRelatedNoteSites {
                    origin,
                    package: copied.package.clone(),
                    source: copied.source.clone(),
                    targets: translated,
                },
            );
        }
        Ok(())
    }
}

fn is_template_normal_note(kind: crate::StoryKind) -> bool {
    matches!(kind, crate::StoryKind::Footnote | crate::StoryKind::Endnote)
}

struct TemplateCopyWave {
    sources: Vec<TemplateProgram>,
    next: std::cell::OnceCell<Box<TemplateCopyWave>>,
}

struct TemplateAllocations {
    rows: Vec<NoteCopy>,
    cursor: usize,
    story_rows: Vec<(crate::StoryKind, String)>,
    note_origins: HashMap<TemplateNoteKey, usize>,
    story_origins: HashMap<(crate::StoryKind, String), usize>,
    copied_stories: HashSet<(crate::StoryKind, String)>,
}

fn is_template_header_footer(kind: crate::StoryKind) -> bool {
    matches!(kind, crate::StoryKind::Header | crate::StoryKind::Footer)
}

fn template_owner_key(source: &TemplateProgram) -> TemplateOwnerKey {
    (
        source.story.kind(),
        source.part.clone(),
        source.story.owner_index(),
    )
}

fn drain_template_allocations<'data>(
    candidate: &mut Document,
    programs: &[ParsedProgram<'_>],
    bindings: &mut HashMap<TemplateOwnerKey, (usize, ProgramExecution<'data>)>,
    pending_drawings: &mut HashSet<u32>,
    evaluation: &mut TemplateEvaluation<'data, '_>,
    work: &mut TemplateAllocations,
) -> NativeProducerResult<Vec<(TemplateProgram, TemplateReplay)>> {
    let key = template_owner_key;
    let mut edits = Vec::new();
    while work.cursor < work.rows.len() {
        let end = work.rows.len();
        let current_sources = candidate
            .template_programs_scoped(
                &mut evaluation.operation,
                &evaluation.lineage,
                &mut evaluation.sources,
            )?
            .into_iter()
            .map(|source| (key(&source), source))
            .collect::<HashMap<_, _>>();
        let identities = candidate
            .template_note_identities(Some(&mut crate::document::TemplateMainWriter {
                operation: &mut evaluation.operation,
                lineage: &evaluation.lineage,
                sources: &mut evaluation.sources,
            }))?
            .into_iter()
            .map(|(kind, part, id, owner)| ((kind, part, id), owner))
            .collect::<HashMap<_, _>>();
        // Register the complete allocation batch first. Nested references use
        // this same actual old-to-new map, never numeric or hash-map order.
        for (kind, source_part, old_id, destination_part, new_id) in &work.rows[work.cursor..end] {
            if is_template_header_footer(*kind) {
                let origin = *work
                    .story_origins
                    .get(&(*kind, source_part.clone()))
                    .ok_or_else(|| {
                        template_error("copied story has no original prepared provenance")
                    })?;
                #[cfg(test)]
                if evaluation.callback_locations.is_some() {
                    eprintln!(
                        "F365 ALLOCATION kind={kind:?} actual_source={source_part} actual_destination={destination_part} checked_original={}",
                        programs[origin].source.part
                    );
                }
                let destination = (*kind, destination_part.clone());
                if work
                    .story_origins
                    .insert(destination.clone(), origin)
                    .is_none()
                {
                    work.story_rows.push(destination);
                }
                work.copied_stories.insert((*kind, source_part.clone()));
                continue;
            }
            let origin = *work
                .note_origins
                .get(&(*kind, source_part.clone(), *old_id))
                .ok_or_else(|| template_error("copied note has no original prepared provenance"))?;
            work.note_origins
                .insert((*kind, destination_part.clone(), *new_id), origin);
        }
        // Detach this batch. Replaying a copied note appends further allocations.
        let batch = work.rows[work.cursor..end].to_vec();
        for (kind, _, _, destination_part, new_id) in batch {
            if is_template_header_footer(kind) {
                continue;
            }
            let origin = work.note_origins[&(kind, destination_part.clone(), new_id)];
            let owner = identities
                .get(&(kind, destination_part.clone(), new_id))
                .ok_or_else(|| template_error("allocated note has no checked physical owner"))?;
            let current = current_sources
                .get(&(kind, destination_part.clone(), *owner))
                .ok_or_else(|| template_error("allocated note source is missing"))?;
            let mut scopes = evaluation
                .note_routing
                .as_mut()
                .and_then(|routing| {
                    routing
                        .pending
                        .remove(&(kind, destination_part.clone(), new_id))
                })
                .ok_or_else(|| template_error("allocated note has no selected lexical context"))?;
            let program = &programs[origin];
            let execution = ProgramExecution {
                blocks: evaluate_program_blocks(
                    program,
                    &program.blocks,
                    &mut scopes,
                    evaluation,
                    true,
                    true,
                )?,
            };
            let rendered = replay_program(
                &programs[origin],
                &execution.blocks,
                current,
                0,
                candidate,
                Some(&mut work.rows),
                pending_drawings,
                true,
                evaluation,
            )?;
            if bindings.insert(key(current), (origin, execution)).is_some() {
                return Err(template_error("allocated note source was prepared twice").into());
            }
            let fresh = canonical_root_base(candidate, current, pending_drawings, evaluation)?;
            edits.push((fresh, rendered));
        }
        work.cursor = end;
    }
    Ok(edits)
}

#[allow(clippy::type_complexity)]
fn render_grammar_with_producer_outcome(
    document: &mut Document,
    data: &Value,
    versioned: bool,
    formatter: Option<
        &mut dyn FnMut(
            &TemplateFormatContext<'_>,
            &mut crate::MailMergeFormattedText,
        ) -> Result<()>,
    >,
) -> NativeProducerResult<usize> {
    let body_work = document.validated_template_body_work()?;
    let records = document.template_word_record_inputs();
    let mut operation = template_operation(
        document,
        &records,
        rdocx_oxml::document::TemplateBodyInput {
            data,
            work: body_work,
        },
    )?;
    let body_capture = operation.body_capture_work();
    let (mut candidate, mut lineage) = TemplateWordLineage::clone_for_staging(document);
    lineage.records = Some(&records);
    let mut main_sources = crate::document::TemplateMainSources::default();
    if formatter.is_some() {
        main_sources.capture_callback_view(document)?;
    }
    let originals =
        candidate.template_programs_scoped(&mut operation, &lineage, &mut main_sources)?;
    let callback_locations = if formatter.is_some() {
        Some(document.template_callback_locations(
            &candidate,
            &mut main_sources,
            &originals,
            Some(&body_capture),
        )?)
    } else {
        None
    };
    candidate.adopt_joint_template_main_read(&mut operation, &mut main_sources)?;
    candidate.prepare_staged_template_package(&mut operation, &mut lineage, &mut main_sources)?;
    let mut sources =
        candidate.template_programs_scoped(&mut operation, &lineage, &mut main_sources)?;
    if let Some((source, identity)) = main_sources.active_reader_continuity(&candidate)
        && !operation.document_read_identity_is_current(source, identity)?
    {
        main_sources.retire_reader_continuity();
    }
    if originals.len() != sources.len() {
        return Err(
            template_error("source normalization changed template root correspondence").into(),
        );
    }
    for (original, current) in originals.iter().zip(&mut sources) {
        retain_original_template_locations(original, current)?;
    }
    let (raw_textboxes, raw_count) = prepare_unowned_textbox_edits(
        &candidate,
        &sources,
        data,
        versioned,
        formatter.is_some(),
        &mut operation,
        &lineage,
        &mut main_sources,
    )?;
    let raw_changed = !raw_textboxes.is_empty();
    let raw_main_changed = raw_textboxes
        .iter()
        .any(|(part, _, _, _)| *part == candidate.doc_part_name);
    for (part, original, rendered, retained) in raw_textboxes {
        candidate.template_publish_scalar_source(
            &part,
            (&original, retained.as_ref()),
            rendered,
            &mut operation,
            &lineage,
            &mut main_sources,
        )?;
    }
    // Reacquire fresh edit ranges after original-only raw scalar edits. Retain
    // original callback locations through the same checked item correspondence.
    if raw_changed {
        let mut refreshed =
            candidate.template_programs_scoped(&mut operation, &lineage, &mut main_sources)?;
        if originals.len() != refreshed.len() {
            return Err(
                template_error("raw scalar publication changed checked template roots").into(),
            );
        }
        for (original, current) in originals.iter().zip(&mut refreshed) {
            retain_original_template_locations(original, current)?;
        }
        sources = refreshed;
    }
    let (charts, chart_count) = prepare_chart_edits(
        &candidate,
        data,
        versioned,
        formatter.is_some(),
        &mut operation,
    )?;
    let main_part = candidate.doc_part_name.clone();
    let mut occupied_form_names = Vec::new();
    let programs = sources
        .iter()
        .zip(&originals)
        .map(|(source, original)| {
            let actual_source = if source.part == main_part {
                main_sources.source.as_ref()
            } else {
                candidate
                    .package
                    .get_part_shared(&source.part)
                    .and_then(|bytes| main_sources.related_source(&source.part, bytes))
            };
            let mut scoped = actual_source.map(|source| (&mut operation, source.as_ref()));
            let original_body = source.story.kind() == crate::StoryKind::Body
                && source.part == main_part
                && original.part == main_part
                && source
                    .original_main
                    .as_ref()
                    .zip(original.original_main.as_ref())
                    .is_some_and(|(current, original)| std::sync::Weak::ptr_eq(current, original))
                && source.original_main.as_ref().is_some_and(|original| {
                    candidate
                        .package
                        .get_part_shared(&main_part)
                        .is_some_and(|stored| {
                            std::sync::Weak::ptr_eq(original, &Arc::downgrade(stored))
                        })
                });
            let related_owner = match source.story.kind() {
                crate::StoryKind::Header | crate::StoryKind::Footer => {
                    source.story.owner_index() == 0
                }
                crate::StoryKind::Footnote | crate::StoryKind::Endnote => {
                    source.story.owner_index() == original.story.owner_index()
                }
                _ => false,
            };
            // Names reserve values from the actual accepted current owner.
            // Original-copy eligibility still requires the separate ingress proof.
            let occupancy = (related_owner
                || (source.story.kind() == crate::StoryKind::Body && source.part == main_part))
                && original.story.kind() == source.story.kind()
                && original.part == source.part
                && candidate.package.get_part_shared(&source.part).is_some();
            let original_related = matches!(
                source.story.kind(),
                crate::StoryKind::Header | crate::StoryKind::Footer
            ) && source.story.owner_index() == 0
                && original.story == source.story
                && original.part == source.part
                && candidate
                    .package
                    .get_part_shared(&source.part)
                    .is_some_and(|current| {
                        lineage
                            .original_document
                            .package
                            .get_part_shared(&source.part)
                            .is_some_and(|original| Arc::ptr_eq(current, original))
                    });
            let legacy_grammar = if original_related {
                TemplateGrammarRead::OriginalRelated
            } else if original_body {
                TemplateGrammarRead::Original
            } else if raw_main_changed
                && source.story.kind() == crate::StoryKind::Body
                && source.part == main_part
                && original.part == main_part
                && original.original_main.as_ref().is_some_and(|storage| {
                    lineage
                        .original_document
                        .package
                        .get_part_shared(&main_part)
                        .is_some_and(|frozen| storage.as_ptr() == Arc::as_ptr(frozen))
                })
                && let Some(parent) = actual_source
                && let Some(read) = candidate.installed_template_main_read(&main_sources, parent)
            {
                TemplateGrammarRead::Retained { original, read }
            } else {
                TemplateGrammarRead::Unqualified
            };
            let mut program = parse_program_with_original_read(
                source,
                versioned,
                false,
                &mut scoped,
                Some(&body_capture),
                legacy_grammar,
                occupancy.then_some(&mut occupied_form_names),
            )?;
            program.original = Some(original);
            if !program.legacy_body.is_empty() {
                program.legacy_body_part = candidate
                    .package
                    .get_part_shared(&source.part)
                    .map(Arc::downgrade);
            }
            Ok(program)
        })
        .collect::<NativeProducerResult<Vec<_>>>()?;
    lineage.occupied_form_names = occupied_form_names;
    for program in &programs {
        let actual_source = if program.source.part == main_part {
            main_sources.source.as_ref()
        } else {
            candidate
                .package
                .get_part_shared(&program.source.part)
                .and_then(|bytes| main_sources.related_source(&program.source.part, bytes))
        };
        let mut scoped = actual_source.map(|source| (&mut operation, source.as_ref()));
        validate_program_numbering(
            program,
            &program.blocks,
            &candidate,
            false,
            &mut scoped,
            Some(&body_capture),
        )?;
    }
    let mut evaluation = TemplateEvaluation {
        data,
        operation,
        lineage,
        sources: main_sources,
        versioned,
        occurrence: 0,
        callback_locations,
        identity_state: None,
        note_routing: None,
        formatter: None,
    };
    let mut prepared_note_ids = Vec::new();
    let mut original_note_scopes = HashMap::new();
    let mut executions = Vec::new();
    for program in &programs {
        let is_note = is_template_normal_note(program.source.story.kind());
        if is_note && evaluation.note_routing.is_none() {
            // Earlier expressions retain their original order. The lexical
            // graph observes checked original openings and does not perform the
            // paid identity read used later by structural replay.
            for original in programs
                .iter()
                .map(|program| program.source)
                .filter(|source| is_template_normal_note(source.story.kind()))
            {
                prepared_note_ids
                    .try_reserve(1)
                    .map_err(template_note_graph_allocation)?;
                prepared_note_ids.push((
                    original.story.kind(),
                    copy_template_note_name(&original.part)?,
                    crate::document::template_prepared_note_id(original)?,
                    original.story.owner_index(),
                ));
            }
            let mut routing = TemplateNoteRouting::default();
            original_note_scopes = routing.originals(&programs, &prepared_note_ids, &candidate)?;
            evaluation.note_routing = Some(routing);
        }
        let mut note_scope = original_note_scopes
            .remove(&template_owner_key(program.source))
            .unwrap_or_default();
        executions.push(ProgramExecution {
            blocks: evaluate_program_blocks(
                program,
                &program.blocks,
                &mut note_scope,
                &mut evaluation,
                true,
                is_note,
            )?,
        });
    }
    // Allocation facts choose the original program and the actual import scope separately.
    let key = template_owner_key;
    let mut bindings = programs
        .iter()
        .enumerate()
        .zip(&executions)
        .map(|((index, program), execution)| {
            Ok((
                key(program.source),
                (index, execution.checked_clone(&mut evaluation.operation)?),
            ))
        })
        .collect::<NativeProducerResult<HashMap<_, _>>>()?;
    for (program, execution) in programs.iter().zip(&executions) {
        if program.source.story.kind() != crate::StoryKind::Body
            || program.source.part != main_part
            || !program.legacy_body_is_current(&candidate)
        {
            continue;
        }
        for block in &execution.blocks {
            let ExecutedBlock::Item {
                index,
                scalars,
                children,
            } = block
            else {
                continue;
            };
            let item = &program.source.items[*index];
            if !scalars.is_empty()
                || !matches!(
                    item.kind,
                    TemplateItemKind::Source(
                        crate::StoryItemKind::Table | crate::StoryItemKind::ContentControl
                    )
                )
            {
                continue;
            }
            let mut receipts = Vec::new();
            if held_original_containers(&program.children[*index], children, &mut receipts)
                .is_none()
                || receipts.is_empty()
            {
                continue;
            }
            let (Some(slot), TemplateInventoryBytes::Scoped { parent, range }) =
                (item.direct_body_slot, &item.raw)
            else {
                continue;
            };
            if item.range != *range {
                continue;
            }
            evaluation.sources.held_inventory_items.insert(
                slot,
                crate::document::HeldTemplateInventoryItem {
                    original: Arc::clone(parent),
                    range: range.clone(),
                    receipts,
                },
            );
        }
    }
    let mut original_note_identities =
        candidate.template_note_identities(Some(&mut crate::document::TemplateMainWriter {
            operation: &mut evaluation.operation,
            lineage: &evaluation.lineage,
            sources: &mut evaluation.sources,
        }))?;
    for identities in [&mut prepared_note_ids, &mut original_note_identities] {
        identities.sort_unstable_by(|left, right| {
            (&left.1, left.0 == crate::StoryKind::Endnote, left.2, left.3).cmp(&(
                &right.1,
                right.0 == crate::StoryKind::Endnote,
                right.2,
                right.3,
            ))
        });
    }
    if prepared_note_ids != original_note_identities {
        return Err(template_error(
            "prepared template note identities differ from the current writer",
        )
        .into());
    }
    let mut note_origins = HashMap::new();
    for (kind, part, id, owner) in original_note_identities {
        let (index, _) = bindings
            .get(&(kind, part.clone(), owner))
            .ok_or_else(|| template_error("original note has no prepared template owner"))?;
        note_origins.insert((kind, part, id), *index);
    }
    evaluation.sources.held_inventory_items.clear();
    // A header or footer copied with a repeated range renders through the
    // program of the template part it was copied from.
    let is_story = is_template_header_footer;
    let story_origins = programs
        .iter()
        .enumerate()
        .filter(|(_, program)| is_story(program.source.story.kind()))
        .map(|(index, program)| {
            (
                (program.source.story.kind(), program.source.part.clone()),
                index,
            )
        })
        .collect::<HashMap<_, _>>();
    let mut allocations = TemplateAllocations {
        rows: Vec::new(),
        cursor: 0,
        story_rows: Vec::new(),
        note_origins,
        story_origins,
        copied_stories: HashSet::new(),
    };
    let mut pending_drawings = HashSet::new();
    let mut structural_edits = Vec::new();
    let mut checked_note_parts = HashMap::new();
    for (program, execution) in programs.iter().zip(&executions) {
        if keep_installed_template_note(
            &candidate,
            &evaluation.sources,
            program.source,
            program.source,
            &execution.blocks,
            &mut checked_note_parts,
        )? {
            continue;
        }
        let body_story = if program.source.story.kind() == crate::StoryKind::Body
            && program.source.part == main_part
            && program.legacy_body_is_current(&candidate)
        {
            let mut receipts = Vec::new();
            for block in &execution.blocks {
                let ExecutedBlock::Repeat {
                    source_range,
                    copies,
                    ..
                } = block
                else {
                    continue;
                };
                if copies.iter().all(Vec::is_empty) {
                    continue;
                }
                let start = program
                    .legacy_body
                    .partition_point(|(index, _)| *index < source_range.start);
                receipts.extend(
                    program.legacy_body[start..]
                        .iter()
                        .take_while(|(index, _)| *index < source_range.end)
                        .map(|(_, receipt)| receipt.borrow()),
                );
            }
            evaluation.operation.legacy_body_story(
                &main_part,
                receipts
                    .iter()
                    .flat_map(|batch| batch.iter().map(Arc::as_ref)),
            )
        } else {
            None
        };
        let previous = body_story
            .as_ref()
            .and_then(|story| evaluation.operation.enter_legacy_body_story(story));
        let rendered = replay_program(
            program,
            &execution.blocks,
            program.source,
            0,
            &mut candidate,
            Some(&mut allocations.rows),
            &mut pending_drawings,
            true,
            &mut evaluation,
        );
        evaluation.operation.restore_template_story(previous);
        let rendered = rendered?;
        let fresh = canonical_root_base(
            &mut candidate,
            program.source,
            &pending_drawings,
            &mut evaluation,
        )?;
        let original_owner = if raw_main_changed && program.source.original_main.is_none() {
            program.original.unwrap_or(program.source)
        } else {
            program.source
        };
        structural_edits.push((
            fresh,
            rendered,
            body_story.map(|story| (original_owner, story)),
        ));
    }
    structural_edits.extend(
        drain_template_allocations(
            &mut candidate,
            &programs,
            &mut bindings,
            &mut pending_drawings,
            &mut evaluation,
            &mut allocations,
        )?
        .into_iter()
        .map(|(source, rendered)| (source, rendered, None)),
    );
    let mut changed = !charts.is_empty() || raw_changed;
    let mut published_body = None;
    let mut unchanged_main_copy = None;
    let mut staged_notes = Vec::new();
    for (source, rendered, original_body) in structural_edits {
        if is_template_normal_note(source.story.kind()) {
            staged_notes.push((source, rendered));
            continue;
        }
        // A copied range, zero-item range or false condition can leave a
        // header or footer without a section to publish into.
        if is_story(source.story.kind())
            && !candidate
                .template_programs_scoped(
                    &mut evaluation.operation,
                    &evaluation.lineage,
                    &mut evaluation.sources,
                )?
                .iter()
                .any(|program| key(program) == key(&source))
        {
            bindings.remove(&key(&source));
            changed = true;
            continue;
        }
        let source =
            canonical_root_base(&mut candidate, &source, &pending_drawings, &mut evaluation)?;
        changed |= rendered.bytes() != source.content.bytes()?;
        if let TemplateReplay::Scoped {
            source: produced, ..
        } = rendered
        {
            let active = if source.story.kind() == crate::StoryKind::Body
                && source.part == main_part
                && let Some((original, story)) = original_body.as_ref()
                && key(original) == key(&source)
                && evaluation
                    .operation
                    .carries_original_legacy_body(&produced, story)?
                && let [original_range] = original.ranges.as_slice()
                && let [current_range] = source.ranges.as_slice()
                && let Some((_, range)) = original.content.scoped_piece(0..original_range.len())?
                && let Some((current_parent, current)) =
                    source.content.scoped_piece(0..current_range.len())?
                && range == *original_range
                && current == *current_range
                && evaluation
                    .sources
                    .source
                    .as_ref()
                    .is_some_and(|actual| std::ptr::eq(actual.as_ref(), current_parent))
                && let Some(stored) = evaluation
                    .lineage
                    .original_document
                    .package
                    .get_part_shared(&main_part)
                && original
                    .original_main
                    .as_ref()
                    .is_some_and(|frozen| std::sync::Weak::ptr_eq(frozen, &Arc::downgrade(stored)))
            {
                Some(story)
            } else {
                None
            };
            let mut bound = false;
            let publication_part = if produced.has_paid_template_related_fields() {
                bindings
                    .get(&key(&source))
                    .and_then(|(origin, _)| programs[*origin].field_copy_scope(&source))
            } else {
                None
            };
            if matches!(
                publication_part,
                Some(crate::document::TemplateCopyScope::Main)
            ) && produced.as_bytes() == source.content.bytes()?
                && let Some(stored) = candidate.package.get_part_shared(&main_part)
            {
                evaluation.operation.body_capture_work().check_refusal()?;
                unchanged_main_copy =
                    Some((source.story, Arc::downgrade(stored), Arc::new(produced)));
                continue;
            }
            candidate.template_publish_program_source(
                &source,
                produced,
                &mut evaluation.operation,
                &evaluation.lineage,
                &mut evaluation.sources,
                active.map(|story| crate::document::TemplateBodyPublication {
                    story,
                    bound: Some(&mut bound),
                }),
                publication_part,
            )?;
            if bound
                && let Some((original, story)) = original_body
                && let Some(published) = evaluation.sources.source.as_ref()
                && let Some(stored) = candidate.package.get_part_shared(&main_part)
                && std::ptr::eq(published.as_bytes(), stored.as_slice())
                && evaluation
                    .operation
                    .carries_original_legacy_body(published, &story)?
            {
                published_body = Some((
                    original,
                    story,
                    Arc::clone(published),
                    Arc::downgrade(stored),
                ));
            }
        } else {
            evaluation.sources.invalidate_model();
            candidate.template_publish_program(
                &source,
                rendered.into_publication(&mut evaluation.operation)?,
                Some(&evaluation.operation.body_capture_work()),
                &mut evaluation.sources,
            )?;
        }
    }
    // A header or footer copied with a repeated range runs its own program,
    // in the root scope its origin runs in, so its blocks and scalars bind to
    // the copy's own items and identities.
    let first_wave = std::cell::OnceCell::new();
    let mut next_wave = &first_wave;
    let mut copied_story_cursor = 0;
    let mut copy_programs = Vec::new();
    let mut copy_bindings = HashMap::new();
    while copied_story_cursor < allocations.story_rows.len() {
        let end = allocations.story_rows.len();
        let pending_parts: HashSet<_> = allocations.story_rows[copied_story_cursor..end]
            .iter()
            .cloned()
            .collect();
        copied_story_cursor = end;
        let sources = candidate.template_selected_related_programs_scoped(
            &pending_parts,
            &mut crate::document::TemplateMainWriter {
                operation: &mut evaluation.operation,
                lineage: &evaluation.lineage,
                sources: &mut evaluation.sources,
            },
        )?;
        if sources.is_empty() {
            continue;
        }
        // A wave owns the actual frozen input until all its parsed programs
        // have participated in the final formatter walk.
        let wave = next_wave.get_or_init(|| {
            Box::new(TemplateCopyWave {
                sources,
                next: std::cell::OnceCell::new(),
            })
        });
        next_wave = &wave.next;
        let first_program = copy_programs.len();
        for source in &wave.sources {
            let actual_source = candidate
                .package
                .get_part_shared(&source.part)
                .and_then(|bytes| evaluation.sources.related_source(&source.part, bytes))
                .cloned();
            let header = actual_source.as_deref().filter(|_| {
                matches!(
                    source.story.kind(),
                    crate::StoryKind::Header | crate::StoryKind::Footer
                )
            });
            let previous = match header {
                Some(source) => evaluation
                    .operation
                    .enter_paid_template_related_copy(source)?,
                None => None,
            };
            let prepared = (|| -> NativeProducerResult<_> {
                let mut scoped = actual_source
                    .as_ref()
                    .map(|actual| (&mut evaluation.operation, actual.as_ref()));
                let program =
                    parse_program(source, versioned, false, &mut scoped, Some(&body_capture))?;
                if holds_scalar_beside_unpaid_field(&program, header)? {
                    return Err(template_error(
                        "a copied header or footer paragraph holds a scalar beside a field",
                    )
                    .into());
                }
                validate_program_numbering(
                    &program,
                    &program.blocks,
                    &candidate,
                    false,
                    &mut scoped,
                    Some(&body_capture),
                )?;
                Ok(program)
            })();
            evaluation.operation.restore_template_story(previous);
            let program = prepared?;
            if let Some(locations) = &mut evaluation.callback_locations {
                let origin = allocations
                    .story_origins
                    .get(&(source.story.kind(), source.part.clone()))
                    .ok_or_else(|| {
                        template_error("copied callback has no allocation provenance")
                    })?;
                inherit_template_callback_locations(
                    programs[*origin].source,
                    program.source,
                    locations,
                )?;
            }
            copy_programs.push(program);
        }
        for (index, program) in copy_programs.iter().enumerate().skip(first_program) {
            let blocks = evaluate_program_blocks(
                program,
                &program.blocks,
                &mut Vec::new(),
                &mut evaluation,
                true,
                false,
            )?;
            let execution = ProgramExecution { blocks };
            let bound = execution.checked_clone(&mut evaluation.operation)?;
            let header = candidate
                .package
                .get_part_shared(&program.source.part)
                .filter(|_| {
                    matches!(
                        program.source.story.kind(),
                        crate::StoryKind::Header | crate::StoryKind::Footer
                    )
                })
                .and_then(|storage| {
                    evaluation
                        .sources
                        .related_source(&program.source.part, storage)
                });
            let previous = match header {
                Some(source) => evaluation
                    .operation
                    .enter_paid_template_related_copy(source)?,
                None => None,
            };
            let replayed = replay_program(
                program,
                &execution.blocks,
                program.source,
                0,
                &mut candidate,
                Some(&mut allocations.rows),
                &mut pending_drawings,
                true,
                &mut evaluation,
            );
            evaluation.operation.restore_template_story(previous);
            let rendered = replayed?;
            let source = canonical_root_base(
                &mut candidate,
                program.source,
                &pending_drawings,
                &mut evaluation,
            )?;
            changed |= rendered.bytes() != source.content.bytes()?;
            if let TemplateReplay::Scoped {
                source: produced, ..
            } = rendered
            {
                let publication_part = if produced.has_paid_template_related_fields() {
                    program.field_copy_scope(&source)
                } else {
                    None
                };
                candidate.template_publish_program_source(
                    &source,
                    produced,
                    &mut evaluation.operation,
                    &evaluation.lineage,
                    &mut evaluation.sources,
                    None,
                    publication_part,
                )?;
            } else {
                evaluation.sources.invalidate_model();
                candidate.template_publish_program(
                    &source,
                    rendered.into_publication(&mut evaluation.operation)?,
                    Some(&evaluation.operation.body_capture_work()),
                    &mut evaluation.sources,
                )?;
            }
            copy_bindings.insert(key(&source), (index, bound));
            staged_notes.extend(drain_template_allocations(
                &mut candidate,
                &programs,
                &mut bindings,
                &mut pending_drawings,
                &mut evaluation,
                &mut allocations,
            )?);
        }
    }
    for (source, rendered) in staged_notes {
        let source =
            canonical_root_base(&mut candidate, &source, &pending_drawings, &mut evaluation)?;
        changed |= rendered.bytes() != source.content.bytes()?;
        match rendered {
            TemplateReplay::Scoped {
                source: produced, ..
            } => {
                candidate.template_publish_program_source(
                    &source,
                    produced,
                    &mut evaluation.operation,
                    &evaluation.lineage,
                    &mut evaluation.sources,
                    None,
                    None,
                )?;
            }
            rendered => {
                evaluation.sources.invalidate_model();
                candidate.template_publish_program(
                    &source,
                    rendered.into_publication(&mut evaluation.operation)?,
                    Some(&evaluation.operation.body_capture_work()),
                    &mut evaluation.sources,
                )?;
            }
        }
    }
    if evaluation
        .note_routing
        .as_ref()
        .is_some_and(|routing| !routing.pending.is_empty())
    {
        return Err(
            template_error("a template note allocation has no physical owner binding").into(),
        );
    }
    let expanded = candidate.template_programs_scoped(
        &mut evaluation.operation,
        &evaluation.lineage,
        &mut evaluation.sources,
    )?;
    let named = expanded
        .iter()
        .map(|current| (current.story.kind(), current.part.clone()))
        .collect::<HashSet<_>>();
    let referenced = candidate
        .header_footer_rel_ids()
        .into_iter()
        .map(|(id, _)| id)
        .collect::<HashSet<_>>();
    #[cfg(test)]
    if F339_REMOVE_LATE_FORMATTER_LOCATION.replace(false) {
        let late = expanded
            .iter()
            .find(|owner| owner.story.kind() == crate::StoryKind::Footer)
            .expect("diagnostic contains one actual Footer owner");
        let (origin, _) = bindings
            .get(&key(late))
            .expect("actual Footer execution is present");
        let [item] = programs[*origin].source.items.as_slice() else {
            panic!("diagnostic Footer contains one physical paragraph");
        };
        assert!(
            evaluation
                .callback_locations
                .as_mut()
                .unwrap()
                .remove(&item.location)
                .is_some()
        );
    }
    let mut prepared = Vec::new();
    prepared
        .try_reserve_exact(expanded.len())
        .map_err(|error| {
            template_error(&format!(
                "could not reserve expanded template formatter owners: {error}"
            ))
        })?;
    for current in expanded {
        let (program, execution, original_owner) = match bindings.remove(&key(&current)) {
            Some((origin, execution)) => (&programs[origin], execution, true),
            None => {
                let (index, execution) = copy_bindings.remove(&key(&current)).ok_or_else(|| {
                    template_error("expanded owner has no prepared source provenance")
                })?;
                (&copy_programs[index], execution, false)
            }
        };
        check_template_formatter_binding(
            program,
            &execution.blocks,
            &current,
            evaluation.callback_locations.as_ref(),
        )?;
        prepared.push((current, program, execution, original_owner));
    }
    if !bindings.is_empty() || !copy_bindings.is_empty() {
        return Err(template_error("prepared template owner disappeared").into());
    }
    evaluation.formatter = formatter;
    for (mut current, program, mut execution, original_owner) in prepared {
        let mut position = 0;
        format_program_execution(
            program,
            &mut execution.blocks,
            &current,
            &mut position,
            &mut evaluation,
        )?;
        if position != current.items.len() && !(position == 0 && current.required_paragraph) {
            return Err(template_error("expanded owner has unbound source items").into());
        }
        if original_owner
            && keep_installed_template_note(
                &candidate,
                &evaluation.sources,
                program.source,
                &current,
                &execution.blocks,
                &mut checked_note_parts,
            )?
        {
            continue;
        }
        let active = if current.story.kind() == crate::StoryKind::Body
            && current.part == main_part
            && let Some((original, story, published, stored)) = &published_body
            && (std::ptr::eq(*original, program.source)
                || program
                    .original
                    .is_some_and(|frozen| std::ptr::eq(*original, frozen)))
            && let [range] = current.ranges.as_slice()
            && let Some((parent, selected)) = current.content.scoped_piece(0..range.len())?
            && *range == selected
            && std::ptr::eq(parent, published.as_ref())
            && candidate
                .package
                .get_part_shared(&main_part)
                .is_some_and(|current| std::sync::Weak::ptr_eq(stored, &Arc::downgrade(current)))
            && evaluation
                .operation
                .carries_original_legacy_body(parent, story)?
        {
            Some(story)
        } else {
            None
        };
        let retained_active = if raw_main_changed
            && let Some(story) = active
            && let Some((_, _, published, _)) = &published_body
            && let Some(read) =
                candidate.installed_template_main_read(&evaluation.sources, published)
        {
            let mut receipts = Vec::new();
            for (_, batch) in &program.legacy_body {
                receipts.extend(batch.borrow().iter().cloned());
            }
            evaluation
                .operation
                .legacy_body_story_with_retained_forms(story, published, read, &receipts)
        } else {
            None
        };
        let active = retained_active.as_ref().or(active);
        if original_owner
            && current.story.kind() == crate::StoryKind::Body
            && current.part == main_part
            && let Some((owner, stored, copy)) = &unchanged_main_copy
            && *owner == current.story
            && candidate
                .package
                .get_part_shared(&main_part)
                .is_some_and(|actual| std::sync::Weak::ptr_eq(stored, &Arc::downgrade(actual)))
        {
            current.use_unchanged_body_copy(copy)?;
            unchanged_main_copy = None;
        }
        let mut related_witness = None;
        let previous = if matches!(
            current.story.kind(),
            crate::StoryKind::Header | crate::StoryKind::Footer
        ) && let Some(storage) = candidate.package.get_part_shared(&current.part)
            && let Some(owner) = evaluation.sources.related_source(&current.part, storage)
            && let [range] = current.ranges.as_slice()
            && let Some((scoped, selected)) = current.content.scoped_piece(0..range.len())?
            && std::ptr::eq(scoped, owner.as_ref())
            && selected == *range
        {
            if original_owner {
                related_witness = evaluation
                    .sources
                    .first_related_copy_images
                    .remove(&current.part);
                match related_witness.as_deref() {
                    Some(copy) => evaluation
                        .operation
                        .enter_paid_template_related_copy(copy)?,
                    None => None,
                }
            } else {
                evaluation
                    .operation
                    .enter_paid_template_related_copy(owner)?
            }
        } else {
            active.and_then(|story| evaluation.operation.enter_legacy_body_story(story))
        };
        let replayed = replay_program_in(
            program,
            &execution.blocks,
            &current,
            0,
            &mut candidate,
            None,
            &mut pending_drawings,
            false,
            &mut evaluation,
            true,
            related_witness.as_deref(),
            None,
        );
        evaluation.operation.restore_template_story(previous);
        match replayed? {
            TemplateProgramReplay::PendingRelated(produced) => {
                changed |= !produced.matches_original(current.content.bytes()?);
                candidate.template_publish_program_source(
                    &current,
                    produced,
                    &mut evaluation.operation,
                    &evaluation.lineage,
                    &mut evaluation.sources,
                    None,
                    None,
                )?;
            }
            TemplateProgramReplay::Complete(TemplateReplay::Scoped {
                source: produced, ..
            }) => {
                changed |= produced.as_bytes() != current.content.bytes()?;
                let publication_part = produced
                    .has_paid_template_related_fields()
                    .then(|| program.field_copy_scope(&current))
                    .flatten();
                candidate.template_publish_program_source(
                    &current,
                    produced,
                    &mut evaluation.operation,
                    &evaluation.lineage,
                    &mut evaluation.sources,
                    active.map(|story| crate::document::TemplateBodyPublication {
                        story,
                        bound: None,
                    }),
                    publication_part,
                )?;
            }
            TemplateProgramReplay::Complete(TemplateReplay::Unscoped {
                bytes: produced, ..
            }) => {
                changed |= produced.as_bytes() != current.content.bytes()?;
                evaluation.sources.invalidate_model();
                candidate.template_publish_program(
                    &current,
                    produced,
                    Some(&evaluation.operation.body_capture_work()),
                    &mut evaluation.sources,
                )?;
            }
        }
    }
    // Replaced parts and unnamed copies retain their existing removal rule.
    // Other unnamed related parts are removed only when they hold template syntax.
    let mut unnamed = allocations
        .story_rows
        .iter()
        .chain(&allocations.copied_stories)
        .filter(|story| !named.contains(*story))
        .map(|(_, part)| part.clone())
        .collect::<Vec<_>>();
    let named_parts = named
        .iter()
        .map(|(_, part)| part.clone())
        .collect::<HashSet<_>>();
    for (part, programs) in candidate.unnamed_template_story_programs(&named_parts)? {
        if programs.iter().any(|program| {
            parse_program(program, versioned, false, &mut None, Some(&body_capture))
                .map_or(true, |parsed| holds_template_syntax(&parsed))
        }) {
            unnamed.push(part);
        }
    }
    unnamed.sort();
    unnamed.dedup();
    for part in unnamed {
        candidate.remove_unnamed_template_story(&part);
        changed = true;
    }
    changed |= candidate.remove_unreferenced_story_relationships(&referenced);
    let count = evaluation.occurrence + chart_count + raw_count;
    if !changed {
        body_capture.finish()?;
        NativeProducerMetadataFailure::finish(evaluation.sources.take_producer_metadata())?;
        return Ok(count);
    }
    for (part, original, rendered) in charts {
        candidate.template_publish_scalar_part(&part, &original, rendered)?;
    }
    let prepared = candidate.prepare_template_publication(
        document,
        &evaluation.operation.body_capture_work(),
        &evaluation.sources,
    )?;
    let pending = evaluation.sources.take_producer_metadata();
    drop(evaluation);
    body_capture.finish()?;
    NativeProducerMetadataFailure::finish(pending)?;
    document.commit_template(prepared);
    Ok(count)
}

fn json_string_at(source: &str, cursor: &mut usize) -> Result<String> {
    let start = *cursor;
    if source.as_bytes().get(start) != Some(&b'"') {
        return Err(template_error(
            "filter arguments and quoted keys require JSON strings",
        ));
    }
    *cursor += 1;
    let mut escaped = false;
    while let Some(&byte) = source.as_bytes().get(*cursor) {
        *cursor += 1;
        if escaped {
            escaped = false;
        } else if byte == b'\\' {
            escaped = true;
        } else if byte == b'"' {
            return serde_json::from_str(&source[start..*cursor])
                .map_err(|_| template_error("invalid JSON string in template"));
        }
    }
    Err(template_error("unclosed JSON string in template"))
}

fn skip_space(source: &str, cursor: &mut usize) {
    while let Some(character) = source[*cursor..].chars().next() {
        if !character.is_whitespace() {
            break;
        }
        *cursor += character.len_utf8();
    }
}

fn parse_expression(source: &str) -> Result<Expression> {
    let source = source.trim();
    let mut cursor = 0;
    let mut path = Vec::new();
    let mut need_key = true;
    loop {
        if source.as_bytes().get(cursor) == Some(&b'[') && !need_key {
            cursor += 1;
            skip_space(source, &mut cursor);
            let step = if source.as_bytes().get(cursor) == Some(&b'"') {
                PathStep::Key(json_string_at(source, &mut cursor)?)
            } else {
                let start = cursor;
                while source
                    .as_bytes()
                    .get(cursor)
                    .is_some_and(u8::is_ascii_digit)
                {
                    cursor += 1;
                }
                if start == cursor {
                    return Err(template_error(
                        "brackets require an array index or quoted object key",
                    ));
                }
                PathStep::Index(
                    source[start..cursor]
                        .parse()
                        .map_err(|_| template_error("array index exceeds supported range"))?,
                )
            };
            skip_space(source, &mut cursor);
            if source.as_bytes().get(cursor) != Some(&b']') {
                return Err(template_error("unclosed path bracket"));
            }
            cursor += 1;
            path.push(step);
        } else if need_key && source.as_bytes().get(cursor) == Some(&b'[') && path.is_empty() {
            // A quoted root key admits punctuation without an invented root name.
            need_key = false;
            continue;
        } else if need_key {
            let start = cursor;
            while let Some(character) = source[cursor..].chars().next() {
                if character.is_whitespace()
                    || matches!(
                        character,
                        '.' | '[' | ']' | '|' | '"' | '\'' | '{' | '}' | '%' | '(' | ')' | '\0'
                    )
                {
                    break;
                }
                cursor += character.len_utf8();
            }
            if cursor == start {
                return Err(template_error("expected a template property name"));
            }
            path.push(PathStep::Key(source[start..cursor].into()));
            need_key = false;
        } else if source.as_bytes().get(cursor) == Some(&b'.') {
            cursor += 1;
            need_key = true;
        } else {
            break;
        }
    }
    if need_key || path.is_empty() {
        return Err(template_error("incomplete template path"));
    }
    let spelling = source[..cursor].to_owned();
    let mut filters = Vec::new();
    loop {
        skip_space(source, &mut cursor);
        if cursor == source.len() {
            break;
        }
        if source.as_bytes().get(cursor) != Some(&b'|') {
            return Err(template_error("unexpected text after template path"));
        }
        cursor += 1;
        skip_space(source, &mut cursor);
        let start = cursor;
        while source
            .as_bytes()
            .get(cursor)
            .is_some_and(u8::is_ascii_alphabetic)
        {
            cursor += 1;
        }
        let name = &source[start..cursor];
        skip_space(source, &mut cursor);
        let filter = match name {
            "trim" => Filter::Trim,
            "upper" => Filter::Upper,
            "lower" => Filter::Lower,
            "default" | "join" => {
                if source.as_bytes().get(cursor) != Some(&b'(') {
                    return Err(template_error("filter requires one JSON string argument"));
                }
                cursor += 1;
                skip_space(source, &mut cursor);
                let argument = json_string_at(source, &mut cursor)?;
                skip_space(source, &mut cursor);
                if source.as_bytes().get(cursor) != Some(&b')') {
                    return Err(template_error(
                        "filter requires exactly one JSON string argument",
                    ));
                }
                cursor += 1;
                if name == "default" {
                    Filter::Default(argument)
                } else {
                    Filter::Join(argument)
                }
            }
            _ => return Err(template_error("unknown template filter")),
        };
        filters.push(filter);
    }
    Ok(Expression {
        spelling,
        path,
        filters,
    })
}

fn traverse_expression<'a>(
    mut value: &'a Value,
    path: &[PathStep],
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'a>,
) -> Result<Option<&'a Value>> {
    for step in path {
        let next = match step {
            PathStep::Key(key) => {
                value
                    .as_object()
                    .ok_or_else(|| template_error("template path crosses a non-object value"))?;
                operation.template_datum_key(value, key)?
            }
            PathStep::Index(index) => {
                value
                    .as_array()
                    .ok_or_else(|| template_error("template path crosses a non-array value"))?;
                operation.template_datum_index(value, *index)?
            }
        };
        let Some(next) = next else {
            return Ok(None);
        };
        value = next;
    }
    Ok(Some(value))
}

fn expression_value<'a>(
    expression: &Expression,
    root: &'a Value,
    scopes: &[Scope<'a>],
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'a>,
) -> Result<Option<&'a Value>> {
    if let Some(PathStep::Key(first)) = expression.path.first() {
        for scope in scopes.iter().rev() {
            if &scope.name == first {
                return scope.value.map_or(Ok(None), |value| {
                    traverse_expression(value, &expression.path[1..], operation)
                });
            }
        }
        for scope in scopes.iter().rev() {
            if scope
                .value
                .and_then(Value::as_object)
                .is_some_and(|object| object.contains_key(first))
            {
                return traverse_expression(
                    scope.value.expect("selected non-deferred scope"),
                    &expression.path,
                    operation,
                );
            }
        }
    }
    traverse_expression(root, &expression.path, operation)
}

#[cfg(test)]
fn expression_text<'a>(
    expression: &Expression,
    root: &'a Value,
    scopes: &[Scope<'a>],
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'a>,
) -> Result<String> {
    expression_text_in(expression, root, scopes, operation, None)
        .map_err(NativeProducerFailure::into_ordinary)
}

// A non-emitting expression keeps only actual borrowed inputs and its filter
// suffix. It never registers scalar copy credit or constructs replacement text.
enum ValidationText<'data, 'expression> {
    Scalar(&'data Value),
    Literal(&'expression str),
    Joined(&'data [Value], &'expression str),
}

enum ExpressionValue<'data, 'expression> {
    Borrowed(&'data Value),
    Emitted(String),
    Validation(ValidationText<'data, 'expression>, usize),
}

fn expression_text_in<'a>(
    expression: &Expression,
    root: &'a Value,
    scopes: &[Scope<'a>],
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'a>,
    inputs: Option<&mut Vec<&'a Value>>,
) -> NativeProducerResult<String> {
    Ok(
        evaluate_expression(expression, root, scopes, operation, inputs, true)?
            .expect("emitting expression returns its text"),
    )
}

fn evaluate_expression<'a>(
    expression: &Expression,
    root: &'a Value,
    scopes: &[Scope<'a>],
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'a>,
    mut inputs: Option<&mut Vec<&'a Value>>,
    emit: bool,
) -> NativeProducerResult<Option<String>> {
    let selected = expression_value(expression, root, scopes, operation)?;
    if emit
        && let Some(inputs) = inputs.as_deref_mut()
        && let Some(value) = selected
        && !value.is_array()
        && !value.is_object()
    {
        inputs.push(value);
    }
    let mut value = selected.map(ExpressionValue::Borrowed);
    for (filter_index, filter) in expression.filters.iter().enumerate() {
        match filter {
            Filter::Default(fallback) => {
                if value
                    .as_ref()
                    .is_none_or(|value| matches!(value, ExpressionValue::Borrowed(Value::Null)))
                {
                    if emit {
                        if let Some(inputs) = inputs.as_deref_mut() {
                            inputs.clear();
                        }
                        NativeProducerFailure::lower(
                            operation.reserve_template_text_copy_with_work_outcome(fallback.len()),
                        )?;
                        value = Some(ExpressionValue::Emitted(fallback.clone()));
                    } else {
                        value = Some(ExpressionValue::Validation(
                            ValidationText::Literal(fallback),
                            filter_index + 1,
                        ));
                    }
                }
            }
            Filter::Join(separator) => {
                let array = match value.as_ref() {
                    Some(ExpressionValue::Borrowed(array @ Value::Array(_))) => *array,
                    _ => {
                        return Err(
                            template_error("join requires an array of scalar values").into()
                        );
                    }
                };
                let Value::Array(values) = array else {
                    unreachable!("array kind was selected")
                };
                if emit {
                    if let Some(inputs) = inputs.as_deref_mut() {
                        inputs.clear();
                    }
                    let items = (0..values.len())
                        .map(|index| {
                            let input = operation
                                .template_datum_index(array, index)?
                                .expect("index belongs to the immutable selected array");
                            if let Some(inputs) = inputs.as_deref_mut() {
                                inputs.push(input);
                            }
                            scalar_text(input, &[], operation)
                        })
                        .collect::<NativeProducerResult<Vec<_>>>()?;
                    let bytes = separator
                        .len()
                        .checked_mul(items.len().saturating_sub(1))
                        .and_then(|separators| {
                            items
                                .iter()
                                .try_fold(separators, |bytes, text| bytes.checked_add(text.len()))
                        })
                        .ok_or_else(|| template_error("template joined text length overflow"))?;
                    NativeProducerFailure::lower(
                        operation.reserve_template_text_copy_with_work_outcome(bytes),
                    )?;
                    value = Some(ExpressionValue::Emitted(items.join(separator)));
                } else {
                    // Validate every scalar kind before checking the final text.
                    // An earlier invalid character cannot hide a later type error.
                    for index in 0..values.len() {
                        let input = operation
                            .template_datum_index(array, index)?
                            .expect("index belongs to the immutable selected array");
                        require_scalar(input, &[])?;
                    }
                    value = Some(ExpressionValue::Validation(
                        ValidationText::Joined(values, separator),
                        filter_index + 1,
                    ));
                }
            }
            Filter::Trim | Filter::Upper | Filter::Lower => {
                let current = value
                    .take()
                    .ok_or_else(|| template_error("missing template path"))?;
                if !emit {
                    let (source, start) = match current {
                        ExpressionValue::Borrowed(input) => {
                            require_scalar(input, &[])?;
                            (ValidationText::Scalar(input), filter_index)
                        }
                        ExpressionValue::Validation(source, start) => (source, start),
                        ExpressionValue::Emitted(_) => unreachable!("validation never emits text"),
                    };
                    value = Some(ExpressionValue::Validation(source, start));
                    continue;
                }
                let text = match current {
                    ExpressionValue::Emitted(text) => Cow::Owned(text),
                    ExpressionValue::Borrowed(input @ Value::String(text)) => {
                        operation.template_scalar_input_bytes(input)?;
                        Cow::Borrowed(text.as_str())
                    }
                    ExpressionValue::Borrowed(input) => {
                        Cow::Owned(scalar_text(input, &[], operation)?)
                    }
                    ExpressionValue::Validation(_, _) => {
                        unreachable!("emitting expression has no validation projection")
                    }
                };
                if matches!(&text, Cow::Borrowed(_))
                    || matches!(filter, Filter::Upper | Filter::Lower)
                {
                    let bytes = match filter {
                        Filter::Trim => Some(text.trim().len()),
                        Filter::Upper => text
                            .chars()
                            .flat_map(char::to_uppercase)
                            .try_fold(0usize, |bytes, c| bytes.checked_add(c.len_utf8())),
                        Filter::Lower => text
                            .chars()
                            .flat_map(char::to_lowercase)
                            .try_fold(0usize, |bytes, c| bytes.checked_add(c.len_utf8())),
                        _ => unreachable!(),
                    }
                    .ok_or_else(|| template_error("template case text length overflow"))?;
                    NativeProducerFailure::lower(
                        operation.reserve_template_text_copy_with_work_outcome(bytes),
                    )?;
                }
                let text = match (filter, text) {
                    (Filter::Trim, Cow::Borrowed(text)) => text.trim().to_owned(),
                    (Filter::Trim, Cow::Owned(mut text)) => {
                        let end = text.trim_end().len();
                        text.truncate(end);
                        let start = text.len() - text.trim_start().len();
                        text.drain(..start);
                        text
                    }
                    (Filter::Upper, text) => text.to_uppercase(),
                    (Filter::Lower, text) => text.to_lowercase(),
                    _ => unreachable!(),
                };
                value = Some(ExpressionValue::Emitted(text));
            }
        }
    }
    match value {
        Some(ExpressionValue::Emitted(text)) => Ok(Some(text)),
        Some(ExpressionValue::Borrowed(value)) if emit => {
            scalar_text(value, &[], operation).map(Some)
        }
        Some(ExpressionValue::Borrowed(value)) => {
            require_scalar(value, &[])?;
            validate_expression_text(ValidationText::Scalar(value), &[])?;
            Ok(None)
        }
        Some(ExpressionValue::Validation(source, start)) => {
            validate_expression_text(source, &expression.filters[start..])?;
            Ok(None)
        }
        None => Err(template_error("missing template path").into()),
    }
}

// Case conversion preserves whitespace. Moving trim to this validation sink
// therefore preserves the final scalar count and invalid-character position.
// Contextual lowercasing changes final sigma's identity, but not either fact.
struct ExpressionTextValidator<'expression> {
    filters: &'expression [Filter],
    pending: Vec<(usize, char)>,
    trim: bool,
    characters: usize,
    whitespace: usize,
    whitespace_invalid: Option<(usize, char)>,
    first_invalid: Option<(usize, char)>,
}

impl ExpressionTextValidator<'_> {
    fn character(&mut self, character: char) {
        self.pending.push((0, character));
        while let Some((index, character)) = self.pending.pop() {
            if let Some(filter) = self.filters.get(index) {
                match filter {
                    Filter::Upper => {
                        for character in character.to_uppercase().rev() {
                            self.pending.push((index + 1, character));
                        }
                    }
                    Filter::Lower => {
                        for character in character.to_lowercase().rev() {
                            self.pending.push((index + 1, character));
                        }
                    }
                    Filter::Trim | Filter::Default(_) => {
                        self.pending.push((index + 1, character));
                    }
                    Filter::Join(_) => unreachable!("join cannot follow string conversion"),
                }
            } else {
                self.final_character(character);
            }
        }
    }

    fn final_character(&mut self, character: char) {
        if self.trim && character.is_whitespace() {
            if self.characters != 0 {
                self.whitespace += 1;
                if self.whitespace_invalid.is_none()
                    && !oxml_core::xml::is_xml_1_0_character(character)
                {
                    self.whitespace_invalid = Some((self.whitespace, character));
                }
            }
            return;
        }
        if let Some((position, invalid)) = self.whitespace_invalid.take()
            && self.first_invalid.is_none()
        {
            self.first_invalid = Some((self.characters + position, invalid));
        }
        self.characters += self.whitespace + 1;
        self.whitespace = 0;
        if self.first_invalid.is_none() && !oxml_core::xml::is_xml_1_0_character(character) {
            self.first_invalid = Some((self.characters, character));
        }
    }

    fn scalar(&mut self, value: &Value) -> Result<()> {
        match value {
            Value::String(text) => {
                std::fmt::Write::write_str(self, text)
                    .expect("character validation sink does not fail formatting");
            }
            Value::Number(value) => {
                std::fmt::write(self, format_args!("{value}"))
                    .map_err(|_| template_error("canonical number formatting failed"))?;
            }
            Value::Bool(value) => {
                std::fmt::Write::write_str(self, if *value { "true" } else { "false" })
                    .expect("character validation sink does not fail formatting");
            }
            Value::Null => {}
            Value::Array(_) | Value::Object(_) => {
                unreachable!("scalar kind was checked before character validation")
            }
        }
        Ok(())
    }
}

impl std::fmt::Write for ExpressionTextValidator<'_> {
    fn write_str(&mut self, text: &str) -> std::fmt::Result {
        for character in text.chars() {
            self.character(character);
        }
        Ok(())
    }
}

fn validate_expression_text(source: ValidationText<'_, '_>, filters: &[Filter]) -> Result<()> {
    let mut validator = ExpressionTextValidator {
        filters,
        pending: Vec::new(),
        trim: filters.iter().any(|filter| matches!(filter, Filter::Trim)),
        characters: 0,
        whitespace: 0,
        whitespace_invalid: None,
        first_invalid: None,
    };
    match source {
        ValidationText::Scalar(value) => validator.scalar(value)?,
        ValidationText::Literal(text) => {
            std::fmt::Write::write_str(&mut validator, text)
                .expect("character validation sink does not fail formatting");
        }
        ValidationText::Joined(values, separator) => {
            for (index, value) in values.iter().enumerate() {
                if index != 0 {
                    std::fmt::Write::write_str(&mut validator, separator)
                        .expect("character validation sink does not fail formatting");
                }
                validator.scalar(value)?;
            }
        }
    }
    if let Some((position, character)) = validator.first_invalid {
        return Err(oxml_core::OxmlError::InvalidValue(format!(
            "template replacement holds U+{:04X} at character {}, a character XML 1.0 cannot carry",
            u32::from(character),
            position,
        ))
        .into());
    }
    Ok(())
}

#[cfg(test)]
#[test]
fn versioned_template_expression_paths_and_filters_are_typed() {
    let data = serde_json::json!({"person":{"name":"  Straße  ","values":[1,false,null,"é"]},"a}}|b":"literal", "zero":0, "empty":"", "wrong":3, "greek":"ΟΣ", "turkish":"İ"});
    for (source, expected) in [
        ("person.name | trim | upper", "STRASSE"),
        ("person.name | upper | trim | trim", "STRASSE"),
        ("greek | lower", "ος"),
        ("turkish | lower", "i\u{307}"),
        (r#"["a}}|b"]"#, "literal"),
        ("person.values[1]", "false"),
        (r#"person.values | join("/")"#, "1/false//é"),
        (r#"absent | default("fallback")"#, "fallback"),
        (r#"zero | default("fallback")"#, "0"),
        (r#"empty | default("fallback")"#, ""),
    ] {
        let word = format!(
            r#"<w:p xmlns:w="{}"><w:r><w:t>{source}</w:t></w:r></w:p>"#,
            rdocx_oxml::namespace::W_NS,
        );
        let mut operation = expression_test_operation(&data, word.as_bytes());
        assert_eq!(
            expression_text(
                &parse_expression(source).unwrap(),
                &data,
                &[],
                &mut operation
            )
            .unwrap(),
            expected,
            "{source}"
        );
    }
    for source in [
        r#"wrong.child | default("fallback")"#,
        r#"person[0] | default("fallback")"#,
        r#"person.values | join(1)"#,
        "person.name | trim()",
        "person.name | unknown",
        "person.values[-1]",
        "person..name",
    ] {
        assert!(
            parse_expression(source)
                .and_then(|expression| expression_text(
                    &expression,
                    &data,
                    &[],
                    &mut rdocx_oxml::document::ScopedWordOperation::with_template_inputs(
                        vec![],
                        vec![],
                        &data
                    )
                    .unwrap()
                ))
                .is_err(),
            "{source}"
        );
    }
}

#[test]
fn template_join_reserves_the_final_copy_before_allocating() {
    let data = serde_json::json!({"values": vec![Value::Null; 1000]});
    let expression = parse_expression(r#"values | join(",")"#).unwrap();
    for remaining in [998, 999] {
        let mut operation =
            rdocx_oxml::document::ScopedWordOperation::with_template_inputs(vec![], vec![], &data)
                .unwrap();
        let values = operation
            .template_datum_key(&data, "values")
            .unwrap()
            .unwrap();
        for index in 0..1000 {
            let input = operation
                .template_datum_index(values, index)
                .unwrap()
                .unwrap();
            assert_eq!(operation.template_scalar_input_bytes(input).unwrap(), 0);
        }
        let allowance = 1000 * 64 * (rdocx_oxml::namespace::W_NS.len() + 64);
        operation
            .reserve_template_text_copy(allowance - remaining)
            .unwrap();
        let result = expression_text(&expression, &data, &[], &mut operation);
        if remaining == 998 {
            assert!(
                result.is_err(),
                "the final 999-byte joined copy must be reserved"
            );
        } else {
            assert_eq!(result.unwrap(), ",".repeat(999));
            assert!(
                operation.reserve_template_text_copy(1).is_err(),
                "the exact final copy consumed the remaining allowance"
            );
        }
    }
}

#[test]
fn template_case_filters_reserve_owned_outputs_but_trim_reuses_them() {
    let data = serde_json::json!({"value": "x".repeat(10_000)});
    for (source, remaining, succeeds) in [
        ("value | upper | lower", 15_000, false),
        ("value | lower | upper", 15_000, false),
        ("value | upper | trim | trim", 10_000, true),
    ] {
        let mut operation =
            rdocx_oxml::document::ScopedWordOperation::with_template_inputs(vec![], vec![], &data)
                .unwrap();
        let input = operation
            .template_datum_key(&data, "value")
            .unwrap()
            .unwrap();
        assert_eq!(
            operation.template_scalar_input_bytes(input).unwrap(),
            10_000
        );
        let allowance = (64 + 10_000) * (rdocx_oxml::namespace::W_NS.len() + 64);
        operation
            .reserve_template_text_copy(allowance - remaining)
            .unwrap();
        let result = expression_text(
            &parse_expression(source).unwrap(),
            &data,
            &[],
            &mut operation,
        );
        assert_eq!(result.is_ok(), succeeds, "{source}");
        if succeeds {
            assert_eq!(result.unwrap(), "X".repeat(10_000));
            assert!(operation.reserve_template_text_copy(1).is_err());
        }
    }
}

#[test]
fn template_scalar_copy_producer_shares_one_input_allowance() {
    let data = serde_json::json!({"big": "x".repeat(10_000), "unused": "z".repeat(1024 * 1024)});
    let mut operation =
        rdocx_oxml::document::ScopedWordOperation::with_template_inputs(vec![], vec![], &data)
            .unwrap();
    let expression = parse_expression("big").unwrap();
    let mut completed = 0;
    for _ in 0..1000 {
        match expression_text(&expression, &data, &[], &mut operation) {
            Ok(text) => {
                assert_eq!(text.len(), 10_000);
                completed += 1;
            }
            Err(error) => {
                assert!(
                    error
                        .to_string()
                        .contains("template text copy exceeds selected input work")
                );
                assert!(completed > 0 && completed < 1000);
                return;
            }
        }
    }
    panic!("repeated real scalar copies must consume one shared input allowance");
}

#[test]
fn template_repeated_json_copies_refuse_atomically_without_unused_sibling_credit() {
    let data =
        serde_json::json!({"big": "x".repeat(10_000), "unused": "z".repeat(16 * 1024 * 1024)});
    let mut document = Document::new();
    document.add_paragraph(&"{{ big }}".repeat(200));
    let before = document.to_bytes().unwrap();
    let error = document
        .render_template_versioned(&data, 1)
        .unwrap_err()
        .to_string();
    assert!(
        error.contains("template text copy exceeds selected input work"),
        "{error}"
    );
    assert_eq!(document.to_bytes().unwrap(), before);
}

#[test]
fn template_empty_json_operands_join_in_the_real_native_pipeline() {
    for input in [Value::Null, Value::String(String::new())] {
        let data = serde_json::json!({"values": vec![input; 1000]});
        let mut document = Document::new();
        document.add_paragraph(r#"{{ values | join(",") }}"#);
        document.render_template_versioned(&data, 1).unwrap();
        assert_eq!(document.paragraphs()[0].text(), ",".repeat(999));
    }
}

#[test]
fn template_ingress_preserves_recursive_model_refusal_without_publication() {
    let mut table = CT_Tbl::new();
    for _ in 1..33 {
        let mut outer = CT_Tbl::new();
        let mut row = CT_Row::new();
        let mut cell = CT_Tc::new();
        cell.content.push(CellContent::Table(table));
        row.cells.push(cell);
        outer.rows.push(row);
        table = outer;
    }
    let mut document = Document::new();
    document.document.body.content.push(std::sync::Arc::new(
        rdocx_oxml::document::BodyContent::Table(Box::new(table)),
    ));
    let expected = document
        .validate_model_resource_limits()
        .unwrap_err()
        .to_string();
    let original_children = document.document.body.content.len();
    let original_parts = document.package.parts.clone();
    let actual = document
        .render_template_versioned(&serde_json::json!({}), 1)
        .unwrap_err()
        .to_string();
    assert_eq!(actual, expected);
    assert_eq!(document.document.body.content.len(), original_children);
    assert_eq!(document.package.parts, original_parts);
}

#[test]
fn versioned_template_filters_keep_nested_borrowed_inputs_and_unicode_output() {
    let data = serde_json::json!({
        "title": "root", "greek": "ΟΣ", "turkish": "İ",
        "rows": [
            {"name": "  Straße  ", "tags": [1, false, null, "é"], "items": [{"label": "one"}]},
            {"name": " second ", "tags": ["", null], "items": []},
        ],
    });
    let original = data.clone();
    let mut document = Document::new();
    for text in [
        "{% for row in rows %}",
        r#"{{ row.name | upper | trim | trim }}:{{ row.tags | join("/") }}"#,
        "{% for child in row.items %}",
        "{{ child.label }}",
        "{% endfor %}",
        "{% endfor %}",
        "{{ title }}",
        "{{ greek | lower }}/{{ turkish | lower }}",
    ] {
        document.add_paragraph(text);
    }
    document.render_template_versioned(&data, 1).unwrap();
    let text = document
        .paragraphs()
        .iter()
        .map(|paragraph| paragraph.text())
        .collect::<Vec<_>>();
    assert_eq!(
        text,
        [
            "STRASSE:1/false//é",
            "one",
            "SECOND:/",
            "root",
            "ος/i\u{307}"
        ]
    );
    assert_eq!(data, original);
    let bytes = document.to_bytes().unwrap();
    let reopened = Document::from_bytes(&bytes).unwrap();
    assert_eq!(
        reopened
            .paragraphs()
            .iter()
            .map(|paragraph| paragraph.text())
            .collect::<Vec<_>>(),
        text
    );
}

#[test]
fn loop_scope_lookup_retains_actual_input_membership_and_deferred_fallback() {
    let data = serde_json::json!({
        "title": "root", "rows": [{"name": "first", "items": [{"label": "nested"}]}],
    });
    let mut operation =
        rdocx_oxml::document::ScopedWordOperation::with_template_inputs(vec![], vec![], &data)
            .unwrap();
    let rows = operation
        .template_datum_key(&data, "rows")
        .unwrap()
        .unwrap();
    let row = operation.template_datum_index(rows, 0).unwrap().unwrap();
    let scopes = [Scope {
        name: "row".into(),
        value: Some(row),
        deferred: false,
    }];
    for path in ["row.name", "name"] {
        let expression = parse_expression(path).unwrap();
        let selected = expression_value(&expression, &data, &scopes, &mut operation)
            .unwrap()
            .unwrap();
        assert!(std::ptr::eq(selected, &row["name"]));
        let legacy_path = path.split('.').map(str::to_owned).collect::<Vec<_>>();
        let ResolvedValue::Value(selected) =
            resolve_value(&data, &scopes, &legacy_path, &mut operation).unwrap()
        else {
            panic!("real borrowed scope must not be deferred")
        };
        assert!(std::ptr::eq(selected, &row["name"]));
    }
    let deferred = [Scope {
        name: "item".into(),
        value: None,
        deferred: true,
    }];
    assert!(deferred_expression(
        &parse_expression("item.label").unwrap(),
        &data,
        &deferred
    ));
    assert!(matches!(
        resolve_value(
            &data,
            &deferred,
            &["item".into(), "label".into()],
            &mut operation
        )
        .unwrap(),
        ResolvedValue::Deferred
    ));
    let ResolvedValue::Value(root) =
        resolve_value(&data, &deferred, &["title".into()], &mut operation).unwrap()
    else {
        panic!("known root input remains selected through deferred validation")
    };
    assert!(std::ptr::eq(root, &data["title"]));
}

#[derive(Debug, Clone)]
struct Scope<'data> {
    name: String,
    value: Option<&'data Value>,
    deferred: bool,
}

enum ResolvedValue<'a> {
    Value(&'a Value),
    Deferred,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum EndKind {
    For,
    If,
}

impl EndKind {
    fn name(self) -> &'static str {
        match self {
            Self::For => "endfor",
            Self::If => "endif",
        }
    }
}

#[derive(Debug, Clone)]
enum Control {
    For { name: String, path: Vec<String> },
    If { path: Vec<String> },
    End(EndKind),
}

#[derive(Debug)]
enum Block<T> {
    Item {
        value: T,
    },
    For {
        name: String,
        path: Vec<String>,
        source_range: std::ops::Range<usize>,
        replacement_range: std::ops::Range<usize>,
        body: Vec<Block<T>>,
    },
    If {
        path: Vec<String>,
        body: Vec<Block<T>>,
    },
}

fn marker_from_sources(sources: &[String]) -> Result<Option<Control>> {
    let with_controls = sources
        .iter()
        .filter(|source| source.contains("{%") || source.contains("%}"))
        .collect::<Vec<_>>();
    if with_controls.is_empty() {
        return Ok(None);
    }
    let nonempty = sources
        .iter()
        .filter(|source| !source.trim().is_empty())
        .collect::<Vec<_>>();
    if nonempty.len() != 1 || with_controls.len() != 1 {
        return Err(template_error(
            "a control marker must occupy its own paragraph or table row",
        ));
    }
    parse_control(nonempty[0]).map(Some)
}

fn parse_control(source: &str) -> Result<Control> {
    let trimmed = source.trim();
    if !trimmed.starts_with("{%") || !trimmed.ends_with("%}") {
        return Err(template_error(
            "a control marker must occupy its own paragraph or table row",
        ));
    }
    let inner = trimmed[2..trimmed.len() - 2].trim();
    if inner.is_empty()
        || inner.contains("{{")
        || inner.contains("{%")
        || inner.contains("}}")
        || inner.contains("%}")
    {
        return Err(template_error("malformed control tag"));
    }
    let words = inner.split_whitespace().collect::<Vec<_>>();
    match words.as_slice() {
        ["for", name, "in", path] => {
            validate_scope_name(name)?;
            Ok(Control::For {
                name: (*name).to_owned(),
                path: parse_path(path)?.into_iter().map(str::to_owned).collect(),
            })
        }
        ["if", path] => Ok(Control::If {
            path: parse_path(path)?.into_iter().map(str::to_owned).collect(),
        }),
        ["endfor"] => Ok(Control::End(EndKind::For)),
        ["endif"] => Ok(Control::End(EndKind::If)),
        _ => Err(template_error("unsupported or malformed control tag")),
    }
}

fn validate_scope_name(name: &str) -> Result<()> {
    if name.is_empty()
        || name.contains('.')
        || name.chars().any(|character| {
            character.is_whitespace() || matches!(character, '{' | '}' | '%' | '\0')
        })
    {
        return Err(template_error("invalid loop variable"));
    }
    Ok(())
}

fn parse_blocks<T: Clone>(
    items: &[T],
    marker: impl Fn(&T) -> Result<Option<Control>>,
) -> Result<Vec<Block<T>>> {
    let (blocks, next) = parse_block_level(items, 0, None, &marker)?;
    if next != items.len() {
        return Err(template_error("unexpected control marker"));
    }
    Ok(blocks)
}

fn parse_block_level<T: Clone, F: Fn(&T) -> Result<Option<Control>>>(
    items: &[T],
    mut index: usize,
    expected: Option<EndKind>,
    marker: &F,
) -> Result<(Vec<Block<T>>, usize)> {
    let mut blocks = Vec::new();
    while index < items.len() {
        match marker(&items[index])? {
            None => {
                blocks.push(Block::Item {
                    value: items[index].clone(),
                });
                index += 1;
            }
            Some(Control::For { name, path }) => {
                let (body, next) = parse_block_level(items, index + 1, Some(EndKind::For), marker)?;
                blocks.push(Block::For {
                    name,
                    path,
                    source_range: index + 1..next - 1,
                    replacement_range: index..next,
                    body,
                });
                index = next;
            }
            Some(Control::If { path }) => {
                let (body, next) = parse_block_level(items, index + 1, Some(EndKind::If), marker)?;
                blocks.push(Block::If { path, body });
                index = next;
            }
            Some(Control::End(actual)) => {
                let Some(expected) = expected else {
                    return Err(template_error(&format!(
                        "unexpected {} marker",
                        actual.name()
                    )));
                };
                if actual != expected {
                    return Err(template_error(&format!(
                        "expected {} before {}",
                        expected.name(),
                        actual.name()
                    )));
                }
                return Ok((blocks, index + 1));
            }
        }
    }
    if let Some(expected) = expected {
        return Err(template_error(&format!(
            "missing {} marker",
            expected.name()
        )));
    }
    Ok((blocks, index))
}

fn is_truthy(value: &Value) -> bool {
    match value {
        Value::Null => false,
        Value::Bool(value) => *value,
        Value::Number(value) => value.as_f64().is_some_and(|number| number != 0.0),
        Value::String(value) => !value.is_empty(),
        Value::Array(value) => !value.is_empty(),
        Value::Object(value) => !value.is_empty(),
    }
}

fn resolve_value<'a>(
    root: &'a Value,
    scopes: &[Scope<'a>],
    path: &[String],
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'a>,
) -> Result<ResolvedValue<'a>> {
    let display_path = path.join(".");
    for scope in scopes.iter().rev() {
        if path
            .first()
            .is_some_and(|component| component == &scope.name)
        {
            if scope.deferred {
                return Ok(ResolvedValue::Deferred);
            }
            return traverse_path(
                scope.value.expect("selected non-deferred scope"),
                &path[1..],
                &display_path,
                operation,
            )
            .map(ResolvedValue::Value);
        }
    }
    let mut saw_deferred = false;
    for scope in scopes.iter().rev() {
        if scope.deferred {
            saw_deferred = true;
            continue;
        }
        if let Some(value) = try_traverse_path(
            scope.value.expect("selected non-deferred scope"),
            path,
            operation,
        )? {
            return Ok(ResolvedValue::Value(value));
        }
    }
    if let Some(value) = try_traverse_path(root, path, operation)? {
        return Ok(ResolvedValue::Value(value));
    }
    if saw_deferred {
        for scope in scopes.iter().rev().filter(|scope| !scope.deferred) {
            if path.first().is_some_and(|component| {
                scope
                    .value
                    .and_then(Value::as_object)
                    .is_some_and(|object| object.contains_key(component))
            }) {
                return traverse_path(
                    scope.value.expect("selected non-deferred scope"),
                    path,
                    &display_path,
                    operation,
                )
                .map(ResolvedValue::Value);
            }
        }
        if path.first().is_some_and(|component| {
            root.as_object()
                .is_some_and(|object| object.contains_key(component))
        }) {
            return traverse_path(root, path, &display_path, operation).map(ResolvedValue::Value);
        }
        return Ok(ResolvedValue::Deferred);
    }
    traverse_path(root, path, &display_path, operation).map(ResolvedValue::Value)
}

fn try_traverse_path<'a>(
    mut value: &'a Value,
    path: &[String],
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'a>,
) -> Result<Option<&'a Value>> {
    for component in path {
        if !value.is_object() {
            return Ok(None);
        }
        let Some(next) = operation.template_datum_key(value, component)? else {
            return Ok(None);
        };
        value = next;
    }
    Ok(Some(value))
}

fn traverse_path<'a>(
    mut value: &'a Value,
    path: &[String],
    display_path: &str,
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'a>,
) -> Result<&'a Value> {
    for component in path {
        let Value::Object(_) = value else {
            return Err(template_error(&format!(
                "path `{display_path}` crosses a non-object value"
            )));
        };
        let Some(next) = operation.template_datum_key(value, component)? else {
            return Err(template_error(&format!("missing path `{display_path}`")));
        };
        value = next;
    }
    Ok(value)
}

fn require_scalar(value: &Value, path: &[String]) -> Result<()> {
    if matches!(value, Value::Array(_) | Value::Object(_)) {
        return Err(template_error(&format!(
            "path `{}` does not resolve to a scalar value",
            path.join("."),
        )));
    }
    Ok(())
}

fn scalar_text<'a>(
    value: &'a Value,
    path: &[String],
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'a>,
) -> NativeProducerResult<String> {
    require_scalar(value, path)?;
    let bytes = operation.template_scalar_input_bytes(value)?;
    NativeProducerFailure::lower(operation.reserve_template_text_copy_with_work_outcome(bytes))?;
    match value {
        Value::String(value) => Ok(value.clone()),
        Value::Number(value) => {
            let mut text = String::with_capacity(bytes);
            std::fmt::write(&mut text, format_args!("{value}"))
                .map_err(|_| template_error("canonical number formatting failed"))?;
            Ok(text)
        }
        Value::Bool(value) => Ok(if *value { "true" } else { "false" }.to_owned()),
        Value::Null => Ok(String::new()),
        Value::Array(_) | Value::Object(_) => {
            unreachable!("scalar kind was checked before admission")
        }
    }
}

fn parse_path(inner: &str) -> Result<Vec<&str>> {
    let path = inner.trim();
    if path.is_empty() {
        return Err(template_error("empty scalar path"));
    }
    let components = path.split('.').collect::<Vec<_>>();
    if components.iter().any(|component| {
        component.is_empty()
            || component.chars().any(|character| {
                character.is_whitespace() || matches!(character, '{' | '}' | '%' | '\0')
            })
    }) {
        return Err(template_error("invalid dotted scalar path"));
    }
    Ok(components)
}

fn template_error(message: &str) -> Error {
    Error::Other(format!("invalid template: {message}"))
}

fn collect_table(table: &CT_Tbl, sources: &mut Vec<String>) {
    for (_, _, control) in &table.content_controls {
        collect_control(control, sources);
    }
    for row in &table.rows {
        collect_row(row, sources);
    }
}

fn collect_control(control: &CT_Sdt, sources: &mut Vec<String>) {
    for content in &control.content {
        match content {
            SdtContent::Paragraph(paragraph) => {
                sources.extend(placeholder::replaceable_texts(paragraph));
            }
            SdtContent::Table(table) => collect_table(table, sources),
            SdtContent::Row(row) => collect_row(row, sources),
            SdtContent::Cell(cell) => collect_cell(cell, sources),
            SdtContent::ContentControl(nested) => collect_control(nested, sources),
            SdtContent::Run(_) | SdtContent::RawXml(_) => {}
        }
    }
}

fn collect_row(row: &CT_Row, sources: &mut Vec<String>) {
    for (_, _, control) in &row.content_controls {
        collect_control(control, sources);
    }
    for cell in &row.cells {
        collect_cell(cell, sources);
    }
}

fn collect_row_marker_sources(row: &CT_Row, sources: &mut Vec<String>) {
    for (_, _, control) in &row.content_controls {
        collect_control_marker_sources(control, sources);
    }
    for cell in &row.cells {
        collect_cell_marker_sources(cell, sources);
    }
}

fn collect_cell_marker_sources(cell: &CT_Tc, sources: &mut Vec<String>) {
    for content in &cell.content {
        match content {
            CellContent::Paragraph(paragraph) => {
                sources.extend(placeholder::replaceable_texts(paragraph));
            }
            CellContent::Table(_) => {}
            CellContent::ContentControl(control) => {
                collect_control_marker_sources(control, sources);
            }
        }
    }
}

fn collect_control_marker_sources(control: &CT_Sdt, sources: &mut Vec<String>) {
    for content in &control.content {
        match content {
            SdtContent::Paragraph(paragraph) => {
                sources.extend(placeholder::replaceable_texts(paragraph));
            }
            SdtContent::Table(_) => {}
            SdtContent::Row(row) => collect_row_marker_sources(row, sources),
            SdtContent::Cell(cell) => collect_cell_marker_sources(cell, sources),
            SdtContent::ContentControl(nested) => {
                collect_control_marker_sources(nested, sources);
            }
            SdtContent::Run(run) => sources.push(
                run.content
                    .iter()
                    .filter_map(|content| match content {
                        RunContent::Text(text) => Some(text.text.as_str()),
                        _ => None,
                    })
                    .collect(),
            ),
            SdtContent::RawXml(_) => {}
        }
    }
}

fn collect_cell(cell: &CT_Tc, sources: &mut Vec<String>) {
    for content in &cell.content {
        match content {
            CellContent::Paragraph(paragraph) => {
                sources.extend(placeholder::replaceable_texts(paragraph));
            }
            CellContent::Table(table) => collect_table(table, sources),
            CellContent::ContentControl(control) => collect_control(control, sources),
        }
    }
}

#[cfg(test)]
pub(crate) fn chart_sources(xml: &[u8]) -> Result<Vec<String>> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut sources = Vec::new();
    let mut buffer = Vec::new();

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Eof) => break,
            Ok(Event::Start(element))
                if matches_local_name(element.name().as_ref(), b"t")
                    || matches_local_name(element.name().as_ref(), b"v") =>
            {
                sources.push(oxml_core::xml_text::read_element_text(
                    &mut reader,
                    element.name(),
                ));
            }
            Ok(_) => {}
            Err(error) => return Err(template_xml_error(error)),
        }
        buffer.clear();
    }

    Ok(sources)
}

fn template_xml_error(error: quick_xml::Error) -> Error {
    Error::Other(format!("invalid template XML: {error}"))
}

#[cfg(test)]
#[test]
fn versioned_template_delimiters_are_quoted_and_escaped_once() {
    let source = r#"A{{ ["x}}|y"] | default("{%literal%}") }}B {{{{name}}}} C {%{% if q %}%}"#;
    let tokens = scalar_tokens(source, true).unwrap();
    let data = serde_json::json!({"x}}|y":"{{inserted}}\u{e000}rdocx-template-0\u{e001}"});
    let mut output = source.to_owned();
    for token in tokens.into_iter().rev() {
        let value = match token.value {
            ScalarValue::Expression(expression) => expression_text(
                &expression,
                &data,
                &[],
                &mut rdocx_oxml::document::ScopedWordOperation::with_template_inputs(
                    vec![],
                    vec![],
                    &data,
                )
                .unwrap(),
            )
            .unwrap(),
            ScalarValue::Literal(text) => text.to_owned(),
        };
        output.replace_range(token.range, &value);
    }
    assert_eq!(
        output,
        "A{{inserted}}\u{e000}rdocx-template-0\u{e001}B {{name}} C {% if q %}"
    );
    for source in [
        "{{ missing",
        "{{ x | default(\"unterminated) }}",
        "{{ x {% }}",
        "bad }}",
    ] {
        assert!(scalar_tokens(source, true).is_err(), "{source}");
    }
}

#[test]
fn scoped_row_consumer_matches_actual_native_direct_and_all_visitors() {
    for body in [
        "<w:tc><w:p><w:r><w:t>{% if flag %}</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:tc>",
        "<w:tc><w:sdt><w:sdtContent><w:r><w:t>direct</w:t><w:t>only</w:t></w:r><w:p><w:r><w:t>both</w:t></w:r></w:p></w:sdtContent></w:sdt></w:tc><w:tc/>",
        "<w:sdt><w:sdtContent><w:tc><w:p><w:r><w:t>control</w:t></w:r></w:p></w:tc></w:sdtContent></w:sdt><w:tc><w:p/></w:tc>",
    ] {
        let xml = format!(
            r#"<w:tr xmlns:w="{}">{body}</w:tr>"#,
            rdocx_oxml::namespace::W_NS
        );
        let wrapped = format!(
            r#"<w:tbl xmlns:w="{}">{xml}</w:tbl>"#,
            rdocx_oxml::namespace::W_NS
        );
        let table = CT_Tbl::from_xml_fragment_checked(wrapped.as_bytes()).unwrap();
        let row = &table.rows[0];
        let mut old_direct = Vec::new();
        collect_row_marker_sources(row, &mut old_direct);
        let mut old_all = Vec::new();
        collect_row(row, &mut old_all);
        let mut operation = rdocx_oxml::document::ScopedWordOperation::new(xml.as_bytes());
        let source = operation.source(0..xml.len(), &Default::default()).unwrap();
        let (buffers, direct, all, hazard) =
            operation.template_row_replaceable_texts(&source).unwrap();
        let strings = |view: &[usize]| {
            view.iter()
                .map(|index| buffers[*index].as_str())
                .collect::<Vec<_>>()
        };
        assert_eq!(strings(&direct), old_direct);
        assert_eq!(strings(&all), old_all);
        assert_eq!(
            program_marker(&old_direct, true).unwrap().is_some(),
            program_marker(
                &direct
                    .iter()
                    .map(|index| buffers[*index].clone())
                    .collect::<Vec<_>>(),
                true
            )
            .unwrap()
            .is_some()
        );
        assert_eq!(
            hazard,
            !row.content_controls.is_empty()
                || row
                    .extra_xml
                    .iter()
                    .any(|(position, raw)| !CT_Row::raw_is_root_attributes(*position, raw))
        );
    }
}

#[cfg(test)]
#[test]
fn scoped_template_clone_lineage_keeps_physical_body_and_field_slots() {
    use rdocx_oxml::document::BodyContent;
    use rdocx_oxml::text::{CT_R, Field};
    let mut paragraph = CT_P::new();
    let mut run = CT_R::new("same");
    run.content
        .push(RunContent::Field(Field::new("CUSTOM", "same")));
    run.content
        .push(RunContent::Field(Field::new("CUSTOM", "same")));
    paragraph.runs.push(run);
    let mut document = Document::new();
    let mut table = CT_Tbl::new();
    let mut row = CT_Row::new();
    let mut cell = CT_Tc::new();
    cell.content = vec![CellContent::Paragraph(paragraph.clone())];
    row.cells.push(cell);
    table.rows.push(row);
    document.document.body.content = vec![
        std::sync::Arc::new(BodyContent::Table(Box::new(table))),
        std::sync::Arc::new(BodyContent::RawXml(Box::new(b"<w:opaque/>".to_vec()))),
        std::sync::Arc::new(BodyContent::Paragraph(Box::new(paragraph))),
    ];
    let (candidate, mut lineage) = TemplateWordLineage::clone_for_staging(&document);
    assert_eq!(
        lineage.preparation[0].as_ref().unwrap().0,
        vec![
            TemplateWordStep::Main,
            TemplateWordStep::BodyItem(0),
            TemplateWordStep::TableRow(0),
            TemplateWordStep::RowCell(0),
            TemplateWordStep::CellItem(0)
        ]
    );
    assert_eq!(
        lineage.preparation[1].as_ref().unwrap().0,
        vec![TemplateWordStep::Main, TemplateWordStep::BodyItem(2)]
    );
    let BodyContent::Paragraph(original) = document.document.body.content[2].as_ref() else {
        unreachable!()
    };
    let BodyContent::Paragraph(current) = candidate.document.body.content[2].as_ref() else {
        unreachable!()
    };
    let path = current.accepted_run_paths().remove(0);
    let nested = lineage.initial_field(0, &path, 1).unwrap();
    let direct = lineage.initial_field(1, &path, 1).unwrap();
    assert!(
        !std::ptr::eq(nested, direct),
        "equal nested content keeps its own actual frozen owner"
    );
    let RunContent::Field(first) = &original.runs[0].content[1] else {
        unreachable!()
    };
    let RunContent::Field(second) = &original.runs[0].content[2] else {
        unreachable!()
    };
    assert!(std::ptr::eq(
        lineage.initial_field(1, &path, 1).unwrap(),
        first
    ));
    assert!(std::ptr::eq(
        lineage.initial_field(1, &path, 2).unwrap(),
        second
    ));
    assert!(!std::ptr::eq(first, second));
    lineage.installed_field(1, &path, 1);
    assert!(lineage.initial_field(1, &path, 1).is_none());
    assert!(std::ptr::eq(
        lineage.initial_field(1, &path, 2).unwrap(),
        second
    ));
    lineage.finish_preparation();
    assert!(lineage.initial_field(1, &path, 2).is_none());
}

#[cfg(test)]
#[test]
fn scoped_template_initial_preparation_uses_the_existing_operation_refusal() {
    use rdocx_oxml::document::{BodyContent, ScopedWordOperation};
    for kind in 0..3 {
        let xml = if kind == 1 {
            format!(
                r#"<w:p xmlns:w="{}"><w:sdt><w:sdtContent><w:r><w:t>outside</w:t></w:r><w:fldSimple w:instr="CUSTOM"><w:r><w:t>cache</w:t></w:r></w:fldSimple></w:sdtContent></w:sdt></w:p>"#,
                rdocx_oxml::namespace::W_NS
            )
        } else {
            format!(
                r#"<w:p xmlns:w="{}"><w:r><w:t>outside</w:t></w:r><w:fldSimple w:instr="CUSTOM"><w:r><w:t>cache</w:t></w:r></w:fldSimple></w:p>"#,
                rdocx_oxml::namespace::W_NS
            )
        };
        let paragraph = CT_P::from_xml_fragment(xml.as_bytes()).unwrap();
        let item = if kind == 2 {
            let mut table = CT_Tbl::new();
            let mut row = CT_Row::new();
            let mut cell = CT_Tc::new();
            cell.content = vec![CellContent::Paragraph(paragraph)];
            row.cells.push(cell);
            table.rows.push(row);
            BodyContent::Table(Box::new(table))
        } else {
            BodyContent::Paragraph(Box::new(paragraph))
        };
        let mut document = Document::new();
        document.document.body.content = vec![std::sync::Arc::new(item)];
        let data = Value::Null;
        let mut operation = ScopedWordOperation::with_template_word_inputs(
            Vec::new(),
            Vec::new(),
            vec![&document.document.body],
            Vec::new(),
            Vec::new(),
            Vec::new(),
            &data,
        )
        .unwrap();
        let mut fields = Vec::new();
        crate::document::visit_body_paragraphs(
            &document.document.body.content,
            false,
            &mut |paragraph| {
                for path in paragraph.accepted_run_paths() {
                    for content in &paragraph.accepted_run(&path).unwrap().content {
                        if let RunContent::Field(field) = content {
                            fields.push((field, field));
                        }
                    }
                }
            },
        );
        assert_eq!(fields.len(), 1, "one physical Field in fixture {kind}");
        let source = operation
            .source_model_document(&document.document, &[], &fields, &[])
            .unwrap();
        // This actual reader establishes selected current Field coverage for
        // the retained parsed-writer fixture before testing copy exhaustion.
        // Unknown writer coverage alone cannot be used as a debit witness.
        operation.source_document(&source).unwrap();
        let mut refused = false;
        for _ in 0..10000 {
            if operation.repeat_source(&source).is_err() {
                refused = true;
                break;
            }
        }
        assert!(
            refused,
            "the actual known Field copy ledger must be exhausted for owner {kind}"
        );
        let (mut candidate, mut lineage) = TemplateWordLineage::clone_for_staging(&document);
        assert!(
            candidate
                .prepare_staged_template_package(
                    &mut operation,
                    &mut lineage,
                    &mut crate::document::TemplateMainSources::default()
                )
                .is_err(),
            "actual owner {kind}"
        );
        assert!(lineage.prepared);
        let mut ordinary = document.clone_for_staging();
        ordinary.prepare_staged_package(None).unwrap();
    }
}

#[cfg(test)]
#[test]
fn scoped_template_initial_preparation_preserves_ordinary_model_and_package_results() {
    use rdocx_oxml::document::{BodyContent, ScopedWordOperation};
    use rdocx_oxml::text::{CT_R, Field};
    let mut paragraph = CT_P::new();
    let mut run = CT_R::new("ordinary sibling");
    run.content
        .push(RunContent::Field(Field::new("CUSTOM", "cache")));
    paragraph.runs.push(run);
    let mut document = Document::new();
    document.document.body.content = vec![std::sync::Arc::new(BodyContent::Paragraph(Box::new(
        paragraph,
    )))];
    let data = Value::Null;
    let mut operation = ScopedWordOperation::with_template_word_inputs(
        Vec::new(),
        Vec::new(),
        vec![&document.document.body],
        Vec::new(),
        Vec::new(),
        Vec::new(),
        &data,
    )
    .unwrap();
    let (mut candidate, mut lineage) = TemplateWordLineage::clone_for_staging(&document);
    let mut ordinary = document.clone_for_staging();
    let expected = ordinary.prepare_staged_package(None).unwrap();
    let actual = candidate
        .prepare_staged_template_package(
            &mut operation,
            &mut lineage,
            &mut crate::document::TemplateMainSources::default(),
        )
        .unwrap();
    assert_eq!(actual, expected);
    assert_eq!(candidate.document, ordinary.document);
    assert_eq!(candidate.package.parts, ordinary.package.parts);
}

#[cfg(test)]
#[test]
fn scoped_template_initial_writer_carries_actual_main_bytes_and_preserves_legacy_programs() {
    use rdocx_oxml::document::{BodyContent, ScopedWordOperation};
    use rdocx_oxml::text::{CT_R, Field};
    let mut paragraph = CT_P::new();
    let mut run = CT_R::new("ordinary sibling");
    run.content
        .push(RunContent::Field(Field::new("CUSTOM", "cache")));
    paragraph.runs.push(run);
    let mut document = Document::new();
    document.document.body.content = vec![std::sync::Arc::new(BodyContent::Paragraph(Box::new(
        paragraph,
    )))];
    let data = Value::Null;
    let mut operation = ScopedWordOperation::with_template_word_inputs(
        Vec::new(),
        Vec::new(),
        vec![&document.document.body],
        Vec::new(),
        Vec::new(),
        Vec::new(),
        &data,
    )
    .unwrap();
    let (mut candidate, lineage) = TemplateWordLineage::clone_for_staging(&document);
    let mut ordinary = document.clone_for_staging();
    let expected = ordinary.template_programs().unwrap();
    let mut main_sources = crate::document::TemplateMainSources::default();
    let actual = candidate
        .template_programs_scoped(&mut operation, &lineage, &mut main_sources)
        .unwrap();
    let source = main_sources.source.take();
    let source = source.expect("the actual fresh main writer returns its source");
    assert_eq!(
        source.as_bytes(),
        candidate
            .package
            .get_part(&candidate.doc_part_name)
            .unwrap()
    );
    assert_eq!(candidate.package.parts, ordinary.package.parts);
    assert_eq!(actual.len(), expected.len());
    for (actual, expected) in actual.iter().zip(&expected) {
        assert_eq!(
            actual.content.bytes().unwrap(),
            expected.content.bytes().unwrap()
        );
        assert_eq!(actual.ranges, expected.ranges);
        assert_eq!(actual.items.len(), expected.items.len());
    }
    // The same carrier remains anchored, without renewed ingress input.
    let copied = operation.repeat_source(&source).unwrap();
    assert_eq!(copied.as_bytes(), source.as_bytes());
}

/// F-X298: one payload Arc in body slots 0 and 2, with an opaque sibling.
#[cfg(test)]
fn fx298_aliased_template_document() -> Document {
    use rdocx_oxml::document::BodyContent;
    use rdocx_oxml::text::{CT_R, Field};
    let mut paragraph = CT_P::new();
    let mut run = CT_R::new("ordinary");
    run.content
        .push(RunContent::Field(Field::new("CUSTOM", "cache")));
    paragraph.runs.push(run);
    let shared = Arc::new(BodyContent::Paragraph(Box::new(paragraph)));
    let mut document = Document::new();
    document.document.body.content = vec![
        Arc::clone(&shared),
        Arc::new(BodyContent::RawXml(Box::new(b"<w:opaque/>".to_vec()))),
        shared,
    ];
    document
}

#[cfg(test)]
#[test]
fn fx298_template_preparation_keeps_each_aliased_slot_path() {
    let document = fx298_aliased_template_document();
    let body = &document.document.body.content;
    assert!(Arc::ptr_eq(&body[0], &body[2]));
    let (candidate, mut lineage) = TemplateWordLineage::clone_for_staging(&document);
    assert_eq!(lineage.preparation.len(), 2);
    let rdocx_oxml::document::BodyContent::Paragraph(current) =
        candidate.document.body.content[2].as_ref()
    else {
        unreachable!()
    };
    let path = current.accepted_run_paths().remove(0);
    let first = lineage.initial_field(0, &path, 1).unwrap();
    let second = lineage.initial_field(1, &path, 1).unwrap();
    // One frozen payload legitimately serves both occurrences.
    assert!(std::ptr::eq(first, second));
    eprintln!("FX298_TEMPLATE_PREPARATION_SEMANTIC_READY");
    assert_eq!(
        lineage.preparation[0].as_ref().unwrap().0,
        vec![TemplateWordStep::Main, TemplateWordStep::BodyItem(0)]
    );
    assert_eq!(
        lineage.preparation[1].as_ref().unwrap().0,
        vec![TemplateWordStep::Main, TemplateWordStep::BodyItem(2)]
    );
    // Installing the second occurrence's Field leaves the first occurrence's
    // initial Field in place.
    lineage.installed_field(1, &path, 1);
    assert!(lineage.initial_field(1, &path, 1).is_none());
    assert!(lineage.initial_field(0, &path, 1).is_some());
}

#[cfg(test)]
#[test]
fn fx298_template_main_writer_publishes_repeated_shared_slots() {
    use rdocx_oxml::document::ScopedWordOperation;
    let document = fx298_aliased_template_document();
    let data = Value::Null;
    let mut operation = ScopedWordOperation::with_template_word_inputs(
        Vec::new(),
        Vec::new(),
        vec![&document.document.body],
        Vec::new(),
        Vec::new(),
        Vec::new(),
        &data,
    )
    .unwrap();
    let (mut candidate, lineage) = TemplateWordLineage::clone_for_staging(&document);
    let mut ordinary = document.clone_for_staging();
    let expected = ordinary.template_programs().unwrap();
    let ordinary_main = ordinary
        .package
        .get_part(&ordinary.doc_part_name)
        .unwrap()
        .to_vec();
    assert_eq!(
        ordinary_main
            .windows(8)
            .filter(|w| w == b"ordinary")
            .count(),
        2
    );
    eprintln!("FX298_TEMPLATE_WRITER_SEMANTIC_READY");
    let mut main_sources = crate::document::TemplateMainSources::default();
    let actual = candidate
        .template_programs_scoped(&mut operation, &lineage, &mut main_sources)
        .unwrap();
    assert_eq!(actual.len(), expected.len());
    let source = main_sources
        .source
        .take()
        .expect("the actual fresh main writer returns its source");
    assert_eq!(source.as_bytes(), ordinary_main.as_slice());
    assert_eq!(candidate.package.parts, ordinary.package.parts);
    // The actual whole-document fallback writer joins every slot's clone
    // pairs. On a fresh candidate both slots still hold the one shared
    // current root, related to the one shared frozen root, and both
    // occurrences publish.
    let mut operation = ScopedWordOperation::with_template_word_inputs(
        Vec::new(),
        Vec::new(),
        vec![&document.document.body],
        Vec::new(),
        Vec::new(),
        Vec::new(),
        &data,
    )
    .unwrap();
    let (candidate, lineage) = TemplateWordLineage::clone_for_staging(&document);
    let body = &candidate.document.body.content;
    assert!(Arc::ptr_eq(&body[0], &body[2]));
    assert!(Arc::ptr_eq(&body[0], &document.document.body.content[0]));
    let mut sources = crate::document::TemplateMainSources::default();
    let whole = crate::document::TemplateMainWriter {
        operation: &mut operation,
        lineage: &lineage,
        sources: &mut sources,
    }
    .document_source(&candidate.document)
    .unwrap();
    assert_eq!(
        whole.as_bytes(),
        candidate.document.to_xml().unwrap().as_slice()
    );
}

#[cfg(test)]
#[test]
fn fx298_template_main_writer_keeps_refusal_for_distinct_frozen_origins() {
    use rdocx_oxml::document::{BodyContent, ScopedWordOperation};
    // Frozen slots 0 and 2 are independent equal payloads. The candidate
    // then aliases its own slot 0 into slot 2, so one current owner relates
    // to two frozen identities and the old refusal must remain.
    let mut document = fx298_aliased_template_document();
    let independent = document.document.body.content[0].as_ref().clone();
    document.document.body.content[2] = Arc::new(independent);
    let data = Value::Null;
    let mut operation = ScopedWordOperation::with_template_word_inputs(
        Vec::new(),
        Vec::new(),
        vec![&document.document.body],
        Vec::new(),
        Vec::new(),
        Vec::new(),
        &data,
    )
    .unwrap();
    let (mut candidate, lineage) = TemplateWordLineage::clone_for_staging(&document);
    let first = Arc::clone(&candidate.document.body.content[0]);
    candidate.document.body.content[2] = first;
    assert!(matches!(
        candidate.document.body.content[2].as_ref(),
        BodyContent::Paragraph(_)
    ));
    let mut sources = crate::document::TemplateMainSources::default();
    let error = crate::document::TemplateMainWriter {
        operation: &mut operation,
        lineage: &lineage,
        sources: &mut sources,
    }
    .document_source(&candidate.document)
    .err()
    .expect("the old origin refusal remains");
    assert!(
        error.to_string().contains("frozen Word"),
        "old origin refusal: {error}"
    );
}

#[cfg(test)]
#[test]
fn scoped_template_initial_writer_uses_the_actual_exhausted_operation() {
    use rdocx_oxml::document::{BodyContent, ScopedWordOperation};
    use rdocx_oxml::text::{CT_R, Field};
    let mut paragraph = CT_P::new();
    let mut run = CT_R::new("ordinary");
    run.content
        .push(RunContent::Field(Field::new("CUSTOM", "cache")));
    paragraph.runs.push(run);
    let mut document = Document::new();
    document.document.body.content = vec![std::sync::Arc::new(BodyContent::Paragraph(Box::new(
        paragraph,
    )))];
    let BodyContent::Paragraph(paragraph) = document.document.body.content[0].as_ref() else {
        unreachable!()
    };
    let RunContent::Field(field) = &paragraph.runs[0].content[1] else {
        unreachable!()
    };
    let data = Value::Null;
    let mut operation = ScopedWordOperation::with_template_word_inputs(
        Vec::new(),
        Vec::new(),
        vec![&document.document.body],
        Vec::new(),
        Vec::new(),
        Vec::new(),
        &data,
    )
    .unwrap();
    let source = operation
        .source_model_document(&document.document, &[], &[(field, field)], &[])
        .unwrap();
    operation.source_document(&source).unwrap();
    assert!((0..10000).any(|_| operation.repeat_source(&source).is_err()));
    let (mut candidate, lineage) = TemplateWordLineage::clone_for_staging(&document);
    let before = candidate.package.parts.clone();
    let mut main_sources = crate::document::TemplateMainSources::default();
    assert!(
        candidate
            .template_programs_scoped(&mut operation, &lineage, &mut main_sources)
            .is_err()
    );
    assert_eq!(
        candidate.package.parts, before,
        "failed main production publishes no part"
    );
    let mut ordinary = document.clone_for_staging();
    ordinary.template_programs().unwrap();
}

#[cfg(test)]
#[test]
fn scoped_template_initial_writer_preserves_opaque_and_inline_control_bytes() {
    use rdocx_oxml::document::{BodyContent, ScopedWordOperation};
    let xml = format!(
        r#"<w:p xmlns:w="{}"><w:sdt><w:sdtPr><w:tag w:val="kept"/></w:sdtPr><w:sdtContent><w:r><w:t>control</w:t></w:r></w:sdtContent></w:sdt><x:opaque xmlns:x="urn:producer" x:keep="yes"/></w:p>"#,
        rdocx_oxml::namespace::W_NS
    );
    let mut document = Document::new();
    document.document.body.content = vec![
        std::sync::Arc::new(BodyContent::RawXml(Box::new(
            br#"<x:unmodeled xmlns:x="urn:producer">opaque</x:unmodeled>"#.to_vec(),
        ))),
        std::sync::Arc::new(BodyContent::Paragraph(Box::new(
            CT_P::from_xml_fragment(xml.as_bytes()).unwrap(),
        ))),
    ];
    let data = Value::Null;
    let mut operation = ScopedWordOperation::with_template_word_inputs(
        Vec::new(),
        Vec::new(),
        vec![&document.document.body],
        Vec::new(),
        Vec::new(),
        Vec::new(),
        &data,
    )
    .unwrap();
    let (mut candidate, lineage) = TemplateWordLineage::clone_for_staging(&document);
    let mut ordinary = document.clone_for_staging();
    let expected = ordinary.template_programs().unwrap();
    let mut main_sources = crate::document::TemplateMainSources::default();
    let actual = candidate
        .template_programs_scoped(&mut operation, &lineage, &mut main_sources)
        .unwrap();
    assert_eq!(candidate.package.parts, ordinary.package.parts);
    assert_eq!(actual.len(), expected.len());
    for (actual, expected) in actual.iter().zip(expected) {
        assert_eq!(
            actual.content.bytes().unwrap(),
            expected.content.bytes().unwrap()
        );
    }
}

#[cfg(test)]
#[test]
fn scoped_template_initial_writer_retains_actual_checked_w14_insertion() {
    use rdocx_oxml::document::{BodyContent, ScopedWordOperation};
    let paragraph = CT_P::from_xml_fragment(
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="0000AAAA"><w:r><w:t>plain</w:t></w:r></w:p>"#,
    )
    .unwrap();
    let mut document = Document::new();
    document.document.body.content = vec![std::sync::Arc::new(BodyContent::Paragraph(Box::new(
        paragraph,
    )))];
    let held_model = document.document.to_xml().unwrap();
    let held_package = document.package.parts.clone();
    let data = Value::Null;
    let mut operation = ScopedWordOperation::with_template_word_inputs_with_body_work(
        Vec::new(),
        Vec::new(),
        vec![&document.document.body],
        Vec::new(),
        Vec::new(),
        Vec::new(),
        rdocx_oxml::document::TemplateBodyInput {
            data: &data,
            work: document.validated_template_body_work().unwrap(),
        },
    )
    .unwrap();
    let (mut candidate, lineage) = TemplateWordLineage::clone_for_staging(&document);
    let mut ordinary = document.clone_for_staging();
    let expected = ordinary.template_programs().unwrap();
    let mut main_sources = crate::document::TemplateMainSources::default();
    let actual = candidate
        .template_programs_scoped(&mut operation, &lineage, &mut main_sources)
        .unwrap();
    let source = main_sources.source.take();
    let source = source.expect("actual checked w14 insertion returns its producer Source");
    assert_eq!(
        source.as_bytes(),
        candidate
            .package
            .get_part(&candidate.doc_part_name)
            .unwrap()
    );
    assert_eq!(document.document.to_xml().unwrap(), held_model);
    assert_eq!(document.package.parts, held_package);
    assert_eq!(candidate.package.parts, ordinary.package.parts);
    assert_eq!(actual.len(), expected.len());
    for (actual, expected) in actual.iter().zip(&expected) {
        assert_eq!(
            actual.content.bytes().unwrap(),
            expected.content.bytes().unwrap()
        );
        assert_eq!(actual.ranges, expected.ranges);
    }
}

#[cfg(test)]
#[test]
fn scoped_template_prepared_main_reaches_actual_grammar_parser_and_sticky_guard() {
    use rdocx_oxml::document::{BodyContent, ScopedWordOperation};
    use rdocx_oxml::text::{CT_R, Field};
    let mut paragraph = CT_P::new();
    paragraph.runs.push(CT_R::new("Hello {{ name }}"));
    let mut run = CT_R::new("");
    run.content = vec![RunContent::Field(Field::new("CUSTOM", "cache"))];
    paragraph.runs.push(run);
    let mut document = Document::new();
    document.document.body.content = vec![std::sync::Arc::new(BodyContent::Paragraph(Box::new(
        paragraph,
    )))];
    let definition = document
        .add_numbering_definition(&[crate::document::ListLevel::decimal()])
        .unwrap();
    document.add_numbering_instance(definition, &[]).unwrap();
    let selected = document.add_numbering_instance(definition, &[]).unwrap();
    document
        .paragraph_mut(0)
        .unwrap()
        .set_numbering(selected, 0);
    let data = Value::Null;
    let mut operation = ScopedWordOperation::with_template_word_inputs(
        Vec::new(),
        Vec::new(),
        vec![&document.document.body],
        Vec::new(),
        Vec::new(),
        Vec::new(),
        &data,
    )
    .unwrap();
    let (mut candidate, mut lineage) = TemplateWordLineage::clone_for_staging(&document);
    let mut main = crate::document::TemplateMainSources::default();
    candidate
        .template_programs_scoped(&mut operation, &lineage, &mut main)
        .unwrap();
    candidate
        .prepare_staged_template_package(&mut operation, &mut lineage, &mut main)
        .unwrap();
    let programs = candidate
        .template_programs_scoped(&mut operation, &lineage, &mut main)
        .unwrap();
    let source_handle = std::sync::Arc::clone(
        main.source
            .as_ref()
            .expect("prepared writer has its actual Source"),
    );
    let source = source_handle.as_ref();
    assert_eq!(source.as_bytes(), candidate.document.to_xml().unwrap());
    assert_eq!(
        source.as_bytes(),
        candidate
            .package
            .get_part(&candidate.doc_part_name)
            .unwrap(),
        "private staging package and actual Source use the same live IDs"
    );

    let mut scoped = Some((&mut operation, source));
    let parsed = parse_program(&programs[0], false, false, &mut scoped, None).unwrap();
    assert!(!parsed.scalars.is_empty());
    validate_program_numbering(
        &parsed,
        &parsed.blocks,
        &candidate,
        true,
        &mut Some((&mut operation, source)),
        None,
    )
    .unwrap();
    let mut exhausted = false;
    for _ in 0..10000 {
        if operation.repeat_source(source).is_err() {
            exhausted = true;
            break;
        }
    }
    assert!(exhausted);
    assert!(
        validate_program_numbering(
            &parsed,
            &parsed.blocks,
            &candidate,
            true,
            &mut Some((&mut operation, source)),
            None
        )
        .is_err()
    );
    validate_program_numbering(&parsed, &parsed.blocks, &candidate, true, &mut None, None).unwrap();
    assert!(
        candidate
            .template_note_identities(Some(&mut crate::document::TemplateMainWriter {
                operation: &mut operation,
                lineage: &lineage,
                sources: &mut main,
            }))
            .is_err()
    );
    assert!(candidate.template_note_identities(None).unwrap().is_empty());
    assert!(
        parse_program(
            &programs[0],
            false,
            false,
            &mut Some((&mut operation, source)),
            None
        )
        .is_err()
    );
    assert!(
        parse_program(&programs[0], false, false, &mut None, None).is_ok(),
        "ordinary parser remains unchanged"
    );
}

#[cfg(test)]
#[test]
fn scoped_template_original_related_note_reaches_actual_refresh_and_grammar() {
    use rdocx_oxml::document::ScopedWordOperation;
    let mut source = Document::new();
    source.add_paragraph("body");
    source.add_footnote("A&B");
    let bytes = source.to_bytes().unwrap();
    let original = Document::from_bytes(&bytes).unwrap();
    let part = original.footnotes_part_name.clone().unwrap();
    let data = serde_json::Value::Null;
    let mut operation = ScopedWordOperation::with_template_word_inputs(
        original
            .package
            .parts
            .iter()
            .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
            .collect(),
        original
            .footnotes
            .footnotes
            .iter()
            .flat_map(|note| note.paragraphs.iter())
            .collect(),
        vec![&original.document.body],
        Vec::new(),
        Vec::new(),
        Vec::new(),
        &data,
    )
    .unwrap();
    let (mut current, mut lineage) = TemplateWordLineage::clone_for_staging(&original);
    let mut sources = crate::document::TemplateMainSources::default();
    current
        .template_programs_scoped(&mut operation, &lineage, &mut sources)
        .unwrap();
    current
        .prepare_staged_template_package(&mut operation, &mut lineage, &mut sources)
        .unwrap();
    let programs = current
        .template_programs_scoped(&mut operation, &lineage, &mut sources)
        .unwrap();
    let source = sources
        .related_source(&part, current.package.get_part_shared(&part).unwrap())
        .unwrap();
    let emitted = operation
        .source_model_notes_from_read(&current.footnotes, false, source)
        .unwrap();
    assert_eq!(
        emitted.as_bytes(),
        current.footnotes.to_xml_footnotes().unwrap()
    );
    let program = programs
        .iter()
        .find(|program| program.part == part)
        .unwrap();
    let mut scoped = Some((&mut operation, source.as_ref()));
    parse_program(program, false, false, &mut scoped, None).unwrap();
    operation.reserve_template_text_copy(4).unwrap();
    let text = current
        .footnotes
        .footnotes
        .iter()
        .find(|note| note.id > 0)
        .unwrap()
        .paragraphs[0]
        .accepted_text();
    assert_eq!(text, " A&B");
}

#[cfg(test)]
#[test]
fn scoped_template_imported_note_keeps_actual_published_source_for_next_reader() {
    let mut original = Document::new();
    let id = original.add_footnote("A&B");
    original.add_paragraph("body").add_footnote_ref(id);
    original.to_bytes().unwrap();
    let data = Value::Null;
    let operation =
        rdocx_oxml::document::ScopedWordOperation::with_template_word_inputs_with_body_work(
            original
                .package
                .parts
                .iter()
                .map(|(part, bytes)| (part.as_str(), bytes.as_slice()))
                .collect(),
            original
                .footnotes
                .footnotes
                .iter()
                .flat_map(|note| note.paragraphs.iter())
                .collect(),
            vec![&original.document.body],
            Vec::new(),
            Vec::new(),
            Vec::new(),
            rdocx_oxml::document::TemplateBodyInput {
                data: &data,
                work: original.validated_template_body_work().unwrap(),
            },
        )
        .unwrap();
    let (mut candidate, lineage) = TemplateWordLineage::clone_for_staging(&original);
    let mut evaluation = TemplateEvaluation {
        data: &data,
        operation,
        lineage,
        sources: Default::default(),
        versioned: true,
        occurrence: 0,
        callback_locations: None,
        identity_state: None,
        note_routing: None,
        formatter: None,
    };
    let programs = candidate
        .template_programs_scoped(
            &mut evaluation.operation,
            &evaluation.lineage,
            &mut evaluation.sources,
        )
        .unwrap();
    let body = programs
        .iter()
        .find(|program| program.story.kind() == crate::StoryKind::Body)
        .unwrap();
    let item = &body.items[0];
    let selected = body
        .content
        .select(
            &mut evaluation.operation,
            item.range.start - body.ranges[0].start..item.range.end - body.ranges[0].start,
        )
        .unwrap()
        .unwrap();
    let selected = evaluation
        .operation
        .close_source_namespaces(selected, &item.scope)
        .unwrap();
    let mut allocations = Vec::new();
    let imported = candidate
        .template_import_repeated_blocks(
            body,
            crate::document::TemplateFragmentSelection::Source(Box::new(selected)),
            true,
            &mut allocations,
            &mut HashSet::new(),
            &mut evaluation,
            None,
            None,
            None,
        )
        .unwrap();
    assert!(
        imported.content.is_scoped(),
        "the main import returns its actual source"
    );
    assert_eq!(allocations.len(), 1);
    let (_, _, old, part, new) = &allocations[0];
    assert_eq!(*old, id);
    assert_ne!(old, new);
    let identities = candidate
        .template_note_identities(Some(&mut crate::document::TemplateMainWriter {
            operation: &mut evaluation.operation,
            lineage: &evaluation.lineage,
            sources: &mut evaluation.sources,
        }))
        .unwrap();
    assert!(
        identities
            .iter()
            .any(|(_, found, id, _)| found == part && id == new)
    );
    let storage = candidate.package.get_part_shared(part).unwrap();
    let source = evaluation
        .sources
        .related_source(part, storage)
        .expect("newly allocated note keeps its actual publication source");
    let notes = evaluation.operation.source_notes(source).unwrap();
    let (index, note) = notes
        .footnotes
        .iter()
        .enumerate()
        .find(|(_, note)| note.id == *new)
        .unwrap();
    let emitted = evaluation
        .operation
        .source_model_note_from_read(note, false, source, index)
        .unwrap();
    let xml = std::str::from_utf8(emitted.as_bytes()).unwrap();
    let start = xml.find("<w:p").unwrap();
    let end = start + xml[start..].find("</w:p>").unwrap() + 6;
    let paragraph = evaluation
        .operation
        .compose_sources(&[(Some(&emitted), start..end, &[])])
        .unwrap();
    let paragraph = evaluation
        .operation
        .close_source_namespaces(
            paragraph,
            &BTreeMap::from([("w".into(), rdocx_oxml::namespace::W_NS.into())]),
        )
        .unwrap();
    let texts = evaluation
        .operation
        .template_replaceable_texts(&paragraph)
        .unwrap();
    assert_eq!(texts.concat(), " A&B");
    evaluation
        .operation
        .reserve_template_text_copy(texts.iter().map(String::len).sum())
        .unwrap();
}

#[cfg(test)]
#[test]
fn scoped_template_initial_revision_and_ruby_keep_real_visible_inputs() {
    let xml = format!(
        r#"<w:document xmlns:w="{}" xmlns:v="urn:test:kept"><w:body><w:p><w:ins w:id="1" w:author="A"><w:r><w:t>A&amp;B</w:t></w:r></w:ins><w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>TOKEN</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>BASE</w:t></w:r></w:rubyBase><v:opaque data="kept"/></w:ruby></w:r></w:p></w:body></w:document>"#,
        rdocx_oxml::namespace::W_NS
    );
    let mut original = Document::new();
    original.document = crate::document::DocumentModel::unproved(
        rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap(),
    );
    let data = Value::Null;
    let mut operation =
        rdocx_oxml::document::ScopedWordOperation::with_template_word_inputs_with_body_work(
            Vec::new(),
            Vec::new(),
            vec![&original.document.body],
            Vec::new(),
            Vec::new(),
            Vec::new(),
            rdocx_oxml::document::TemplateBodyInput {
                data: &data,
                work: original.validated_template_body_work().unwrap(),
            },
        )
        .unwrap();
    let (mut current, lineage) = TemplateWordLineage::clone_for_staging(&original);
    let mut sources = crate::document::TemplateMainSources::default();
    let programs = current
        .template_programs_scoped(&mut operation, &lineage, &mut sources)
        .unwrap();
    let body = programs
        .iter()
        .find(|program| program.story.kind() == crate::StoryKind::Body)
        .unwrap();
    let item = &body.items[0];
    assert!(body.content.is_scoped());
    assert!(
        std::str::from_utf8(body.content.bytes().unwrap())
            .unwrap()
            .contains("data=\"kept\"")
    );
    let paragraph = body
        .content
        .select(
            &mut operation,
            item.range.start - body.ranges[0].start..item.range.end - body.ranges[0].start,
        )
        .unwrap()
        .unwrap();
    let paragraph = operation
        .close_source_namespaces(paragraph, &item.scope)
        .unwrap();
    let texts = operation.template_replaceable_texts(&paragraph).unwrap();
    assert_eq!(texts.concat(), "A&BBASE");
    operation
        .reserve_template_text_copy(texts.iter().map(String::len).sum())
        .unwrap();
}

#[test]
fn template_nonemitting_repeated_scalars_do_not_produce_text() {
    let data = serde_json::json!({"enabled": false, "value": "x".repeat(10_000)});
    for versioned in [false, true] {
        let mut document = Document::new();
        document.add_paragraph("{% if enabled %}");
        document.add_paragraph(&"{{ value }}".repeat(600));
        document.add_paragraph("{% endif %}");
        if versioned {
            document.render_template_versioned(&data, 1).unwrap();
        } else {
            document.render_template(&data).unwrap();
        }
        assert!(document.paragraphs().is_empty());
    }
}

#[cfg(test)]
fn expression_test_operation<'a>(
    data: &'a Value,
    word: &'a [u8],
) -> rdocx_oxml::document::ScopedWordOperation<'a> {
    let mut operation = rdocx_oxml::document::ScopedWordOperation::with_template_inputs(
        vec![("word/document.xml", word)],
        vec![],
        data,
    )
    .unwrap();
    let source = operation
        .source_part("word/document.xml", 0..word.len(), &BTreeMap::new())
        .unwrap();
    operation.template_replaceable_texts(&source).unwrap();
    operation
}

#[test]
fn template_nonemitting_filters_preserve_final_character_errors_and_type_order() {
    let data = serde_json::json!({
        "null": null, "array": ["x"], "bad_members": ["\0", {}],
        "edges": "\u{b}\u{c} Straße \u{b}\u{c}", "middle": "x\u{b}y",
        "sharp": "ß\0", "turkish": "İ\0", "greek": "ΟΣ\0",
        "joined": ["\u{b}Straße", "İ\u{c}"], "n": 1.25e-10,
        "bool": false, "empty": [], "nested": {"name": "value"},
    });
    for source in [
        "null | trim | default(\"fallback\")",
        "missing | upper | default(\"fallback\")",
        "array | upper | join(\",\")",
        "array | join(\",\") | join(\";\")",
        "bad_members | join(\",\")",
        "edges | upper | trim | lower",
        "middle | trim",
        "sharp | upper",
        "turkish | lower",
        "greek | lower | upper | lower",
        "joined | join(\" \\u000b \\u000c \\u000b \\u000c \\u000b\") | trim",
        "joined | join(\"\") | trim | upper | lower",
        "n | upper | trim",
        "bool | lower",
        "empty | join(\"\\u0000\")",
        "missing | default(\" \\u000bok\\u000c \\u000b\") | trim",
        "nested.name[0]",
        "n.name",
    ] {
        let expression = parse_expression(source).unwrap();
        let escaped = source.replace('&', "&amp;").replace('<', "&lt;");
        let word = format!(
            r#"<w:p xmlns:w="{}"><w:r><w:t>{escaped}</w:t></w:r></w:p>"#,
            rdocx_oxml::namespace::W_NS,
        );
        // Word cannot hold literal VT/FF. Only the expression's JSON string
        // spelling enters this physical Word fixture.
        let word = word.replace('\u{b}', "\\u000b").replace('\u{c}', "\\u000c");
        let mut emitted_operation = expression_test_operation(&data, word.as_bytes());
        let emitted =
            expression_text(&expression, &data, &[], &mut emitted_operation).and_then(|text| {
                oxml_core::xml::reject_non_xml_characters("template replacement", &text)?;
                Ok(text)
            });
        let mut validation_operation = expression_test_operation(&data, word.as_bytes());
        let validated = evaluate_expression(
            &expression,
            &data,
            &[],
            &mut validation_operation,
            None,
            false,
        )
        .map_err(NativeProducerFailure::into_ordinary);
        assert_eq!(
            emitted.as_ref().map(|_| ()).map_err(ToString::to_string),
            validated.as_ref().map(|_| ()).map_err(ToString::to_string),
            "{source}",
        );
        if let Ok(text) = emitted {
            assert_eq!(validated.unwrap(), None);
            if source.starts_with("null |") {
                assert_eq!(text, "");
            }
        }
    }
    for (source, position) in [
        ("sharp | upper", 3),
        ("turkish | lower", 3),
        ("greek | lower", 3),
    ] {
        let mut operation =
            rdocx_oxml::document::ScopedWordOperation::with_template_inputs(vec![], vec![], &data)
                .unwrap();
        let error = evaluate_expression(
            &parse_expression(source).unwrap(),
            &data,
            &[],
            &mut operation,
            None,
            false,
        )
        .unwrap_err()
        .into_ordinary()
        .to_string();
        assert!(
            error.contains(&format!("U+0000 at character {position},")),
            "{error}"
        );
    }
}

#[test]
fn template_nonemitting_borrowed_recipes_neither_copy_nor_activate_json_credit() {
    let data = serde_json::json!({
        "value": " x ".repeat(10_000),
        "joined": ["x".repeat(10_000), false, null, 1.25e100],
    });
    let mut operation =
        rdocx_oxml::document::ScopedWordOperation::with_template_inputs(vec![], vec![], &data)
            .unwrap();
    for source in [
        "value | trim | upper | lower",
        "joined | join(\" / \\u000b \\u000c \\u000b \\u000c \\u000b\") | upper | trim",
        "missing | default(\"long fallback\") | upper | trim",
    ] {
        let expression = parse_expression(source).unwrap();
        for _ in 0..40 {
            // The join's internal separator is deliberately invalid, so its
            // ordinary character error is allowed, but never a work refusal.
            match evaluate_expression(&expression, &data, &[], &mut operation, None, false) {
                Ok(value) => assert_eq!(value, None),
                Err(error) => assert!(
                    error.to_string().contains("XML 1.0 cannot carry"),
                    "{error}"
                ),
            }
        }
    }
    let fallback = format!(
        "missing | default(\"{}\") | upper | trim",
        "x".repeat(30_000)
    );
    let fallback = parse_expression(&fallback).unwrap();
    for _ in 0..40 {
        assert_eq!(
            evaluate_expression(&fallback, &data, &[], &mut operation, None, false).unwrap(),
            None
        );
    }
    assert!(
        operation.reserve_template_text_copy(1).is_err(),
        "validation supplied no JSON copy allowance"
    );
    // Sticky output refusal does not turn pure validation into an emitter.
    assert!(
        evaluate_expression(
            &parse_expression("value | upper").unwrap(),
            &data,
            &[],
            &mut operation,
            None,
            false
        )
        .is_ok()
    );
}

#[test]
fn template_nonemitting_false_program_keeps_errors_and_deferred_paths() {
    for versioned in [false, true] {
        for (source, succeeds) in [
            ("{{ missing }}", false),
            ("{{ row.name }}", true),
            ("{{ known.child }}", false),
        ] {
            let mut document = Document::new();
            for paragraph in ["{% for row in rows %}", source, "{% endfor %}"] {
                document.add_paragraph(paragraph);
            }
            let data = serde_json::json!({"rows": [], "known": 1});
            let before = document.document.body.content.len();
            let result = if versioned {
                document.render_template_versioned(&data, 1)
            } else {
                document.render_template(&data)
            };
            // Unknown unqualified fields are deferred in an empty loop too.
            let succeeds = succeeds || source == "{{ missing }}";
            assert_eq!(
                result.is_ok(),
                succeeds,
                "{versioned}: {source}: {result:?}"
            );
            if !succeeds {
                assert_eq!(document.document.body.content.len(), before);
            }
        }
        let mut document = Document::new();
        for paragraph in ["{% if enabled %}", "{{ missing }}", "{% endif %}"] {
            document.add_paragraph(paragraph);
        }
        let data = serde_json::json!({"enabled": false});
        let result = if versioned {
            document.render_template_versioned(&data, 1)
        } else {
            document.render_template(&data)
        };
        assert!(result.is_err());
    }
}

#[test]
fn template_nonemitting_refactor_preserves_emitting_reservation_error_order() {
    let data = serde_json::json!({"value": "xxxxx", "joined": ["xxxxx", {}]});
    for source in ["value | upper | join(\",\")", "joined | join(\",\")"] {
        let mut operation =
            rdocx_oxml::document::ScopedWordOperation::with_template_inputs(vec![], vec![], &data)
                .unwrap();
        let selected = if source.starts_with("value") {
            operation
                .template_datum_key(&data, "value")
                .unwrap()
                .unwrap()
        } else {
            let array = operation
                .template_datum_key(&data, "joined")
                .unwrap()
                .unwrap();
            operation.template_datum_index(array, 0).unwrap().unwrap()
        };
        let bytes = operation.template_scalar_input_bytes(selected).unwrap();
        let allowance = (bytes + 64) * (rdocx_oxml::namespace::W_NS.len() + 64);
        operation.reserve_template_text_copy(allowance).unwrap();
        let error = expression_text(
            &parse_expression(source).unwrap(),
            &data,
            &[],
            &mut operation,
        )
        .unwrap_err()
        .to_string();
        assert!(
            error.contains("template text copy exceeds selected input work"),
            "{error}"
        );
    }
}

#[test]
fn template_default_copy_is_reserved_against_actual_word_input() {
    let data = serde_json::json!({});
    let word = format!(
        r#"<w:p xmlns:w="{}"><w:r><w:t>missing | default("fallback")</w:t></w:r></w:p>"#,
        rdocx_oxml::namespace::W_NS
    );
    let mut operation = expression_test_operation(&data, word.as_bytes());
    let expression = parse_expression("missing | default(\"fallback\")").unwrap();
    let mut copied = 0;
    loop {
        match expression_text(&expression, &data, &[], &mut operation) {
            Ok(text) => {
                assert_eq!(text, "fallback");
                copied += text.len();
            }
            Err(error) => {
                assert!(
                    error
                        .to_string()
                        .contains("template text copy exceeds selected input work")
                );
                break;
            }
        }
        assert!(copied <= word.len() * (rdocx_oxml::namespace::W_NS.len() + 64));
    }
    assert!(copied > 0);
}

#[cfg(test)]
pub(crate) fn f382_import_repeated_comment_fixture(
    original: &Document,
    source_branch: bool,
) -> Result<(Document, TemplateProgram)> {
    // This is the real operation/lineage setup used by render_grammar, bounded
    // to the body-and-comment fixture. It supplies no synthetic Source owner.
    let data = Value::Null;
    let records = original.template_word_record_inputs();
    let mut paragraphs = Vec::new();
    crate::document::visit_body_paragraphs(&original.document.body.content, false, &mut |p| {
        paragraphs.push(p);
    });
    let mut raw = records.records();
    if let Some(comments) = &original.comments {
        raw.extend(comments.extra_xml.iter().map(|(_, bytes)| bytes.as_slice()));
        for comment in &comments.comments {
            paragraphs.extend(comment.paragraphs.iter());
            raw.extend(comment.extra_xml.iter().map(|(_, bytes)| bytes.as_slice()));
        }
    }
    let operation =
        rdocx_oxml::document::ScopedWordOperation::with_template_word_inputs_with_body_work(
            original
                .package
                .parts
                .iter()
                .map(|(part, bytes)| (part.as_str(), bytes.as_slice()))
                .collect(),
            paragraphs,
            vec![&original.document.body],
            Vec::new(),
            Vec::new(),
            raw,
            rdocx_oxml::document::TemplateBodyInput {
                data: &data,
                work: original.validated_template_body_work().unwrap(),
            },
        )?;
    let (mut candidate, mut lineage) = TemplateWordLineage::clone_for_staging(original);
    lineage.records = Some(&records);
    let mut evaluation = TemplateEvaluation {
        data: &data,
        operation,
        lineage,
        sources: Default::default(),
        versioned: true,
        occurrence: 0,
        callback_locations: None,
        identity_state: None,
        note_routing: None,
        formatter: None,
    };
    let programs = candidate
        .template_programs_scoped(
            &mut evaluation.operation,
            &evaluation.lineage,
            &mut evaluation.sources,
        )
        .map_err(NativeProducerFailure::into_ordinary)?;
    let body = programs
        .iter()
        .find(|program| program.story.kind() == crate::StoryKind::Body)
        .ok_or_else(|| template_error("F382 fixture has no actual body program"))?;
    let item = body
        .items
        .first()
        .ok_or_else(|| template_error("F382 fixture has no selected paragraph"))?;
    let selected = if source_branch {
        let selected = body
            .content
            .select(
                &mut evaluation.operation,
                item.range.start - body.ranges[0].start..item.range.end - body.ranges[0].start,
            )?
            .ok_or_else(|| template_error("F382 fixture has no actual Source"))?;
        let selected = evaluation
            .operation
            .close_source_namespaces(selected, &item.scope)?;
        crate::document::TemplateFragmentSelection::Source(Box::new(selected))
    } else {
        crate::document::TemplateFragmentSelection::Bytes(
            crate::document::close_content_fragment_namespaces_in(
                item.raw.bytes()?,
                &item.scope,
                Some(&evaluation.operation.body_capture_work()),
            )?,
        )
    };
    let mut copied_stories = Vec::new();
    let mut pending_drawings = HashSet::new();
    let imported = candidate
        .template_import_repeated_blocks(
            body,
            selected,
            true,
            &mut copied_stories,
            &mut pending_drawings,
            &mut evaluation,
            None,
            None,
            None,
        )
        .map_err(NativeProducerFailure::into_ordinary)?;
    // Return the actual owning candidate and provisional imported program.
    // The document aggregate inspects both. This is not final publication.
    Ok((candidate, imported))
}

#[cfg(test)]
pub(crate) fn f381_repeated_modern_source_control(
    document: &mut Document,
    source_branch: bool,
) -> Result<()> {
    let data = Value::Null;
    document.validate_model_resource_limits()?;
    let records = document.template_word_record_inputs();
    let mut current_paragraphs = Vec::new();
    crate::document::visit_body_paragraphs(
        &document.document.body.content,
        false,
        &mut |paragraph| {
            current_paragraphs.push(paragraph);
        },
    );
    for note in &document.footnotes.footnotes {
        for paragraph in &note.paragraphs {
            crate::document::visit_paragraph(paragraph, false, &mut |paragraph| {
                current_paragraphs.push(paragraph);
            });
        }
    }
    if let Some(glossary) = &document.glossary {
        for part in &glossary.doc_parts {
            crate::document::visit_body_paragraphs(&part.body.content, false, &mut |paragraph| {
                current_paragraphs.push(paragraph);
            });
        }
    }
    if let Some(comments) = &document.comments {
        for comment in &comments.comments {
            current_paragraphs.extend(comment.paragraphs.iter());
        }
    }
    let mut current_bodies = vec![&document.document.body];
    let mut current_word_sources = Vec::new();
    if let Some(glossary) = &document.glossary {
        current_word_sources.push(glossary.retained_xml());
        for part in &glossary.doc_parts {
            current_bodies.push(&part.body);
            current_word_sources.push(part.retained_xml());
        }
    }
    if let Some(comments) = &document.comments {
        current_word_sources.extend(comments.extra_xml.iter().map(|(_, raw)| raw.as_slice()));
        for comment in &comments.comments {
            current_word_sources.extend(comment.extra_xml.iter().map(|(_, raw)| raw.as_slice()));
        }
    }
    current_word_sources.extend(records.records());
    let mut operation =
        rdocx_oxml::document::ScopedWordOperation::with_template_word_inputs_with_body_work(
            document
                .package
                .parts
                .iter()
                .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
                .collect(),
            current_paragraphs,
            current_bodies,
            Vec::new(),
            Vec::new(),
            current_word_sources,
            rdocx_oxml::document::TemplateBodyInput {
                data: &data,
                work: document.validated_template_body_work().unwrap(),
            },
        )?;
    let (mut candidate, mut lineage) = TemplateWordLineage::clone_for_staging(document);
    lineage.records = Some(&records);
    let mut main_sources = crate::document::TemplateMainSources::default();
    let originals = candidate
        .template_programs_scoped(&mut operation, &lineage, &mut main_sources)
        .map_err(NativeProducerFailure::into_ordinary)?;
    candidate
        .prepare_staged_template_package(&mut operation, &mut lineage, &mut main_sources)
        .map_err(NativeProducerFailure::into_ordinary)?;
    let mut programs = candidate
        .template_programs_scoped(&mut operation, &lineage, &mut main_sources)
        .map_err(NativeProducerFailure::into_ordinary)?;
    if originals.len() != programs.len() {
        return Err(template_error(
            "F378 preparation changed actual root correspondence",
        ));
    }
    for (original, current) in originals.iter().zip(&mut programs) {
        retain_original_template_locations(original, current)?;
    }
    let mut evaluation = TemplateEvaluation {
        data: &data,
        operation,
        lineage,
        sources: main_sources,
        versioned: true,
        occurrence: 0,
        callback_locations: None,
        identity_state: None,
        note_routing: None,
        formatter: None,
    };
    let body = programs
        .iter()
        .find(|program| program.story.kind() == crate::StoryKind::Body)
        .ok_or_else(|| template_error("F381 repeat control has no actual body"))?;
    let item = body
        .items
        .first()
        .ok_or_else(|| template_error("F381 repeat control has no first item"))?;
    let mut current_root = body.clone();
    let mut allocations = Vec::new();
    let mut pending_drawings = HashSet::new();
    for copy in 0..2 {
        if source_branch && copy == 1 {
            for relationship in candidate.package.get_part_rels(&candidate.doc_part_name).into_iter().flat_map(|relationships| &relationships.items)
                .filter(|relationship| matches!(relationship.rel_type.as_str(),
                    "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds"
                    | "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible")) {
                let part = oxml_opc::OpcPackage::resolve_rel_target(&candidate.doc_part_name, &relationship.target);
                let storage = candidate.package.get_part_shared(&part).unwrap();
                assert!(evaluation.sources.related_source(&part, storage).is_some(), "actual current modern publication Source");
                assert!(evaluation.lineage.original_part_source(&mut evaluation.operation, &part, storage)?.is_none(), "current publication is not a synthetic original");
            }
        }
        let selected = if source_branch {
            let selected = body
                .content
                .select(
                    &mut evaluation.operation,
                    item.range.start - body.ranges[0].start..item.range.end - body.ranges[0].start,
                )?
                .ok_or_else(|| template_error("F381 repeat control has no Source parent"))?;
            crate::document::TemplateFragmentSelection::Source(Box::new(
                evaluation
                    .operation
                    .close_source_namespaces(selected, &item.scope)?,
            ))
        } else {
            crate::document::TemplateFragmentSelection::Bytes(
                crate::document::close_content_fragment_namespaces_in(
                    item.raw.bytes()?,
                    &item.scope,
                    Some(&evaluation.operation.body_capture_work()),
                )?,
            )
        };
        let imported = candidate
            .template_import_repeated_blocks(
                body,
                selected,
                copy == 0,
                &mut allocations,
                &mut pending_drawings,
                &mut evaluation,
                None,
                None,
                None,
            )
            .map_err(NativeProducerFailure::into_ordinary)?;
        assert_eq!(imported.content.is_scoped(), source_branch);
        assert_eq!(imported.items.len(), 1);
        let imported_item = &imported.items[0];
        let start = imported_item.range.start - imported.ranges[0].start;
        let end = imported_item.range.end - imported.ranges[0].start;
        assert_eq!(
            &imported.content.bytes()?[start..end],
            imported_item.raw.bytes()?
        );
        let selected_source = if let Some(selected) = imported
            .content
            .select(&mut evaluation.operation, start..end)?
        {
            Some(
                evaluation
                    .operation
                    .close_source_namespaces(selected, &imported_item.scope)?,
            )
        } else {
            None
        };
        let fresh = canonical_root_base(
            &mut candidate,
            &current_root,
            &pending_drawings,
            &mut evaluation,
        )
        .map_err(NativeProducerFailure::into_ordinary)?;
        let terminal = fresh
            .items
            .last()
            .ok_or_else(|| template_error("F381 repeat control lost original owners"))?;
        assert!(
            terminal.kind == TemplateItemKind::Source(crate::StoryItemKind::PreservedNode),
            "F381 repeat control must end at the preserved section boundary"
        );
        assert!(terminal.raw.bytes()?.starts_with(b"<w:sectPr"));
        assert_eq!(
            terminal.scope.get("w").map(String::as_str),
            Some(rdocx_oxml::namespace::W_NS)
        );
        assert!(
            fresh.items[..fresh.items.len() - 1]
                .iter()
                .all(|item| item.range.end <= terminal.range.start)
        );
        // Append real block content before the fixture's retained final section.
        let insertion = terminal.range.start - fresh.ranges[0].start;
        let fresh_len = fresh.content.bytes()?.len();
        if let Some((parent, prefix)) = fresh.content.scoped_piece(0..insertion)? {
            let (_, suffix) = fresh
                .content
                .scoped_piece(insertion..fresh_len)?
                .expect("scoped template program");
            let middle = if let Some(selected) = &selected_source {
                (Some(selected), 0..selected.as_bytes().len(), &[][..])
            } else {
                (None, 0..0, imported_item.raw.bytes()?)
            };
            let produced = evaluation.operation.compose_sources(&[
                (Some(parent), prefix, &[][..]),
                middle,
                (Some(parent), suffix, &[][..]),
            ])?;
            candidate
                .template_publish_program_source(
                    &fresh,
                    produced,
                    &mut evaluation.operation,
                    &evaluation.lineage,
                    &mut evaluation.sources,
                    None,
                    None,
                )
                .map_err(NativeProducerFailure::into_ordinary)?;
        } else {
            let mut bytes = fresh.content.bytes()?.to_vec();
            bytes.splice(
                insertion..insertion,
                imported_item.raw.bytes()?.iter().copied(),
            );
            evaluation.sources.invalidate_model();
            candidate.template_publish_program(
                &fresh,
                WordNamespacePublicationBytes::untracked(bytes),
                Some(&evaluation.operation.body_capture_work()),
                &mut evaluation.sources,
            )?;
        }
        // The next copy starts from the actual newly published root, whose
        // item roster has grown. Original selection/source above stays frozen.
        current_root = candidate
            .template_programs_scoped(
                &mut evaluation.operation,
                &evaluation.lineage,
                &mut evaluation.sources,
            )
            .map_err(NativeProducerFailure::into_ordinary)?
            .into_iter()
            .find(|program| {
                program.part == body.part
                    && program.story.kind() == body.story.kind()
                    && program.story.owner_index() == body.story.owner_index()
            })
            .ok_or_else(|| template_error("F381 repeat control lost published body"))?;
        assert_eq!(current_root.items.len(), body.items.len() + copy + 1);
        assert!(current_root.items.last().is_some_and(|item| {
            item.raw
                .bytes()
                .is_ok_and(|raw| raw.starts_with(b"<w:sectPr"))
                && item.scope.get("w").map(String::as_str) == Some(rdocx_oxml::namespace::W_NS)
        }));
    }
    let prepared = candidate.prepare_and_reopen_staged()?;
    drop(evaluation);
    prepared.validate_comment_ownership()?;
    document.commit_template(prepared);
    Ok(())
}

#[cfg(test)]
pub(crate) fn f378_publish_repeated_selected_story_fixture(
    document: &mut Document,
    source_branch: bool,
    replacement_item_index: Option<usize>,
) -> Result<()> {
    let data = Value::Null;
    document.validate_model_resource_limits()?;
    let records = document.template_word_record_inputs();
    let mut current_paragraphs = Vec::new();
    crate::document::visit_body_paragraphs(
        &document.document.body.content,
        false,
        &mut |paragraph| {
            current_paragraphs.push(paragraph);
        },
    );
    for note in &document.footnotes.footnotes {
        for paragraph in &note.paragraphs {
            crate::document::visit_paragraph(paragraph, false, &mut |paragraph| {
                current_paragraphs.push(paragraph);
            });
        }
    }
    if let Some(glossary) = &document.glossary {
        for part in &glossary.doc_parts {
            crate::document::visit_body_paragraphs(&part.body.content, false, &mut |paragraph| {
                current_paragraphs.push(paragraph);
            });
        }
    }
    if let Some(comments) = &document.comments {
        for comment in &comments.comments {
            current_paragraphs.extend(comment.paragraphs.iter());
        }
    }
    let mut current_bodies = vec![&document.document.body];
    let mut current_word_sources = Vec::new();
    if let Some(glossary) = &document.glossary {
        current_word_sources.push(glossary.retained_xml());
        for part in &glossary.doc_parts {
            current_bodies.push(&part.body);
            current_word_sources.push(part.retained_xml());
        }
    }
    if let Some(comments) = &document.comments {
        current_word_sources.extend(comments.extra_xml.iter().map(|(_, raw)| raw.as_slice()));
        for comment in &comments.comments {
            current_word_sources.extend(comment.extra_xml.iter().map(|(_, raw)| raw.as_slice()));
        }
    }
    current_word_sources.extend(records.records());
    let mut operation =
        rdocx_oxml::document::ScopedWordOperation::with_template_word_inputs_with_body_work(
            document
                .package
                .parts
                .iter()
                .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
                .collect(),
            current_paragraphs,
            current_bodies,
            Vec::new(),
            Vec::new(),
            current_word_sources,
            rdocx_oxml::document::TemplateBodyInput {
                data: &data,
                work: document.validated_template_body_work().unwrap(),
            },
        )?;
    let (mut candidate, mut lineage) = TemplateWordLineage::clone_for_staging(document);
    lineage.records = Some(&records);
    let mut main_sources = crate::document::TemplateMainSources::default();
    let originals = candidate
        .template_programs_scoped(&mut operation, &lineage, &mut main_sources)
        .map_err(NativeProducerFailure::into_ordinary)?;
    candidate
        .prepare_staged_template_package(&mut operation, &mut lineage, &mut main_sources)
        .map_err(NativeProducerFailure::into_ordinary)?;
    let mut programs = candidate
        .template_programs_scoped(&mut operation, &lineage, &mut main_sources)
        .map_err(NativeProducerFailure::into_ordinary)?;
    if originals.len() != programs.len() {
        return Err(template_error(
            "F378 preparation changed actual root correspondence",
        ));
    }
    for (original, current) in originals.iter().zip(&mut programs) {
        retain_original_template_locations(original, current)?;
    }
    let mut evaluation = TemplateEvaluation {
        data: &data,
        operation,
        lineage,
        sources: main_sources,
        versioned: true,
        occurrence: 0,
        callback_locations: None,
        identity_state: None,
        note_routing: None,
        formatter: None,
    };
    let body = programs
        .iter()
        .find(|program| program.story.kind() == crate::StoryKind::Body)
        .ok_or_else(|| template_error("F378 fixture has no actual body program"))?;
    let item = body
        .items
        .first()
        .ok_or_else(|| template_error("F378 fixture has no actual first item"))?;
    // The positive still selects this exact original commented first item.
    // Its distinct replacement seat is an already existing actual body item.
    let replacement_item = replacement_item_index.map(|index| {
        assert_eq!(
            index, 1,
            "the genuine existing unselected tail, not a new blank item"
        );
        let target = body.items.get(index).expect("actual second original item");
        let start = target
            .range
            .start
            .checked_sub(body.ranges[0].start)
            .expect("actual replacement starts within original body frame");
        let end = target
            .range
            .end
            .checked_sub(body.ranges[0].start)
            .expect("actual replacement ends within original body frame");
        assert!(item.range.end <= target.range.start);
        assert_eq!(
            body.content.bytes().unwrap().get(start..end),
            Some(target.raw.bytes().unwrap())
        );
        assert_eq!(
            target.raw.bytes().unwrap(),
            b"<w:p><w:r><w:t>F378-unselected-tail</w:t></w:r></w:p>"
        );
        target
    });
    let selected = if source_branch {
        let selected = body
            .content
            .select(
                &mut evaluation.operation,
                item.range.start - body.ranges[0].start..item.range.end - body.ranges[0].start,
            )?
            .ok_or_else(|| template_error("F378 actual parent Source absent"))?;
        crate::document::TemplateFragmentSelection::Source(Box::new(
            evaluation
                .operation
                .close_source_namespaces(selected, &item.scope)?,
        ))
    } else {
        crate::document::TemplateFragmentSelection::Bytes(
            crate::document::close_content_fragment_namespaces_in(
                item.raw.bytes()?,
                &item.scope,
                Some(&evaluation.operation.body_capture_work()),
            )?,
        )
    };
    let mut allocations = Vec::new();
    let mut pending_drawings = HashSet::new();
    let imported = candidate
        .template_import_repeated_blocks(
            body,
            selected,
            true,
            &mut allocations,
            &mut pending_drawings,
            &mut evaluation,
            None,
            None,
            None,
        )
        .map_err(NativeProducerFailure::into_ordinary)?;
    assert_eq!(
        imported.content.is_scoped(),
        source_branch,
        "F378 actual importer Source branch"
    );
    assert_eq!(
        imported.items.len(),
        1,
        "F378 selected direct paragraph correspondence"
    );
    let imported_item = &imported.items[0];
    let imported_start = imported_item.range.start - imported.ranges[0].start;
    let imported_end = imported_item.range.end - imported.ranges[0].start;
    assert_eq!(
        &imported.content.bytes()?[imported_start..imported_end],
        imported_item.raw.bytes()?
    );
    let selected_source = if let Some(selected) = imported
        .content
        .select(&mut evaluation.operation, imported_start..imported_end)?
    {
        Some(
            evaluation
                .operation
                .close_source_namespaces(selected, &imported_item.scope)?,
        )
    } else {
        None
    };
    let selected_bytes = if selected_source.is_none() {
        crate::document::close_content_fragment_namespaces_in(
            imported_item.raw.bytes()?,
            &imported_item.scope,
            Some(&evaluation.operation.body_capture_work()),
        )?
    } else {
        Vec::new()
    };
    let fresh = canonical_root_base(&mut candidate, body, &pending_drawings, &mut evaluation)
        .map_err(NativeProducerFailure::into_ordinary)?;
    let current_item = if let Some(target) = replacement_item {
        let index = replacement_item_index.expect("selected actual replacement index");
        let current = fresh
            .items
            .get(index)
            .expect("same actual second current item");
        let first = fresh.items.first().expect("retained actual first item");
        assert_eq!(
            first.raw.bytes()?,
            item.raw.bytes()?,
            "original selected item survives before publication"
        );
        assert_eq!(
            current.raw.bytes()?,
            target.raw.bytes()?,
            "current destination is the frozen real tail item"
        );
        let start = current
            .range
            .start
            .checked_sub(fresh.ranges[0].start)
            .expect("current replacement starts inside actual frame");
        let end = current
            .range
            .end
            .checked_sub(fresh.ranges[0].start)
            .expect("current replacement ends inside actual frame");
        assert!(first.range.end <= current.range.start);
        assert_eq!(
            fresh.content.bytes()?.get(start..end),
            Some(current.raw.bytes()?)
        );
        current
    } else {
        fresh
            .items
            .first()
            .ok_or_else(|| template_error("F378 actual current first item disappeared"))?
    };
    let start = current_item.range.start - fresh.ranges[0].start;
    let end = current_item.range.end - fresh.ranges[0].start;
    let fresh_len = fresh.content.bytes()?.len();
    let rendered = if let Some((parent, prefix)) = fresh.content.scoped_piece(0..start)? {
        let (_, suffix) = fresh
            .content
            .scoped_piece(end..fresh_len)?
            .expect("scoped template program");
        let middle = match &selected_source {
            Some(source) => (Some(source), 0..source.as_bytes().len(), &[][..]),
            None => (None, 0..0, selected_bytes.as_slice()),
        };
        TemplateReplay::Scoped {
            source: evaluation.operation.compose_sources(&[
                (Some(parent), prefix, &[]),
                middle,
                (Some(parent), suffix, &[]),
            ])?,
            facts: ReplayFacts::default(),
        }
    } else {
        let mut bytes = WordNamespacePublicationBytes::untracked(fresh.content.bytes()?.to_vec());
        let selected = match selected_source {
            Some(source) => evaluation
                .operation
                .finish_source_with_namespace_publication(source)?,
            None => WordNamespacePublicationBytes::untracked(selected_bytes),
        };
        bytes.replace_range(start..end, selected)?;
        TemplateReplay::Unscoped {
            bytes,
            facts: ReplayFacts::default(),
        }
    };
    match rendered {
        TemplateReplay::Scoped {
            source: produced, ..
        } => candidate
            .template_publish_program_source(
                &fresh,
                produced,
                &mut evaluation.operation,
                &evaluation.lineage,
                &mut evaluation.sources,
                None,
                None,
            )
            .map_err(NativeProducerFailure::into_ordinary)?,
        TemplateReplay::Unscoped { bytes, .. } => {
            evaluation.sources.invalidate_model();
            candidate.template_publish_program(
                &fresh,
                bytes,
                Some(&evaluation.operation.body_capture_work()),
                &mut evaluation.sources,
            )?;
        }
    }
    let prepared = candidate.prepare_template_publication(
        document,
        &evaluation.operation.body_capture_work(),
        &evaluation.sources,
    )?;
    drop(evaluation);
    document.commit_template(prepared);
    Ok(())
}

// F393_R1_TEST_ONLY_BEGIN. No lower ledger observation or production behavior change.
#[cfg(test)]
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
struct F393ReplayCarrierObservation {
    attempts: [usize; 6],
    repeat_ok: [usize; 6],
    completed: [usize; 6],
    bytes: [usize; 6],
    equal_bytes: [usize; 6],
    distinct_backing: [usize; 6],
    source_pointer: [usize; 6],
    source_length: [usize; 6],
    overflow: bool,
}

#[cfg(test)]
std::thread_local! {
    static F393_REPLAY_CARRIER_OBSERVATION:
        std::cell::Cell<Option<F393ReplayCarrierObservation>> = const { std::cell::Cell::new(None) };
}

#[cfg(test)]
fn f393_replay_carrier_attempt(site: usize, source: &rdocx_oxml::document::ScopedWordSource) {
    F393_REPLAY_CARRIER_OBSERVATION.with(|slot| {
        let Some(mut observation) = slot.get() else {
            return;
        };
        if let Some(next) = observation.attempts[site].checked_add(1) {
            observation.attempts[site] = next;
        } else {
            observation.overflow = true;
        }
        observation.source_pointer[site] = source.as_bytes().as_ptr() as usize;
        observation.source_length[site] = source.as_bytes().len();
        slot.set(Some(observation));
    });
}

#[cfg(test)]
fn f393_replay_carrier_repeat_result(site: usize, succeeded: bool) {
    F393_REPLAY_CARRIER_OBSERVATION.with(|slot| {
        let Some(mut observation) = slot.get() else {
            return;
        };
        if succeeded {
            if let Some(next) = observation.repeat_ok[site].checked_add(1) {
                observation.repeat_ok[site] = next;
            } else {
                observation.overflow = true;
            }
        }
        slot.set(Some(observation));
    });
}

#[cfg(test)]
fn f393_replay_carrier_finish_result(
    site: usize,
    source: &rdocx_oxml::document::ScopedWordSource,
    result: std::result::Result<&[u8], ()>,
) {
    F393_REPLAY_CARRIER_OBSERVATION.with(|slot| {
        let Some(mut observation) = slot.get() else {
            return;
        };
        if let Ok(raw) = result {
            let updates = [
                observation.completed[site].checked_add(1),
                observation.bytes[site].checked_add(raw.len()),
                observation.equal_bytes[site].checked_add(usize::from(raw == source.as_bytes())),
                observation.distinct_backing[site].checked_add(usize::from(
                    !raw.is_empty() && raw.as_ptr() != source.as_bytes().as_ptr(),
                )),
            ];
            if let [Some(completed), Some(bytes), Some(equal), Some(distinct)] = updates {
                observation.completed[site] = completed;
                observation.bytes[site] = bytes;
                observation.equal_bytes[site] = equal;
                observation.distinct_backing[site] = distinct;
            } else {
                observation.overflow = true;
            }
        }
        slot.set(Some(observation));
    });
}

#[cfg(test)]
struct F393ReplayCarrierGuard {
    active: bool,
}

#[cfg(test)]
impl F393ReplayCarrierGuard {
    fn begin(enabled: bool) -> Self {
        F393_REPLAY_CARRIER_OBSERVATION.with(|slot| {
            assert!(slot.get().is_none(), "F393 observer must enter disarmed");
            if enabled {
                slot.set(Some(F393ReplayCarrierObservation::default()));
            }
        });
        Self { active: enabled }
    }

    fn finish(mut self) -> F393ReplayCarrierObservation {
        let observation = F393_REPLAY_CARRIER_OBSERVATION.with(|slot| slot.replace(None));
        self.active = false;
        observation.unwrap_or_default()
    }
}

#[cfg(test)]
impl Drop for F393ReplayCarrierGuard {
    fn drop(&mut self) {
        if self.active {
            F393_REPLAY_CARRIER_OBSERVATION.with(|slot| slot.set(None));
        }
    }
}

#[cfg(test)]
fn f393_replay_r1_case(count: usize, observe: bool) -> (Vec<u8>, F393ReplayCarrierObservation) {
    let mut original = Document::new();
    // The default section is a real preserved inventory item, not a replay paragraph.
    original.document.body.sect_pr = None;
    assert!(
        original.document.body.sect_pr.is_none(),
        "F393 R1 controlled NoSection model"
    );
    assert!(
        original.document.body.content.is_empty(),
        "F393 R1 donor starts with zero body children"
    );
    for index in 0..count {
        original.add_paragraph(&format!("F393 ordinary {index}"));
    }
    assert_eq!(
        original.document.body.content.len(),
        count,
        "F393 R1 controlled model paragraph count"
    );
    assert!(
        original.document.body.content.iter().all(|item| matches!(
            item.as_ref(),
            rdocx_oxml::document::BodyContent::Paragraph(_)
        )),
        "F393 R1 model contains only the requested ordinary paragraphs"
    );
    let initial_save = original.to_bytes();
    eprintln!(
        "F393 R1 count={count} observe={observe} donor={:?}",
        initial_save.as_ref().map(Vec::len)
    );
    initial_save.expect("F393 R1 donor serialization must succeed before replay");
    let old_package = original.package.parts.clone();
    let data = Value::Null;
    let operation =
        rdocx_oxml::document::ScopedWordOperation::with_template_word_inputs_with_body_work(
            original
                .package
                .parts
                .iter()
                .map(|(part, bytes)| (part.as_str(), bytes.as_slice()))
                .collect(),
            Vec::new(),
            vec![&original.document.body],
            Vec::new(),
            Vec::new(),
            Vec::new(),
            rdocx_oxml::document::TemplateBodyInput {
                data: &data,
                work: original.validated_template_body_work().unwrap(),
            },
        );
    eprintln!(
        "F393 R1 count={count} observe={observe} operation_ok={}",
        operation.is_ok()
    );
    let operation = operation.expect("F393 R1 actual donor admission must succeed");
    let (mut candidate, lineage) = TemplateWordLineage::clone_for_staging(&original);
    let mut evaluation = TemplateEvaluation {
        data: &data,
        operation,
        lineage,
        sources: Default::default(),
        versioned: true,
        occurrence: 0,
        callback_locations: None,
        identity_state: None,
        note_routing: None,
        formatter: None,
    };
    let programs = candidate.template_programs_scoped(
        &mut evaluation.operation,
        &evaluation.lineage,
        &mut evaluation.sources,
    );
    eprintln!(
        "F393 R1 count={count} observe={observe} inventory_ok={}",
        programs.is_ok()
    );
    let programs = programs.expect("F393 R1 current scoped inventory must succeed");
    let body = programs
        .iter()
        .find(|program| program.story.kind() == crate::StoryKind::Body)
        .expect("F393 R1 actual body program must exist");
    assert_eq!(
        body.items.len(),
        count,
        "F393 R1 exact admitted ordinary item count"
    );
    assert!(
        body.items.iter().all(|item| matches!(
            item.kind,
            TemplateItemKind::Source(crate::StoryItemKind::Paragraph)
        )),
        "F393 R1 inventory contains only the requested ordinary paragraphs"
    );
    assert!(
        body.content.is_scoped(),
        "F393 R1 body must retain actual current Source"
    );
    let current_source = evaluation
        .sources
        .source
        .as_ref()
        .expect("F393 R1 main source must be actual scoped output");
    let current_pointer = current_source.as_bytes().as_ptr();
    let current_bytes = current_source.as_bytes().to_vec();
    let parsed = {
        let mut scoped = Some((&mut evaluation.operation, current_source.as_ref()));
        let parsed = parse_program(body, true, false, &mut scoped, None);
        eprintln!(
            "F393 R1 count={count} observe={observe} parse_ok={}",
            parsed.is_ok()
        );
        parsed.expect("F393 R1 actual no-tag parser must succeed")
    };
    assert!(
        parsed.scalars.iter().all(Vec::is_empty),
        "F393 R1 no scalar tags"
    );
    let blocks = evaluate_program_blocks(
        &parsed,
        &parsed.blocks,
        &mut Vec::new(),
        &mut evaluation,
        true,
        false,
    );
    eprintln!(
        "F393 R1 count={count} observe={observe} evaluate_ok={}",
        blocks.is_ok()
    );
    let blocks = blocks.expect("F393 R1 no-tag evaluation must succeed");
    let candidate_model = candidate.document.clone();
    let candidate_package = candidate.package.parts.clone();
    let guard = F393ReplayCarrierGuard::begin(observe);
    let result = replay_program(
        &parsed,
        &blocks,
        body,
        0,
        &mut candidate,
        None,
        &mut HashSet::new(),
        false,
        &mut evaluation,
    );
    let observation = guard.finish();
    eprintln!(
        "F393 R1 count={count} observe={observe} replay={:?} observation={observation:?}",
        result.as_ref().map(|value| value.bytes().len())
    );
    let replayed =
        result.expect("F393 R1 actual replay must succeed before intended duplicate RED");
    assert_eq!(
        replayed.bytes(),
        body.content.bytes().unwrap(),
        "F393 R1 no-tag actual replay bytes"
    );
    let TemplateReplay::Scoped { source, .. } = &replayed else {
        panic!("F393 R1 replay retains its produced Source")
    };
    assert_eq!(
        source.as_bytes(),
        replayed.bytes(),
        "F393 R1 actual same Source bytes"
    );
    if observe {
        assert!(
            !observation.overflow,
            "F393 R1 primitive observation must not overflow"
        );
        if observation.attempts[0] != 0 {
            assert_eq!(
                observation.source_pointer[0],
                source.as_bytes().as_ptr() as usize,
                "F393 R1 reached C01 retains its actual input Source backing"
            );
            assert_eq!(observation.source_length[0], source.as_bytes().len());
        }
        assert_eq!(
            observation.attempts[..4],
            observation.repeat_ok[..4],
            "F393 R1 every observed real repeat completed"
        );
        assert_eq!(
            observation.attempts[..4],
            observation.completed[..4],
            "F393 R1 every observed real carrier finished"
        );
        assert_eq!(
            observation.completed[..4],
            observation.equal_bytes[..4],
            "F393 R1 every completed carrier matches its retained Source bytes"
        );
    } else {
        assert_eq!(observation, F393ReplayCarrierObservation::default());
    }
    let current_source = evaluation.sources.source.as_ref().unwrap();
    assert_eq!(
        current_source.as_bytes().as_ptr(),
        current_pointer,
        "F393 R1 original current Source backing remains live"
    );
    assert_eq!(current_source.as_bytes(), current_bytes.as_slice());
    assert_eq!(
        candidate.document, candidate_model,
        "F393 R1 replay model remains candidate-local"
    );
    assert_eq!(
        candidate.package.parts, candidate_package,
        "F393 R1 no publication during replay"
    );
    assert_eq!(
        original.package.parts, old_package,
        "F393 R1 original package remains held"
    );
    F393_REPLAY_CARRIER_OBSERVATION.with(|slot| assert!(slot.get().is_none()));
    (
        replayed.into_bytes(&mut evaluation.operation).unwrap(),
        observation,
    )
}

#[cfg(test)]
#[test]
fn replay_reads_keep_one_scoped_output() {
    let mut qualified = Vec::new();
    for count in [0, 1, 8] {
        let disabled = f393_replay_r1_case(count, false);
        let enabled = f393_replay_r1_case(count, true);
        assert_eq!(
            disabled.0, enabled.0,
            "F393 R1 disabled/enabled actual bytes count={count}"
        );
        eprintln!("F393 R1 common_pass count={count}");
        qualified.push((count, enabled.1));
    }
    // Intended fixed-policy assertion only after every actual producer/common premise.
    for (count, observation) in qualified {
        assert_eq!(
            observation.attempts[..4],
            [0; 4],
            "F393 R1 representation-only carrier attempts must be zero count={count}"
        );
        assert_eq!(observation.completed[..4], [0; 4]);
        assert_eq!(observation.bytes[..4], [0; 4]);
        assert_eq!(observation.distinct_backing[..4], [0; 4]);
    }
}
// F393_R1_TEST_ONLY_END.

#[cfg(test)]
#[test]
fn replay_real_output_copies_remain_charged() {
    let run = |copies: usize, enabled: bool| {
        let mut document = Document::new();
        document.add_paragraph("{% for row in rows %}");
        document.add_paragraph("kept");
        document.add_paragraph("{% endfor %}");
        let data = serde_json::json!({"rows":vec![Value::Null; copies]});
        let guard = F393ReplayCarrierGuard::begin(enabled);
        let result = document.render_template_versioned(&data, 1);
        let observed = guard.finish();
        eprintln!(
            "F393 R3 copies={copies} enabled={enabled} result={result:?} observation={observed:?}"
        );
        result.expect("actual independent repeated-copy producer must succeed");
        let bytes = document.to_bytes().unwrap();
        let reopened = Document::from_bytes(&bytes).unwrap();
        assert_eq!(reopened.text(), "kept\n".repeat(copies));
        let main = reopened
            .package
            .get_part(&reopened.doc_part_name)
            .unwrap()
            .to_vec();
        if enabled {
            assert!(!observed.overflow);
            assert_eq!(
                observed.attempts[4], copies,
                "one actual importer Source copy per occurrence"
            );
            assert_eq!(observed.repeat_ok[4], copies);
            assert_eq!(observed.completed[4], copies);
            assert_eq!(observed.equal_bytes[4], copies);
            assert_eq!(observed.distinct_backing[4], copies);
            assert_eq!(observed.bytes[4] > 0, copies > 0);
            assert_eq!(observed.attempts[..4], [0; 4]);
        } else {
            assert_eq!(observed, F393ReplayCarrierObservation::default());
        }
        (main, observed)
    };
    for count in [0, 1, 3] {
        let disabled = run(count, false);
        let enabled = run(count, true);
        assert_eq!(
            disabled.0, enabled.0,
            "real copy observation preserves actual output"
        );
    }
    // A zero-copy loop in a real cell must keep its required paragraph producer.
    let mut document = Document::new();
    let mut table = CT_Tbl::new();
    let mut row = CT_Row::new();
    let mut cell = CT_Tc::new();
    cell.content = ["{% for row in rows %}", "{{ row }}", "{% endfor %}"]
        .into_iter()
        .map(|text| {
            let mut paragraph = CT_P::new();
            paragraph.runs.push(rdocx_oxml::text::CT_R::new(text));
            CellContent::Paragraph(paragraph)
        })
        .collect();
    row.cells.push(cell);
    table.rows.push(row);
    document
        .document
        .body
        .content
        .push(Arc::new(rdocx_oxml::document::BodyContent::Table(
            Box::new(table),
        )));
    let data = serde_json::json!({"rows":[]});
    let guard = F393ReplayCarrierGuard::begin(true);
    let result = document.render_template_versioned(&data, 1);
    let observed = guard.finish();
    eprintln!("F393 R3 required-cell result={result:?} observed={observed:?}");
    result.unwrap();
    assert!(
        observed.attempts[5] > 0,
        "actual first empty/required Source occurrence remains"
    );
    assert_eq!(observed.attempts[5], observed.repeat_ok[5]);
    assert_eq!(observed.repeat_ok[5], observed.completed[5]);
    assert_eq!(observed.attempts[..4], [0; 4]);
    let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
    let rdocx_oxml::document::BodyContent::Table(table) =
        reopened.document.body.content[0].as_ref()
    else {
        unreachable!()
    };
    assert!(matches!(
        table.rows[0].cells[0].content.as_slice(),
        [CellContent::Paragraph(_)]
    ));
}

#[cfg(test)]
#[test]
fn replay_storage_keeps_public_template_context() {
    let mut outputs = Vec::new();
    for mode in [0, 1, 2] {
        let mut document = Document::new();
        document.add_paragraph("Body {{ name }}");
        let mut table = CT_Tbl::new();
        let mut row = CT_Row::new();
        let mut cell = CT_Tc::new();
        let mut paragraph = CT_P::new();
        paragraph
            .runs
            .push(rdocx_oxml::text::CT_R::new("Cell {{ name }}"));
        cell.content = vec![CellContent::Paragraph(paragraph)];
        row.cells.push(cell);
        table.rows.push(row);
        document
            .document
            .body
            .content
            .push(Arc::new(rdocx_oxml::document::BodyContent::Table(
                Box::new(table),
            )));
        let data = serde_json::json!({"name":"A&B"});
        let mut callbacks = Vec::new();
        let count = match mode {
            0 => document.render_template(&data),
            1 => document.render_template_versioned(&data, 1),
            _ => document.render_template_with_formatter(&data, &mut |context, _| {
                callbacks.push((
                    format!("{:?}", context.location),
                    context.path.to_owned(),
                    context.occurrence,
                ));
                Ok(())
            }),
        }
        .unwrap();
        assert_eq!(count, 2);
        if mode == 2 {
            assert_eq!(callbacks.len(), 2);
            assert_eq!(
                callbacks
                    .iter()
                    .map(|(_, p, o)| (p.as_str(), *o))
                    .collect::<Vec<_>>(),
                [("name", 0), ("name", 1)]
            );
            assert_ne!(
                callbacks[0].0, callbacks[1].0,
                "actual body and cell retain distinct locations"
            );
        }
        let bytes = document.to_bytes().unwrap();
        let reopened = Document::from_bytes(&bytes).unwrap();
        assert_eq!(reopened.paragraphs()[0].text(), "Body A&B");
        let rdocx_oxml::document::BodyContent::Table(table) =
            reopened.document.body.content[1].as_ref()
        else {
            unreachable!()
        };
        let CellContent::Paragraph(paragraph) = &table.rows[0].cells[0].content[0] else {
            unreachable!()
        };
        assert_eq!(paragraph.accepted_text(), "Cell A&B");
        let main = reopened
            .package
            .get_part(&reopened.doc_part_name)
            .unwrap()
            .to_vec();
        assert!(std::str::from_utf8(&main).unwrap().contains("A&amp;B"));
        outputs.push(main);
    }
    assert!(
        outputs.windows(2).all(|pair| pair[0] == pair[1]),
        "same input across real three public routes"
    );
}

#[cfg(test)]
#[test]
fn fx333_rich_final_transport_keeps_a_real_aliased_copy_failure_typed() {
    use rdocx_oxml::OxmlError;
    use rdocx_oxml::document::ScopedWordOperation;

    let xml = br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:fldSimple w:instr="CUSTOM"><w:r><w:t>cache</w:t></w:r></w:fldSimple></w:p></w:body></w:document>"#;
    for retained in [true, false] {
        let mut operation = ScopedWordOperation::new(xml);
        let source = operation.compose_sources(&[(None, 0..0, xml)]).unwrap();
        operation
            .source_document_with_work_outcome(&source)
            .unwrap()
            .unwrap();
        let (backing, source) = operation
            .share_template_publication_with_work_outcome(source)
            .unwrap()
            .unwrap();
        let pointer = backing.as_ptr();
        let package = retained.then_some(backing);
        let replay = TemplateReplay::Scoped {
            source,
            facts: ReplayFacts::default(),
        };
        let finalized = replay.into_publication(&mut operation);
        if let Some(package) = package {
            assert!(matches!(
                finalized,
                Err(NativeProducerFailure::NormalizedWork(OxmlError::InvalidValue(message)))
                    if message == "normalized result exceeds its preflight source work"
            ));
            assert_eq!(package.as_slice(), xml);
        } else {
            let bytes = finalized.unwrap();
            assert_eq!(bytes.as_bytes(), xml);
            assert_eq!(bytes.as_bytes().as_ptr(), pointer);
        }
    }

    let mut genuine = ScopedWordOperation::new(xml);
    let source = genuine.compose_sources(&[(None, 0..0, xml)]).unwrap();
    let mut foreign = ScopedWordOperation::new(xml);
    let replay = TemplateReplay::Scoped {
        source,
        facts: ReplayFacts::default(),
    };
    assert!(matches!(
        replay.into_publication(&mut foreign),
        Err(NativeProducerFailure::Ordinary(Error::Oxml(OxmlError::InvalidValue(message))))
            if message.contains("another scoped operation")
    ));
}

#[cfg(test)]
#[test]
fn replay_storage_preserves_failure_atomicity() {
    let mut results = Vec::new();
    for enabled in [false, true] {
        let mut document = Document::new();
        document.add_paragraph("{% for row in rows %}");
        document.add_paragraph("{{ row.value }}");
        document.add_paragraph("{% endfor %}");
        let before = document.to_bytes().unwrap();
        let parts = document.package.parts.clone();
        let model = document.document.clone();
        let data = serde_json::json!({"rows":[{"value":"first"},{"value":"second"}]});
        let mut calls = Vec::new();
        let guard = F393ReplayCarrierGuard::begin(enabled);
        let result = document.render_template_with_formatter(&data, &mut |context, _| {
            calls.push((context.path.to_owned(), context.occurrence));
            if calls.len() == 2 {
                return Err(Error::Other("F393 ordinary late formatter refusal".into()));
            }
            Ok(())
        });
        let observed = guard.finish();
        eprintln!("F393 R5 enabled={enabled} result={result:?} observed={observed:?}");
        let error = result.unwrap_err();
        assert!(
            matches!(&error,Error::Other(message) if message=="F393 ordinary late formatter refusal")
        );
        assert_eq!(
            calls.len(),
            2,
            "second actual callback refuses after first successful callback"
        );
        assert_eq!(document.package.parts, parts);
        assert_eq!(document.document, model);
        assert_eq!(document.to_bytes().unwrap(), before);
        if enabled {
            assert!(!observed.overflow);
            assert_eq!(
                observed.completed[4], 2,
                "actual structural importer production precedes late callback failure"
            );
            assert_eq!(observed.attempts[4], observed.completed[4]);
            assert_eq!(observed.attempts[..4], [0; 4]);
        } else {
            assert_eq!(observed, F393ReplayCarrierObservation::default())
        }
        results.push((format!("{error:?}"), calls, document.package.parts.clone()));
    }
    assert_eq!(
        results[0], results[1],
        "observer-disabled/enabled actual failure identity and caller state"
    );
    let data = Value::Null;
    let word = format!(
        r#"<w:p xmlns:w="{}"><w:r><w:t>kept</w:t></w:r></w:p>"#,
        rdocx_oxml::namespace::W_NS
    );
    let mut original = expression_test_operation(&data, word.as_bytes());
    let mut foreign = expression_test_operation(&data, word.as_bytes());
    let source = original
        .source_part("word/document.xml", 0..word.len(), &BTreeMap::new())
        .unwrap();
    let error = TemplateReplay::Scoped {
        source,
        facts: ReplayFacts::default(),
    }
    .into_bytes(&mut foreign)
    .unwrap_err();
    assert!(
        matches!(error,Error::Oxml(oxml_core::OxmlError::InvalidValue(ref message)) if message=="source belongs to another scoped operation")
    );
}

#[cfg(test)]
#[test]
fn replay_related_owner_outputs_survive_reopen() {
    for versioned in [false, true] {
        let mut document = Document::new();
        document.add_paragraph("{% for row in rows %}");
        let note = document.add_footnote("Note {{ row }}");
        document.add_paragraph("Entry").add_footnote_ref(note);
        document.add_paragraph("{% endfor %}");
        document.add_paragraph("sentinel");
        let data = serde_json::json!({"row":"ROOT","rows":["ITER1","ITER2"]});
        if versioned {
            document.render_template_versioned(&data, 1).unwrap();
        } else {
            document.render_template(&data).unwrap();
        }
        let bytes = document.to_bytes().unwrap();
        let reopened = Document::from_bytes(&bytes).unwrap();
        assert_eq!(reopened.text(), "Entry\nEntry\nsentinel\n");
        let mut values = reopened
            .footnotes
            .footnotes
            .iter()
            .filter(|note| note.id > 0)
            .map(|note| {
                note.paragraphs
                    .iter()
                    .map(CT_P::accepted_text)
                    .collect::<String>()
                    .trim()
                    .to_owned()
            })
            .collect::<Vec<_>>();
        values.sort();
        // F-X339 evaluates copied loop footnotes in their loop scopes while
        // keeping the unreferenced original note with empty loop scalar text.
        assert_eq!(values, ["Note", "Note ITER1", "Note ITER2"]);
        let main = std::str::from_utf8(reopened.package.get_part(&reopened.doc_part_name).unwrap())
            .unwrap();
        let mut reader = Reader::from_str(main);
        let mut references = Vec::new();
        loop {
            match reader.read_event().unwrap() {
                Event::Empty(start) if start.name().as_ref() == b"w:footnoteReference" => {
                    let value = start
                        .attributes()
                        .map(|attribute| attribute.unwrap())
                        .find(|attribute| attribute.key.as_ref() == b"w:id")
                        .unwrap();
                    references.push(
                        std::str::from_utf8(value.value.as_ref())
                            .unwrap()
                            .parse::<i32>()
                            .unwrap(),
                    );
                }
                Event::Eof => break,
                _ => {}
            }
        }
        references.sort_unstable();
        let normal_ids = reopened
            .footnotes
            .footnotes
            .iter()
            .filter(|current| current.id > 0)
            .map(|current| current.id)
            .collect::<std::collections::BTreeSet<_>>();
        assert_eq!(
            normal_ids.len(),
            3,
            "retained original plus two actual copied normal notes"
        );
        assert!(
            normal_ids.contains(&note),
            "original note identity stays retained"
        );
        assert_eq!(references.len(), 2);
        assert_ne!(
            references[0], references[1],
            "each actual body copy references its own note"
        );
        assert!(
            references
                .iter()
                .all(|id| normal_ids.contains(id) && *id != note),
            "two distinct referenced copied notes, not all retained normal IDs"
        );
        assert!(!main.contains("{{"));
    }
}

#[cfg(test)]
#[test]
fn replay_mixed_storage_preserves_nested_bytes() {
    let word = rdocx_oxml::namespace::W_NS;
    let original_alias = format!(
        r#"<w:p xmlns:w="{word}" xmlns:x="urn:kept" x:root="original"><w:r><w:t>before</w:t></w:r></w:p>"#
    );
    let parent = format!(
        r#"<w:body xmlns:w="{word}">{original_alias}<w:p><w:r><w:t>sentinel</w:t></w:r></w:p></w:body>"#
    );
    let child = format!(
        r#"<w:p xmlns:w="{word}" xmlns:x="urn:kept" x:root="prepared"><w:r><w:t>A&amp;B</w:t></w:r><x:opaque x:kept="literal"/></w:p>"#
    );
    let relative = parent.find(&original_alias).unwrap()
        ..parent.find(&original_alias).unwrap() + original_alias.len();
    let original_end = fragment_root_start_tag_end(original_alias.as_bytes()).unwrap();
    let child_end = fragment_root_start_tag_end(child.as_bytes()).unwrap();
    let expected = [
        &original_alias.as_bytes()[..original_end],
        &child.as_bytes()[child_end..],
    ]
    .concat();
    let data = Value::Null;
    for parent_scoped in [false, true] {
        for child_scoped in [false, true] {
            let mut operation = rdocx_oxml::document::ScopedWordOperation::with_template_inputs(
                vec![
                    ("word/parent.xml", parent.as_bytes()),
                    ("word/child.xml", child.as_bytes()),
                ],
                Vec::new(),
                &data,
            )
            .unwrap();
            let parent_value = if parent_scoped {
                TemplateReplay::Scoped {
                    source: operation
                        .source_part("word/parent.xml", 0..parent.len(), &BTreeMap::new())
                        .unwrap(),
                    facts: ReplayFacts::default(),
                }
            } else {
                TemplateReplay::Unscoped {
                    bytes: WordNamespacePublicationBytes::untracked(parent.as_bytes().to_vec()),
                    facts: ReplayFacts::default(),
                }
            };
            let child_value = if child_scoped {
                TemplateReplay::Scoped {
                    source: operation
                        .source_part("word/child.xml", 0..child.len(), &BTreeMap::new())
                        .unwrap(),
                    facts: ReplayFacts::default(),
                }
            } else {
                let raw = child.as_bytes().to_vec();
                assert!(!raw.is_empty(), "actual raw child fixture must be nonempty");
                let pointer = raw.as_ptr();
                let length = raw.len();
                let capacity = raw.capacity();
                let moved = TemplateReplay::Unscoped {
                    bytes: WordNamespacePublicationBytes::untracked(raw),
                    facts: ReplayFacts::default(),
                }
                .into_bytes(&mut operation)
                .unwrap();
                assert_eq!(
                    moved.as_ptr(),
                    pointer,
                    "private raw into_bytes moves the same nonempty Vec allocation"
                );
                assert_eq!(moved.len(), length);
                assert_eq!(moved.capacity(), capacity);
                assert_eq!(moved.as_slice(), child.as_bytes());
                TemplateReplay::Unscoped {
                    bytes: WordNamespacePublicationBytes::untracked(moved),
                    facts: ReplayFacts::default(),
                }
            };
            let parent_pointer = parent_value.bytes().as_ptr();
            let restored = restore_paired_copy_root(
                &parent_value,
                relative.clone(),
                child_value,
                &mut operation,
                None,
            )
            .unwrap();
            assert_eq!(
                matches!(&restored, TemplateReplay::Scoped { .. }),
                parent_scoped && child_scoped
            );
            assert_eq!(
                restored.bytes(),
                expected.as_slice(),
                "actual mixed parent={parent_scoped} child={child_scoped}"
            );
            assert_eq!(
                restored.bytes().as_ptr(),
                restored.bytes().as_ptr(),
                "borrowed reads retain actual backing"
            );
            assert_eq!(parent_value.bytes(), parent.as_bytes());
            assert_eq!(
                parent_value.bytes().as_ptr(),
                parent_pointer,
                "held actual parent remains immutable"
            );
            assert_eq!(restored.into_bytes(&mut operation).unwrap(), expected);
            let invalid_child = TemplateReplay::Unscoped {
                bytes: WordNamespacePublicationBytes::untracked(child.as_bytes().to_vec()),
                facts: ReplayFacts::default(),
            };
            let error = match restore_paired_copy_root(
                &parent_value,
                0..parent.len() + 1,
                invalid_child,
                &mut operation,
                None,
            ) {
                Err(error) => error.into_ordinary(),
                Ok(_) => panic!("real out-of-range alias must refuse"),
            };
            assert!(
                matches!(error,Error::Other(ref message)if message=="invalid template: paired template child source is stale"),
                "actual alias bounds refusal: {error:?}"
            );
            assert_eq!(parent_value.bytes(), parent.as_bytes());
        }
    }
}

#[cfg(test)]
#[test]
fn replay_row_wrappers_preserve_aliases_opaque_siblings_and_order() {
    let mut outputs = Vec::new();
    for mode in [0, 1, 2] {
        let mut seed = Document::new();
        {
            let mut table = seed.add_table(4, 1);
            for (row, text) in [
                "{% for row in rows %}",
                "Value {{ row }}",
                "{% endfor %}",
                "sentinel",
            ]
            .into_iter()
            .enumerate()
            {
                table.cell(row, 0).unwrap().set_text(text);
            }
        }
        let rdocx_oxml::document::BodyContent::Table(table) =
            Arc::make_mut(&mut seed.document.body.content[0])
        else {
            unreachable!()
        };
        for (index, kind) in [(1, "row"), (3, "sentinel")] {
            let CellContent::Paragraph(paragraph) = &mut table.rows[index].cells[0].content[0]
            else {
                unreachable!()
            };
            let name = if index == 1 { "opaque" } else { "kept" };
            paragraph.extra_xml.push((
                paragraph.runs.len(),
                format!(r#"<x:{name} xmlns:x="urn:f393-kept" x:kind="{kind}"/>"#).into_bytes(),
            ));
        }
        let saved = seed
            .to_bytes()
            .expect("actual authored table serializes before alias fixture transformation");
        let mut opened =
            Document::from_bytes(&saved).expect("actual authored current serialization admits");
        let canonical =
            std::str::from_utf8(opened.package.get_part(&opened.doc_part_name).unwrap()).unwrap();
        let aliased = canonical
            .replace("xmlns:w=", "xmlns:q=")
            .replace("w:", "q:");
        opened
            .package
            .set_part(&opened.doc_part_name, aliased.into_bytes());
        opened
            .package
            .set_part("/customXml/f393-kept.xml", b"<kept>literal</kept>".to_vec());
        let mut document = Document::from_package(opened.package)
            .expect("actual authored serialized alias fixture admits");
        let data = serde_json::json!({"rows":["A&B","C+D"]});
        let mut calls = Vec::new();
        let count = match mode {
            0 => document.render_template(&data),
            1 => document.render_template_versioned(&data, 1),
            _ => document.render_template_with_formatter(&data, &mut |context, _| {
                calls.push((
                    format!("{:?}", context.location),
                    context.path.to_owned(),
                    context.occurrence,
                ));
                Ok(())
            }),
        }
        .unwrap();
        assert_eq!(count, 2);
        if mode == 2 {
            assert_eq!(calls.len(), 2);
            assert!(calls.iter().all(|(_, path, _)| path == "row"));
        }
        let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
        assert_eq!(
            reopened
                .package
                .get_part("/customXml/f393-kept.xml")
                .unwrap(),
            b"<kept>literal</kept>"
        );
        let rdocx_oxml::document::BodyContent::Table(table) =
            reopened.document.body.content[0].as_ref()
        else {
            unreachable!()
        };
        assert_eq!(table.rows.len(), 3);
        let texts = table
            .rows
            .iter()
            .map(|row| {
                row.cells
                    .iter()
                    .flat_map(|cell| cell.content.iter())
                    .filter_map(|content| match content {
                        CellContent::Paragraph(p) => Some(p.accepted_text()),
                        _ => None,
                    })
                    .collect::<String>()
            })
            .collect::<Vec<_>>();
        assert_eq!(texts, ["Value A&B", "Value C+D", "sentinel"]);
        let main = reopened.package.get_part(&reopened.doc_part_name).unwrap();
        let raw = std::str::from_utf8(main).unwrap();
        assert_eq!(
            raw.matches(r#"<x:opaque xmlns:x="urn:f393-kept" x:kind="row"/>"#)
                .count(),
            2
        );
        assert_eq!(
            raw.matches(r#"<x:kept xmlns:x="urn:f393-kept" x:kind="sentinel"/>"#)
                .count(),
            1
        );
        assert!(!raw.contains("{%"));
        assert!(!raw.contains("{{"));
        outputs.push(main.to_vec());
    }
    assert!(outputs.windows(2).all(|pair| pair[0] == pair[1]));
}

#[cfg(test)]
#[test]
fn replay_actual_child_overlap_refuses_before_publication() {
    let mut original = Document::new();
    original.document.body.sect_pr = None;
    let mut table = CT_Tbl::new();
    let mut row = CT_Row::new();
    for _ in 0..2 {
        let mut cell = CT_Tc::new();
        let mut paragraph = CT_P::new();
        paragraph.runs.push(rdocx_oxml::text::CT_R::new("kept"));
        cell.content = vec![CellContent::Paragraph(paragraph)];
        row.cells.push(cell);
    }
    table.rows.push(row);
    original
        .document
        .body
        .content
        .push(Arc::new(rdocx_oxml::document::BodyContent::Table(
            Box::new(table),
        )));
    original.to_bytes().unwrap();
    let data = Value::Null;
    let operation =
        rdocx_oxml::document::ScopedWordOperation::with_template_word_inputs_with_body_work(
            original
                .package
                .parts
                .iter()
                .map(|(part, bytes)| (part.as_str(), bytes.as_slice()))
                .collect(),
            Vec::new(),
            vec![&original.document.body],
            Vec::new(),
            Vec::new(),
            Vec::new(),
            rdocx_oxml::document::TemplateBodyInput {
                data: &data,
                work: original.validated_template_body_work().unwrap(),
            },
        )
        .unwrap();
    let (mut candidate, lineage) = TemplateWordLineage::clone_for_staging(&original);
    let mut evaluation = TemplateEvaluation {
        data: &data,
        operation,
        lineage,
        sources: Default::default(),
        versioned: true,
        occurrence: 0,
        callback_locations: None,
        identity_state: None,
        note_routing: None,
        formatter: None,
    };
    let programs = candidate
        .template_programs_scoped(
            &mut evaluation.operation,
            &evaluation.lineage,
            &mut evaluation.sources,
        )
        .unwrap();
    let body = programs
        .iter()
        .find(|p| p.story.kind() == crate::StoryKind::Body)
        .unwrap();
    assert_eq!(body.items.len(), 1);
    assert_eq!(
        body.items[0].children.len(),
        1,
        "actual table grammar container"
    );
    let table_rows = &body.items[0].children[0];
    assert!(
        table_rows.table_rows,
        "actual producer-issued row container"
    );
    assert_eq!(table_rows.items.len(), 1, "actual single authored row");
    assert_eq!(
        table_rows.items[0].children.len(),
        2,
        "two genuine existing cell programs required before negative corruption"
    );
    let main = evaluation.sources.source.as_ref().unwrap();
    let parsed = {
        let mut scoped = Some((&mut evaluation.operation, main.as_ref()));
        parse_program(body, true, false, &mut scoped, None).unwrap()
    };
    let blocks = evaluate_program_blocks(
        &parsed,
        &parsed.blocks,
        &mut Vec::new(),
        &mut evaluation,
        true,
        false,
    )
    .unwrap();
    let mut corrupt = body.clone();
    // Explicit negative metadata only: duplicate one actual returned child,
    // never claim a second origin or healthy reader correspondence from it.
    let row = &mut corrupt.items[0].children[0].items[0];
    row.children[1] = row.children[0].clone();
    let before_parts = candidate.package.parts.clone();
    let before_model = candidate.document.clone();
    let error = match replay_program(
        &parsed,
        &blocks,
        &corrupt,
        0,
        &mut candidate,
        None,
        &mut HashSet::new(),
        false,
        &mut evaluation,
    ) {
        Err(error) => error.into_ordinary(),
        Ok(_) => panic!("actual overlapping children must refuse"),
    };
    assert!(
        matches!(error,Error::Other(ref message)if message=="invalid template: template child sources overlap"),
        "{error:?}"
    );
    assert_eq!(candidate.package.parts, before_parts);
    assert_eq!(candidate.document, before_model);
}

#[cfg(test)]
#[test]
fn replay_related_callbacks_keep_full_original_locations_and_literal_comments() {
    use crate::{RunPosition, RunRange, StoryKind};
    let mut outputs = Vec::new();
    for mode in [0, 1, 2] {
        let mut seed = Document::new();
        seed.add_paragraph("Body {{ body }}");
        seed.add_paragraph("untouched sentinel");
        seed.set_header("Header {{ header }}");
        seed.set_footer("Footer {{ footer }}");
        let reference = seed.paragraph_story_location(0).unwrap().unwrap();
        let note_id = seed
            .create_endnote(&reference, "Endnote {{ endnote }}")
            .unwrap();
        let comment_id = seed
            .add_comment(
                RunRange {
                    start: RunPosition {
                        body_index: 0,
                        run_index: 0,
                    },
                    end: RunPosition {
                        body_index: 0,
                        run_index: 1,
                    },
                },
                "F393",
                Some("F"),
                "Literal {{ comment }} {% for x in missing %}",
            )
            .unwrap();
        let bytes = seed.to_bytes().unwrap();
        let mut document = Document::from_bytes(&bytes).unwrap();
        document
            .package
            .set_part("/custom/f393-owner.bin", b"unrelated owner bytes".to_vec());
        let original = document.story_range_paragraphs().unwrap();
        let mut expected = BTreeMap::new();
        for (location, xml) in &original {
            if location.story().kind() == StoryKind::Comment {
                continue;
            }
            let xml = std::str::from_utf8(xml).unwrap();
            for path in ["body", "header", "footer", "endnote"] {
                if xml.contains(&format!("{{{{ {path} }}}}")) {
                    assert!(expected.insert(path.to_owned(), location.clone()).is_none());
                }
            }
        }
        assert_eq!(expected.len(), 4, "actual four original physical owners");
        assert_eq!(expected["body"].story().kind(), StoryKind::Body);
        assert_eq!(expected["header"].story().kind(), StoryKind::Header);
        assert_eq!(expected["footer"].story().kind(), StoryKind::Footer);
        assert_eq!(expected["endnote"].story().kind(), StoryKind::Endnote);
        let comment_part = document
            .stories()
            .unwrap()
            .into_iter()
            .find(|story| story.kind() == StoryKind::Comment)
            .unwrap()
            .part_name()
            .to_owned();
        let comment_before = document.package.get_part(&comment_part).unwrap().to_vec();
        let data =
            serde_json::json!({"body":"A&B", "header":"H+1", "footer":"F<2", "endnote":"N&3"});
        let mut calls = Vec::new();
        let count = match mode {
            0 => document.render_template(&data),
            1 => document.render_template_versioned(&data, 1),
            _ => document.render_template_with_formatter(&data, &mut |context, _| {
                calls.push((
                    context.location.clone(),
                    context.path.to_owned(),
                    context.occurrence,
                ));
                Ok(())
            }),
        }
        .unwrap();
        assert_eq!(count, 4);
        if mode == 2 {
            assert_eq!(calls.len(), 4);
            let mut seen = HashSet::new();
            for (location, path, _) in &calls {
                assert_eq!(
                    location, &expected[path],
                    "complete original ContentLocation for {path}"
                );
                assert!(seen.insert(path.clone()));
            }
            let mut occurrences = calls.iter().map(|(_, _, n)| *n).collect::<Vec<_>>();
            occurrences.sort_unstable();
            assert_eq!(occurrences, vec![0, 1, 2, 3]);
        }
        let saved = document.to_bytes().unwrap();
        let reopened = Document::from_bytes(&saved).unwrap();
        assert_eq!(reopened.paragraph(0).unwrap().text(), "Body A&B");
        assert_eq!(reopened.paragraph(1).unwrap().text(), "untouched sentinel");
        assert_eq!(
            reopened.package.get_part("/custom/f393-owner.bin").unwrap(),
            b"unrelated owner bytes"
        );
        assert_eq!(
            reopened.package.get_part(&comment_part).unwrap(),
            comment_before
        );
        let mut owner_xml = BTreeMap::new();
        for (location, xml) in reopened.story_range_paragraphs().unwrap() {
            let kind = location.story().kind();
            if matches!(
                kind,
                StoryKind::Header | StoryKind::Footer | StoryKind::Endnote
            ) {
                owner_xml
                    .entry(format!("{kind:?}"))
                    .or_insert_with(Vec::new)
                    .extend(xml);
            }
        }
        assert!(
            std::str::from_utf8(&owner_xml["Header"])
                .unwrap()
                .contains("Header H+1")
        );
        assert!(
            std::str::from_utf8(&owner_xml["Footer"])
                .unwrap()
                .contains("Footer F&lt;2")
        );
        assert!(
            std::str::from_utf8(&owner_xml["Endnote"])
                .unwrap()
                .contains("Endnote N&amp;3")
        );
        let comments =
            std::str::from_utf8(reopened.package.get_part(&comment_part).unwrap()).unwrap();
        assert!(comments.contains("Literal {{ comment }} {% for x in missing %}"));
        assert!(comments.contains(&format!("w:id=\"{comment_id}\"")));
        let endnote_part = reopened
            .stories()
            .unwrap()
            .into_iter()
            .find(|story| story.kind() == StoryKind::Endnote)
            .unwrap()
            .part_name()
            .to_owned();
        let main = std::str::from_utf8(reopened.package.get_part(&reopened.doc_part_name).unwrap())
            .unwrap();
        assert!(main.contains(&format!("w:endnoteReference w:id=\"{note_id}\"")));
        assert!(
            std::str::from_utf8(reopened.package.get_part(&endnote_part).unwrap())
                .unwrap()
                .contains(&format!("w:id=\"{note_id}\""))
        );
        outputs.push((
            reopened
                .package
                .get_part(&reopened.doc_part_name)
                .unwrap()
                .to_vec(),
            owner_xml,
        ));
    }
    assert!(outputs.windows(2).all(|pair| pair[0] == pair[1]));
}

#[cfg(test)]
#[test]
fn replay_glossary_entry_keeps_actual_part_and_opaque_body() {
    use crate::{BuildingBlock, BuildingBlockKind};
    let mut outputs = Vec::new();
    for mode in [0, 1, 2] {
        let mut document = Document::new();
        document.add_paragraph("Body {{ name }}");
        let mut body = rdocx_oxml::document::CT_Body {
            sect_pr: None,
            ..Default::default()
        };
        let mut paragraph = CT_P::new();
        paragraph
            .runs
            .push(rdocx_oxml::text::CT_R::new("Glossary {{ missing }}"));
        paragraph.extra_xml.push((
            paragraph.runs.len(),
            r#"<x:kept xmlns:x="urn:f393-glossary" x:value="literal"/>"#
                .as_bytes()
                .to_vec(),
        ));
        body.content
            .push(Arc::new(rdocx_oxml::document::BodyContent::Paragraph(
                Box::new(paragraph),
            )));
        let block = document
            .create_building_block(BuildingBlock {
                name: "F393 entry".to_owned(),
                kind: BuildingBlockKind::AutoText,
                category: Some("F393 category".to_owned()),
                description: None,
                guid: None,
                gallery: Some("autoTxt".to_owned()),
                behaviors: Vec::new(),
                body,
            })
            .unwrap();
        let before_glossary = document
            .package
            .get_part(&block.glossary_part)
            .unwrap()
            .to_vec();
        let original_body = document.paragraph_story_location(0).unwrap().unwrap();
        let data = serde_json::json!({"name":"A&B"});
        let mut calls = Vec::new();
        let count = match mode {
            0 => document.render_template(&data),
            1 => document.render_template_versioned(&data, 1),
            _ => document.render_template_with_formatter(&data, &mut |context, _| {
                calls.push((
                    context.location.clone(),
                    context.path.to_owned(),
                    context.occurrence,
                ));
                Ok(())
            }),
        }
        .unwrap();
        assert_eq!(count, 1);
        if mode == 2 {
            assert_eq!(calls.len(), 1);
            assert_eq!(calls[0].0, original_body);
            assert_ne!(calls[0].0.story().part_name(), block.glossary_part);
            assert_eq!(calls[0].1, "name");
            assert_eq!(calls[0].2, 0);
        }
        let bytes = document.to_bytes().unwrap();
        let reopened = Document::from_bytes(&bytes).unwrap();
        let blocks = reopened.building_blocks().unwrap();
        assert_eq!(blocks.len(), 1);
        assert_eq!(blocks[0].glossary_part, block.glossary_part);
        assert_eq!(blocks[0].ordinal, block.ordinal);
        assert_eq!(blocks[0].block.name, block.block.name);
        assert_eq!(blocks[0].block.category, block.block.category);
        assert_eq!(blocks[0].block.gallery.as_deref(), Some("autoTxt"));
        let rdocx_oxml::document::BodyContent::Paragraph(paragraph) =
            blocks[0].block.body.content[0].as_ref()
        else {
            panic!("actual glossary paragraph");
        };
        assert_eq!(paragraph.accepted_text(), "Glossary {{ missing }}");
        let xml = reopened.package.get_part(&block.glossary_part).unwrap();
        let text = std::str::from_utf8(xml).unwrap();
        assert!(text.contains("Glossary {{ missing }}"));
        assert!(text.contains(r#"<x:kept xmlns:x="urn:f393-glossary" x:value="literal"/>"#));
        assert_eq!(xml, before_glossary);
        assert_eq!(reopened.paragraph(0).unwrap().text(), "Body A&B");

        outputs.push(xml.to_vec());
    }
    assert!(outputs.windows(2).all(|pair| pair[0] == pair[1]));
}

#[cfg(test)]
#[test]
fn replay_actual_namespace_parser_failure_keeps_first_error_and_caller() {
    let mut corresponding = Vec::new();
    for enabled in [false, true] {
        let mut seed = Document::new();
        for text in [
            "{% for row in rows %}",
            "{{ row.value }}",
            "{% endfor %}",
            "untouched sentinel",
        ] {
            seed.add_paragraph(text);
        }
        let admitted_input = seed.to_bytes().unwrap();
        let mut document = Document::from_bytes(&admitted_input)
            .expect("actual ordinary input admission before negative formatter output");
        let before = document.to_bytes().unwrap();
        let parts = document.package.parts.clone();
        let model = document.document.clone();
        let notes = document.footnotes.clone();
        assert!(
            !std::str::from_utf8(document.package.get_part(&document.doc_part_name).unwrap())
                .unwrap()
                .contains("xmlns:q")
        );
        let data = serde_json::json!({"rows":[{"value":"first"},{"value":"second"}]});
        let mut calls = Vec::new();
        let guard = F393ReplayCarrierGuard::begin(enabled);
        let result = document.render_template_with_formatter(&data, &mut |context, formatted| {
            calls.push((
                context.location.clone(),
                context.path.to_owned(),
                context.occurrence,
            ));
            let mut properties = rdocx_oxml::properties::CT_RPr::default();
            // The actual public callback returns Ok with this retained payload.
            // Its ordinary writer emits it and the checked paragraph consumer
            // must reject its actual unbound namespace, rather than fallback.
            properties.revision_xml.push(b"<q:opaque/>".to_vec());
            formatted.run_properties = Some(properties);
            Ok(())
        });
        let observed = guard.finish();
        eprintln!(
            "F393 Q867 enabled={enabled} actual={result:?} observed={observed:?} callbacks={calls:?}"
        );
        let error = result
            .expect_err("ordinary checked parser must reject unbound returned property prefix");
        assert!(
            matches!(&error, Error::Oxml(oxml_core::OxmlError::InvalidValue(message))
            if message == "element XML: InvalidNamespace(\"unbound namespace prefix q\")"),
            "actual first parser error: {error:?}"
        );
        assert_eq!(
            calls.len(),
            1,
            "first callback returned Ok, ordinary namespace/parser refusal prevents second callback"
        );
        assert_eq!(calls[0].1, "row.value");
        assert_eq!(calls[0].2, 0);
        assert_eq!(document.package.parts, parts);
        assert_eq!(document.document, model);
        assert_eq!(document.footnotes, notes);
        assert_eq!(document.to_bytes().unwrap(), before);
        if enabled {
            assert!(!observed.overflow);
            assert_eq!(observed.attempts[..4], [0; 4]);
            assert_eq!(
                observed.completed[4], 2,
                "both actual structural imports completed before checked formatter production refuses"
            );
            assert_eq!(observed.attempts[4], observed.completed[4]);
        } else {
            assert_eq!(observed, F393ReplayCarrierObservation::default());
        }
        corresponding.push((
            format!("{error:?}"),
            calls,
            document.package.parts.clone(),
            document.document.clone(),
        ));
    }
    assert_eq!(
        corresponding[0], corresponding[1],
        "observer disabled/enabled retain exact first Result, original callback and caller state"
    );
}

#[cfg(test)]
#[test]
fn f380_projected_header_factory_keeps_actual_arcs_and_resolved_wires() {
    use crate::StyleBuilder;
    use crate::document::DocumentFragment;
    use crate::field::F380_SUFFIX_OBSERVATIONS;
    use oxml_opc::OpcPackage;
    use oxml_opc::relationship::rel_types;
    use rdocx_oxml::namespace::{R_NS, W_NS};
    use rdocx_oxml::revision::RevisionContent;

    for (mode, mixed) in [
        ("prior", false),
        ("prior", true),
        ("current", true),
        ("nonmain", true),
    ] {
        println!("F380 S-SOME FACTORY {mode} mixed={mixed} BEGIN_SETUP");
        let mut seed = Document::new();
        seed.add_style(StyleBuilder::paragraph("HeaderOnly", "HeaderOnly"))
            .unwrap();
        let mut package =
            OpcPackage::from_reader(std::io::Cursor::new(seed.to_bytes().unwrap())).unwrap();
        let prior = |id: &str| {
            format!(
                r#"<w:sectPr><w:sectPrChange w:id="41" w:author="F380"><w:sectPr><w:headerReference w:type="default" r:id="{id}"/></w:sectPr></w:sectPrChange></w:sectPr>"#
            )
        };
        let selected_section = if mode == "current" {
            r#"<w:sectPr><w:headerReference w:type="default" r:id="rPrior"/><w:headerReference w:type="even" r:id="rAlias"/></w:sectPr>"#.to_owned()
        } else {
            prior("rPrior").replacen(
                "</w:sectPr></w:sectPrChange>",
                r#"<w:headerReference w:type="even" r:id="rAlias"/></w:sectPr></w:sectPrChange>"#,
                1,
            )
        };
        let body = format!(
            r#"<w:p><w:pPr>{selected_section}</w:pPr><w:r><w:t>F380 selected paragraph</w:t></w:r></w:p><w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rActive"/></w:sectPr></w:pPr><w:r><w:t>F380 active old user</w:t></w:r></w:p><w:p><w:pPr>{}</w:pPr><w:r><w:t>F380 unselected prior</w:t></w:r></w:p>{}"#,
            prior("rUnselectedBad"),
            prior("rFinalBad")
        );
        package.set_part("/word/document.xml", format!(r#"<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}"><w:body>{body}</w:body></w:document>"#).into_bytes());
        let stored = if mixed {
            "/word/Header2.XML"
        } else {
            "/word/header2.xml"
        };
        assert!(package.get_part_shared(stored).is_none());
        package.set_part(stored, format!(r#"<w:hdr xmlns:w="{W_NS}"><w:p><w:pPr><w:pStyle w:val="HeaderOnly"/></w:pPr><w:r><w:t>F380 selected H2</w:t></w:r></w:p></w:hdr>"#).into_bytes());
        let active_section = if mode == "nonmain" {
            prior("rPrior")
        } else {
            String::new()
        };
        package.set_part("/word/header1.xml", format!(r#"<w:hdr xmlns:w="{W_NS}" xmlns:r="{R_NS}"><w:p><w:pPr>{active_section}</w:pPr><w:r><w:t>F380 active H1</w:t></w:r></w:p></w:hdr>"#).into_bytes());
        for part in [
            stored,
            "/word/header1.xml",
            "/word/header3.xml",
            "/word/header4.xml",
            "/word/header5.xml",
        ] {
            package.content_types.add_override(
                part,
                "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
            );
        }
        for part in [
            "/word/header3.xml",
            "/word/header4.xml",
            "/word/header5.xml",
        ] {
            package.set_part(
                part,
                format!(r#"<w:hdr xmlns:w="{W_NS}"><w:p></w:hdr>"#).into_bytes(),
            );
        }
        let main = package.get_or_create_part_rels("/word/document.xml");
        main.add_with_id("rActive", rel_types::HEADER, "header1.xml");
        main.add_with_id(
            "rPrior",
            rel_types::HEADER,
            if mode == "nonmain" {
                "header5.xml"
            } else {
                "header2.xml"
            },
        );
        main.add_with_id(
            "rAlias",
            rel_types::HEADER,
            if mode == "nonmain" {
                "HEADER5.XML"
            } else {
                "HEADER2.XML"
            },
        );
        main.add_with_id("rUnselectedBad", rel_types::HEADER, "header4.xml");
        main.add_with_id("rFinalBad", rel_types::HEADER, "header3.xml");
        if mode == "nonmain" {
            package
                .get_or_create_part_rels("/word/header1.xml")
                .add_with_id("rPrior", rel_types::HEADER, "header2.xml");
        }
        let mut cursor = std::io::Cursor::new(Vec::new());
        package.write_to(&mut cursor).unwrap();
        let frozen = cursor.into_inner();
        let zip = zip::ZipArchive::new(std::io::Cursor::new(&frozen)).unwrap();
        let members = zip
            .file_names()
            .map(|name| name.map(|name| name.into_owned()))
            .collect::<std::result::Result<Vec<String>, _>>()
            .expect("every actual ZIP member name must decode");
        assert!(
            members
                .iter()
                .any(|name| name == stored.trim_start_matches('/'))
        );
        assert_eq!(
            members
                .iter()
                .filter(|member| member.eq_ignore_ascii_case("word/header2.xml"))
                .count(),
            1
        );
        let document = Document::from_bytes(&frozen).expect(
            "ordinary package must admit the prepared prior shape before Source qualification",
        );
        if mode != "current" {
            let rdocx_oxml::document::BodyContent::Paragraph(paragraph) =
                document.document.body.content[0].as_ref()
            else {
                panic!("actual paragraph required");
            };
            let change = paragraph
                .properties
                .as_ref()
                .unwrap()
                .sect_pr
                .as_ref()
                .unwrap()
                .change
                .as_ref()
                .expect("genuine admitted typed section change");
            assert!(
                matches!(change.content(), RevisionContent::PriorSectionProperties(properties) if properties.header_refs.len() == 2)
            );
        }
        let data = Value::Null;
        let records = document.template_word_record_inputs();
        let mut current_paragraphs = Vec::new();
        crate::document::visit_body_paragraphs(
            &document.document.body.content,
            false,
            &mut |paragraph| {
                current_paragraphs.push(paragraph);
            },
        );
        for note in &document.footnotes.footnotes {
            for paragraph in &note.paragraphs {
                crate::document::visit_paragraph(paragraph, false, &mut |paragraph| {
                    current_paragraphs.push(paragraph);
                });
            }
        }
        if let Some(glossary) = &document.glossary {
            for part in &glossary.doc_parts {
                crate::document::visit_body_paragraphs(
                    &part.body.content,
                    false,
                    &mut |paragraph| {
                        current_paragraphs.push(paragraph);
                    },
                );
            }
        }
        if let Some(comments) = &document.comments {
            for comment in &comments.comments {
                current_paragraphs.extend(comment.paragraphs.iter());
            }
        }
        let mut current_bodies = vec![&document.document.body];
        let mut current_word_sources = Vec::new();
        if let Some(glossary) = &document.glossary {
            current_word_sources.push(glossary.retained_xml());
            for part in &glossary.doc_parts {
                current_bodies.push(&part.body);
                current_word_sources.push(part.retained_xml());
            }
        }
        if let Some(comments) = &document.comments {
            current_word_sources.extend(comments.extra_xml.iter().map(|(_, raw)| raw.as_slice()));
            for comment in &comments.comments {
                current_word_sources
                    .extend(comment.extra_xml.iter().map(|(_, raw)| raw.as_slice()));
            }
        }
        current_word_sources.extend(records.records());
        let operation =
            rdocx_oxml::document::ScopedWordOperation::with_template_word_inputs_with_body_work(
                document
                    .package
                    .parts
                    .iter()
                    .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
                    .collect(),
                current_paragraphs,
                current_bodies,
                Vec::new(),
                Vec::new(),
                current_word_sources,
                rdocx_oxml::document::TemplateBodyInput {
                    data: &data,
                    work: document.validated_template_body_work().unwrap(),
                },
            )
            .unwrap();
        let (mut working, mut lineage) = TemplateWordLineage::clone_for_staging(&document);
        lineage.records = Some(&records);
        let sources = crate::document::TemplateMainSources::default();
        let mut evaluation = TemplateEvaluation {
            data: &data,
            operation,
            lineage,
            sources,
            versioned: true,
            occurrence: 0,
            callback_locations: None,
            identity_state: None,
            note_routing: None,
            formatter: None,
        };
        let originals = working
            .template_programs_scoped(
                &mut evaluation.operation,
                &evaluation.lineage,
                &mut evaluation.sources,
            )
            .unwrap();
        working
            .prepare_staged_template_package(
                &mut evaluation.operation,
                &mut evaluation.lineage,
                &mut evaluation.sources,
            )
            .unwrap();
        let mut programs = working
            .template_programs_scoped(
                &mut evaluation.operation,
                &evaluation.lineage,
                &mut evaluation.sources,
            )
            .unwrap();
        assert_eq!(
            originals.len(),
            programs.len(),
            "actual normalized root correspondence"
        );
        for (original, current) in originals.iter().zip(&mut programs) {
            retain_original_template_locations(original, current).unwrap();
        }
        let program = programs
            .iter()
            .find(|program| {
                if mode == "nonmain" {
                    program.part.eq_ignore_ascii_case("/word/header1.xml")
                } else {
                    program.story.kind() == crate::StoryKind::Body
                }
            })
            .expect("actual existing program source");
        let item = program.items.first().expect("actual selected item");
        let selected = program
            .content
            .select(
                &mut evaluation.operation,
                item.range.start - program.ranges[0].start
                    ..item.range.end - program.ranges[0].start,
            )
            .unwrap()
            .expect("actual program Source");
        let selected = evaluation
            .operation
            .close_source_namespaces(selected, &item.scope)
            .unwrap();
        let input_arc = Arc::clone(
            working
                .package
                .get_part_shared("/word/header2.xml")
                .unwrap(),
        );
        if mode != "current" {
            assert!(
                Arc::ptr_eq(
                    &input_arc,
                    document.package.get_part_shared(stored).unwrap()
                ),
                "projection ingress uses the actual preserved prepared candidate Arc"
            );
        }
        F380_SUFFIX_OBSERVATIONS
            .with(|cell| assert!(cell.borrow_mut().replace(Vec::new()).is_none()));
        let (fragment, input) = DocumentFragment::from_part_source(
            &mut working,
            &program.part,
            selected,
            &mut evaluation,
            None,
        )
        .expect("actual Some factory admission");
        assert!(!fragment.contains_section_properties());
        let target_arc = Arc::clone(
            working
                .package
                .get_part_shared("/word/header2.xml")
                .unwrap(),
        );
        if mode != "current" {
            assert!(
                Arc::ptr_eq(&target_arc, &input_arc),
                "the newly selected cold dependency keeps its actual frozen Arc through factory preparation/projection"
            );
        }

        let observation = F380_SUFFIX_OBSERVATIONS.with(|cell| cell.borrow_mut().take().unwrap());
        assert_eq!(observation.len(), 1);
        let work = &observation[0];
        assert_eq!(work.phase, "factory");
        assert!(
            work.factory_body_bytes > 0
                && work.relationship_scan_bytes > 0
                && work.factory_id_bytes > 0
        );
        assert!(
            work.factory_completed
                .iter()
                .any(|part| part.eq_ignore_ascii_case("/word/header2.xml"))
        );
        for excluded in [
            "/word/header3.xml",
            "/word/header4.xml",
            "/word/header5.xml",
        ] {
            assert!(
                !work
                    .factory_acquisitions
                    .iter()
                    .any(|part| part.eq_ignore_ascii_case(excluded)),
                "unselected/final/old nonmain-ID targets are not newly acquired"
            );
        }
        let wire = input
            .related
            .get("/word/header2.xml")
            .expect("actual resolved-spelling wire entry");
        if mode != "nonmain" {
            assert!(Arc::ptr_eq(
                wire,
                input
                    .related
                    .get("/word/HEADER2.XML")
                    .expect("second actual resolved alias wire entry")
            ));
        }
        assert_eq!(wire.as_bytes(), target_arc.as_slice());
        assert!(
            evaluation
                .sources
                .related_source("/word/HEADER2.XML", &target_arc)
                .is_some()
        );
        if mode == "prior" {
            assert_eq!(
                work.original_source_names
                    .iter()
                    .filter(|part| part.eq_ignore_ascii_case(stored))
                    .map(String::as_str)
                    .collect::<Vec<_>>(),
                [stored],
                "cold alias acquisition mints with the actual frozen stored key exactly once"
            );
        }
        let parsed = evaluation
            .operation
            .source_document(&input.main)
            .expect("real scoped main reader consumes projected factory output");
        let rdocx_oxml::document::BodyContent::Paragraph(p) = parsed.body.content[0].as_ref()
        else {
            panic!("projected paragraph required");
        };
        let section = p.properties.as_ref().unwrap().sect_pr.as_ref().unwrap();
        let refs = if let Some(change) = &section.change {
            let RevisionContent::PriorSectionProperties(properties) = change.content() else {
                panic!("typed prior result required");
            };
            &properties.header_refs
        } else {
            &section.header_refs
        };
        assert!(!refs.is_empty());
        if mode == "nonmain" {
            assert_ne!(
                refs[0].rel_id, "rPrior",
                "real projection remaps the conflicting nonmain source ID"
            );
        } else {
            assert_eq!(refs[0].rel_id, "rPrior");
        }
        let foreign = Arc::new(target_arc.as_ref().clone());
        assert!(!Arc::ptr_eq(&foreign, &target_arc));
        for alias in ["/word/header2.xml", "/word/HEADER2.XML"] {
            assert!(
                evaluation
                    .lineage
                    .original_part_source(&mut evaluation.operation, alias, &foreign)
                    .unwrap()
                    .is_none()
            );
            assert!(evaluation.sources.related_source(alias, &foreign).is_none());
        }
        for wrong_identity in ["/word/header1.xml", "/word/never-an-original.xml"] {
            assert!(
                evaluation
                    .lineage
                    .original_part_source(
                        &mut evaluation.operation,
                        wrong_identity,
                        document.package.get_part_shared(stored).unwrap()
                    )
                    .unwrap()
                    .is_none(),
                "a genuine frozen Arc cannot acquire Source under an unrelated identity"
            );
        }
        {
            let mut writer = crate::document::TemplateMainWriter {
                operation: &mut evaluation.operation,
                lineage: &evaluation.lineage,
                sources: &mut evaluation.sources,
            };
            assert!(
                writer
                    .take_related_source("/word/HEADER2.XML", &foreign)
                    .unwrap()
                    .is_none()
            );
        }
        assert!(
            evaluation
                .sources
                .related_source("/word/header2.xml", &target_arc)
                .is_none(),
            "mismatching current Arc invalidates the old cache entry"
        );
        println!(
            "F380 S-SOME FACTORY {mode} mixed={mixed} actual_scoped_main_read=true actual_wire=true foreign_equal_arc_refused=true work={work:?}"
        );
        drop(evaluation);
    }
}

#[cfg(test)]
#[test]
fn f380_empty_suffix_copy_feeds_later_same_operation_factory() {
    use crate::StyleBuilder;
    use crate::document::TemplateFragmentSelection;
    use crate::field::{F378_IMPORT_OBSERVATIONS, F380_SUFFIX_OBSERVATIONS};
    use oxml_opc::{OpcPackage, relationship::rel_types};
    use rdocx_oxml::namespace::{R_NS, W_NS};
    fn values(xml: &[u8], tag: &[u8], namespace: &str, attribute: &[u8]) -> Vec<String> {
        use quick_xml::{
            XmlVersion,
            name::{Namespace, ResolveResult},
            reader::NsReader,
        };
        let mut reader = NsReader::from_reader(xml);
        let mut buffer = Vec::new();
        let mut output = Vec::new();
        loop {
            match reader.read_event_into(&mut buffer).unwrap() {
                Event::Start(node) | Event::Empty(node)
                    if node.local_name().as_ref() == tag
                        && matches!(reader.resolver().resolve_element(node.name()).0, ResolveResult::Bound(Namespace(uri)) if uri == W_NS.as_bytes()) =>
                {
                    for value in node.attributes() {
                        let value = value.unwrap();
                        if value.key.local_name().as_ref() == attribute
                            && matches!(reader.resolver().resolve_attribute(value.key).0, ResolveResult::Bound(Namespace(uri)) if uri == namespace.as_bytes())
                        {
                            output.push(
                                value
                                    .decoded_and_normalized_value(
                                        XmlVersion::Implicit1_0,
                                        reader.decoder(),
                                    )
                                    .unwrap()
                                    .into_owned(),
                            );
                        }
                    }
                }
                Event::Eof => break,
                _ => {}
            }
            buffer.clear();
        }
        output
    }
    let mut seed = Document::new();
    seed.add_style(StyleBuilder::paragraph("HeaderOnly", "HeaderOnly"))
        .unwrap();
    let mut package =
        OpcPackage::from_reader(std::io::Cursor::new(seed.to_bytes().unwrap())).unwrap();
    let prior = |revision: u32, id: &str| {
        format!(
            r#"<w:sectPr><w:sectPrChange w:id="{revision}" w:author="F380"><w:sectPr><w:headerReference w:type="default" r:id="{id}"/></w:sectPr></w:sectPrChange></w:sectPr>"#
        )
    };
    package.set_part("/word/document.xml", format!(r#"<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}"><w:body><w:p><w:pPr><w:pStyle w:val="HeaderOnly"/>{}</w:pPr><w:bookmarkStart w:id="17" w:name="BodyMark"/><w:r><w:t>F380 first selected paragraph</w:t></w:r><w:bookmarkEnd w:id="17"/></w:p><w:p><w:pPr>{}</w:pPr><w:r><w:t>F380 second selected paragraph</w:t></w:r></w:p><w:p><w:pPr>{}</w:pPr><w:r><w:t>F380 retained old prior user</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#, prior(41,"rSelected"), prior(42,"rSelected"), prior(43,"rOld")).into_bytes());
    let original_header = format!(r#"<w:hdr xmlns:w="{W_NS}"><w:p><w:pPr><w:pStyle w:val="HeaderOnly"/></w:pPr><w:bookmarkStart w:id="31" w:name="H"/><w:fldSimple w:instr=" REF H "><w:r><w:t>F380 own H cache</w:t></w:r></w:fldSimple><w:fldSimple w:instr=" REF BodyMark "><w:r><w:t>F380 body cache</w:t></w:r></w:fldSimple><w:bookmarkEnd w:id="31"/></w:p></w:hdr>"#).into_bytes();
    package.set_part("/word/header1.xml", original_header.clone());
    package.content_types.add_override(
        "/word/header1.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
    );
    package
        .get_or_create_part_rels("/word/document.xml")
        .add_with_id("rSelected", rel_types::HEADER, "header1.xml");
    package
        .get_or_create_part_rels("/word/document.xml")
        .add_with_id("rOld", rel_types::HEADER, "HEADER1.XML");
    let mut cursor = std::io::Cursor::new(Vec::new());
    package.write_to(&mut cursor).unwrap();
    let input = cursor.into_inner();
    let document = Document::from_bytes(&input).unwrap();
    assert!(
        document.package.parts.values().all(|bytes| !bytes
            .windows(b"MailMerge".len())
            .any(|window| window == b"MailMerge")),
        "literal allocator prerequisites precede actual operation"
    );
    assert!(
        document
            .package
            .get_part_shared("/word/header1-merge-1.xml")
            .is_none()
    );
    assert!(
        document
            .package
            .get_part_shared("/word/HEADER1-MERGE-1-merge-1.XML")
            .is_none()
    );
    let records = document.template_word_record_inputs();
    let data = Value::Null;
    let mut current_paragraphs = Vec::new();
    crate::document::visit_body_paragraphs(
        &document.document.body.content,
        false,
        &mut |paragraph| {
            current_paragraphs.push(paragraph);
        },
    );
    for note in &document.footnotes.footnotes {
        for paragraph in &note.paragraphs {
            crate::document::visit_paragraph(paragraph, false, &mut |paragraph| {
                current_paragraphs.push(paragraph);
            });
        }
    }
    if let Some(glossary) = &document.glossary {
        for part in &glossary.doc_parts {
            crate::document::visit_body_paragraphs(&part.body.content, false, &mut |paragraph| {
                current_paragraphs.push(paragraph);
            });
        }
    }
    if let Some(comments) = &document.comments {
        for comment in &comments.comments {
            current_paragraphs.extend(comment.paragraphs.iter());
        }
    }
    let mut current_bodies = vec![&document.document.body];
    let mut current_word_sources = Vec::new();
    if let Some(glossary) = &document.glossary {
        current_word_sources.push(glossary.retained_xml());
        for part in &glossary.doc_parts {
            current_bodies.push(&part.body);
            current_word_sources.push(part.retained_xml());
        }
    }
    if let Some(comments) = &document.comments {
        current_word_sources.extend(comments.extra_xml.iter().map(|(_, raw)| raw.as_slice()));
        for comment in &comments.comments {
            current_word_sources.extend(comment.extra_xml.iter().map(|(_, raw)| raw.as_slice()));
        }
    }
    current_word_sources.extend(records.records());
    let operation =
        rdocx_oxml::document::ScopedWordOperation::with_template_word_inputs_with_body_work(
            document
                .package
                .parts
                .iter()
                .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
                .collect(),
            current_paragraphs,
            current_bodies,
            Vec::new(),
            Vec::new(),
            current_word_sources,
            rdocx_oxml::document::TemplateBodyInput {
                data: &data,
                work: document.validated_template_body_work().unwrap(),
            },
        )
        .unwrap();
    let (mut working, mut lineage) = TemplateWordLineage::clone_for_staging(&document);
    lineage.records = Some(&records);
    let mut evaluation = TemplateEvaluation {
        data: &data,
        operation,
        lineage,
        sources: Default::default(),
        versioned: true,
        occurrence: 0,
        callback_locations: None,
        identity_state: None,
        note_routing: None,
        formatter: None,
    };
    let originals = working
        .template_programs_scoped(
            &mut evaluation.operation,
            &evaluation.lineage,
            &mut evaluation.sources,
        )
        .unwrap();
    working
        .prepare_staged_template_package(
            &mut evaluation.operation,
            &mut evaluation.lineage,
            &mut evaluation.sources,
        )
        .unwrap();
    let mut programs = working
        .template_programs_scoped(
            &mut evaluation.operation,
            &evaluation.lineage,
            &mut evaluation.sources,
        )
        .unwrap();
    assert_eq!(
        originals.len(),
        programs.len(),
        "actual normalized root correspondence"
    );
    for (original, current) in originals.iter().zip(&mut programs) {
        retain_original_template_locations(original, current).unwrap();
    }
    let mut copied_frame = None;
    for pass in 0..3 {
        println!("F380 S-SOME SAME_OPERATION pass={pass} BEGIN_ACTUAL_PRODUCER");
        if pass == 2 {
            working
                .set_style(StyleBuilder::paragraph("HeaderOnly", "HeaderOnly").bold(true))
                .unwrap();
            assert_eq!(
                working
                    .styles
                    .get_by_id("HeaderOnly")
                    .unwrap()
                    .rpr
                    .as_ref()
                    .unwrap()
                    .bold,
                Some(true)
            );
            assert!(working.styles.get_by_id("HeaderOnlyMerge1").is_none());
            // Change only the OPC target's lexical case. Its physical target
            // and actual produced Arc remain the same, with no cache injection.
            let relationships = working
                .package
                .get_or_create_part_rels("/word/document.xml");
            for relation in &mut relationships.items {
                if relation.rel_type == rel_types::HEADER
                    && relation.target.eq_ignore_ascii_case("header1-merge-1.xml")
                {
                    relation.target = "HEADER1-MERGE-1.XML".into();
                }
            }
            let current = working
                .package
                .get_part_shared("/word/HEADER1-MERGE-1.XML")
                .unwrap();
            assert!(Arc::ptr_eq(current, copied_frame.as_ref().unwrap()));
            assert!(
                evaluation
                    .sources
                    .related_source("/word/HEADER1-MERGE-1.XML", current)
                    .is_some()
            );
            assert!(
                evaluation
                    .lineage
                    .original_part_source(
                        &mut evaluation.operation,
                        "/word/HEADER1-MERGE-1.XML",
                        current
                    )
                    .unwrap()
                    .is_none(),
                "fresh producer cannot masquerade as an original frozen part"
            );
        }
        if pass > 0 {
            programs = working
                .template_programs_scoped(
                    &mut evaluation.operation,
                    &evaluation.lineage,
                    &mut evaluation.sources,
                )
                .unwrap();
        }
        let body = programs
            .iter()
            .find(|program| program.story.kind() == crate::StoryKind::Body)
            .unwrap();
        let first = usize::from(pass == 2);
        let count = if pass == 2 { 1 } else { 2 };
        let selected_start = body.items[first].range.start - body.ranges[0].start;
        let selected_end = body.items[first + count - 1].range.end - body.ranges[0].start;
        let selected = body
            .content
            .select(&mut evaluation.operation, selected_start..selected_end)
            .unwrap()
            .unwrap();
        let selected = evaluation
            .operation
            .close_source_namespaces(selected, &body.items[first].scope)
            .unwrap();
        F378_IMPORT_OBSERVATIONS
            .with(|cell| assert!(cell.borrow_mut().replace(Vec::new()).is_none()));
        F380_SUFFIX_OBSERVATIONS
            .with(|cell| assert!(cell.borrow_mut().replace(Vec::new()).is_none()));
        let mut allocations = Vec::new();
        let mut pending_drawings = HashSet::new();
        let prior_current_bytes: Option<Vec<u8>> =
            copied_frame.as_ref().map(|frame| frame.as_slice().to_vec());
        let result = working.template_import_repeated_blocks(
            body,
            TemplateFragmentSelection::Source(Box::new(selected)),
            pass == 0,
            &mut allocations,
            &mut pending_drawings,
            &mut evaluation,
            None,
            None,
            None,
        );
        let observations = F378_IMPORT_OBSERVATIONS.with(|cell| cell.borrow_mut().take().unwrap());
        let phase_work = F380_SUFFIX_OBSERVATIONS.with(|cell| cell.borrow_mut().take().unwrap());
        println!(
            "F380 S-SOME SAME_OPERATION pass={pass} actual_result={} phase_work={phase_work:?}",
            result
                .as_ref()
                .map(|program| program.items.len())
                .map_err(|error| format!("{error:?}"))
                .map_or_else(|error| error, |count| count.to_string())
        );
        let imported =
            result.expect("genuine first/fresh/current import must succeed before source credit");
        assert_eq!(imported.items.len(), count);
        assert!(imported.content.is_scoped());
        assert_eq!(observations.len(), 1);
        assert!(observations[0].missing_original_header_sources.is_empty());
        assert_eq!(
            observations[0]
                .owners
                .iter()
                .filter(|owner| owner.story.kind() == crate::StoryKind::Header)
                .count(),
            1
        );
        assert!(
            observations[0]
                .owners
                .iter()
                .filter(|owner| owner.story.kind() == crate::StoryKind::Header)
                .all(|owner| owner.source_parent.is_some())
        );
        let producer = phase_work
            .iter()
            .find(|work| work.phase == "producer")
            .unwrap();
        let suffix = phase_work
            .iter()
            .find(|work| work.phase == "suffix")
            .unwrap();
        let factory = phase_work
            .iter()
            .find(|work| work.phase == "factory")
            .unwrap();
        assert_eq!(producer.source_attempts, producer.source_completed);
        assert_eq!(suffix.source_attempts, suffix.source_completed);
        if pass < 2 {
            assert_eq!(suffix.companion_publications, 0);
            assert_eq!(suffix.source_attempts, [0; 5]);
        }
        if pass == 0 {
            assert_eq!(factory.source_attempts, [0, 0, 0, 1, 0]);
            assert_eq!(factory.source_completed, [0, 0, 0, 1, 0]);
            assert_eq!(producer.producer_completions, 0);
            assert_eq!(producer.producer_cache_hits, 1);
            assert_eq!(producer.producer_batches, 0);
            assert_eq!(
                producer.source_attempts,
                [0, 0, 0, 0, 0],
                "unchanged raw copy registers its actual new Arc in factory and hits the producer cache without Source compose/repeat/finish/read"
            );
            assert_eq!(observations[0].scoped_header_publications, 0);
        }
        if pass == 1 {
            assert_eq!(producer.producer_completions, 1);
            assert_eq!(producer.producer_cache_hits, 0);
            assert_eq!(producer.source_attempts[3], 1);
            assert_eq!(producer.source_attempts[4], 0);
            assert_eq!(observations[0].scoped_header_publications, 0);
            assert!(producer.producer_batches > 0);
            assert!(
                producer.source_attempts[0] > 0
                    && producer.source_attempts[1] > 0
                    && producer.source_attempts[2] > 0
            );
            let current = Arc::clone(
                working
                    .package
                    .get_part_shared("/word/header1-merge-1.xml")
                    .expect("actual first fresh part from the occupied original stem"),
            );
            assert_ne!(current.as_slice(), original_header);
            assert!(
                evaluation
                    .sources
                    .related_source("/word/header1-merge-1.xml", &current)
                    .is_some()
            );
            assert_eq!(
                values(&current, b"bookmarkStart", W_NS, b"name"),
                ["MailMerge2"]
            );
            assert_eq!(
                values(&current, b"fldSimple", W_NS, b"instr")
                    .iter()
                    .map(|text| text.split_whitespace().collect::<Vec<_>>())
                    .collect::<Vec<_>>(),
                [vec!["REF", "MailMerge2"], vec!["REF", "MailMerge1"]]
            );
            copied_frame = Some(current);
        }
        if pass == 2 {
            assert!(
                factory
                    .factory_completed
                    .iter()
                    .any(|part| part == "/word/HEADER1-MERGE-1.XML")
            );
            assert!(
                !factory
                    .original_source_names
                    .iter()
                    .any(|part| part.eq_ignore_ascii_case("/word/header1-merge-1.xml"))
            );
            assert_eq!(factory.source_attempts, [0, 0, 0, 1, 0]);
            assert_eq!(factory.source_completed, [0, 0, 0, 1, 0]);
            assert_eq!(
                factory.source_input_bytes[3],
                copied_frame.as_ref().unwrap().len()
            );
            assert_eq!(producer.producer_cache_hits, 1);
            assert_eq!(producer.producer_completions, 0);
            assert_eq!(producer.producer_batches, 0);
            assert_eq!(producer.source_attempts, [0, 0, 0, 0, 0]);
            assert_eq!(
                observations[0].initial_leaf_reuses,
                [(
                    "/word/HEADER1-MERGE-1.XML".to_owned(),
                    "/word/header1-merge-1.xml".to_owned()
                )]
            );
            assert!(observations[0].late_owner_updates.is_empty());
            assert_eq!(observations[0].scoped_header_publications, 0);
            assert_eq!(suffix.fresh_owners, 1);
            assert_eq!(suffix.companion_publications, 1);
            assert_eq!(
                values(
                    working
                        .package
                        .get_part("/word/HEADER1-MERGE-1-merge-1.XML")
                        .unwrap(),
                    b"bookmarkStart",
                    W_NS,
                    b"name"
                ),
                ["MailMerge3"]
            );
            assert_eq!(
                values(
                    working
                        .package
                        .get_part("/word/HEADER1-MERGE-1-merge-1.XML")
                        .unwrap(),
                    b"fldSimple",
                    W_NS,
                    b"instr"
                )
                .iter()
                .map(|text| text.split_whitespace().collect::<Vec<_>>())
                .collect::<Vec<_>>(),
                [vec!["REF", "MailMerge3"], vec!["REF", "MailMerge1"]]
            );
            assert_eq!(
                values(
                    working
                        .package
                        .get_part("/word/HEADER1-MERGE-1-merge-1.XML")
                        .unwrap(),
                    b"pStyle",
                    W_NS,
                    b"val"
                ),
                ["HeaderOnlyMerge1"]
            );
            let held = copied_frame.as_ref().unwrap();
            let before_bytes = prior_current_bytes.as_deref().unwrap();
            let replacement = working
                .package
                .get_part_shared("/word/header1-merge-1.xml")
                .unwrap();
            assert!(Arc::ptr_eq(replacement, held));
            assert_eq!(held.as_slice(), before_bytes);
            assert_eq!(replacement.as_slice(), before_bytes);
            let current_source = evaluation
                .sources
                .related_source("/word/header1-merge-1.xml", replacement)
                .expect(
                    "actual factory/producer cache retained this held Arc with its current Source",
                );
            assert_eq!(current_source.as_bytes(), replacement.as_slice());
            assert_eq!(
                values(replacement, b"bookmarkStart", W_NS, b"name"),
                ["MailMerge2"]
            );
            assert_eq!(
                values(replacement, b"fldSimple", W_NS, b"instr")
                    .iter()
                    .map(|text| text.split_whitespace().collect::<Vec<_>>())
                    .collect::<Vec<_>>(),
                [vec!["REF", "MailMerge2"], vec!["REF", "MailMerge1"]]
            );
            assert_eq!(values(replacement, b"pStyle", W_NS, b"val"), ["HeaderOnly"]);
        }
        let begin = imported.items[0].range.start - imported.ranges[0].start;
        let end = imported.items[count - 1].range.end - imported.ranges[0].start;
        let middle = imported
            .content
            .select(&mut evaluation.operation, begin..end)
            .unwrap()
            .unwrap();
        let middle = evaluation
            .operation
            .close_source_namespaces(middle, &imported.items[0].scope)
            .unwrap();
        let fresh =
            canonical_root_base(&mut working, body, &pending_drawings, &mut evaluation).unwrap();
        let begin = fresh.items[first].range.start - fresh.ranges[0].start;
        let end = fresh.items[first + count - 1].range.end - fresh.ranges[0].start;
        let fresh_len = fresh.content.bytes().unwrap().len();
        let (root, prefix) = fresh.content.scoped_piece(0..begin).unwrap().unwrap();
        let (_, suffix) = fresh.content.scoped_piece(end..fresh_len).unwrap().unwrap();
        let produced = evaluation
            .operation
            .compose_sources(&[
                (Some(root), prefix, &[]),
                (Some(&middle), 0..middle.as_bytes().len(), &[]),
                (Some(root), suffix, &[]),
            ])
            .unwrap();
        working
            .template_publish_program_source(
                &fresh,
                produced,
                &mut evaluation.operation,
                &evaluation.lineage,
                &mut evaluation.sources,
                None,
                None,
            )
            .unwrap();
        assert_eq!(
            working.package.get_part("/word/header1.xml").unwrap(),
            original_header
        );
        if pass == 2 {
            let ids = values(
                working.package.get_part("/word/document.xml").unwrap(),
                b"headerReference",
                R_NS,
                b"id",
            );
            let targets = ids
                .iter()
                .map(|id| {
                    let relation = working
                        .package
                        .get_part_rels("/word/document.xml")
                        .unwrap()
                        .get_by_id(id)
                        .unwrap();
                    OpcPackage::resolve_rel_target("/word/document.xml", &relation.target)
                        .to_ascii_lowercase()
                })
                .collect::<Vec<_>>();
            assert_eq!(
                targets,
                [
                    "/word/header1-merge-1.xml",
                    "/word/header1-merge-1-merge-1.xml",
                    "/word/header1.xml"
                ]
            );
        }
    }
    let prepared = working.prepare_and_reopen_staged().unwrap();
    drop(evaluation);
    let mut final_document = prepared;
    let saved = final_document.to_bytes().unwrap();
    let reopened = Document::from_bytes(&saved).unwrap();
    assert_eq!(
        reopened.package.get_part("/word/header1.xml").unwrap(),
        original_header
    );
    assert_eq!(
        values(
            reopened
                .package
                .get_part("/word/HEADER1-MERGE-1-merge-1.XML")
                .unwrap(),
            b"bookmarkStart",
            W_NS,
            b"name"
        ),
        ["MailMerge3"]
    );
    println!(
        "F380 S-SOME SAME_OPERATION completed=3 real_empty_S_producer=true later_factory_current_Arc=true saved_reopened=true"
    );
    // Independent all-empty raw-copy counterpart. Its real own relationship
    // prevents leaf reuse, while no identity/reference/style value changes.
    let mut empty_seed = Document::new();
    empty_seed
        .add_style(StyleBuilder::paragraph("HeaderOnly", "HeaderOnly"))
        .unwrap();
    let mut empty_package =
        OpcPackage::from_reader(std::io::Cursor::new(empty_seed.to_bytes().unwrap())).unwrap();
    empty_package.set_part("/word/document.xml", format!(r#"<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}"><w:body><w:p><w:pPr><w:pStyle w:val="HeaderOnly"/>{}</w:pPr><w:r><w:t>F380 empty-recipe selected</w:t></w:r></w:p><w:p><w:r><w:t>F380 empty-recipe retained</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#, prior(51,"rHeader")).into_bytes());
    let empty_header = format!(r#"<w:hdr xmlns:w="{W_NS}" xmlns:r="{R_NS}"><w:p><w:pPr><w:pStyle w:val="HeaderOnly"/></w:pPr><w:hyperlink r:id="rKeep"><w:r><w:t>F380 same raw copy</w:t></w:r></w:hyperlink></w:p></w:hdr>"#).into_bytes();
    empty_package.set_part("/word/header1.xml", empty_header.clone());
    empty_package.set_part(
        "/word/f380-target.xml",
        b"<target custody='F380'/>".to_vec(),
    );
    empty_package.content_types.add_override(
        "/word/header1.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
    );
    empty_package
        .content_types
        .add_override("/word/f380-target.xml", "application/xml");
    empty_package
        .get_or_create_part_rels("/word/document.xml")
        .add_with_id("rHeader", rel_types::HEADER, "header1.xml");
    empty_package
        .get_or_create_part_rels("/word/header1.xml")
        .add_with_id("rKeep", rel_types::HYPERLINK, "f380-target.xml");
    let mut empty_bytes = std::io::Cursor::new(Vec::new());
    empty_package.write_to(&mut empty_bytes).unwrap();
    let mut empty_document = Document::from_bytes(&empty_bytes.into_inner()).unwrap();
    assert!(
        empty_document
            .package
            .get_part_shared("/word/header1-merge-1.xml")
            .is_none()
    );
    F380_SUFFIX_OBSERVATIONS.with(|cell| assert!(cell.borrow_mut().replace(Vec::new()).is_none()));
    let result = f378_publish_repeated_selected_story_fixture(&mut empty_document, true, None);
    let phases = F380_SUFFIX_OBSERVATIONS.with(|cell| cell.borrow_mut().take().unwrap());
    println!("F380 S-SOME ALL_EMPTY_RECIPE actual_result={result:?} phases={phases:?}");
    result.expect("real all-empty copied producer must succeed before registration credit");
    let producer = phases.iter().find(|work| work.phase == "producer").unwrap();
    let suffix = phases.iter().find(|work| work.phase == "suffix").unwrap();
    assert_eq!(producer.producer_completions, 1);
    assert_eq!(producer.producer_batches, 0);
    assert_eq!(
        producer.source_attempts,
        [0, 0, 0, 1, 0],
        "only actual cache registration, without Source compose/repeat/finish/read"
    );
    assert_eq!(producer.source_attempts, producer.source_completed);
    assert_eq!(suffix.companion_publications, 0);
    assert_eq!(suffix.source_attempts, [0; 5]);
    assert_eq!(
        empty_document
            .package
            .get_part("/word/header1.xml")
            .unwrap(),
        empty_header
    );
    assert_eq!(
        empty_document
            .package
            .get_part("/word/header1-merge-1.xml")
            .unwrap(),
        empty_header
    );
    let relation = empty_document
        .package
        .get_part_rels("/word/header1-merge-1.xml")
        .unwrap()
        .get_by_id("rKeep")
        .unwrap();
    assert_eq!(relation.rel_type, rel_types::HYPERLINK);
    assert_eq!(
        OpcPackage::resolve_rel_target("/word/header1-merge-1.xml", &relation.target),
        "/word/f380-target.xml"
    );
    assert_eq!(
        empty_document
            .package
            .get_part("/word/f380-target.xml")
            .unwrap(),
        b"<target custody='F380'/>"
    );

    // An actual late P header publisher registers the current Arc before the
    // producer guard. A header-only comment dependency supplies that delta.
    let mut cache_seed = Document::new();
    let mut cache_package =
        OpcPackage::from_reader(std::io::Cursor::new(cache_seed.to_bytes().unwrap())).unwrap();
    cache_package.set_part("/word/document.xml", format!(r#"<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}"><w:body><w:p><w:pPr>{}</w:pPr><w:r><w:t>F380 cache selected</w:t></w:r></w:p><w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rOld"/></w:sectPr></w:pPr><w:r><w:t>F380 cache retained old user</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#, prior(61,"rSelected")).into_bytes());
    let cache_header = format!(r#"<w:hdr xmlns:w="{W_NS}"><w:p><w:commentRangeStart w:id="0"/><w:r><w:t>F380 cache selected comment</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p></w:hdr>"#).into_bytes();
    cache_package.set_part("/word/header1.xml", cache_header.clone());
    cache_package.set_part("/word/comments.xml", format!(r#"<w:comments xmlns:w="{W_NS}"><w:comment w:id="0" w:author="F380"><w:p><w:r><w:t>F380 cache comment definition</w:t></w:r></w:p></w:comment></w:comments>"#).into_bytes());
    cache_package.content_types.add_override(
        "/word/header1.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
    );
    cache_package.content_types.add_override(
        "/word/comments.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
    );
    let main_rels = cache_package.get_or_create_part_rels("/word/document.xml");
    main_rels.add_with_id("rSelected", rel_types::HEADER, "header1.xml");
    main_rels.add_with_id("rOld", rel_types::HEADER, "header1.xml");
    main_rels.add_with_id("rComments", rel_types::COMMENTS, "comments.xml");
    assert!(cache_package.get_part_rels("/word/header1.xml").is_none());
    let mut cache_wire = std::io::Cursor::new(Vec::new());
    cache_package.write_to(&mut cache_wire).unwrap();
    let mut cache_document = Document::from_bytes(&cache_wire.into_inner()).unwrap();
    assert_eq!(cache_document.comments.as_ref().unwrap().comments.len(), 1);
    assert_eq!(cache_document.comments.as_ref().unwrap().comments[0].id, 0);
    assert!(
        cache_document
            .package
            .get_part_shared("/word/header1-merge-1.xml")
            .is_none()
    );
    F378_IMPORT_OBSERVATIONS.with(|cell| assert!(cell.borrow_mut().replace(Vec::new()).is_none()));
    F380_SUFFIX_OBSERVATIONS.with(|cell| assert!(cell.borrow_mut().replace(Vec::new()).is_none()));
    let result = f378_publish_repeated_selected_story_fixture(&mut cache_document, true, None);
    let imports = F378_IMPORT_OBSERVATIONS.with(|cell| cell.borrow_mut().take().unwrap());
    let phases = F380_SUFFIX_OBSERVATIONS.with(|cell| cell.borrow_mut().take().unwrap());
    println!("F380 S-SOME REAL_PUBLISHER_CACHE_HIT actual_result={result:?} phases={phases:?}");
    result.expect("actual late P publisher must precede cache-hit credit");
    assert_eq!(imports.len(), 1);
    let import = &imports[0];
    assert!(import.phase_a_comments.is_empty());
    assert_eq!(
        import.comment_ids,
        BTreeMap::from([("0".into(), "1".into())])
    );
    assert_eq!(
        import.initial_leaf_reuses,
        [("/word/header1.xml".into(), "/word/header1.xml".into())]
    );
    assert_eq!(
        import.late_owner_updates,
        [(
            "/word/header1.xml".into(),
            "/word/header1.xml".into(),
            false,
            "/word/header1-merge-1.xml".into()
        )]
    );
    assert_eq!(import.scoped_header_publications, 1);
    assert!(import.missing_original_header_sources.is_empty());
    assert!(
        import
            .owners
            .iter()
            .filter(|owner| owner.story.kind() == crate::StoryKind::Header)
            .all(|owner| owner.source_parent.is_some())
    );
    let producer = phases.iter().find(|work| work.phase == "producer").unwrap();
    let suffix = phases.iter().find(|work| work.phase == "suffix").unwrap();
    assert_eq!(producer.producer_cache_hits, 1);
    assert_eq!(producer.producer_completions, 0);
    assert_eq!(producer.producer_batches, 0);
    assert_eq!(producer.source_attempts, [0; 5]);
    assert_eq!(producer.source_completed, [0; 5]);
    assert_eq!(suffix.companion_publications, 0);
    assert_eq!(suffix.source_attempts, [0; 5]);
    assert_eq!(suffix.source_completed, [0; 5]);
    let saved = cache_document.to_bytes().unwrap();
    let mut reopened = Document::from_bytes(&saved).unwrap();
    for bytes in [&saved, &reopened.to_bytes().unwrap()] {
        let package = OpcPackage::from_reader(std::io::Cursor::new(bytes)).unwrap();
        assert_eq!(package.get_part("/word/header1.xml").unwrap(), cache_header);
        let main = package.get_part("/word/document.xml").unwrap();
        let references = values(main, b"headerReference", R_NS, b"id");
        assert_eq!(references.len(), 2);
        let targets = references
            .iter()
            .map(|id| {
                let edge = package
                    .get_part_rels("/word/document.xml")
                    .unwrap()
                    .get_by_id(id)
                    .unwrap();
                assert_eq!(edge.rel_type, rel_types::HEADER);
                assert!(edge.target_mode.is_none());
                OpcPackage::resolve_rel_target("/word/document.xml", &edge.target)
            })
            .collect::<Vec<_>>();
        assert_eq!(targets, ["/word/header1-merge-1.xml", "/word/header1.xml"]);
        let fresh = package.get_part("/word/header1-merge-1.xml").unwrap();
        for tag in [
            b"commentRangeStart".as_slice(),
            b"commentRangeEnd",
            b"commentReference",
        ] {
            assert_eq!(values(fresh, tag, W_NS, b"id"), ["1"]);
        }
        let comments = rdocx_oxml::comments::CT_Comments::from_xml(
            package.get_part("/word/comments.xml").unwrap(),
        )
        .unwrap();
        assert_eq!(
            comments
                .comments
                .iter()
                .map(|comment| comment.id)
                .collect::<Vec<_>>(),
            [0, 1]
        );
        assert!(
            comments
                .comments
                .iter()
                .all(|comment| comment.author.as_deref() == Some("F380"))
        );
        for comment in &comments.comments {
            assert_eq!(
                comment
                    .paragraphs
                    .iter()
                    .map(CT_P::text)
                    .collect::<Vec<_>>(),
                ["F380 cache comment definition"]
            );
        }
    }
    println!(
        "F380 S-SOME REAL_PUBLISHER_CACHE_HIT actual_P_publications=1 producer_hit=1 no_extra_producer_source_work=true saved_reopened=true"
    );
}

#[cfg(test)]
#[test]
fn f380_factory_errors_keep_actual_ingress_and_old_p_priority() {
    use crate::field::F380_SUFFIX_OBSERVATIONS;
    use oxml_opc::{OpcPackage, relationship::rel_types};
    use rdocx_oxml::namespace::{R_NS, W_NS};
    for fault in [
        "projection-before-census",
        "new-prior-source",
        "old-P-after-ingress",
    ] {
        println!("F380 E-OLD-FIRST SOURCE_PHASE fault={fault} BEGIN_SETUP");
        let mut seed = Document::new();
        let mut package =
            OpcPackage::from_reader(std::io::Cursor::new(seed.to_bytes().unwrap())).unwrap();
        let addition = match fault {
            "projection-before-census" => {
                r#"<x:keep r:id="rMissing"/><x:bad r:id="&F380Unknown;"/>"#
            }
            "old-P-after-ingress" => r#"<x:keep r:id="rMissing"/>"#,
            _ => "",
        };
        package.set_part("/word/document.xml", format!(r#"<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}" xmlns:x="urn:F380:opaque"><w:body><w:p><w:pPr><w:sectPr><w:sectPrChange w:id="41" w:author="F380"><w:sectPr><w:headerReference w:type="default" r:id="rPrior"/></w:sectPr></w:sectPrChange></w:sectPr></w:pPr><w:r><w:t>F380 selected first-error input</w:t></w:r>{addition}</w:p><w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rActive"/></w:sectPr></w:pPr><w:r><w:t>F380 retained old user</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#).into_bytes());
        let healthy = format!(r#"<w:hdr xmlns:w="{W_NS}"><w:p><w:r><w:t>F380 healthy header</w:t></w:r></w:p></w:hdr>"#).into_bytes();
        let malformed = format!(r#"<w:hdr xmlns:w="{W_NS}"><w:p></w:hdr>"#).into_bytes();
        package.set_part("/word/header1.xml", healthy.clone());
        package.set_part(
            "/word/header2.xml",
            if fault == "new-prior-source" {
                malformed.clone()
            } else {
                healthy
            },
        );
        for part in ["/word/header1.xml", "/word/header2.xml"] {
            package.content_types.add_override(
                part,
                "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
            );
        }
        package
            .get_or_create_part_rels("/word/document.xml")
            .add_with_id("rActive", rel_types::HEADER, "header1.xml");
        package
            .get_or_create_part_rels("/word/document.xml")
            .add_with_id("rPrior", rel_types::HEADER, "header2.xml");
        let mut cursor = std::io::Cursor::new(Vec::new());
        package.write_to(&mut cursor).unwrap();
        let mut document = Document::from_bytes(&cursor.into_inner()).expect(
            "ordinary constructor must admit the intentional lazy target/opaque error input",
        );
        let parts = document.package.parts.clone();
        let model = document.document.clone();
        let identifiers = Arc::clone(&document.identifiers);
        F380_SUFFIX_OBSERVATIONS
            .with(|cell| assert!(cell.borrow_mut().replace(Vec::new()).is_none()));
        let result = f378_publish_repeated_selected_story_fixture(&mut document, true, None);
        let work = F380_SUFFIX_OBSERVATIONS.with(|cell| cell.borrow_mut().take().unwrap());
        println!(
            "F380 E-OLD-FIRST SOURCE_PHASE fault={fault} actual_result={result:?} work={work:?}"
        );
        let error = result.expect_err(
            "fixed literal malformed/old-missing inputs must reach their actual existing error",
        );
        assert_eq!(document.package.parts, parts);
        assert!(std::ptr::eq(&*document.document, &*model));
        assert!(Arc::ptr_eq(&document.identifiers, &identifiers));
        if fault == "projection-before-census" {
            let expected = format!(
                "invalid story relationship id: {}",
                quick_xml::escape::unescape("&F380Unknown;").unwrap_err()
            );
            assert_eq!(error.to_string(), expected);
            assert!(
                work.is_empty(),
                "ordinary story validation refuses before the actual factory observation scope"
            );
            println!(
                "F380 E-OLD-FIRST SOURCE_PHASE fault={fault} actual_first_error_verified=true atomic_receiver=true"
            );
            continue;
        }
        assert_eq!(
            work.len(),
            1,
            "actual factory scope entered, before post-P producer completion and S"
        );
        let factory = &work[0];
        assert_eq!(factory.phase, "factory");
        match fault {
            "new-prior-source" => {
                assert!(factory.factory_body_bytes > 0 && factory.relationship_scan_bytes > 0);
                assert!(
                    factory
                        .factory_acquisitions
                        .iter()
                        .any(|part| part == "/word/header2.xml")
                );
                assert!(
                    factory
                        .original_source_names
                        .iter()
                        .any(|part| part == "/word/header2.xml")
                );
                assert!(
                    !factory
                        .original_source_completed
                        .iter()
                        .any(|part| part == "/word/header2.xml")
                );
                let mut parser = quick_xml::Reader::from_reader(malformed.as_slice());
                let mut buffer = Vec::new();
                let expected_xml_error = loop {
                    match parser.read_event_into(&mut buffer) {
                        Err(error) => break error,
                        Ok(Event::Eof) => panic!("literal mismatched target must be malformed"),
                        _ => {}
                    }
                    buffer.clear();
                };
                assert!(matches!(&error, Error::Oxml(rdocx_oxml::OxmlError::Xml(_))));
                assert_eq!(
                    error.to_string(),
                    format!("OXML parsing error: XML error: {expected_xml_error}")
                );
            }
            "old-P-after-ingress" => {
                assert_eq!(
                    error.to_string(),
                    "rich mail merge fragment relationship rMissing is missing"
                );
                assert!(factory.factory_body_bytes > 0);
                assert!(
                    factory
                        .factory_completed
                        .iter()
                        .any(|part| part == "/word/header2.xml")
                );
                assert_eq!(
                    factory.original_source_names,
                    factory.original_source_completed
                );
            }
            _ => unreachable!(),
        }
        println!(
            "F380 E-OLD-FIRST SOURCE_PHASE fault={fault} actual_first_error_verified=true atomic_receiver=true"
        );
    }
}

#[cfg(test)]
#[test]
fn related_template_next_reader_retains_only_the_actual_installed_source() {
    use crate::document::{TemplateMainSources, TemplateMainWriter};
    use rdocx_oxml::document::ScopedWordOperation;

    #[derive(Clone, Copy, PartialEq, Eq)]
    enum LaterRead {
        Baseline,
        Stale,
        Repeat,
        Finish,
        UnfundedRepeat,
        UnfundedFinish,
    }

    let mut seed = Document::new();
    seed.add_paragraph("body");
    seed.set_header("HEADER-SEED");
    let mut seeded = Document::from_bytes(&seed.to_bytes().unwrap()).unwrap();
    let part = seeded
        .package
        .parts
        .keys()
        .find(|name| name.starts_with("/word/header"))
        .expect("actual authored Header part")
        .to_owned();
    let xml = std::str::from_utf8(seeded.package.get_part(&part).unwrap()).unwrap();
    let start = xml.find("<w:p>").or_else(|| xml.find("<w:p ")).unwrap();
    let end = xml.rfind("</w:hdr>").unwrap();
    let shell = xml[..start].to_owned();
    assert!(shell.starts_with("<?xml "));
    let authored = format!(
        r#"{}<w:p><w:r><w:t>{{{{ title }}}}</w:t></w:r><w:fldSimple w:instr="CUSTOM"><w:r><w:t>{{{{ cache }}}}</w:t></w:r></w:fldSimple></w:p>{}"#,
        shell,
        &xml[end..]
    );
    seeded.package.set_part(&part, authored.into_bytes());
    let mut encoded = std::io::Cursor::new(Vec::new());
    seeded.package.write_to(&mut encoded).unwrap();
    let original = Document::from_bytes(encoded.get_ref()).unwrap();
    let frozen = Arc::clone(original.package.get_part_shared(&part).unwrap());
    let records = original.template_word_record_inputs();
    let cache = "B".repeat(32);
    let data = serde_json::json!({"title": "published title", "cache": cache});
    let header = |programs: Vec<TemplateProgram>| {
        programs
            .into_iter()
            .find(|program| {
                program.story.kind() == crate::StoryKind::Header && program.part == part
            })
            .expect("actual related program")
    };
    let run = |mode: LaterRead, remaining: usize| {
        let (mut candidate, mut lineage) = TemplateWordLineage::clone_for_staging(&original);
        lineage.records = Some(&records);
        let mut operation = ScopedWordOperation::with_template_word_inputs_with_body_work(
            original
                .package
                .parts
                .iter()
                .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
                .collect(),
            original.document.body.paragraphs().collect(),
            vec![&original.document.body],
            Vec::new(),
            Vec::new(),
            records.records(),
            rdocx_oxml::document::TemplateBodyInput {
                data: &data,
                work: original.validated_template_body_work().unwrap(),
            },
        )
        .unwrap();
        let mut sources = TemplateMainSources::default();
        let current = header(
            candidate
                .template_programs_scoped(&mut operation, &lineage, &mut sources)
                .unwrap(),
        );
        let actual_input = candidate.package.get_part_shared(&part).unwrap();
        let full = sources
            .related_source(&part, actual_input)
            .cloned()
            .expect("actual frozen related source");
        let program = parse_program(
            &current,
            true,
            false,
            &mut Some((&mut operation, &full)),
            None,
        )
        .unwrap();
        drop(full);
        let mut evaluation = TemplateEvaluation {
            data: &data,
            operation,
            lineage,
            sources,
            versioned: true,
            occurrence: 0,
            callback_locations: None,
            identity_state: None,
            note_routing: None,
            formatter: None,
        };
        let mut blocks = evaluate_program_blocks(
            &program,
            &program.blocks,
            &mut Vec::new(),
            &mut evaluation,
            true,
            false,
        )
        .unwrap();
        let mut position = 0;
        format_program_execution(
            &program,
            &mut blocks,
            &current,
            &mut position,
            &mut evaluation,
        )
        .unwrap();
        assert_eq!(position, 1);
        assert!(
            matches!(&blocks[..], [ExecutedBlock::Item { scalars, children, .. }]
            if scalars.len() == 2 && children.is_empty())
        );
        let output = replay_program_in(
            &program,
            &blocks,
            &current,
            0,
            &mut candidate,
            None,
            &mut HashSet::new(),
            false,
            &mut evaluation,
            true,
            None,
            None,
        )
        .unwrap();
        let TemplateProgramReplay::PendingRelated(output) = output else {
            panic!("the actual related scalar did not retain its formatted owner");
        };
        candidate
            .template_publish_program_source(
                &current,
                output,
                &mut evaluation.operation,
                &evaluation.lineage,
                &mut evaluation.sources,
                None,
                None,
            )
            .unwrap();
        let published = Arc::clone(candidate.package.get_part_shared(&part).unwrap());
        assert!(!Arc::ptr_eq(&frozen, &published));
        let cached = evaluation
            .sources
            .related_source(&part, &published)
            .expect("installed related Source");
        assert_eq!(cached.as_bytes().as_ptr(), published.as_ptr());
        let record = Arc::downgrade(cached);
        let xml = std::str::from_utf8(&published).unwrap();
        assert!(xml.starts_with(shell.as_str()));
        assert!(xml.contains("published title"));
        assert!(xml.contains(cache.as_str()));
        let field_start = xml.find("<w:fldSimple ").unwrap();
        let field_end = field_start
            + xml[field_start..].find("</w:fldSimple>").unwrap()
            + "</w:fldSimple>".len();
        let width = field_end - field_start;
        let probe_at = field_start + xml[field_start..field_end].find(cache.as_str()).unwrap();

        let installed = if mode == LaterRead::Stale {
            let equal = Arc::new(published.as_ref().clone());
            assert!(!Arc::ptr_eq(&equal, &published));
            assert!(!Arc::ptr_eq(&equal, &frozen));
            candidate.package.set_part(&part, Arc::clone(&equal));
            equal
        } else {
            Arc::clone(&published)
        };
        let actual = header(
            candidate
                .template_programs_scoped(
                    &mut evaluation.operation,
                    &evaluation.lineage,
                    &mut evaluation.sources,
                )
                .unwrap(),
        );
        assert!(Arc::ptr_eq(
            candidate.package.get_part_shared(&part).unwrap(),
            &installed
        ));
        assert_eq!(
            actual.content.bytes().unwrap(),
            candidate
                .package
                .get_part(&part)
                .unwrap()
                .get(actual.ranges[0].clone())
                .unwrap()
        );
        if mode == LaterRead::Stale {
            assert!(!actual.content.is_scoped());
            assert!(
                evaluation
                    .sources
                    .related_source(&part, &installed)
                    .is_none()
            );
            assert!(record.upgrade().is_none());
            return (0, 0);
        }
        assert!(actual.content.is_scoped());
        drop(actual);
        let restored = evaluation
            .sources
            .related_source(&part, &installed)
            .expect("restored actual related Source");
        assert!(std::sync::Weak::ptr_eq(&record, &Arc::downgrade(restored)));
        assert_eq!(restored.as_bytes().as_ptr(), installed.as_ptr());

        // Select one actual cached Field byte which the related publication
        // already copied. Repeating that admitted byte spends exactly one.
        let probe = evaluation
            .operation
            .compose_sources(&[(Some(restored.as_ref()), probe_at..probe_at + 1, &[])])
            .unwrap();
        assert_eq!(probe.as_bytes(), b"B");
        if matches!(mode, LaterRead::UnfundedRepeat | LaterRead::UnfundedFinish) {
            for _ in 0..remaining.checked_sub(width).unwrap() + 1 {
                evaluation.operation.repeat_source(&probe).unwrap();
            }
        }
        let result = match mode {
            LaterRead::Repeat | LaterRead::UnfundedRepeat => evaluation
                .operation
                .repeat_source(restored)
                .and_then(|source| evaluation.operation.finish_source(source)),
            LaterRead::Finish | LaterRead::UnfundedFinish => {
                let mut writer = TemplateMainWriter {
                    operation: &mut evaluation.operation,
                    lineage: &evaluation.lineage,
                    sources: &mut evaluation.sources,
                };
                let retained = writer
                    .take_related_source(&part, &installed)
                    .unwrap()
                    .unwrap();
                assert!(std::sync::Weak::ptr_eq(&record, &Arc::downgrade(&retained)));
                let retained = Arc::try_unwrap(retained)
                    .ok()
                    .expect("only the restored Source handle");
                assert_eq!(retained.as_bytes().as_ptr(), installed.as_ptr());
                writer.operation.finish_source(retained)
            }
            _ => Ok(Vec::new()),
        };
        assert!(Arc::ptr_eq(
            candidate.package.get_part_shared(&part).unwrap(),
            &published
        ));
        if matches!(mode, LaterRead::UnfundedRepeat | LaterRead::UnfundedFinish) {
            assert!(
                result
                    .unwrap_err()
                    .to_string()
                    .contains("normalized result exceeds its preflight source work")
            );
            assert!(evaluation.operation.repeat_source(&probe).is_err());
            return (0, width);
        }
        if matches!(mode, LaterRead::Repeat | LaterRead::Finish) {
            let bytes = result.unwrap();
            assert_eq!(bytes, published.as_slice());
            assert_ne!(bytes.as_ptr(), published.as_ptr());
        } else {
            let reopened = Document::from_bytes(&candidate.to_bytes().unwrap()).unwrap();
            assert_eq!(
                reopened.package.get_part(&part).unwrap(),
                published.as_slice()
            );
        }
        let residual = (0..10_000)
            .take_while(|_| evaluation.operation.repeat_source(&probe).is_ok())
            .count();
        assert!(
            residual < 10_000,
            "the positively classified byte must spend actual Field budget"
        );
        (residual, width)
    };
    let (room, width) = run(LaterRead::Baseline, 0);
    assert!(room >= width && width > 0);
    assert_eq!(run(LaterRead::Stale, 0), (0, 0));
    for mode in [LaterRead::Repeat, LaterRead::Finish] {
        assert_eq!(run(mode, 0), (room - width, width));
    }
    for mode in [LaterRead::UnfundedRepeat, LaterRead::UnfundedFinish] {
        assert_eq!(run(mode, room), (0, width));
    }
}

#[cfg(test)]
#[test]
fn q3312_selected_comment_pair_replays_through_actual_source_and_bytes_factories() {
    use oxml_opc::{OpcPackage, relationship::rel_types};
    use rdocx_oxml::namespace::W_NS;
    use std::io::Cursor;

    use crate::field::{Q3312_LATE_FAULT, Q3312LateFault, Q3312LateFaultGuard};

    #[derive(Clone, Copy, Debug, PartialEq, Eq)]
    enum Case {
        After,
        Before,
        ChangedPairOwner,
        ChangedRetainedOwner,
        OpeningShell,
        ClosingShell,
        Reversed,
        NestedPair,
        NestedReference,
        OpaquePair,
        OpaqueReference,
        DuplicatePair,
        DuplicateReference,
        ForeignReference,
        WrongOriginalContext,
        EarlierBookmark,
        Late(Q3312LateFault),
    }
    let cases = [
        Case::After,
        Case::Before,
        Case::ChangedPairOwner,
        Case::ChangedRetainedOwner,
        Case::OpeningShell,
        Case::ClosingShell,
        Case::Reversed,
        Case::NestedPair,
        Case::NestedReference,
        Case::OpaquePair,
        Case::OpaqueReference,
        Case::DuplicatePair,
        Case::DuplicateReference,
        Case::ForeignReference,
        Case::WrongOriginalContext,
        Case::Late(Q3312LateFault::WrongSelectedContext),
        Case::EarlierBookmark,
        Case::Late(Q3312LateFault::MainIdentity),
        Case::Late(Q3312LateFault::SharedGlossary),
        Case::Late(Q3312LateFault::Definition),
        Case::Late(Q3312LateFault::DependencyOwner),
    ];
    for (case, scoped) in cases
        .into_iter()
        .flat_map(|case| [(case, true), (case, false)])
    {
        let mut seed = Document::new();
        let mut package = OpcPackage::from_reader(Cursor::new(seed.to_bytes().unwrap())).unwrap();
        let main = "/word/document.xml";
        let comments = "/word/comments.xml";
        let mut open = "<w:r><w:t>{% for item in items %}</w:t></w:r>".to_owned();
        let mut close = "<w:r><w:t>{% endfor %}</w:t></w:r>".to_owned();
        let reference = r#"<w:r><w:commentReference w:id="1"/></w:r>"#;
        let text_box = |content: &str| {
            format!(
                r#"<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="Q3312Box"><v:textbox><w:txbxContent><w:p>{content}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>"#,
            )
        };
        let opaque = |content: &str| {
            format!(r#"<f:keep xmlns:f="urn:rdocx:q3312:opaque">{content}</f:keep>"#)
        };
        let mut before = String::new();
        let mut after = String::new();
        match case {
            Case::Before => before = format!("<w:p>{reference}</w:p>"),
            Case::OpeningShell => open.push_str(reference),
            Case::ClosingShell => close.push_str(reference),
            Case::NestedReference => after = format!("<w:p>{}</w:p>", text_box(reference)),
            Case::OpaqueReference => after = format!("<w:p>{}</w:p>", opaque(reference)),
            Case::DuplicatePair => after = format!(
                r#"<w:p><w:commentRangeStart w:id="1"/>{reference}<w:commentRangeEnd w:id="1"/></w:p>"#,
            ),
            Case::DuplicateReference => after = format!("<w:p>{reference}</w:p><w:p>{reference}</w:p>"),
            Case::ForeignReference => after = r#"<w:p><w:r><f:commentReference xmlns:f="urn:rdocx:q3312:foreign" f:id="1"/></w:r></w:p>"#.to_owned(),
            _ => after = format!("<w:p>{reference}</w:p>"),
        }
        let (first, last) = if case == Case::Reversed {
            ("commentRangeEnd", "commentRangeStart")
        } else {
            ("commentRangeStart", "commentRangeEnd")
        };
        let bookmark = if case == Case::EarlierBookmark {
            r#"<w:bookmarkStart w:id="84" w:name="unclosed"/>"#
        } else {
            ""
        };
        let selected = usize::from(case == Case::Before) + 1;
        let pair =
            format!(r#"<w:{first} w:id="1"/><w:r><w:t>Selected</w:t></w:r><w:{last} w:id="1"/>"#,);
        let pair = match case {
            Case::NestedPair => text_box(&pair),
            Case::OpaquePair => opaque(&pair),
            _ => pair,
        };
        package.set_part(main, format!(
        r#"<w:document xmlns:w="{W_NS}"><w:body>{before}<w:p>{open}</w:p><w:p>{bookmark}{pair}</w:p><w:p><w:r><w:t>Another item</w:t></w:r></w:p><w:p>{close}</w:p>{after}<w:sectPr/></w:body></w:document>"#,
    ).into_bytes());
        package.set_part(comments, format!(
        r#"<w:comments xmlns:w="{W_NS}"><w:comment w:id="1" w:author="Q3312"><w:p><w:r><w:t>Retained definition</w:t></w:r></w:p></w:comment></w:comments>"#,
    ).into_bytes());
        package.content_types.add_override(
            comments,
            "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
        );
        package.get_or_create_part_rels(main).add_with_id(
            "Q3312Comments",
            rel_types::COMMENTS,
            "comments.xml",
        );
        let mut zip = Cursor::new(Vec::new());
        package.write_to(&mut zip).unwrap();
        let frozen_bytes = zip.into_inner();
        let original = Document::from_bytes(&frozen_bytes).unwrap();
        if matches!(case, Case::DuplicatePair | Case::DuplicateReference) {
            assert!(original.validate_comment_ownership().is_err());
        } else {
            original.validate_comment_ownership().unwrap();
        }
        let other_original = (case == Case::WrongOriginalContext)
            .then(|| Document::from_bytes(&frozen_bytes).unwrap());
        if let Some(other) = &other_original {
            let old_part = original.package.get_part_shared(main).unwrap();
            let other_part = other.package.get_part_shared(main).unwrap();
            assert_eq!(old_part.as_slice(), other_part.as_slice());
            assert!(!Arc::ptr_eq(old_part, other_part));
        }
        let mut held = original.clone_for_staging();
        let held_before = held.to_bytes().unwrap();

        let records = original.template_word_record_inputs();
        let data = serde_json::json!({"items": [1, 2]});
        let root = |programs: Vec<TemplateProgram>| {
            programs
                .into_iter()
                .find(|program| program.story.kind() == crate::StoryKind::Body)
                .unwrap()
        };

        let mut operation =
            rdocx_oxml::document::ScopedWordOperation::with_template_word_inputs_with_body_work(
                original
                    .package
                    .parts
                    .iter()
                    .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
                    .collect(),
                original.document.body.paragraphs().collect(),
                vec![&original.document.body],
                Vec::new(),
                Vec::new(),
                records.records(),
                rdocx_oxml::document::TemplateBodyInput {
                    data: &data,
                    work: original.validated_template_body_work().unwrap(),
                },
            )
            .unwrap();
        let (mut candidate, mut lineage) = TemplateWordLineage::clone_for_staging(&original);
        lineage.records = Some(&records);
        let mut sources = crate::document::TemplateMainSources::default();
        let ingress = root(
            candidate
                .template_programs_scoped(&mut operation, &lineage, &mut sources)
                .unwrap(),
        );
        assert_eq!(ingress.items[selected].original_body_slot, Some(selected));
        assert!(ingress.original_main.as_ref().is_some_and(|main_storage| {
            std::sync::Weak::ptr_eq(
                main_storage,
                &Arc::downgrade(original.package.get_part_shared(main).unwrap()),
            )
        }));
        if scoped && case == Case::After {
            let item = &ingress.items[selected];
            let bytes = crate::document::close_content_fragment_namespaces(
                item.raw.bytes().unwrap(),
                &item.scope,
            )
            .unwrap();
            let fragment =
                crate::document::DocumentFragment::from_part_content(&original, main, bytes, None)
                    .unwrap();
            let mut ordinary = Document::new();
            ordinary.add_paragraph("Ordinary destination");
            let before = ordinary.to_bytes().unwrap();
            let position = ordinary.direct_body_item_location(0).unwrap().unwrap();
            let outcome = ordinary.import_fragment(
                &position,
                &fragment,
                crate::document::FragmentConflictPolicy::reuse_equivalent(),
            );
            assert!(matches!(outcome, Err(Error::Other(ref error))
                if error == "document fragment comment ownership is incomplete or ambiguous"));
            assert_eq!(ordinary.to_bytes().unwrap(), before);
        }
        candidate
            .prepare_staged_template_package(&mut operation, &mut lineage, &mut sources)
            .unwrap();
        let substitute = match case {
            Case::ChangedPairOwner => Some(selected),
            Case::ChangedRetainedOwner => Some(4),
            _ => None,
        };
        if let Some(slot) = substitute {
            let actual = &candidate.document.body.content[slot];
            candidate.document.body.content[slot] = Arc::new(actual.as_ref().clone());
        }
        let mut current = root(if scoped {
            candidate
                .template_programs_scoped(&mut operation, &lineage, &mut sources)
                .unwrap()
        } else {
            candidate
                .template_body_programs_from_current_writer(
                    &lineage,
                    &sources,
                    Some(&operation.body_capture_work()),
                )
                .unwrap()
        });
        retain_original_template_locations(&ingress, &mut current).unwrap();
        assert_eq!(
            current.items[selected].body_slot,
            (case != Case::ChangedPairOwner).then_some(selected)
        );
        if case == Case::ChangedRetainedOwner {
            assert!(current.items[4].body_slot.is_none());
        }
        assert_eq!(current.content.is_scoped(), scoped);
        let mut parsed = parse_program(&current, true, false, &mut None, None).unwrap();
        parsed.original = Some(&ingress);
        let mut evaluation = TemplateEvaluation {
            data: &data,
            operation,
            lineage,
            sources,
            versioned: true,
            occurrence: 0,
            callback_locations: None,
            identity_state: None,
            note_routing: None,
            formatter: None,
        };
        if let Some(other) = &other_original {
            evaluation.lineage.original_document = other;
        }
        let execution = evaluate_program_blocks(
            &parsed,
            &parsed.blocks,
            &mut Vec::new(),
            &mut evaluation,
            true,
            false,
        )
        .unwrap();
        let _late_fault_guard = match case {
            Case::Late(fault) => Some(Q3312LateFaultGuard::arm(fault)),
            _ => None,
        };
        #[cfg(debug_assertions)]
        let _ = crate::document::take_template_comment_work();
        let mut allocations = Vec::new();
        let mut drawings = HashSet::new();
        let rendered = replay_program(
            &parsed,
            &execution,
            &current,
            0,
            &mut candidate,
            Some(&mut allocations),
            &mut drawings,
            true,
            &mut evaluation,
        );
        let fault_still_armed = Q3312_LATE_FAULT.take();
        assert_eq!(fault_still_armed, None, "{case:?}, Source {scoped}");
        if !matches!(case, Case::After | Case::Before) {
            let expected = if case == Case::EarlierBookmark {
                "document fragment bookmark ownership is incomplete or ambiguous"
            } else {
                "document fragment comment ownership is incomplete or ambiguous"
            };
            assert!(
                matches!(rendered, Err(NativeProducerFailure::Ordinary(Error::Other(ref error))) if error == expected),
                "{case:?}, Source {scoped}"
            );
            #[cfg(debug_assertions)]
            {
                let work = crate::document::take_template_comment_work();
                if matches!(
                    case,
                    Case::EarlierBookmark
                        | Case::WrongOriginalContext
                        | Case::Late(Q3312LateFault::MainIdentity)
                ) {
                    assert_eq!(work, crate::document::TemplateCommentWork::default());
                } else {
                    assert!(work.marker_bytes > 0 && !work.invalid, "{case:?}: {work:?}");
                }
                if matches!(case, Case::Late(Q3312LateFault::SharedGlossary)) {
                    assert!(
                        work.comment_owner_edges > 0 && work.set_capacity_entries > 0,
                        "shared-target refusal records its reached ownership proof: {work:?}"
                    );
                }
                if matches!(
                    case,
                    Case::NestedPair
                        | Case::NestedReference
                        | Case::OpaquePair
                        | Case::OpaqueReference
                ) {
                    assert_eq!(work.non_direct_comment_refusals, 1, "{case:?}: {work:?}");
                }
            }
            assert_eq!(original.package.get_part(main), package.get_part(main));
            assert_eq!(
                original.package.get_part(comments),
                package.get_part(comments)
            );
            assert_eq!(held.package.get_part(main), package.get_part(main));
            assert_eq!(held.package.get_part(comments), package.get_part(comments));
            assert_eq!(held.to_bytes().unwrap(), held_before);
            continue;
        }
        #[cfg(debug_assertions)]
        {
            let work = crate::document::take_template_comment_work();
            assert!(
                work.proof_scan_bytes > 0 && work.compared_bytes > 0 && !work.invalid,
                "{case:?}: {work:?}"
            );
        }
        let rendered = rendered.unwrap();
        let fresh =
            canonical_root_base(&mut candidate, &current, &drawings, &mut evaluation).unwrap();
        match rendered {
            TemplateReplay::Scoped { source, .. } => {
                candidate
                    .template_publish_program_source(
                        &fresh,
                        source,
                        &mut evaluation.operation,
                        &evaluation.lineage,
                        &mut evaluation.sources,
                        None,
                        None,
                    )
                    .unwrap();
            }
            TemplateReplay::Unscoped { bytes: raw, .. } => {
                candidate
                    .template_publish_program(&fresh, raw, None, &mut evaluation.sources)
                    .unwrap();
            }
        }
        let mut published = candidate
            .prepare_template_publication(
                &original,
                &evaluation.operation.body_capture_work(),
                &evaluation.sources,
            )
            .unwrap();
        let saved = published.to_bytes().unwrap();
        let reopened = Document::from_bytes(&saved).unwrap();
        reopened.validate_comment_ownership().unwrap();
        let markers =
            crate::comments::comment_source_markers(reopened.package.get_part(main).unwrap())
                .unwrap();
        assert_eq!(markers.len(), 5);
        assert_eq!(
            markers
                .iter()
                .filter(|marker| marker.id == 1 && marker.family == 2)
                .count(),
            1
        );
        let pairs = markers
            .iter()
            .filter(|marker| marker.id != 1)
            .collect::<Vec<_>>();
        assert_eq!(pairs.len(), 4);
        assert_eq!(
            pairs.iter().map(|marker| marker.family).collect::<Vec<_>>(),
            [0, 1, 0, 1],
        );
        assert_eq!(pairs[0].id, pairs[1].id);
        assert_eq!(pairs[2].id, pairs[3].id);
        assert_ne!(pairs[0].id, pairs[2].id);
        assert_eq!(reopened.comments.as_ref().unwrap().comments.len(), 3);
        assert_eq!(original.package.get_part(main), package.get_part(main));
        assert_eq!(
            original.package.get_part(comments),
            package.get_part(comments)
        );
    }
}

#[cfg(test)]
#[test]
fn s961_batch3_c1_s4_unrelated_comment_on_outside_reference_paragraph_succeeds() {
    use oxml_opc::OpcPackage;
    use std::io::Cursor;
    const W_NS: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    // An unrelated complete comment (id=2) sharing the outside reference
    // paragraph with a Q3312 [1, 1, 0] loop comment (id=1) must not cause
    // prove_template_fragment_comment_pair to reject the valid template.
    let mut seed = Document::new();
    let mut package = OpcPackage::from_reader(Cursor::new(seed.to_bytes().unwrap())).unwrap();
    let main = "/word/document.xml";
    let comments_part = "/word/comments.xml";
    let body = format!(
        r#"<w:document xmlns:w="{W_NS}"><w:body><w:p><w:r><w:t>{{% for item in items %}}</w:t></w:r></w:p><w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Row {{{{ item }}}}</w:t></w:r><w:commentRangeEnd w:id="1"/></w:p><w:p><w:r><w:t>{{% endfor %}}</w:t></w:r></w:p><w:p><w:commentRangeStart w:id="2"/><w:r><w:t>Outside</w:t></w:r><w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r><w:r><w:commentReference w:id="1"/></w:r></w:p><w:sectPr/></w:body></w:document>"#
    );
    let comments_xml = format!(
        r#"<w:comments xmlns:w="{W_NS}"><w:comment w:id="1" w:author="Alice"><w:p><w:r><w:t>Loop range note</w:t></w:r></w:p></w:comment><w:comment w:id="2" w:author="Bob"><w:p><w:r><w:t>Unrelated outside note</w:t></w:r></w:p></w:comment></w:comments>"#
    );
    package.set_part(main, body.into_bytes());
    package.set_part(comments_part, comments_xml.into_bytes());
    package.content_types.add_override(
        comments_part,
        "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
    );
    package
        .get_or_create_part_rels(main)
        .add(oxml_opc::relationship::rel_types::COMMENTS, "comments.xml");
    let mut doc = Document::from_package(package).unwrap();
    let data = serde_json::json!({ "items": ["One", "Two"] });
    let replaced = doc.render_template_versioned(&data, 1).unwrap();
    assert!(replaced >= 2);
    let reopened = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
    reopened.validate_comment_ownership().unwrap();
    assert!(
        reopened
            .comments()
            .iter()
            .any(|c| c.text().contains("Unrelated outside note"))
    );
    assert!(
        reopened
            .comments()
            .iter()
            .any(|c| c.text().contains("Loop range note"))
    );
}

#[cfg(test)]
#[test]
fn fx338_locator_resolves_checked_indices_merges_overlaps_and_preserves_touching() {
    use crate::StoryKind;
    use crate::document::template_text_box_ranges;

    const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#;

    // Empty index set succeeds without scanning or requiring a root.
    assert!(
        template_text_box_ranges(b"not xml at all", StoryKind::Body, &HashSet::new())
            .unwrap()
            .is_empty()
    );

    // Non-root kinds (TextBox, Footnote) and absent/ambiguous roots fail with named template errors.
    let single_box = format!(
        r#"<w:document {W}><w:body><w:p><w:r><w:t>prefix é λ</w:t></w:r><w:r><w:pict><v:shape id="B0"><v:textbox><w:txbxContent><w:p><w:r><w:t>inside</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p></w:body></w:document>"#
    );
    let idx0: HashSet<usize> = [0].into_iter().collect();
    let idx01: HashSet<usize> = [0, 1].into_iter().collect();

    let err = template_text_box_ranges(single_box.as_bytes(), StoryKind::TextBox, &idx0)
        .expect_err("TextBox is not a valid raw root");
    assert!(
        err.to_string()
            .contains("checked text-box raw source has no matching root owner"),
        "unexpected error: {err}"
    );
    let err = template_text_box_ranges(single_box.as_bytes(), StoryKind::Header, &idx0)
        .expect_err("Header root missing from document.xml");
    assert!(
        err.to_string()
            .contains("checked text-box raw source has no matching root owner"),
        "unexpected error: {err}"
    );
    let dup_roots = format!(
        r#"<w:document {W}><w:body><w:p><w:r><w:pict><v:shape id="B0"><v:textbox><w:txbxContent><w:p/></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p></w:body><w:body/></w:document>"#
    );
    let err = template_text_box_ranges(dup_roots.as_bytes(), StoryKind::Body, &idx0)
        .expect_err("multiple root owners must fail");
    assert!(
        err.to_string()
            .contains("checked text-box raw source root owner is ambiguous"),
        "unexpected error: {err}"
    );
    let err = template_text_box_ranges(single_box.as_bytes(), StoryKind::Body, &idx01)
        .expect_err("missing index 1 must fail");
    assert!(
        err.to_string()
            .contains("checked text-box owner was not found in current raw source"),
        "unexpected error: {err}"
    );

    // Multibyte prefix and UTF-8 BOM both yield exact physical byte slices.
    for bom in [false, true] {
        let mut bytes = if bom {
            b"\xef\xbb\xbf".to_vec()
        } else {
            Vec::new()
        };
        bytes.extend_from_slice(single_box.as_bytes());
        let ranges = template_text_box_ranges(&bytes, StoryKind::Body, &idx0).unwrap();
        assert_eq!(ranges.len(), 1);
        assert_eq!(
            &bytes[ranges[0].clone()],
            b"<w:txbxContent><w:p><w:r><w:t>inside</w:t></w:r></w:p></w:txbxContent>"
        );
    }

    // Foreign-namespace txbxContent is never admitted as a checked Word owner.
    let foreign_only = format!(
        r#"<w:document {W} xmlns:x="urn:example:foreign"><w:body><w:p><w:r><w:pict><v:shape id="F0"><v:textbox><x:txbxContent><w:p><w:r><w:t>foreign</w:t></w:r></w:p></x:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p></w:body></w:document>"#
    );
    let err = template_text_box_ranges(foreign_only.as_bytes(), StoryKind::Body, &idx0)
        .expect_err("foreign txbxContent must not match checked owner");
    assert!(
        err.to_string()
            .contains("checked text-box owner was not found in current raw source"),
        "unexpected error: {err}"
    );

    // Nested checked boxes merge strictly overlapping intervals into the outer box range.
    let nested = format!(
        r#"<w:document {W}><w:body><w:p><w:r><w:pict><v:shape id="Outer"><v:textbox><w:txbxContent><w:p><w:r><w:pict><v:shape id="Inner"><v:textbox><w:txbxContent><w:p><w:r><w:t>inner</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p></w:body></w:document>"#
    );
    let merged = template_text_box_ranges(nested.as_bytes(), StoryKind::Body, &idx01).unwrap();
    assert_eq!(merged.len(), 1);
    let outer_start = nested.find("<w:txbxContent>").unwrap();
    let outer_end = nested.rfind("</w:txbxContent>").unwrap() + "</w:txbxContent>".len();
    assert_eq!(merged[0], outer_start..outer_end);

    // Touching adjacent checked boxes (a..b and b..c) stay separate.
    let touching = format!(
        r#"<w:document {W}><w:body><w:p><w:r><w:pict><v:shape id="Adj"><v:textbox><w:txbxContent><w:p><w:r><w:t>first</w:t></w:r></w:p></w:txbxContent><w:txbxContent><w:p><w:r><w:t>second</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p></w:body></w:document>"#
    );
    let separate = template_text_box_ranges(touching.as_bytes(), StoryKind::Body, &idx01).unwrap();
    assert_eq!(separate.len(), 2);
    assert_eq!(separate[0].end, separate[1].start);
    assert_eq!(
        &touching.as_bytes()[separate[0].clone()],
        b"<w:txbxContent><w:p><w:r><w:t>first</w:t></w:r></w:p></w:txbxContent>"
    );
    assert_eq!(
        &touching.as_bytes()[separate[1].clone()],
        b"<w:txbxContent><w:p><w:r><w:t>second</w:t></w:r></w:p></w:txbxContent>"
    );

    // Paired mc:AlternateContent returns both Choice and Fallback txbxContent spans.
    let ac = format!(
        r#"<w:document {W}><w:body><w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="100" cy="100"/><wp:wrapNone/><wp:docPr id="40" name="Box"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/office/word/2010/wordprocessingShape"><wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:t>pair</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape id="Box1"><v:textbox><w:txbxContent><w:p><w:r><w:t>pair</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p></w:body></w:document>"#
    );
    let paired = template_text_box_ranges(ac.as_bytes(), StoryKind::Body, &idx0).unwrap();
    assert_eq!(paired.len(), 2);
    assert!(paired[0].end < paired[1].start);
    assert_eq!(
        &ac.as_bytes()[paired[0].clone()],
        b"<w:txbxContent><w:p><w:r><w:t>pair</w:t></w:r></w:p></w:txbxContent>"
    );
    assert_eq!(
        &ac.as_bytes()[paired[1].clone()],
        b"<w:txbxContent><w:p><w:r><w:t>pair</w:t></w:r></w:p></w:txbxContent>"
    );

    // Asymmetric AlternateContent branches propagate the existing pairing refusal.
    let asymmetric = ac.replacen(">pair<", ">different<", 1);
    let err = template_text_box_ranges(asymmetric.as_bytes(), StoryKind::Body, &idx0)
        .expect_err("asymmetric paired branches must fail");
    assert!(
        err.to_string().contains("asymmetric"),
        "unexpected error: {err}"
    );
}

#[cfg(test)]
#[test]
fn fx338_collector_tracks_roots_sticky_conflicts_and_skips_non_physical_textbox_children() {
    use crate::{ContentLocation, StoryId, StoryItemKind, StoryKind};

    let make_program =
        |kind: StoryKind, part: &str, index: usize, raw: &[u8], children: Vec<TemplateProgram>| {
            let items = if children.is_empty() {
                Vec::new()
            } else {
                vec![TemplateProgramItem {
                    location: ContentLocation::new(
                        StoryId::new(kind, part, index),
                        StoryItemKind::Paragraph,
                        vec![0],
                    ),
                    body_slot: None,
                    direct_body_slot: None,
                    original_body_slot: None,
                    range: 0..raw.len(),
                    kind: TemplateItemKind::Source(StoryItemKind::Paragraph),
                    field_owned: false,
                    marker_unsafe: false,
                    raw: TemplateInventoryBytes::Unscoped(raw.to_vec()),
                    scope: BTreeMap::new(),
                    children,
                }]
            };
            TemplateProgram {
                story: StoryId::new(kind, part, index),
                part: part.to_owned(),
                ranges: std::iter::once(0..raw.len()).collect(),
                alias_slots: Vec::new(),
                content: TemplateInventoryBytes::Unscoped(raw.to_vec()),
                original_main: None,
                scope: BTreeMap::new(),
                required_paragraph: kind == StoryKind::TableCell,
                table_rows: false,
                items,
                generated: None,
            }
        };

    // Nested physical TextBox (index 1) plus non-physical TextBox child (<w:sdt>, index 9)
    // and TableCell (must not overwrite root kind).
    let non_physical_sdt = make_program(
        StoryKind::TextBox,
        "/word/document.xml",
        9,
        b"<w:sdt><w:sdtContent/></w:sdt>",
        Vec::new(),
    );
    let physical_box = make_program(
        StoryKind::TextBox,
        "/word/document.xml",
        1,
        b"<w:txbxContent><w:p/></w:txbxContent>",
        vec![non_physical_sdt],
    );
    let cell = make_program(
        StoryKind::TableCell,
        "/word/document.xml",
        0,
        b"<w:tc><w:p/></w:tc>",
        vec![physical_box],
    );
    let body = make_program(
        StoryKind::Body,
        "/word/document.xml",
        0,
        b"<w:body/>",
        vec![cell],
    );
    // Sticky conflict: Body -> Header -> Body on the same part stays None.
    let conflict_a = make_program(
        StoryKind::Body,
        "/word/conflict.xml",
        0,
        b"<w:body/>",
        Vec::new(),
    );
    let conflict_b = make_program(
        StoryKind::Header,
        "/word/conflict.xml",
        0,
        b"<w:hdr/>",
        Vec::new(),
    );
    let conflict_c = make_program(
        StoryKind::Body,
        "/word/conflict.xml",
        0,
        b"<w:body/>",
        Vec::new(),
    );
    // Orphan TextBox without any root program for its part.
    let orphan_box = make_program(
        StoryKind::TextBox,
        "/word/orphan.xml",
        0,
        b"<w:txbxContent/>",
        Vec::new(),
    );
    // Footnote program for an unvisited related part.
    let footnote = make_program(
        StoryKind::Footnote,
        "/word/footnotes.xml",
        0,
        b"<w:footnote/>",
        Vec::new(),
    );

    let (checked, roots) = collect_checked_text_boxes(&[
        body, conflict_a, conflict_b, conflict_c, orphan_box, footnote,
    ])
    .unwrap();
    assert_eq!(
        checked.get("/word/document.xml"),
        Some(&[1usize].into_iter().collect())
    );
    assert_eq!(
        roots.get("/word/document.xml").copied().flatten(),
        Some(StoryKind::Body)
    );
    assert_eq!(roots.get("/word/conflict.xml").copied(), Some(None));
    assert_eq!(roots.get("/word/orphan.xml"), None);
    assert_eq!(
        checked.get("/word/orphan.xml"),
        Some(&[0usize].into_iter().collect())
    );
    assert_eq!(
        roots.get("/word/footnotes.xml").copied().flatten(),
        Some(StoryKind::Footnote)
    );
}

#[cfg(test)]
#[test]
fn fx338_repeated_visit_same_header_part_recomputes_per_visit() {
    use oxml_opc::OpcPackage;
    use std::io::Cursor;

    let mut seed = Document::new();
    seed.add_paragraph("Body untouched");
    seed.set_header("HDR_PLACEHOLDER");
    let mut package = OpcPackage::from_reader(Cursor::new(seed.to_bytes().unwrap())).unwrap();
    let header_part = package
        .parts
        .keys()
        .find(|name| name.starts_with("/word/header") && name.ends_with(".xml"))
        .unwrap()
        .clone();
    let header_target = header_part
        .strip_prefix("/word/")
        .unwrap_or(&header_part)
        .to_owned();
    let rels = package.get_or_create_part_rels("/word/document.xml");
    let second_rid = rels.add(oxml_opc::relationship::rel_types::HEADER, &header_target);
    let main_xml =
        String::from_utf8(package.get_part("/word/document.xml").unwrap().to_vec()).unwrap();
    let sect_open = main_xml.rfind("<w:sectPr").unwrap();
    let sect_start = sect_open + main_xml[sect_open..].find('>').unwrap() + 1;
    let updated_main = format!(
        "{}<w:headerReference w:type=\"first\" r:id=\"{second_rid}\"/>{}",
        &main_xml[..sect_start],
        &main_xml[sect_start..]
    );
    package.set_part("/word/document.xml", updated_main.into_bytes());

    let hdr_xml = String::from_utf8(package.get_part(&header_part).unwrap().to_vec()).unwrap();
    let hdr_open = hdr_xml.find("<w:hdr").unwrap();
    let hdr_start = hdr_open + hdr_xml[hdr_open..].find('>').unwrap() + 1;
    let hdr_end = hdr_xml.rfind("</w:hdr>").unwrap();
    let box_xml = r#"<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="HBox"><v:textbox><w:txbxContent><w:p><w:r><w:t>{% for item in items %}</w:t></w:r></w:p><w:p><w:r><w:t>{{ item }}</w:t></w:r></w:p><w:p><w:r><w:t>{% endfor %}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>"#;
    let updated_hdr = format!(
        "{}{}{}",
        &hdr_xml[..hdr_start],
        box_xml,
        &hdr_xml[hdr_end..]
    );
    package.set_part(&header_part, updated_hdr.into_bytes());

    let mut out = Cursor::new(Vec::new());
    package.write_to(&mut out).unwrap();
    let bytes = out.into_inner();

    let mut doc = Document::from_bytes(&bytes).unwrap();
    let same_part_visits = doc
        .header_footer_rel_ids()
        .into_iter()
        .filter(|(rid, is_header)| {
            *is_header
                && doc
                    .package
                    .get_part_rels("/word/document.xml")
                    .is_some_and(|rels| {
                        rels.items
                            .iter()
                            .any(|rel| rel.id == *rid && rel.target == header_target)
                    })
        })
        .count();
    assert_eq!(
        same_part_visits, 2,
        "two distinct header rel IDs must target the same header part"
    );
    let data = serde_json::json!({ "items": ["alpha", "beta"] });
    let count = doc.render_template_versioned(&data, 1).unwrap();
    assert_eq!(count, 2);

    let mut reopened = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
    let saved_pkg = OpcPackage::from_reader(Cursor::new(reopened.to_bytes().unwrap())).unwrap();
    let final_hdr = String::from_utf8(saved_pkg.get_part(&header_part).unwrap().to_vec()).unwrap();
    assert!(final_hdr.contains("alpha"));
    assert!(final_hdr.contains("beta"));
    assert!(!final_hdr.contains("{{"));
    assert!(!final_hdr.contains("{%"));
}

#[cfg(test)]
#[test]
fn fx362_first_physical_202_byte_field_skips_main_factory() {
    let w = rdocx_oxml::namespace::W_NS;
    let xml = format!(
        r#"<w:document xmlns:w="{w}"><w:body><w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>7</w:t></w:r></w:fldSimple></w:p><w:sectPr/></w:body></w:document>"#
    );
    assert_eq!(xml.len(), 202);
    let zip = crate::document::fx362_physical_document(xml.into_bytes());
    let data = serde_json::json!({});
    for repeats in [0, 1, 20] {
        for route in ["legacy", "versioned", "formatter"] {
            let mut doc = Document::from_bytes(&zip).unwrap();
            SCOPED_INVENTORY_REPEATS.set(repeats);
            MAIN_SOURCE_FACTORY_CALLS.set(0);
            SCALAR_DISCOVERIES.set(0);
            let count = match route {
                "legacy" => doc.render_template(&data),
                "versioned" => doc.render_template_versioned(&data, 1),
                _ => doc.render_template_with_formatter(&data, &mut |_, _| {
                    panic!("unexpected formatter callback")
                }),
            }
            .unwrap();
            assert_eq!(count, 0, "{route}");
            assert_eq!(SCOPED_INVENTORY_REPEATS.get(), 0);
            assert_eq!(SCALAR_DISCOVERIES.get(), 1, "{route} accepted discoveries");
            assert_eq!(
                MAIN_SOURCE_FACTORY_CALLS.get(),
                0,
                "{route} main Source factories"
            );
        }
    }
}

#[cfg(test)]
#[test]
fn fx362_cold_physical_page_field_renders_ok_zero_with_same_reader_arc_and_no_main_factory() {
    let w = rdocx_oxml::namespace::W_NS;
    let main_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="{w}" xmlns:k="urn:fx362:root" k:r="R"><w:body xmlns:b="urn:fx362:body" b:tag="B"><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:fldSimple w:instr=" PAGE "><w:r><w:t>7</w:t></w:r></w:fldSimple></w:p><w:sectPr/></w:body></w:document>"#
    );
    let zip = crate::document::fx362_physical_document(main_xml.into_bytes());

    // All three public routes render Ok(0) with zero callbacks and preserve bytes/attributes.
    let data = serde_json::json!({ "unused": "value" });
    for route in ["legacy", "versioned", "formatter"] {
        let mut doc = Document::from_bytes(&zip).unwrap();
        let before_xml = doc.part_xml("/word/document.xml").unwrap();
        let mut callbacks = 0usize;
        let count = match route {
            "legacy" => doc.render_template(&data).unwrap(),
            "versioned" => doc.render_template_versioned(&data, 1).unwrap(),
            _ => doc
                .render_template_with_formatter(&data, &mut |_, _| {
                    callbacks += 1;
                    Ok(())
                })
                .unwrap(),
        };
        assert_eq!(count, 0, "route {route} must render Ok(0)");
        assert_eq!(callbacks, 0, "route {route} must emit 0 callbacks");
        assert_eq!(doc.part_xml("/word/document.xml").unwrap(), before_xml);
        let reopened = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
        let xml = reopened.part_xml("/word/document.xml").unwrap();
        assert!(xml.contains(r#"b:tag="B""#), "{xml}");
        assert!(xml.contains(r#"w:val="right""#), "{xml}");
        assert!(xml.contains("PAGE"), "{xml}");
        assert!(xml.contains(">7<"), "{xml}");
    }

    // Verify joint read adoption, continuity across prepare_staged_template_package,
    // terminal discovery with same reader Arc, and retirement on DerefMut / Clone / multi-part.
    let original = Document::from_bytes(&zip).unwrap();
    let records = original.template_word_record_inputs();
    let mut operation = template_operation(
        &original,
        &records,
        rdocx_oxml::document::TemplateBodyInput {
            data: &data,
            work: original.validated_template_body_work().unwrap(),
        },
    )
    .unwrap();
    let (mut candidate, mut lineage) = TemplateWordLineage::clone_for_staging(&original);
    let mut main_sources = crate::document::TemplateMainSources::default();
    let originals = candidate
        .template_programs_scoped(&mut operation, &lineage, &mut main_sources)
        .unwrap();
    assert!(!originals.is_empty());
    candidate
        .adopt_joint_template_main_read(&mut operation, &mut main_sources)
        .unwrap();
    let adopted_arc = main_sources
        .active_reader_continuity(&candidate)
        .expect("joint read must install active continuity")
        .0
        .clone();
    candidate
        .prepare_staged_template_package(&mut operation, &mut lineage, &mut main_sources)
        .unwrap();
    let (after_prepare_arc, identity) = main_sources
        .active_reader_continuity(&candidate)
        .map(|(src, id)| (Arc::clone(src), id.clone()))
        .expect("no-write prepare must preserve single-owner continuity");
    assert!(Arc::ptr_eq(&adopted_arc, &after_prepare_arc));
    assert!(
        operation
            .document_read_identity_is_current(&after_prepare_arc, &identity)
            .unwrap()
    );
    let sources = candidate
        .template_programs_scoped(&mut operation, &lineage, &mut main_sources)
        .unwrap();
    let (raw_edits, raw_count) = prepare_unowned_textbox_edits(
        &candidate,
        &sources,
        &data,
        true,
        false,
        &mut operation,
        &lineage,
        &mut main_sources,
    )
    .unwrap();
    assert!(raw_edits.is_empty());
    assert_eq!(raw_count, 0);

    // Cloning DocumentModel retires custody immediately; DerefMut also retires custody.
    let cloned_model = candidate.document.clone();
    assert!(main_sources.active_reader_continuity(&candidate).is_some());
    drop(cloned_model);
    let mut cow_candidate = candidate.clone_for_staging();
    assert!(
        main_sources
            .active_reader_continuity(&cow_candidate)
            .is_none(),
        "cloned candidate drops read_custody and retires continuity"
    );
    let _ = &mut *cow_candidate.document;
    let _ = &mut *candidate.document;
    assert!(
        main_sources.active_reader_continuity(&candidate).is_none(),
        "DerefMut on DocumentModel must retire continuity"
    );

    // Multi-part document (with header) still succeeds cleanly via the standard multi-part path.
    let mut with_header = Document::from_bytes(&zip).unwrap();
    with_header.set_header("Header text");
    let header_zip = with_header.to_bytes().unwrap();
    let mut multi = Document::from_bytes(&header_zip).unwrap();
    assert_eq!(multi.render_template_versioned(&data, 1).unwrap(), 0);
}

#[cfg(test)]
#[test]
fn fx362_growing_physical_owners_and_note_identities_reuse_current_main() {
    for count in [1usize, 8, 16, 32] {
        let mut seed = Document::new();
        let mut ids = Vec::new();
        for index in 0..count {
            let id = seed.add_footnote(&format!("note-{index}"));
            seed.add_paragraph(&format!("para-{index}"))
                .add_footnote_ref(id);
            ids.push(id);
        }
        let zip = seed.to_bytes().unwrap();
        let original = Document::from_bytes(&zip).unwrap();
        let data = serde_json::Value::Null;
        if count == 1 {
            let parts: Vec<(&str, &[u8])> = original
                .package
                .parts
                .iter()
                .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
                .collect();
            let mut operation = rdocx_oxml::document::ScopedWordOperation::with_template_inputs(
                parts,
                Vec::new(),
                &data,
            )
            .unwrap();
            let (mut candidate, lineage) = TemplateWordLineage::clone_for_staging(&original);
            let mut sources = crate::document::TemplateMainSources::default();
            candidate
                .template_programs_scoped(&mut operation, &lineage, &mut sources)
                .unwrap();
            let error = candidate
                .template_note_identities(Some(&mut crate::document::TemplateMainWriter {
                    operation: &mut operation,
                    lineage: &lineage,
                    sources: &mut sources,
                }))
                .unwrap_err()
                .into_ordinary();
            assert!(
                error
                    .to_string()
                    .contains("invalid frozen Word Text relationship"),
                "{error}"
            );
        }
        let records = original.template_word_record_inputs();
        let mut operation = template_operation(
            &original,
            &records,
            rdocx_oxml::document::TemplateBodyInput {
                data: &data,
                work: original.validated_template_body_work().unwrap(),
            },
        )
        .unwrap();
        let (mut candidate, mut lineage) = TemplateWordLineage::clone_for_staging(&original);
        lineage.records = Some(&records);
        let mut sources = crate::document::TemplateMainSources::default();
        let scoped = candidate
            .template_programs_scoped(&mut operation, &lineage, &mut sources)
            .unwrap();
        let body = scoped
            .iter()
            .find(|program| program.story.kind() == crate::StoryKind::Body)
            .unwrap();
        assert!(body.content.is_scoped());
        assert_eq!(body.items.len(), count + 1, "paragraphs plus sectPr");

        let scoped_notes = candidate
            .template_note_identities(Some(&mut crate::document::TemplateMainWriter {
                operation: &mut operation,
                lineage: &lineage,
                sources: &mut sources,
            }))
            .unwrap();
        let unscoped_notes = candidate.template_note_identities(None).unwrap();
        let mut public = Document::from_bytes(&zip).unwrap();
        NOTE_INVENTORY_BORROWS.set(0);
        assert_eq!(public.render_template_versioned(&data, 1).unwrap(), 0);
        assert_eq!(
            NOTE_INVENTORY_BORROWS.get(),
            1,
            "real normalized inventory for {count} notes"
        );
        let saved = Document::from_bytes(&public.to_bytes().unwrap()).unwrap();
        let expected = ids
            .iter()
            .enumerate()
            .map(|(index, id)| (*id, format!(" note-{index}")))
            .collect::<Vec<_>>();
        assert_eq!(original.footnotes(), expected);
        assert_eq!(saved.footnotes(), expected);
        assert_eq!(scoped_notes, unscoped_notes);
        assert_eq!(
            scoped_notes
                .iter()
                .filter(|(kind, _, _, _)| *kind == crate::StoryKind::Footnote)
                .map(|(_, _, id, _)| *id)
                .collect::<Vec<_>>(),
            ids
        );
    }
}

#[cfg(test)]
#[test]
fn f339_preflights_late_footer_before_delivering_earlier_body_callback() {
    let mut seed = Document::new();
    seed.add_paragraph("{{ title }}");
    seed.set_footer("{{ footer }}");
    let bytes = seed.to_bytes().unwrap();
    let data = serde_json::json!({"title": "visible body", "footer": "visible footer"});

    let mut control = Document::from_bytes(&bytes).unwrap();
    let mut delivered = Vec::new();
    assert_eq!(
        control
            .render_template_with_formatter(&data, &mut |context, _| {
                delivered.push((context.location.story().kind(), context.path.to_owned()));
                Ok(())
            })
            .unwrap(),
        2,
    );
    assert_eq!(
        delivered,
        [
            (crate::StoryKind::Body, "title".to_owned()),
            (crate::StoryKind::Footer, "footer".to_owned()),
        ]
    );

    let mut candidate = Document::from_bytes(&bytes).unwrap();
    let before = candidate.to_bytes().unwrap();
    delivered.clear();
    F339_REMOVE_LATE_FORMATTER_LOCATION.set(true);
    let error = candidate
        .render_template_with_formatter(&data, &mut |context, _| {
            delivered.push((context.location.story().kind(), context.path.to_owned()));
            Ok(())
        })
        .unwrap_err();
    assert!(
        error
            .to_string()
            .contains("expanded template has no original scalar formatter location")
    );
    assert!(!F339_REMOVE_LATE_FORMATTER_LOCATION.get());
    assert!(delivered.is_empty());
    assert_eq!(candidate.to_bytes().unwrap(), before);
}

#[cfg(test)]
#[test]
fn f339_measures_tight_cycle_work_in_the_actual_note_imports() {
    use std::io::Cursor;

    let mut seed = Document::new();
    assert_eq!(seed.add_footnote("Graph A"), 2);
    assert_eq!(seed.add_footnote("Graph B"), 3);
    assert_eq!(seed.add_footnote("Exit {{ item }}"), 4);
    seed.add_paragraph("{% for item in items %}");
    seed.add_paragraph("Body").add_footnote_ref(2);
    seed.add_paragraph("{% endfor %}");
    let mut package =
        oxml_opc::OpcPackage::from_reader(Cursor::new(seed.to_bytes().unwrap())).unwrap();
    let main = "/word/document.xml";
    let relation = package
        .get_part_rels(main)
        .unwrap()
        .items
        .iter()
        .find(|relation| relation.rel_type == oxml_opc::relationship::rel_types::FOOTNOTES)
        .unwrap();
    let note_part = oxml_opc::OpcPackage::resolve_rel_target(main, &relation.target);
    let mut xml = std::str::from_utf8(package.get_part(&note_part).unwrap())
        .unwrap()
        .to_owned();
    for (label, extra) in [
        (
            "Graph A",
            r#"<w:r><w:footnoteReference w:id="3"/></w:r><w:r><w:footnoteReference w:id="4"/></w:r>"#,
        ),
        ("Graph B", r#"<w:r><w:footnoteReference w:id="2"/></w:r>"#),
    ] {
        let needle = format!(">{label}</w:t></w:r>");
        assert_eq!(xml.matches(&needle).count(), 1);
        xml = xml.replacen(&needle, &format!("{needle}{extra}"), 1);
    }
    package.set_part(&note_part, xml.into_bytes());
    let mut input = Cursor::new(Vec::new());
    package.write_to(&mut input).unwrap();
    let mut document = Document::from_bytes(&input.into_inner()).unwrap();
    F339_NOTE_GRAPH_WORK.with(|slot| {
        assert!(
            slot.replace(Some(TemplateNoteGraphWork::default()))
                .is_none()
        );
    });
    let status = document.render_template_versioned(&serde_json::json!({"items":["one","two"]}), 1);
    let work = F339_NOTE_GRAPH_WORK.with(|slot| slot.take()).unwrap();
    assert_eq!(status.unwrap(), 3);
    let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
    let notes = reopened.footnotes();
    assert_eq!(notes.len(), 9);
    for (id, expected) in [(4, "Exit"), (7, "Exit one"), (10, "Exit two")] {
        assert_eq!(
            notes.iter().find(|(seen, _)| *seen == id).unwrap().1.trim(),
            expected
        );
    }

    // Three exact positive graph searches for the original owners, followed
    // by the same size graph for each of two actual imports.
    eprintln!("F339 actual route work {work:?}");
    assert_eq!(work.searches, 9);
    assert_eq!(work.distance_slot_reads, 156);
    assert_eq!(work.maximum_vertices, 4);
    assert_eq!(work.maximum_edges, 4);
    assert_eq!(work.settled, 30);
    assert_eq!(work.incoming_edges, 30);
    assert_eq!(work.candidate_routes, 18);
    assert_eq!(work.reachability_pops, 27);
    assert_eq!(work.blocked_path_revisits, 3);
    assert_eq!(work.maximum_frontier, 2);
    // Count the actual directed and reverse vector capacities, in elements.
    assert!(work.maximum_adjacency_slots >= 2 * work.maximum_edges);
    assert!(work.maximum_distance_slots >= work.maximum_vertices);
    assert!(work.maximum_frontier_slots >= work.maximum_frontier);
    assert!(work.maximum_sets_slots >= 3 * work.maximum_vertices);
}

#[cfg(test)]
#[test]
fn f339_rejects_dropped_actual_related_scope_before_callbacks() {
    use oxml_opc::{OpcPackage, relationship::rel_types};
    use std::io::Cursor;
    const MAIN: &str = "/word/document.xml";
    let mut seed = Document::new();
    seed.add_paragraph("Seed");
    seed.set_header("HEADER-SEED");
    assert_eq!(seed.add_footnote("{{ item }}"), 2);
    let mut package = OpcPackage::from_reader(Cursor::new(seed.to_bytes().unwrap())).unwrap();
    let relationships = package.get_part_rels(MAIN).unwrap();
    let relation = relationships.get_by_type(rel_types::HEADER).unwrap();
    let header = OpcPackage::resolve_rel_target(MAIN, &relation.target);
    let main = std::str::from_utf8(package.get_part(MAIN).unwrap()).unwrap();
    let opening = main.find("<w:body>").unwrap() + "<w:body>".len();
    let closing = main.find("</w:body>").unwrap();
    let section = &main[main.rfind("<w:sectPr").unwrap()..closing];
    let main = format!(
        concat!(
            "{}<w:p><w:r><w:t>{{{{ title }}}}</w:t></w:r></w:p>",
            "<w:p><w:r><w:t>{{% for entry in entries %}}</w:t></w:r></w:p>",
            r#"<w:p><w:bookmarkStart w:id="3" w:name="Loop"/><w:r><w:t>Body</w:t></w:r><w:bookmarkEnd w:id="3"/></w:p>"#,
            "<w:p><w:pPr>{}</w:pPr></w:p>",
            "<w:p><w:r><w:t>{{% endfor %}}</w:t></w:r></w:p><w:sectPr/>{}"
        ),
        &main[..opening],
        section,
        &main[closing..]
    );
    package.set_part(MAIN, main.into_bytes());
    let raw = std::str::from_utf8(package.get_part(&header).unwrap()).unwrap();
    let marker = "<w:r><w:t>HEADER-SEED</w:t></w:r>";
    assert_eq!(raw.matches(marker).count(), 1);
    let raw = raw.replacen(marker, concat!(
        r#"<w:fldSimple w:instr=" REF Loop \h "><w:r><w:t>Reference result</w:t></w:r></w:fldSimple>"#,
        "</w:p><w:p><w:r><w:t>{% for item in header_items %}</w:t></w:r>",
        r#"</w:p><w:p><w:r><w:footnoteReference w:id="2"/></w:r>"#,
        "</w:p><w:p><w:r><w:t>{% endfor %}</w:t></w:r>"
    ), 1);
    package.set_part(&header, raw.into_bytes());
    let mut input = Cursor::new(Vec::new());
    package.write_to(&mut input).unwrap();
    let input = input.into_inner();
    let data = serde_json::json!({"title":"Visible body","entries":["a","b"],"header_items":["H"]});
    let mut document = Document::from_bytes(&input).unwrap();
    let before = document.to_bytes().unwrap();
    let mut delivered = Vec::new();
    let held = document.story_range_paragraphs().unwrap();
    for (drop_source, refuse_metadata, expected) in [
        (
            true,
            false,
            "selected related note dependency has no checked grammar owner",
        ),
        (
            true,
            true,
            "selected related note dependency has no checked grammar owner",
        ),
        (false, true, "copied related note owner allocation failed"),
    ] {
        F339_DROP_REACHED_RELATED_SOURCE.set(drop_source);
        crate::field::F352_REFUSE_COPIED_RELATED_METADATA.set(refuse_metadata);
        let error = document
            .render_template_with_formatter(&data, &mut |context, value| {
                delivered.push((
                    context.occurrence,
                    context.location.clone(),
                    value.text.clone(),
                ));
                Ok(())
            })
            .unwrap_err();
        assert!(!F339_DROP_REACHED_RELATED_SOURCE.get());
        assert!(!crate::field::F352_REFUSE_COPIED_RELATED_METADATA.get());
        assert!(error.to_string().contains(expected), "{error}");
        assert!(delivered.is_empty());
        assert_eq!(document.to_bytes().unwrap(), before);
        assert_eq!(document.story_range_paragraphs().unwrap(), held);
    }
    assert_eq!(
        document
            .render_template_with_formatter(&data, &mut |context, value| {
                delivered.push((
                    context.occurrence,
                    context.location.clone(),
                    value.text.clone(),
                ));
                Ok(())
            })
            .unwrap(),
        7
    );
    assert_eq!(
        delivered
            .iter()
            .map(|(index, place, value)| (*index, place.story().kind(), value.as_str()))
            .collect::<Vec<_>>(),
        [
            (0, crate::StoryKind::Body, "Visible body"),
            (1, crate::StoryKind::Footnote, ""),
            (2, crate::StoryKind::Footnote, ""),
            (3, crate::StoryKind::Footnote, ""),
            (4, crate::StoryKind::Footnote, "H"),
            (5, crate::StoryKind::Footnote, "H"),
            (6, crate::StoryKind::Footnote, "H"),
        ]
    );
    let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
    assert_eq!(reopened.footnotes().len(), 6);
}

#[cfg(test)]
#[test]
fn f339_earlier_active_path_precedes_later_unselected_note_observation() {
    let mut seed = Document::new();
    let note = seed.add_footnote("Note {{ title }}");
    seed.add_paragraph("{{ title }}");
    seed.add_paragraph("{% if include_note %}");
    let mut later = seed.add_paragraph(&format!("Later scoped paragraph {}", "p".repeat(8192)));
    later.add_footnote_ref(note);
    drop(later);
    seed.add_paragraph("{% endif %}");
    let input = seed.to_bytes().unwrap();
    let mut document = Document::from_bytes(&input).unwrap();
    let before = document.to_bytes().unwrap();
    let mut callbacks = Vec::new();
    F339_NOTE_IDENTITY_READS.set(0);
    F339_RAW_NOTE_SCANS.set(0);
    let error = document
        .render_template_with_formatter(
            &serde_json::json!({"include_note":false}),
            &mut |context, value| {
                callbacks.push((
                    context.occurrence,
                    context.location.story().kind(),
                    value.text.clone(),
                ));
                Ok(())
            },
        )
        .unwrap_err();
    assert!(
        error.to_string().contains("missing template path"),
        "{error}"
    );
    assert_eq!(F339_NOTE_IDENTITY_READS.get(), 0);
    assert_eq!(F339_RAW_NOTE_SCANS.get(), 0);
    assert!(callbacks.is_empty());
    assert_eq!(document.to_bytes().unwrap(), before);

    assert_eq!(
        document
            .render_template_with_formatter(
                &serde_json::json!({"title":"Visible","include_note":false}),
                &mut |context, value| {
                    callbacks.push((
                        context.occurrence,
                        context.location.story().kind(),
                        value.text.clone(),
                    ));
                    Ok(())
                }
            )
            .unwrap(),
        2
    );
    assert!(F339_NOTE_IDENTITY_READS.get() > 0);
    assert_eq!(F339_RAW_NOTE_SCANS.get(), 1);
    assert_eq!(
        callbacks,
        [
            (0, crate::StoryKind::Body, "Visible".to_owned()),
            (1, crate::StoryKind::Footnote, "Visible".to_owned())
        ]
    );
    let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
    assert_eq!(reopened.footnotes(), [(note, " Note Visible".to_owned())]);
    assert!(
        !reopened
            .part_xml("/word/document.xml")
            .unwrap()
            .contains("Later scoped paragraph")
    );
}
