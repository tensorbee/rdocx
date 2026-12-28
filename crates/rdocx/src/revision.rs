//! Native tracked-revision inspection and atomic resolution.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::ops::Range;

use quick_xml::events::{BytesStart, Event};
use quick_xml::{Reader, XmlVersion};
pub use rdocx_oxml::RevisionKind;
use rdocx_oxml::properties::structural_shell_property_is_modeled;
use rdocx_oxml::text::CT_P;
use rdocx_oxml::{CT_Document, CT_Revision};
use sha2::{Digest, Sha256};

use crate::{Document, Error, ParagraphRef, Result, StoryId};

const WORD_NS: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
pub(crate) const TRACKED_MOVE_NAME_PREFIX: &str = "rdocx-move-";

type NamespaceScope = HashMap<String, String>;
type NamespaceDeclarations = Vec<(String, String)>;
type ResolvedStoryLeaves = (Vec<u8>, usize, Vec<Option<Range<usize>>>);

/// Whether a tracked revision takes its text out of the accepted view, as a
/// deletion or a move away does. The exporters leave that text out.
pub(crate) fn revision_removes_text(revision: &CT_Revision) -> bool {
    matches!(
        revision.kind(),
        RevisionKind::Deletion | RevisionKind::MoveFrom
    )
}

/// The content of a tracked insertion or move in, which the exporters write in
/// place. None for an empty one, and for a deletion, a move away or a property
/// change.
pub(crate) fn accepted_revision_content(revision: &CT_Revision) -> Option<&CT_P> {
    matches!(
        revision.kind(),
        RevisionKind::Insertion | RevisionKind::MoveTo
    )
    .then(|| revision.content_paragraph())
    .flatten()
}

/// Whether the preserved paragraph child `paragraph.extra_xml[index]` is the
/// source of one of the typed `paragraph.revisions`, which the exporters read
/// through the revision instead.
pub(crate) fn raw_is_typed_revision(paragraph: &CT_P, index: usize) -> bool {
    let run_index = paragraph.extra_xml[index].0;
    let slot = paragraph.extra_xml[..index]
        .iter()
        .filter(|(at, _)| *at == run_index)
        .count();
    paragraph
        .revisions
        .iter()
        .any(|(at, revision_slot, _)| *at == run_index && *revision_slot == slot)
}

/// An immutable view of one tracked revision in the main document.
#[derive(Debug, Clone, Copy)]
pub struct RevisionRef<'a> {
    pub(crate) inner: &'a CT_Revision,
}

impl RevisionRef<'_> {
    pub fn id(&self) -> i32 {
        self.inner.id()
    }

    pub fn author(&self) -> &str {
        self.inner.author()
    }

    pub fn timestamp(&self) -> Option<&str> {
        self.inner.timestamp()
    }

    pub fn kind(&self) -> RevisionKind {
        self.inner.kind()
    }

    /// Return the insertion content as a paragraph reader projection.
    ///
    /// This retains runs, hyperlinks, fields, and preserved XML in their
    /// original inline order. Non-insertion revisions return `None`.
    pub fn insertion_paragraph(&self) -> Option<ParagraphRef<'_>> {
        if !matches!(
            self.inner.kind(),
            RevisionKind::Insertion | RevisionKind::MoveTo
        ) {
            return None;
        }
        self.inner
            .content_paragraph()
            .map(|inner| ParagraphRef { inner })
    }
}

/// One owned tracked revision and the Word story that holds it.
///
/// [`Document::story_revisions`] returns one snapshot for each revision
/// element that accepting or rejecting every revision resolves.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct StoryRevision {
    story: StoryId,
    id: i32,
    author: String,
    timestamp: Option<String>,
    kind: RevisionKind,
    text: String,
}

type DrawingDebtSlots = Vec<(usize, &'static str, NamespaceDeclarations)>;
type DrawingDebtRanges = Vec<Option<Range<usize>>>;

// Plain operation-local transport, never a Source/model owner.
pub(crate) struct DrawingDebtReceiver {
    rows: Vec<serde_json::Value>,
    pending: Option<Error>,
    selected_locator: bool,
    prepared: Vec<DrawingDebtPart>,
    settled_moves: Vec<SettledMoveDrawing>,
}

struct DrawingDebtPart {
    part: String,
    // One slot per actually selected whole source run, ordered in source.
    slots: DrawingDebtSlots,
    rendered: Option<(DrawingDebtRanges, Vec<u8>)>,
}

fn drawing_move_record(
    row: &serde_json::Value,
) -> Result<Option<crate::comparison::MoveDrawingDebt>> {
    let Some(moved) = crate::comparison::drawing_move_row(row) else {
        return Ok(None);
    };
    for side in ["old", "new"] {
        let fields = [
            "range",
            "hash",
            "revision",
            "author",
            "timestamp",
            "pending",
        ];
        if row[side].as_object().is_none_or(|object| {
            object.len() != fields.len() || fields.iter().any(|key| !object.contains_key(*key))
        }) {
            return Err(Error::Other(
                "drawing inverse move side schema is invalid".into(),
            ));
        }
    }
    let old = drawing_record_metadata(&row["old"], RevisionKind::MoveFrom)?;
    let new = drawing_record_metadata(&row["new"], RevisionKind::MoveTo)?;
    if old.id != new.id
        || old.author != new.author
        || old.timestamp != new.timestamp
        || old.timestamp.is_none()
    {
        return Err(Error::Other(
            "drawing inverse move metadata is not paired".into(),
        ));
    }
    Ok(Some(moved))
}

struct SettledMoveDrawing {
    part: String,
    part_hash: Vec<u8>,
    range: Range<usize>,
    run_hash: Vec<u8>,
    context: NamespaceDeclarations,
    literal: String,
    graph: crate::comparison::DrawingPictureGraph,
    move_id: i32,
    locator: String,
}

fn move_pair_remains(xml: &[u8], id: i32) -> Result<bool> {
    let mut reader = quick_xml::NsReader::from_reader(xml);
    loop {
        let (namespace, event) = reader.read_resolved_event().map_err(xml_error)?;
        match event {
            Event::Start(root) | Event::Empty(root)
                if matches!(namespace, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == WORD_NS.as_bytes())
                    && matches!(root.local_name().as_ref(), b"moveFrom" | b"moveTo") =>
            {
                for attribute in root.attributes() {
                    let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
                    let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
                    if matches!(namespace, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == WORD_NS.as_bytes())
                        && local.as_ref() == b"id"
                    {
                        let value = attribute
                            .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                            .map_err(|error| Error::Other(error.to_string()))?;
                        if value.parse::<i32>().ok() == Some(id) {
                            return Ok(true);
                        }
                    }
                }
            }
            Event::Eof => return Ok(false),
            _ => {}
        }
    }
}

fn settled_move_run<'a>(
    source: &'a [u8],
    range: &Range<usize>,
) -> Result<(NamespaceDeclarations, &'a str)> {
    let tree = XmlTree::parse(source)?;
    let (index, run) = tree
        .elements
        .iter()
        .enumerate()
        .find(|(_, element)| element.start == range.start && element.end == range.end)
        .ok_or_else(|| {
            Error::Other("settled move range is not its actual complete owner".into())
        })?;
    if !run.word
        || run.local != "r"
        || !tree.semantic_element(index)
        || !run.parent.is_some_and(|parent| {
            tree.elements[parent].word
                && tree.elements[parent].local == "p"
                && tree.elements[parent].parent.is_some_and(|body| {
                    tree.elements[body].word && tree.elements[body].local == "body"
                })
        })
    {
        return Err(Error::Other(
            "settled move has no actual main-body run".into(),
        ));
    }
    let context = run
        .parent
        .map(|parent| tree.source_scope(parent))
        .unwrap_or_default()
        .into_iter()
        .map(|(prefix, uri)| {
            (
                if prefix.is_empty() {
                    "xmlns".into()
                } else {
                    format!("xmlns:{prefix}")
                },
                uri,
            )
        })
        .collect();
    let raw = source
        .get(range.clone())
        .ok_or_else(|| Error::Other("settled move exceeds its actual part".into()))?;
    Ok((
        context,
        std::str::from_utf8(raw).map_err(|error| Error::Other(error.to_string()))?,
    ))
}

fn prepare_settled_move(
    document: &Document,
    part: &str,
    output: &[u8],
    range: Range<usize>,
    row: &serde_json::Value,
    side: &str,
) -> Result<SettledMoveDrawing> {
    let moved = drawing_move_record(row)?
        .ok_or_else(|| Error::Other("settled move record disappeared".into()))?;
    let which = usize::from(side == "new");
    let literal = if which == 0 {
        moved.from_literal.clone()
    } else {
        moved.to_literal.clone()
    };
    let (context, raw) = settled_move_run(output, &range)?;
    let (span, embed) = crate::comparison::move_picture_publication(raw, &context)
        .ok_or_else(|| Error::Other("settled move lost its actual inline picture".into()))?;
    let metadata = drawing_record_metadata(&row["old"], RevisionKind::MoveFrom)?;
    if raw.get(span) != Some(literal.as_str())
        || embed != moved.graphs[which].embed
        || crate::comparison::qualified_drawing_id_counts(output)?.get(&moved.original_id)
            != Some(&1)
        || move_pair_remains(output, metadata.id)?
        || crate::comparison::drawing_picture_graph(&document.package, part, &embed).as_ref()
            != Some(&moved.graphs[which])
    {
        return Err(Error::Other(
            "settled move ID, graph or removed-half proof changed".into(),
        ));
    }
    let tree = XmlTree::parse(output)?;
    let locator = drawing_record_string(row, "locator")?.to_owned();
    if tree
        .drawing_debt
        .iter()
        .any(|(_, value)| value.as_ref().is_ok_and(|value| value == &locator))
    {
        return Err(Error::Other(
            "settled move still has its pending marker".into(),
        ));
    }
    Ok(SettledMoveDrawing {
        part: part.to_owned(),
        part_hash: Sha256::digest(output).to_vec(),
        range,
        run_hash: Sha256::digest(raw.as_bytes()).to_vec(),
        context,
        literal,
        graph: moved.graphs[which].clone(),
        move_id: metadata.id,
        locator,
    })
}

impl SettledMoveDrawing {
    fn validate(&self, document: &Document) -> Result<()> {
        let source = document
            .package
            .get_part(&self.part)
            .ok_or_else(|| Error::Other("settled move final part disappeared".into()))?;
        if &Sha256::digest(source)[..] != self.part_hash.as_slice() {
            return Err(Error::Other(
                "settled move final part changed during reopen".into(),
            ));
        }
        let (context, raw) = settled_move_run(source, &self.range)?;
        let (span, embed) = crate::comparison::move_picture_publication(raw, &context)
            .ok_or_else(|| Error::Other("settled move reopened picture is unproved".into()))?;
        let id = self
            .literal
            .parse::<u32>()
            .map_err(|_| Error::Other("settled move literal changed".into()))?;
        if context != self.context
            || &Sha256::digest(raw.as_bytes())[..] != self.run_hash.as_slice()
            || raw.get(span) != Some(self.literal.as_str())
            || embed != self.graph.embed
            || crate::comparison::qualified_drawing_id_counts(source)?.get(&id) != Some(&1)
            || move_pair_remains(source, self.move_id)?
            || crate::comparison::drawing_picture_graph(&document.package, &self.part, &embed)
                .as_ref()
                != Some(&self.graph)
        {
            return Err(Error::Other(
                "settled move reopened owner or graph changed".into(),
            ));
        }
        let tree = XmlTree::parse(source)?;
        if tree
            .drawing_debt
            .iter()
            .any(|(_, value)| value.as_ref().is_ok_and(|value| value == &self.locator))
        {
            return Err(Error::Other(
                "settled move reopened pending marker survived".into(),
            ));
        }
        Ok(())
    }
}

fn drawing_extended_record(
    row: &serde_json::Value,
) -> Result<Option<crate::comparison::ExtendedDrawingDebt>> {
    let Some(value) = row.get("extended") else {
        return Ok(None);
    };
    const ROW_FIELDS: [&str; 13] = [
        "part",
        "role",
        "source_hash",
        "locator",
        "old",
        "new",
        "marker_prefix",
        "mc_prefix",
        "ignorable_key",
        "preserve_key",
        "prior_ignorable",
        "prior_preserve",
        "extended",
    ];
    if row.as_object().is_none_or(|object| {
        object.len() != ROW_FIELDS.len()
            || ROW_FIELDS.iter().any(|name| !object.contains_key(*name))
    }) {
        return Err(Error::Other(
            "drawing inverse extended row schema is invalid".into(),
        ));
    }
    crate::comparison::ExtendedDrawingDebt::from_record(value).map(Some)
}

fn drawing_record_string<'a>(row: &'a serde_json::Value, name: &str) -> Result<&'a str> {
    row.get(name)
        .and_then(serde_json::Value::as_str)
        .ok_or_else(|| Error::Other(format!("drawing inverse field {name} is invalid")))
}

fn drawing_record_u32(row: &serde_json::Value, name: &str) -> Result<u32> {
    row.get(name)
        .and_then(serde_json::Value::as_u64)
        .and_then(|value| u32::try_from(value).ok())
        .ok_or_else(|| Error::Other(format!("drawing inverse number {name} is invalid")))
}

fn drawing_record_range(side: &serde_json::Value) -> Result<Option<Range<usize>>> {
    let raw = side
        .get("range")
        .ok_or_else(|| Error::Other("drawing inverse range is missing".into()))?;
    if raw.is_null() {
        return Ok(None);
    }
    let items = raw
        .as_array()
        .filter(|items| items.len() == 2)
        .ok_or_else(|| Error::Other("drawing inverse range is invalid".into()))?;
    let start = items[0]
        .as_u64()
        .and_then(|n| usize::try_from(n).ok())
        .ok_or_else(|| Error::Other("drawing inverse range start overflows".into()))?;
    let end = items[1]
        .as_u64()
        .and_then(|n| usize::try_from(n).ok())
        .ok_or_else(|| Error::Other("drawing inverse range end overflows".into()))?;
    if start >= end {
        return Err(Error::Other("drawing inverse range is empty".into()));
    }
    Ok(Some(start..end))
}

fn drawing_record_metadata(
    side: &serde_json::Value,
    kind: RevisionKind,
) -> Result<RevisionMetadata> {
    let id = drawing_record_u32(side, "revision")?;
    let id =
        i32::try_from(id).map_err(|_| Error::Other("drawing inverse revision overflows".into()))?;
    let timestamp = match side.get("timestamp") {
        Some(serde_json::Value::Null) => None,
        Some(value) => Some(
            value
                .as_str()
                .ok_or_else(|| Error::Other("drawing inverse timestamp is invalid".into()))?
                .to_owned(),
        ),
        None => return Err(Error::Other("drawing inverse timestamp is missing".into())),
    };
    Ok(RevisionMetadata {
        id,
        kind,
        author: drawing_record_string(side, "author")?.to_owned(),
        timestamp,
    })
}

fn drawing_record_hash_matches(value: &serde_json::Value, bytes: &[u8]) -> bool {
    let actual = Sha256::digest(bytes);
    value.as_array().is_some_and(|items| {
        items.len() == actual.len()
            && items
                .iter()
                .zip(actual.iter())
                .all(|(item, byte)| item.as_u64() == Some(u64::from(*byte)))
    })
}

fn validate_drawing_debt_mc(
    tree: &XmlTree<'_>,
    index: usize,
    row: &serde_json::Value,
) -> Result<()> {
    const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    let element = &tree.elements[index];
    let marker = drawing_record_string(row, "marker_prefix")?;
    let mc = drawing_record_string(row, "mc_prefix")?;
    if mc.is_empty() && !(row["prior_ignorable"].is_string() && row["prior_preserve"].is_string()) {
        return Err(Error::Other(
            "drawing inverse omitted MC prefix without prior MC attributes".into(),
        ));
    }
    let mut required_decls = vec![(marker, crate::comparison::DRAWING_DEBT_NS)];
    if !mc.is_empty() {
        required_decls.push((mc, MC));
    }
    for (prefix, uri) in required_decls {
        if element
            .namespace_declarations
            .iter()
            .filter(|(name, value)| name == prefix && value == uri)
            .count()
            != 1
        {
            return Err(Error::Other(
                "drawing inverse owned namespace declaration changed".into(),
            ));
        }
    }
    let scope = tree.source_scope(index);
    let mut reader = Reader::from_reader(&tree.source[element.start..element.open_end]);
    let Event::Start(start) = reader.read_event().map_err(xml_error)? else {
        return Err(Error::Other(
            "drawing inverse marker lacks a complete run opening".into(),
        ));
    };
    let mut found = [false; 3];
    for attribute in start.attributes() {
        let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
        let key = std::str::from_utf8(attribute.key.as_ref())
            .map_err(|error| Error::Other(error.to_string()))?;
        let Some((prefix, local)) = key.split_once(':') else {
            continue;
        };
        let uri = scope
            .iter()
            .find(|(name, _)| name == prefix)
            .map(|(_, uri)| uri.as_str());
        let (slot, expected) =
            if uri == Some(crate::comparison::DRAWING_DEBT_NS) && local == "pending" {
                if prefix != marker {
                    return Err(Error::Other(
                        "drawing inverse owned marker prefix changed".into(),
                    ));
                }
                (0, drawing_record_string(row, "locator")?.to_owned())
            } else if uri == Some(MC) && matches!(local, "Ignorable" | "PreserveAttributes") {
                let (slot, field, prior, token) = if local == "Ignorable" {
                    (1, "ignorable_key", "prior_ignorable", marker.to_owned())
                } else {
                    (
                        2,
                        "preserve_key",
                        "prior_preserve",
                        format!("{marker}:pending"),
                    )
                };
                if key != drawing_record_string(row, field)? {
                    return Err(Error::Other(
                        "drawing inverse MC attribute owner changed".into(),
                    ));
                }
                let expected = match row.get(prior) {
                    Some(serde_json::Value::Null) => token,
                    Some(value) => format!(
                        "{} {token}",
                        value.as_str().ok_or_else(|| Error::Other(
                            "drawing inverse MC prior is invalid".into()
                        ))?
                    ),
                    None => return Err(Error::Other("drawing inverse MC prior is missing".into())),
                };
                (slot, expected)
            } else {
                continue;
            };
        if found[slot] {
            return Err(Error::Other(
                "drawing inverse expanded marker/MC attribute is duplicated".into(),
            ));
        }
        found[slot] = true;
        let (_, begin, end) = crate::field::attribute_source_span(
            &tree.source[element.start..element.open_end],
            attribute.key.as_ref(),
        )
        .ok_or_else(|| Error::Other("drawing inverse exact attribute source is absent".into()))?;
        if tree.source.get(element.start + begin..element.start + end) != Some(expected.as_bytes())
        {
            return Err(Error::Other(
                "drawing inverse marker/MC token data changed".into(),
            ));
        }
    }
    if found != [true; 3] {
        return Err(Error::Other(
            "drawing inverse required marker/MC attributes are missing".into(),
        ));
    }
    Ok(())
}

// An editor can keep the custom XML relationship while changing its target
// and stripping the physical occurrence marker. The retained root establishes
// missing inverse evidence, without granting authority to any relocated row.
fn has_relocated_drawing_debt(document: &Document) -> bool {
    use crate::comparison::{COMMENT_COMPARISON_REL, DRAWING_DEBT_NS, is_drawing_debt_part};
    use quick_xml::name::PrefixDeclaration;

    let owner = &document.doc_part_name;
    let Some(relationships) = document.package.get_part_rels(owner) else {
        return false;
    };
    let mut targets = relationships
        .items
        .iter()
        .filter(|relationship| {
            relationship.rel_type == COMMENT_COMPARISON_REL
                && crate::document::relationship_is_internal(relationship)
        })
        .map(|relationship| oxml_opc::OpcPackage::resolve_rel_target(owner, &relationship.target))
        .filter(|target| !is_drawing_debt_part(target))
        .peekable();
    let Some(first) = targets.next() else {
        return false;
    };
    let several_targets = targets.peek().is_some();
    // A single target uses the ordinary lookup. For several targets, reuse
    // the operation-local index to avoid rescanning the package for each one.
    let lookup = several_targets
        .then(|| document.package.try_lookup())
        .flatten();
    let mut inspected = HashSet::new();
    std::iter::once(first).chain(targets).any(|target| {
        if inspected.contains(&target) {
            return false;
        }
        let raw = lookup.as_ref().map_or_else(
            || document.package.get_part(&target),
            |lookup| lookup.get_part(&target),
        );
        let is_owned = raw.is_some_and(|raw| {
            let mut reader = quick_xml::Reader::from_reader(raw);
            loop {
                match reader.read_event() {
                    Ok(Event::Start(root) | Event::Empty(root)) => {
                        let (local, prefix) = root.name().decompose();
                        if local.as_ref() != b"drawingIdDebt"
                            || prefix.is_some_and(|p| matches!(p.as_ref(), b"xml" | b"xmlns"))
                        {
                            return false;
                        }
                        let mut owned = false;
                        for attribute in root.attributes() {
                            let Ok(attribute) = attribute else {
                                return false;
                            };
                            let Ok(value) = attribute.decoded_and_normalized_value(
                                XmlVersion::Implicit1_0,
                                reader.decoder(),
                            ) else {
                                return false;
                            };
                            match (prefix, attribute.key.as_namespace_binding()) {
                                (_, Some(PrefixDeclaration::Named(b"xmlns"))) => {
                                    return false;
                                }
                                (_, Some(PrefixDeclaration::Named(b"xml")))
                                    if value != "http://www.w3.org/XML/1998/namespace" =>
                                {
                                    return false;
                                }
                                (None, Some(PrefixDeclaration::Default)) => {
                                    owned = value == DRAWING_DEBT_NS;
                                }
                                (Some(prefix), Some(PrefixDeclaration::Named(name)))
                                    if prefix.as_ref() == name =>
                                {
                                    owned = value == DRAWING_DEBT_NS;
                                }
                                _ => {}
                            }
                        }
                        return owned;
                    }
                    Ok(Event::Decl(_) | Event::PI(_) | Event::Comment(_)) => {}
                    Ok(Event::Text(text)) if text.iter().all(u8::is_ascii_whitespace) => {}
                    _ => return false,
                }
            }
        });
        if !is_owned && several_targets && inspected.try_reserve(1).is_ok() {
            inspected.insert(target);
        }
        is_owned
    })
}

impl DrawingDebtReceiver {
    fn read(document: &Document) -> Self {
        let result = (|| -> Result<Vec<serde_json::Value>> {
            let mut debt_parts = document
                .package
                .parts
                .iter()
                .filter(|(part, _)| crate::comparison::is_drawing_debt_part(part));
            let Some((_, raw)) = debt_parts.next() else {
                return Ok(Vec::new());
            };
            if debt_parts.next().is_some() {
                return Err(Error::Other(
                    "drawing inverse package part is duplicated".into(),
                ));
            }
            let mut overrides = document
                .package
                .content_types
                .overrides
                .iter()
                .filter(|(part, _)| crate::comparison::is_drawing_debt_part(part));
            let valid_override = overrides
                .next()
                .is_some_and(|(_, content)| content == "application/xml")
                && overrides.next().is_none();
            if !valid_override {
                return Err(Error::Other(
                    "drawing inverse content-type override is missing".into(),
                ));
            }
            if document
                .package
                .package_rels
                .items
                .iter()
                .any(|relationship| {
                    crate::document::relationship_is_internal(relationship)
                        && crate::comparison::is_drawing_debt_part(
                            &oxml_opc::OpcPackage::resolve_rel_target("/", &relationship.target),
                        )
                })
            {
                return Err(Error::Other(
                    "drawing inverse package-root ownership is ambiguous".into(),
                ));
            }
            let mut relationships =
                document
                    .package
                    .part_rels
                    .iter()
                    .flat_map(|(owner, relationships)| {
                        relationships
                            .items
                            .iter()
                            .filter(move |relationship| {
                                crate::document::relationship_is_internal(relationship)
                                    && crate::comparison::is_drawing_debt_part(
                                        &oxml_opc::OpcPackage::resolve_rel_target(
                                            owner,
                                            &relationship.target,
                                        ),
                                    )
                            })
                            .map(move |relationship| (owner, relationship))
                    });
            let valid = relationships.next().is_some_and(|(owner, relationship)| {
                owner == &document.doc_part_name
                    && relationship.rel_type == crate::comparison::COMMENT_COMPARISON_REL
            });
            if !valid || relationships.next().is_some() {
                return Err(Error::Other(
                    "drawing inverse relationship is missing or ambiguous".into(),
                ));
            }
            let encoded = std::str::from_utf8(raw)
                .map_err(|error| Error::Other(error.to_string()))?
                .strip_prefix(crate::comparison::DRAWING_DEBT_OPEN)
                .and_then(|value| value.strip_suffix(crate::comparison::DRAWING_DEBT_CLOSE))
                .ok_or_else(|| Error::Other("drawing inverse root is invalid".into()))?;
            use base64::Engine;
            let decoded = base64::engine::general_purpose::STANDARD
                .decode(encoded)
                .map_err(|error| Error::Other(error.to_string()))?;
            let record: serde_json::Value = serde_json::from_slice(&decoded)
                .map_err(|error| Error::Other(error.to_string()))?;
            let version = record.get("version").and_then(serde_json::Value::as_u64);
            if !matches!(version, Some(1..=3)) {
                return Err(Error::Other(
                    "drawing inverse version is unsupported".into(),
                ));
            }
            let rows = record
                .get("rows")
                .and_then(serde_json::Value::as_array)
                .filter(|rows| !rows.is_empty())
                .ok_or_else(|| Error::Other("drawing inverse rows are missing".into()))?;
            let extended_rows = rows.iter().any(|row| row.get("extended").is_some());
            let move_rows = rows.iter().any(crate::comparison::drawing_row_is_move);
            if version
                != Some(if move_rows {
                    3
                } else if extended_rows {
                    2
                } else {
                    1
                })
            {
                return Err(Error::Other(
                    "drawing inverse version is unsupported".into(),
                ));
            }
            if (extended_rows || move_rows)
                && record.as_object().is_none_or(|object| object.len() != 2)
            {
                return Err(Error::Other(
                    "drawing inverse extended envelope is invalid".into(),
                ));
            }
            for row in rows {
                if let Some(moved) = drawing_move_record(row)? {
                    if drawing_record_string(row, "part")? != document.doc_part_name
                        || drawing_record_string(row, "role")? != "document"
                        || ["old", "new"]
                            .iter()
                            .any(|side| row[*side]["pending"].as_bool() != Some(true))
                    {
                        return Err(Error::Other(
                            "drawing inverse move role or pending pair is invalid".into(),
                        ));
                    }
                    for picture in &moved.graphs {
                        if crate::comparison::drawing_picture_graph(
                            &document.package,
                            &document.doc_part_name,
                            &picture.embed,
                        )
                        .as_ref()
                            != Some(picture)
                        {
                            return Err(Error::Other("drawing inverse move graph is stale".into()));
                        }
                    }
                    continue;
                }
                if row["old"]["pending"].as_bool() != Some(true)
                    && row["new"]["pending"].as_bool() != Some(true)
                {
                    return Err(Error::Other(
                        "drawing inverse row has no pending revision side".into(),
                    ));
                }
                let Some(extended) = drawing_extended_record(row)? else {
                    continue;
                };
                if drawing_record_string(row, "part")? != document.doc_part_name
                    || drawing_record_string(row, "role")? != "document"
                {
                    return Err(Error::Other(
                        "drawing inverse extended role is outside the main part".into(),
                    ));
                }
                if let Some(pictures) = &extended.pictures {
                    for (side, picture) in ["old", "new"].into_iter().zip(pictures) {
                        if drawing_record_range(&row[side])?.is_some()
                            && crate::comparison::drawing_picture_graph(
                                &document.package,
                                &document.doc_part_name,
                                &picture.embed,
                            )
                            .as_ref()
                                != Some(picture)
                        {
                            return Err(Error::Other(
                                "drawing inverse extended picture graph is stale".into(),
                            ));
                        }
                    }
                }
            }
            Ok(rows.clone())
        })()
        .and_then(|rows| {
            if has_relocated_drawing_debt(document) {
                Err(Error::Other(
                    "drawing inverse record moved from its owned package part".into(),
                ))
            } else {
                Ok(rows)
            }
        });
        match result {
            Ok(rows) => Self {
                rows,
                pending: None,
                selected_locator: false,
                prepared: Vec::new(),
                settled_moves: Vec::new(),
            },
            Err(error) => Self {
                rows: Vec::new(),
                pending: Some(error),
                selected_locator: false,
                prepared: Vec::new(),
                settled_moves: Vec::new(),
            },
        }
    }

    fn prepare_tree(
        &mut self,
        tree: &XmlTree<'_>,
        part: &str,
        scope: &RevisionScope<'_>,
    ) -> Vec<usize> {
        if !self.selected_locator {
            // A locator only supplies refusal evidence. Actual parsed ancestor
            // metadata, never a stored row ID, establishes scoped selection.
            self.selected_locator = tree.drawing_debt.iter().any(|(index, _)| {
                let mut current = Some(*index);
                while let Some(index) = current {
                    let element = &tree.elements[index];
                    if element.revision.as_ref().is_some_and(|metadata| {
                        tree.semantic_element(index) && scope.matches(metadata)
                    }) {
                        return true;
                    }
                    current = element.parent;
                }
                false
            });
        }
        // All new failures are latched, retaining every original renderer Result.
        let result = self.prepare_tree_checked(tree, part);
        match result {
            Ok((selected, slots)) => {
                if !slots.is_empty() {
                    self.prepared.push(DrawingDebtPart {
                        part: part.to_owned(),
                        slots,
                        rendered: None,
                    });
                }
                selected
            }
            Err(error) => {
                if self.pending.is_none() {
                    self.pending = Some(error);
                }
                Vec::new()
            }
        }
    }

    fn prepared_move_elements(&self, part: &str, selected: &[usize]) -> HashSet<usize> {
        let Some(trace) = self.prepared.iter().find(|trace| trace.part == part) else {
            return HashSet::new();
        };
        if trace.slots.len() != selected.len() {
            return HashSet::new();
        }
        selected
            .iter()
            .zip(&trace.slots)
            .filter_map(|(element, (row, _, _))| {
                self.rows
                    .get(*row)
                    .filter(|row| crate::comparison::drawing_row_is_move(row))
                    .map(|_| *element)
            })
            .collect()
    }

    fn observe_render(&mut self, part: &str, output: &[u8], mapped: DrawingDebtRanges) {
        let Some(trace) = self.prepared.iter_mut().find(|trace| trace.part == part) else {
            return;
        };
        if trace.rendered.is_some()
            || trace.slots.len() != mapped.len()
            || mapped
                .iter()
                .flatten()
                .any(|range| range.start >= range.end || range.end > output.len())
        {
            if self.pending.is_none() {
                self.pending = Some(Error::Other(
                    "drawing inverse actual renderer handback is invalid".into(),
                ));
            }
            return;
        }
        trace.rendered = Some((mapped, Sha256::digest(output).to_vec()));
    }

    fn prepare_tree_checked(
        &self,
        tree: &XmlTree<'_>,
        part: &str,
    ) -> Result<(Vec<usize>, DrawingDebtSlots)> {
        if tree.drawing_debt_allocation_failed {
            return Err(Error::Other(
                "drawing inverse locator storage failed".into(),
            ));
        }
        let mut locators = HashMap::new();
        for (index, locator) in &tree.drawing_debt {
            let locator = locator
                .as_ref()
                .map_err(|error| Error::Other(error.clone()))?;
            let run = &tree.elements[*index];
            if !run.word
                || run.local != "r"
                || !tree.semantic_element(*index)
                || locators.insert(locator.as_str(), *index).is_some()
            {
                return Err(Error::Other(
                    "drawing inverse locator owner is invalid or duplicated".into(),
                ));
            }
        }
        let source_hash = self
            .rows
            .iter()
            .any(|row| row["part"].as_str() == Some(part))
            .then(|| serde_json::json!(Sha256::digest(tree.source).to_vec()));
        let mut selected = Vec::new();
        let mut expected_markers = HashSet::new();
        for (row_index, row) in self.rows.iter().enumerate() {
            if drawing_record_string(row, "part")? != part {
                continue;
            }
            if drawing_record_string(row, "role")? != tree.elements[tree.root].local
                || !tree.elements[tree.root].word
                || !matches!(
                    tree.elements[tree.root].local.as_str(),
                    "document" | "hdr" | "ftr"
                )
                || source_hash.as_ref() != Some(&row["source_hash"])
            {
                return Err(Error::Other(
                    "drawing inverse story or input binding is stale".into(),
                ));
            }
            let moved = drawing_move_record(row)?;
            let extended = drawing_extended_record(row)?;
            let (original, temporary) = if let Some(moved) = &moved {
                (moved.original_id, moved.temporary_id)
            } else if let Some(extended) = &extended {
                let first = &extended.ids[0];
                (first.original, first.temporary)
            } else {
                (
                    drawing_record_u32(row, "original_id")?,
                    drawing_record_u32(row, "temporary_id")?,
                )
            };
            if original == temporary || temporary == 0 {
                return Err(Error::Other(
                    "drawing inverse temporary id is invalid".into(),
                ));
            }
            let old_meta = drawing_record_metadata(
                &row["old"],
                if moved.is_some() {
                    RevisionKind::MoveFrom
                } else {
                    RevisionKind::Deletion
                },
            )?;
            let new_meta = drawing_record_metadata(
                &row["new"],
                if moved.is_some() {
                    RevisionKind::MoveTo
                } else {
                    RevisionKind::Insertion
                },
            )?;
            let expected_locator = if moved.is_some() {
                crate::comparison::move_drawing_debt_locator(old_meta.id, temporary)
            } else {
                crate::comparison::drawing_debt_locator(
                    extended.is_some(),
                    old_meta.id,
                    new_meta.id,
                    temporary,
                )
            };
            let locator = drawing_record_string(row, "locator")?;
            if locator != expected_locator || !expected_markers.insert(locator) {
                return Err(Error::Other(
                    "drawing inverse locator does not match its exact row".into(),
                ));
            }
            for (side_name, metadata, expected_id) in
                [("old", old_meta, original), ("new", new_meta, temporary)]
            {
                let side = &row[side_name];
                let pending = side
                    .get("pending")
                    .and_then(serde_json::Value::as_bool)
                    .ok_or_else(|| {
                        Error::Other("drawing inverse pending state is invalid".into())
                    })?;
                let Some(range) = drawing_record_range(side)? else {
                    if pending || side_name == "new" {
                        return Err(Error::Other(
                            "drawing inverse pending run is missing".into(),
                        ));
                    }
                    continue;
                };
                let index = tree
                    .elements
                    .iter()
                    .position(|element| element.start == range.start && element.end == range.end)
                    .ok_or_else(|| {
                        Error::Other("drawing inverse range is not a whole actual run".into())
                    })?;
                let run = &tree.elements[index];
                let raw = tree.source.get(range.clone()).ok_or_else(|| {
                    Error::Other("drawing inverse run exceeds its actual source".into())
                })?;
                if !run.word
                    || run.local != "r"
                    || !tree.semantic_element(index)
                    || !drawing_record_hash_matches(&side["hash"], raw)
                {
                    return Err(Error::Other("drawing inverse run binding is stale".into()));
                }
                if pending
                    && !run.parent.is_some_and(|parent| {
                        tree.semantic_element(parent)
                            && tree.elements[parent].revision.as_ref() == Some(&metadata)
                    })
                {
                    return Err(Error::Other(
                        "drawing inverse pending revision owner changed".into(),
                    ));
                }
                if moved.is_some()
                    && !run.parent.is_some_and(|owner| {
                        tree.elements[owner].parent.is_some_and(|paragraph| {
                            tree.elements[paragraph].word
                                && tree.elements[paragraph].local == "p"
                                && tree.elements[paragraph].parent.is_some_and(|body| {
                                    tree.elements[body].word
                                        && tree.elements[body].local == "body"
                                        && tree.elements[body].parent == Some(tree.root)
                                })
                        })
                    })
                {
                    return Err(Error::Other(
                        "drawing inverse move has no direct main-body owner".into(),
                    ));
                }
                let context = run
                    .parent
                    .map(|parent| tree.source_scope(parent))
                    .unwrap_or_default();
                let context = context
                    .into_iter()
                    .map(|(prefix, uri)| {
                        (
                            if prefix.is_empty() {
                                "xmlns".to_owned()
                            } else {
                                format!("xmlns:{prefix}")
                            },
                            uri,
                        )
                    })
                    .collect::<Vec<_>>();
                let raw_str =
                    std::str::from_utf8(raw).map_err(|error| Error::Other(error.to_string()))?;
                let side = if side_name == "new" {
                    crate::comparison::DrawingDebtSide::New
                } else {
                    crate::comparison::DrawingDebtSide::Old
                };
                if let Some(moved) = &moved {
                    if moved.checked_run(raw_str, &context, side).is_none() {
                        return Err(Error::Other(
                            "drawing inverse move physical owner changed".into(),
                        ));
                    }
                } else if let Some(extended) = &extended {
                    extended.checked_run(raw_str, &context, side)?;
                } else {
                    let (_, actual_id) =
                        crate::comparison::drawing_publication_id_span(raw_str, &context)
                            .ok_or_else(|| {
                                Error::Other(
                                    "drawing inverse lacks one direct qualified drawing".into(),
                                )
                            })?;
                    if actual_id != expected_id {
                        return Err(Error::Other("drawing inverse physical id changed".into()));
                    }
                }
                if side_name == "new" {
                    validate_drawing_debt_mc(tree, index, row)?;
                }
                if side_name == "new" && locators.get(locator) != Some(&index) {
                    return Err(Error::Other(
                        "drawing inverse marker is missing or crossed".into(),
                    ));
                }
                selected.push((range, index, row_index, side_name, context));
            }
        }
        if locators
            .keys()
            .any(|locator| !expected_markers.contains(locator))
        {
            return Err(Error::Other(
                "drawing inverse locator has no exact sidecar row".into(),
            ));
        }
        selected.sort_by_key(|item| item.0.start);
        let mut previous = 0;
        for (range, ..) in &selected {
            if range.start < previous {
                return Err(Error::Other("drawing inverse source owners overlap".into()));
            }
            previous = range.end;
        }
        Ok((
            selected.iter().map(|item| item.1).collect(),
            selected
                .into_iter()
                .map(|(_, _, row, side, context)| (row, side, context))
                .collect(),
        ))
    }
}

fn drawing_remove_marker(
    run: &[u8],
    row: &serde_json::Value,
    context: &Vec<(String, String)>,
    restore: bool,
) -> Result<Vec<u8>> {
    let text = std::str::from_utf8(run).map_err(|error| Error::Other(error.to_string()))?;
    let mut reader = Reader::from_reader(run);
    let Event::Start(_) = reader.read_event().map_err(xml_error)? else {
        return Err(Error::Other(
            "drawing inverse output has no complete run".into(),
        ));
    };
    let opening = reader.buffer_position() as usize;
    let marker = drawing_record_string(row, "marker_prefix")?;
    let mc = drawing_record_string(row, "mc_prefix")?;
    let mut edits = Vec::<(Range<usize>, Vec<u8>)>::new();
    let mut expected_attrs = vec![
        (
            format!("{marker}:pending"),
            None,
            drawing_record_string(row, "locator")?.to_owned(),
        ),
        (
            format!("xmlns:{marker}"),
            None,
            crate::comparison::DRAWING_DEBT_NS.to_owned(),
        ),
    ];
    if !mc.is_empty() {
        expected_attrs.push((
            format!("xmlns:{mc}"),
            None,
            "http://schemas.openxmlformats.org/markup-compatibility/2006".to_owned(),
        ));
    }
    expected_attrs.extend([
        (
            drawing_record_string(row, "ignorable_key")?.to_owned(),
            row["prior_ignorable"].as_str(),
            row["prior_ignorable"]
                .as_str()
                .map_or_else(|| marker.to_owned(), |prior| format!("{prior} {marker}")),
        ),
        (
            drawing_record_string(row, "preserve_key")?.to_owned(),
            row["prior_preserve"].as_str(),
            row["prior_preserve"].as_str().map_or_else(
                || format!("{marker}:pending"),
                |prior| format!("{prior} {marker}:pending"),
            ),
        ),
    ]);
    for (key, prior, expected) in expected_attrs {
        let (name, start, end) =
            crate::field::attribute_source_span(&run[..opening], key.as_bytes()).ok_or_else(
                || Error::Other("drawing inverse owned output attribute is missing".into()),
            )?;
        if run.get(start..end) != Some(expected.as_bytes()) {
            return Err(Error::Other(
                "drawing inverse owned output attribute changed".into(),
            ));
        }
        if let Some(prior) = prior {
            edits.push((start..end, prior.as_bytes().to_vec()));
        } else {
            if name == 0 || run.get(name - 1) != Some(&b' ') || end + 1 > opening {
                return Err(Error::Other(
                    "drawing inverse owned attribute boundary changed".into(),
                ));
            }
            edits.push((name - 1..end + 1, Vec::new()));
        }
    }
    let moved = drawing_move_record(row)?;
    let extended = drawing_extended_record(row)?;
    if let Some(moved) = &moved {
        let span = moved
            .checked_run(text, context, crate::comparison::DrawingDebtSide::New)
            .ok_or_else(|| Error::Other("drawing inverse move output changed".into()))?;
        if restore {
            edits.push((span, moved.to_literal.as_bytes().to_vec()));
        }
    } else if let Some(extended) = &extended {
        let physical =
            extended.checked_run(text, context, crate::comparison::DrawingDebtSide::New)?;
        if restore {
            for ((span, _), entry) in physical.ids.into_iter().zip(&extended.ids) {
                edits.push((span, entry.insertion_literal.as_bytes().to_vec()));
            }
        }
    } else if restore {
        let (span, actual_id) = crate::comparison::drawing_publication_id_span(text, context)
            .ok_or_else(|| Error::Other("drawing inverse output lost its actual drawing".into()))?;
        if actual_id != drawing_record_u32(row, "temporary_id")? {
            return Err(Error::Other(
                "drawing inverse output temporary id changed".into(),
            ));
        }
        edits.push((
            span,
            drawing_record_u32(row, "original_id")?
                .to_string()
                .into_bytes(),
        ));
    }
    edits.sort_by_key(|edit| edit.0.start);
    let mut previous = 0;
    for (range, _) in &edits {
        if range.start < previous || range.start > range.end || range.end > run.len() {
            return Err(Error::Other("drawing inverse output edits overlap".into()));
        }
        previous = range.end;
    }
    let mut output = run.to_vec();
    for (range, bytes) in edits.into_iter().rev() {
        output.splice(range, bytes);
    }
    Ok(output)
}

// Transport untouched pending roots through this exact actual splice recipe.
fn drawing_range_after_edit_lens(
    range: Range<usize>,
    edits: &[(Range<usize>, usize)],
) -> Result<Range<usize>> {
    let mut removed = 0usize;
    let mut inserted = 0usize;
    for (edit, inserted_len) in edits {
        if edit.end <= range.start {
            removed = removed
                .checked_add(edit.len())
                .ok_or_else(|| Error::Other("drawing inverse recipe removal overflow".into()))?;
            inserted = inserted
                .checked_add(*inserted_len)
                .ok_or_else(|| Error::Other("drawing inverse recipe insertion overflow".into()))?;
        } else if edit.start < range.end {
            return Err(Error::Other(
                "drawing inverse recipe crosses another pending owner".into(),
            ));
        }
    }
    let start = range
        .start
        .checked_sub(removed)
        .and_then(|start| start.checked_add(inserted));
    let end = range
        .end
        .checked_sub(removed)
        .and_then(|end| end.checked_add(inserted));
    match (start, end) {
        (Some(start), Some(end)) if start < end => Ok(start..end),
        _ => Err(Error::Other("drawing inverse recipe range overflow".into())),
    }
}

fn drawing_range_after_edits(
    range: Range<usize>,
    edits: &[(Range<usize>, Vec<u8>)],
) -> Result<Range<usize>> {
    let lens = edits
        .iter()
        .map(|(edit, bytes)| (edit.clone(), bytes.len()))
        .collect::<Vec<_>>();
    drawing_range_after_edit_lens(range, &lens)
}

impl DrawingDebtReceiver {
    pub(crate) fn apply_part_edits(
        &mut self,
        part: &str,
        before_bytes: &[u8],
        after_bytes: &[u8],
        edits: &[(Range<usize>, usize)],
    ) -> Result<()> {
        if self.pending.is_some() || self.rows.is_empty() || edits.is_empty() {
            return Ok(());
        }
        let before_hash = Sha256::digest(before_bytes).to_vec();
        let after_hash = Sha256::digest(after_bytes).to_vec();
        let mut rendered_part = false;
        for trace in &mut self.prepared {
            if !trace.part.eq_ignore_ascii_case(part) {
                continue;
            }
            if let Some((mapped, observed_hash)) = &mut trace.rendered {
                rendered_part = true;
                if observed_hash.as_slice() != before_hash.as_slice() {
                    return Err(Error::Other(
                        "drawing inverse rendered source changed before commit".into(),
                    ));
                }
                for slot in mapped.iter_mut() {
                    if let Some(range) = slot.take() {
                        let shifted = drawing_range_after_edit_lens(range.clone(), edits)?;
                        let before_slice = before_bytes.get(range).ok_or_else(|| {
                            Error::Other(
                                "drawing inverse rendered owner exceeds prior source".into(),
                            )
                        })?;
                        let after_slice = after_bytes.get(shifted.clone()).ok_or_else(|| {
                            Error::Other(
                                "drawing inverse custody-shifted rendered owner exceeds output"
                                    .into(),
                            )
                        })?;
                        if before_slice != after_slice {
                            return Err(Error::Other(
                                "drawing inverse custody-shifted rendered owner bytes changed"
                                    .into(),
                            ));
                        }
                        *slot = Some(shifted);
                    }
                }
                *observed_hash = after_hash.clone();
            }
        }
        if !rendered_part {
            let hash_json = serde_json::json!(after_hash);
            for row in &mut self.rows {
                if !row["part"]
                    .as_str()
                    .is_some_and(|row_part| row_part.eq_ignore_ascii_case(part))
                {
                    continue;
                }
                if !drawing_record_hash_matches(&row["source_hash"], before_bytes) {
                    return Err(Error::Other(
                        "drawing inverse story source changed before custody settlement".into(),
                    ));
                }
                for side in ["old", "new"] {
                    if let Some(range) = drawing_record_range(&row[side])? {
                        let range = drawing_range_after_edit_lens(range, edits)?;
                        let raw = after_bytes.get(range.clone()).ok_or_else(|| {
                            Error::Other(
                                "drawing inverse custody-shifted owner exceeds output".into(),
                            )
                        })?;
                        if !drawing_record_hash_matches(&row[side]["hash"], raw) {
                            return Err(Error::Other(
                                "drawing inverse custody-shifted owner bytes changed".into(),
                            ));
                        }
                        row[side]["range"] = serde_json::json!([range.start, range.end]);
                    }
                }
                row["source_hash"] = hash_json.clone();
            }
        }
        Ok(())
    }

    fn finish(
        &mut self,
        candidate: &mut Document,
        resolution: Resolution,
        scope: &RevisionScope<'_>,
    ) -> Result<()> {
        if let Some(error) = self.pending.take() {
            return Err(error);
        }
        for row in &self.rows {
            if !self
                .prepared
                .iter()
                .any(|part| row["part"].as_str() == Some(part.part.as_str()))
            {
                return Err(Error::Other(
                    "drawing inverse story was not actually visited".into(),
                ));
            }
        }
        let mut rows = self.rows.clone();
        let mut consumed = HashSet::new();
        let mut updates = Vec::new();
        let mut settled = Vec::new();
        for trace in &self.prepared {
            let Some((mapped, observed_hash)) = &trace.rendered else {
                continue;
            };
            let source = candidate
                .package
                .get_part(&trace.part)
                .ok_or_else(|| Error::Other("drawing inverse rendered story disappeared".into()))?;
            if &Sha256::digest(source)[..] != observed_hash.as_slice() {
                return Err(Error::Other(
                    "drawing inverse rendered source changed before commit".into(),
                ));
            }
            let mut edits = Vec::new();
            for (slot, (row_index, side_name, _)) in trace.slots.iter().enumerate() {
                let moved = crate::comparison::drawing_row_is_move(&rows[*row_index]);
                let side = &mut rows[*row_index][*side_name];
                let kind = if moved {
                    if *side_name == "old" {
                        RevisionKind::MoveFrom
                    } else {
                        RevisionKind::MoveTo
                    }
                } else if *side_name == "old" {
                    RevisionKind::Deletion
                } else {
                    RevisionKind::Insertion
                };
                let metadata = drawing_record_metadata(side, kind)?;
                let pending = side["pending"].as_bool().ok_or_else(|| {
                    Error::Other("drawing inverse pending state is invalid".into())
                })?;
                let selected = pending && scope.matches(&metadata);
                let range = mapped
                    .get(slot)
                    .ok_or_else(|| Error::Other("drawing inverse render slot is absent".into()))?;
                let must_survive = !selected || keeps_content(resolution, metadata.kind);
                if range.is_some() != must_survive {
                    return Err(Error::Other(
                        "drawing inverse actual handback lacks the selected survival proof".into(),
                    ));
                }

                if let Some(range) = range {
                    let raw = source.get(range.clone()).ok_or_else(|| {
                        Error::Other("drawing inverse rendered owner escapes output".into())
                    })?;
                    side["range"] = serde_json::json!([range.start, range.end]);
                    side["hash"] = serde_json::json!(Sha256::digest(raw).to_vec());
                } else {
                    side["range"] = serde_json::Value::Null;
                    side["hash"] = serde_json::Value::Null;
                }
                side["pending"] = serde_json::json!(pending && !selected && range.is_some());
            }
            for (row_index, row) in rows
                .iter()
                .enumerate()
                .filter(|(_, row)| row["part"].as_str() == Some(trace.part.as_str()))
            {
                let old = drawing_record_range(&row["old"])?;
                let new = drawing_record_range(&row["new"])?;
                let complete = row["old"]["pending"].as_bool() == Some(false)
                    && row["new"]["pending"].as_bool() == Some(false);
                if let Some(_moved) = drawing_move_record(row)? {
                    if !complete {
                        if row["old"]["pending"] != row["new"]["pending"]
                            || old.is_none()
                            || new.is_none()
                        {
                            return Err(Error::Other(
                                "drawing inverse move selection was not a paired operation".into(),
                            ));
                        }
                        continue;
                    }
                    if old.is_some() == new.is_some() {
                        return Err(Error::Other(
                            "drawing inverse move lacks one actual survivor and one removed half"
                                .into(),
                        ));
                    }
                }
                if new.is_none() || complete {
                    if let Some(new) = new {
                        let context = trace.slots.iter().find(|(index, side, _)| *index == row_index && *side == "new")
                            .map(|(_, _, context)| context).ok_or_else(|| Error::Other("drawing inverse surviving owner has no actual renderer context".into()))?;
                        // Full acceptance restores only when the actual old run is gone.
                        // A mixed scope retaining both keeps the checked distinct ID.
                        let restore = old.is_none();
                        let bytes =
                            drawing_remove_marker(&source[new.clone()], row, context, restore)?;
                        edits.push((new, bytes));
                    }
                    consumed.insert(row_index);
                }
            }
            edits.sort_by_key(|edit| edit.0.start);
            let mut previous = 0;
            for (range, _) in &edits {
                if range.start < previous || range.start >= range.end || range.end > source.len() {
                    return Err(Error::Other("drawing inverse final edits overlap".into()));
                }
                previous = range.end;
            }
            let mut output = source.to_vec();
            for (range, bytes) in edits.iter().rev() {
                output.splice(range.clone(), bytes.iter().copied());
            }
            let hash = serde_json::json!(Sha256::digest(&output).to_vec());
            for (index, row) in rows.iter().enumerate().filter(|(index, row)| {
                consumed.contains(index)
                    && row["part"].as_str() == Some(trace.part.as_str())
                    && crate::comparison::drawing_row_is_move(row)
            }) {
                let (side, range) = if let Some(range) = drawing_record_range(&row["new"])? {
                    ("new", range)
                } else {
                    (
                        "old",
                        drawing_record_range(&row["old"])?.ok_or_else(|| {
                            Error::Other("drawing inverse move lost both renderer slots".into())
                        })?,
                    )
                };
                let range = if side == "new" {
                    let replacement =
                        edits
                            .iter()
                            .find(|(edit, _)| edit == &range)
                            .ok_or_else(|| {
                                Error::Other(
                                    "drawing inverse move cleanup has no own replacement".into(),
                                )
                            })?;
                    let preceding = edits
                        .iter()
                        .filter(|(edit, _)| edit.end <= range.start)
                        .cloned()
                        .collect::<Vec<_>>();
                    let shifted = drawing_range_after_edits(range, &preceding)?;
                    shifted.start
                        ..shifted
                            .start
                            .checked_add(replacement.1.len())
                            .ok_or_else(|| {
                                Error::Other("drawing inverse move survivor overflows".into())
                            })?
                } else {
                    drawing_range_after_edits(range, &edits)?
                };
                let _ = index;
                settled.push(prepare_settled_move(
                    candidate,
                    &trace.part,
                    &output,
                    range,
                    row,
                    side,
                )?);
            }
            for (index, row) in rows
                .iter_mut()
                .enumerate()
                .filter(|(_, row)| row["part"].as_str() == Some(trace.part.as_str()))
            {
                if consumed.contains(&index) {
                    continue;
                }
                for side in ["old", "new"] {
                    if let Some(range) = drawing_record_range(&row[side])? {
                        let range = drawing_range_after_edits(range, &edits)?;
                        let raw = output.get(range.clone()).ok_or_else(|| {
                            Error::Other("drawing inverse remapped owner exceeds output".into())
                        })?;
                        row[side]["range"] = serde_json::json!([range.start, range.end]);
                        row[side]["hash"] = serde_json::json!(Sha256::digest(raw).to_vec());
                    }
                }
                row["source_hash"] = hash.clone();
            }
            if !edits.is_empty() {
                updates.push((trace.part.clone(), output));
            }
        }
        let retained = rows
            .into_iter()
            .enumerate()
            .filter_map(|(index, row)| (!consumed.contains(&index)).then_some(row))
            .collect::<Vec<_>>();
        // All validation and complete recipes succeed before any candidate mutation.
        let main_model = updates
            .iter()
            .find(|(part, _)| part == &candidate.doc_part_name)
            .map(|(_, bytes)| CT_Document::from_xml(bytes))
            .transpose()?;
        let record = if retained.is_empty() {
            None
        } else {
            let data = crate::comparison::drawing_debt_record(&retained)?;
            use base64::Engine;
            Some(
                format!(
                    "{}{}{}",
                    crate::comparison::DRAWING_DEBT_OPEN,
                    base64::engine::general_purpose::STANDARD.encode(data),
                    crate::comparison::DRAWING_DEBT_CLOSE
                )
                .into_bytes(),
            )
        };
        for (part, bytes) in updates {
            candidate.package.set_part(&part, bytes);
        }
        if let Some(model) = main_model {
            candidate.document = crate::document::DocumentModel::unproved(model);
        }
        if !self.rows.is_empty() {
            if let Some(record) = record {
                candidate
                    .package
                    .set_part(crate::comparison::DRAWING_DEBT_PART, record);
            } else {
                candidate
                    .package
                    .remove_part(crate::comparison::DRAWING_DEBT_PART);
                let override_keys: Vec<String> = candidate
                    .package
                    .content_types
                    .overrides
                    .keys()
                    .filter(|key| crate::comparison::is_drawing_debt_part(key))
                    .cloned()
                    .collect();
                for key in override_keys {
                    candidate.package.content_types.remove_override(&key);
                }
                if let Some(relationships) = candidate
                    .package
                    .get_part_rels_mut(&candidate.doc_part_name)
                {
                    relationships.items.retain(|relationship| {
                        relationship.rel_type != crate::comparison::COMMENT_COMPARISON_REL
                            || !crate::document::relationship_is_internal(relationship)
                            || !crate::comparison::is_drawing_debt_part(
                                &oxml_opc::OpcPackage::resolve_rel_target(
                                    &candidate.doc_part_name,
                                    &relationship.target,
                                ),
                            )
                    });
                }
            }
        }
        self.rows = retained;
        self.settled_moves = settled;
        Ok(())
    }

    fn validate_final_binding(&self, candidate: &Document) -> Result<()> {
        let mut checked = HashSet::new();
        for row in &self.rows {
            let part = drawing_record_string(row, "part")?;
            if !checked.insert(part) {
                continue;
            }
            let source = candidate.package.get_part(part).ok_or_else(|| {
                Error::Other("drawing inverse final pending story is absent".into())
            })?;
            if !drawing_record_hash_matches(&row["source_hash"], source) {
                return Err(Error::Other(
                    "drawing inverse final writer changed pending custody".into(),
                ));
            }
        }
        for settled in &self.settled_moves {
            settled.validate(candidate)?;
        }
        Ok(())
    }
}

fn comment_comparison_record(
    document: &Document,
) -> Result<Option<(serde_json::Value, RevisionMetadata)>> {
    let Some(raw) = document
        .package
        .get_part(crate::comparison::COMMENT_COMPARISON_PART)
    else {
        return Ok(None);
    };
    use base64::Engine;
    let encoded = std::str::from_utf8(raw)
        .map_err(|error| Error::Other(error.to_string()))?
        .strip_prefix(crate::comparison::COMMENT_COMPARISON_OPEN)
        .and_then(|xml| xml.strip_suffix(crate::comparison::COMMENT_COMPARISON_CLOSE))
        .ok_or_else(|| Error::Other("invalid comment comparison XML".to_owned()))?;
    let data = base64::engine::general_purpose::STANDARD
        .decode(encoded)
        .map_err(|error| Error::Other(error.to_string()))?;
    let record: serde_json::Value =
        serde_json::from_slice(&data).map_err(|error| Error::Other(error.to_string()))?;
    let metadata = RevisionMetadata {
        kind: RevisionKind::Insertion,
        id: record
            .get("id")
            .and_then(serde_json::Value::as_i64)
            .and_then(|id| i32::try_from(id).ok())
            .ok_or_else(|| Error::Other("invalid comment revision id".to_owned()))?,
        author: record
            .get("author")
            .and_then(serde_json::Value::as_str)
            .ok_or_else(|| Error::Other("invalid comment revision author".to_owned()))?
            .to_owned(),
        timestamp: Some(
            record
                .get("timestamp")
                .and_then(serde_json::Value::as_str)
                .ok_or_else(|| Error::Other("invalid comment revision date".to_owned()))?
                .to_owned(),
        ),
    };
    Ok(Some((record, metadata)))
}

pub(crate) fn pending_retained_comment_ids(document: &Document) -> Result<Vec<i32>> {
    let Some((record, _)) = comment_comparison_record(document)? else {
        return Ok(Vec::new());
    };
    if record.get("version").and_then(serde_json::Value::as_u64)
        != Some(crate::comparison::RETAINED_COMMENT_COMPARISON_VERSION)
    {
        return Ok(Vec::new());
    }
    Ok(crate::comparison::retained_comparison_comments(&record)?
        .comments
        .into_iter()
        .map(|comment| comment.id)
        .collect())
}

pub(crate) fn comment_comparison_revision(
    document: &Document,
    story: StoryId,
) -> Result<Option<StoryRevision>> {
    Ok(
        comment_comparison_record(document)?.map(|(_, metadata)| StoryRevision {
            story,
            id: metadata.id,
            author: metadata.author,
            timestamp: metadata.timestamp,
            kind: metadata.kind,
            text: String::new(),
        }),
    )
}

impl StoryRevision {
    /// Stored visible text of this revision, or its current property owner.
    ///
    /// This owned snapshot does not evaluate fields or change with later edits.
    pub fn text(&self) -> &str {
        &self.text
    }

    /// Return the story that holds this revision.
    ///
    /// Table cells fold into the story that holds the table. The identity is
    /// one of those returned by [`Document::stories`] for the same document.
    pub fn story(&self) -> &StoryId {
        &self.story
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

    pub fn kind(&self) -> RevisionKind {
        self.kind
    }
}

#[derive(Clone, Copy)]
pub(crate) enum Resolution {
    Accept,
    Reject,
}

#[derive(Clone)]
pub(crate) enum RevisionScope<'a> {
    All,
    Author(&'a str),
    Id(i32),
    Ids(&'a HashSet<i32>),
    DateRange { start: Instant, end: Instant },
}

#[derive(Clone, PartialEq, Eq)]
pub(crate) struct RevisionMetadata {
    pub(crate) kind: RevisionKind,
    pub(crate) id: i32,
    pub(crate) author: String,
    pub(crate) timestamp: Option<String>,
}

type OrdinaryNoteRevisions = Vec<(Range<usize>, RevisionMetadata)>;

#[derive(Debug)]
pub(crate) enum OrdinaryNoteGrammar {
    ParagraphMarks,
    TrackedReference,
}

pub(crate) struct OrdinaryNoteShape {
    pub(crate) grammar: OrdinaryNoteGrammar,
    pub(crate) addition: bool,
    pub(crate) revisions: OrdinaryNoteRevisions,
}

type OrdinaryNoteAttributes = Vec<(String, String, String)>;

pub(crate) struct XmlElement {
    pub(crate) start: usize,
    pub(crate) open_end: usize,
    pub(crate) close_start: usize,
    pub(crate) end: usize,
    pub(crate) name: String,
    pub(crate) local: String,
    pub(crate) word: bool,
    pub(crate) modeled: bool,
    pub(crate) empty: bool,
    pub(crate) parent: Option<usize>,
    pub(crate) children: Vec<usize>,
    pub(crate) revision: Option<RevisionMetadata>,
    pub(crate) namespace_declarations: NamespaceDeclarations,
    field_marker: Option<String>,
    snapshot_field_marker: Option<String>,
    snapshot_scalar: String,
}

/// Read-projection facts share the existing tree, never a second parsed model.
struct SnapshotFacts {
    nodes: Vec<SnapshotNode>,
    fields: Vec<SnapshotField>,
    #[cfg(test)]
    preparation_visits: usize,
    #[cfg(test)]
    owner_visits: std::cell::Cell<usize>,
}

#[derive(Clone, Copy)]
struct SnapshotNode {
    story: usize,
    domain: usize,
    domain_end: usize,
    canonical_w: bool,
    control_parent: Option<usize>,
    admitted: bool,
    wrappers: bool,
    hidden: bool,
    row_removed: bool,
    seed: Option<usize>,
}

#[derive(Clone, Copy)]
struct SnapshotField {
    previous: Option<usize>,
    domain: usize,
    end: usize,
    instructions: usize,
    result: bool,
}

// Called at the existing element parse seat. A failure is deferred, never a
// replacement for an original parser/renderer Result.
fn drawing_pending_locator(
    start: &BytesStart<'_>,
    scope: &NamespaceScope,
) -> Option<std::result::Result<String, String>> {
    if !scope
        .values()
        .any(|uri| uri == crate::comparison::DRAWING_DEBT_NS)
    {
        return None;
    }
    let mut found = None;
    for attribute in start.attributes() {
        let attribute = match attribute {
            Ok(attribute) => attribute,
            Err(error) => return Some(Err(error.to_string())),
        };
        let key = match std::str::from_utf8(attribute.key.as_ref()) {
            Ok(key) => key,
            Err(error) => return Some(Err(error.to_string())),
        };
        let Some((prefix, "pending")) = key.split_once(':') else {
            continue;
        };
        if scope
            .get(prefix)
            .is_none_or(|uri| uri != crate::comparison::DRAWING_DEBT_NS)
        {
            continue;
        }
        if found.is_some() {
            return Some(Err("drawing inverse locator is duplicated".into()));
        }
        found = Some(
            attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
                .map_err(|error| error.to_string())
                .and_then(|value| {
                    if value.starts_with("v3:") {
                        let mut fields = value.split(':');
                        let version = fields.next();
                        let role = fields.next();
                        let revision = fields.next();
                        let temporary = fields.next();
                        let canonical = |value: Option<&str>, maximum: u32, positive: bool| {
                            value.is_some_and(|value| {
                                !value.is_empty()
                                    && value.len() <= 10
                                    && value.bytes().all(|byte| byte.is_ascii_digit())
                                    && value.parse::<u32>().ok().is_some_and(|id| {
                                        id <= maximum
                                            && (!positive || id != 0)
                                            && id.to_string() == value
                                    })
                            })
                        };
                        if version != Some("v3")
                            || role != Some("move")
                            || value.len() > 29
                            || fields.next().is_some()
                            || !canonical(revision, i32::MAX as u32, false)
                            || !canonical(temporary, u32::MAX, true)
                        {
                            return Err("drawing inverse locator is invalid".into());
                        }
                        return Ok(value.into_owned());
                    }
                    let mut fields = value.split(':');
                    let version = fields.next();
                    let deletion = fields.next();
                    let insertion = fields.next();
                    let temporary = fields.next();
                    let decimal = |field: Option<&str>| {
                        field.is_some_and(|field| {
                            !field.is_empty()
                                && field.len() <= 10
                                && field.bytes().all(|byte| byte.is_ascii_digit())
                        })
                    };
                    if value.len() > 35
                        || !matches!(version, Some("v1" | "v2"))
                        || fields.next().is_some()
                        || !decimal(deletion)
                        || !decimal(insertion)
                        || !decimal(temporary)
                        || deletion.and_then(|v| v.parse::<i32>().ok()).is_none()
                        || insertion.and_then(|v| v.parse::<i32>().ok()).is_none()
                        || temporary
                            .and_then(|v| v.parse::<u32>().ok())
                            .is_none_or(|id| id == 0)
                    {
                        return Err("drawing inverse locator is invalid".into());
                    }
                    Ok(value.into_owned())
                }),
        );
    }
    found
}

pub(crate) struct XmlTree<'a> {
    source: &'a [u8],
    pub(crate) elements: Vec<XmlElement>,
    pub(crate) root: usize,
    note_admission: Option<Vec<bool>>,
    drawing_debt: Vec<(usize, std::result::Result<String, String>)>,
    drawing_debt_allocation_failed: bool,
    full_grid_groups: Vec<Vec<i32>>,
    full_grid_copy_rows: HashSet<usize>,
    full_grid_snapshots: HashMap<usize, (usize, usize)>,
}

fn full_grid_xml_whitespace(bytes: &[u8]) -> bool {
    bytes
        .iter()
        .all(|byte| matches!(byte, b' ' | b'\t' | b'\r' | b'\n'))
}

fn full_grid_revision_local(local: &str) -> bool {
    is_revision_local(local)
        || matches!(
            local,
            "cellMerge" | "tblGridChange" | "tcPrChange" | "trPrChange"
        )
}

struct FullGridRowPair {
    rows: Vec<usize>,
    row: usize,
    column: usize,
    marks: [usize; 3],
}

struct FullGridRevision {
    members: Vec<usize>,
    copied_rows: [usize; 2],
    snapshots: Vec<(usize, usize, usize)>,
}

impl XmlTree<'_> {
    fn grid_fragment(&self, index: usize) -> Result<Vec<u8>> {
        let node = &self.elements[index];
        crate::document::close_content_fragment_namespaces(
            &self.source[node.start..node.end],
            &self.source_scope(index).into_iter().collect(),
        )
    }

    pub(crate) fn require_full_grid_copy(&self, offset: usize) -> Result<()> {
        let row = self
            .elements
            .binary_search_by_key(&offset, |node| node.start)
            .map_err(|_| Error::Other("full-grid row has no physical owner".into()))?;
        if !self.full_grid_copy_safe(row, &[])? {
            return Err(Error::Other(
                "full-grid row copy cannot duplicate annotations, drawings or other owned payload"
                    .into(),
            ));
        }
        Ok(())
    }

    fn full_grid_copy_safe(&self, root: usize, omit: &[usize]) -> Result<bool> {
        let mut todo = vec![root];
        let mut omitted = Vec::new();
        while let Some(index) = todo.pop() {
            let node = &self.elements[index];
            if omit.contains(&index) {
                omitted.push(node.start..node.end);
                continue;
            }
            if !node.word
                || full_grid_revision_local(&node.local)
                || matches!(
                    node.local.as_str(),
                    "sdt"
                        | "hyperlink"
                        | "customXml"
                        | "smartTag"
                        | "fldSimple"
                        | "fldChar"
                        | "bookmarkStart"
                        | "bookmarkEnd"
                        | "permStart"
                        | "permEnd"
                        | "proofErr"
                        | "commentRangeStart"
                        | "commentRangeEnd"
                        | "commentReference"
                        | "footnoteReference"
                        | "endnoteReference"
                        | "footnoteRef"
                        | "endnoteRef"
                        | "drawing"
                        | "pict"
                        | "object"
                        | "sectPr"
                )
            {
                return Ok(false);
            }
            let Some(attributes) = self.ordinary_note_attributes(index)? else {
                return Ok(false);
            };
            if attributes.iter().any(|(ns, local, _)| {
                (ns != WORD_NS
                    && !(ns == "http://www.w3.org/XML/1998/namespace" && local == "space"))
                    || matches!(local.as_str(), "id" | "paraId" | "textId")
            }) {
                return Ok(false);
            }
            // Formatting whitespace is immaterial to admission, but the writer
            // still copies it from the original row. Text inside a run stays exact.
            if node.local != "t" {
                let mut cursor = node.open_end;
                for &child in &node.children {
                    let child = &self.elements[child];
                    if cursor < child.start
                        && full_grid_xml_whitespace(&self.source[cursor..child.start])
                    {
                        omitted.push(cursor..child.start);
                    }
                    cursor = child.end;
                }
                if cursor < node.close_start
                    && full_grid_xml_whitespace(&self.source[cursor..node.close_start])
                {
                    omitted.push(cursor..node.close_start);
                }
            }
            todo.extend(node.children.iter().copied());
        }
        omitted.sort_unstable_by_key(|range| range.start);
        let row = &self.elements[root];
        let mut proof = Vec::new();
        let mut cursor = row.start;
        for range in omitted {
            proof.extend_from_slice(&self.source[cursor..range.start]);
            cursor = range.end;
        }
        proof.extend_from_slice(&self.source[cursor..row.end]);
        Ok(
            rdocx_oxml::properties::protected_source_residual(&proof, &self.source_scope(root))?
                .is_empty(),
        )
    }

    pub(crate) fn full_grid_payload_has_revisions(
        &self,
        root: usize,
        allowed: Option<usize>,
    ) -> bool {
        self.elements[root..]
            .iter()
            .enumerate()
            .take_while(|(_, node)| node.start < self.elements[root].end)
            .any(|(relative, node)| {
                Some(root + relative) != allowed
                    && node.word
                    && full_grid_revision_local(&node.local)
            })
    }

    fn grid_cells(&self, row: usize) -> Option<Vec<usize>> {
        let mut cells = Vec::new();
        for index in self.elements[row].children.iter().copied() {
            let child = &self.elements[index];
            match (child.word, child.local.as_str()) {
                (true, "tc") => cells.push(index),
                (true, "trPr" | "tblPrEx") => (),
                _ => return None,
            }
        }
        (!cells.is_empty()).then_some(cells)
    }

    pub(crate) fn full_grid_structure_uncontested(&self, table: usize, allowed: &[usize]) -> bool {
        let allowed: HashSet<_> = allowed.iter().copied().collect();
        let marked = |owner: usize, property: &str| {
            self.elements[owner].children.iter().any(|&index| {
                let node = &self.elements[index];
                node.word
                    && node.local == property
                    && node.children.iter().any(|&child| {
                        let marker = &self.elements[child];
                        marker.word
                            && full_grid_revision_local(&marker.local)
                            && !allowed.contains(&child)
                    })
            })
        };
        !marked(table, "tblPr")
            && self.elements[table].children.iter().all(|&row| {
                let node = &self.elements[row];
                if !node.word || node.local != "tr" {
                    return true;
                }
                !marked(row, "trPr")
                    && self
                        .grid_cells(row)
                        .is_some_and(|cells| cells.into_iter().all(|cell| !marked(cell, "tcPr")))
            })
    }

    pub(crate) fn is_pending_full_grid_copy_row(&self, index: usize) -> bool {
        self.full_grid_copy_rows.contains(&index)
    }

    pub(crate) fn has_full_grid_group_at(&self, offset: usize) -> bool {
        self.elements
            .binary_search_by_key(&offset, |element| element.start)
            .ok()
            .and_then(|table| self.direct_word_child(table, "tblGrid").ok())
            .is_some_and(|grid| self.full_grid_snapshots.contains_key(&grid))
    }

    pub(crate) fn has_table_grid_change_at(&self, offset: usize) -> bool {
        self.elements
            .binary_search_by_key(&offset, |element| element.start)
            .ok()
            .and_then(|table| self.direct_word_child(table, "tblGrid").ok())
            .is_some_and(|grid| self.direct_word_child(grid, "tblGridChange").is_ok())
    }

    // The element tree does not record processing instructions, comments or
    // other source events. Account for the raw gaps before retiring an owner.
    fn full_grid_child_gaps_clear(&self, index: usize) -> bool {
        let node = &self.elements[index];
        let mut cursor = node.open_end;
        for &child in &node.children {
            let child = &self.elements[child];
            if !full_grid_xml_whitespace(&self.source[cursor..child.start]) {
                return false;
            }
            cursor = child.end;
        }
        full_grid_xml_whitespace(&self.source[cursor..node.close_start])
    }

    pub(crate) fn require_full_grid_source(&self, offset: usize) -> Result<()> {
        let index = self
            .elements
            .binary_search_by_key(&offset, |node| node.start)
            .map_err(|_| Error::Other("full-grid history has no physical source grid".into()))?;
        if self.checked_grid_widths(index, None).is_none() {
            return Err(Error::Other(
                "full-grid source has unmodeled grid content".into(),
            ));
        }
        Ok(())
    }

    fn full_grid_plain_mark(&self, index: usize) -> bool {
        let node = &self.elements[index];
        node.revision.is_some()
            && node.children.is_empty()
            && self.full_grid_child_gaps_clear(index)
            && self
                .ordinary_note_attributes(index)
                .ok()
                .flatten()
                .is_some_and(|attrs| {
                    attrs.iter().all(|(ns, name, _)| {
                        ns == WORD_NS && matches!(name.as_str(), "id" | "author" | "date")
                    })
                })
    }

    fn checked_grid_widths(&self, grid: usize, except: Option<usize>) -> Option<Vec<i32>> {
        let mut widths = Vec::new();
        if !self.full_grid_child_gaps_clear(grid)
            || !self.ordinary_note_attributes(grid).ok()??.is_empty()
        {
            return None;
        }
        for index in self.elements[grid]
            .children
            .iter()
            .copied()
            .filter(|&child| Some(child) != except)
        {
            let node = &self.elements[index];
            if !node.word
                || node.local != "gridCol"
                || !node.children.is_empty()
                || !self.full_grid_child_gaps_clear(index)
            {
                return None;
            }
            let attrs = self.ordinary_note_attributes(index).ok()??;
            let [(ns, name, value)] = attrs.as_slice() else {
                return None;
            };
            let width = value.parse().ok()?;
            if ns != WORD_NS || name != "w" || width <= 0 {
                return None;
            }
            widths.push(width);
        }
        (!widths.is_empty()).then_some(widths)
    }

    fn full_grid_history(
        &self,
        parent: usize,
        marker: usize,
        local: &str,
    ) -> Option<(usize, usize, usize)> {
        let &[prior] = self.elements[marker].children.as_slice() else {
            return None;
        };
        let prior_node = &self.elements[prior];
        (self.elements[parent].children.last() == Some(&marker)
            && self.full_grid_child_gaps_clear(marker)
            && prior_node.word
            && prior_node.local == local)
            .then_some((parent, marker, prior))
    }

    fn full_grid_pair(&self, table: usize) -> Option<FullGridRowPair> {
        let rows = self.elements[table]
            .children
            .iter()
            .copied()
            .filter(|&index| self.elements[index].word && self.elements[index].local == "tr")
            .collect::<Vec<_>>();
        let mark = |row, local: &str| {
            let props = self.direct_word_child(row, "trPr").ok()?;
            let index = self.direct_word_child(props, local).ok()?;
            self.full_grid_plain_mark(index).then_some(index)
        };
        let mut pairs = rows.windows(2).enumerate().filter_map(|(row, pair)| {
            let deletion = mark(pair[0], "del")?;
            let insertion = mark(pair[1], "ins")?;
            if !full_grid_xml_whitespace(
                &self.source[self.elements[pair[0]].end..self.elements[pair[1]].start],
            ) {
                return None;
            }
            let cells = self.grid_cells(pair[1])?;
            let mut inserted = cells.iter().enumerate().filter_map(|(column, &cell)| {
                let props = self.direct_word_child(cell, "tcPr").ok()?;
                let index = self.direct_word_child(props, "cellIns").ok()?;
                self.full_grid_plain_mark(index).then_some((column, index))
            });
            let (column, cell) = inserted.next()?;
            inserted
                .next()
                .is_none()
                .then_some((row, column, deletion, insertion, cell))
        });
        let (row, column, deletion, insertion, cell) = pairs.next()?;
        pairs.next().is_none().then_some(FullGridRowPair {
            rows,
            row,
            column,
            marks: [deletion, insertion, cell],
        })
    }

    fn full_grid_table_projection(
        &self,
        table: usize,
        discarded: usize,
        row_marks: &[usize],
        snapshots: &[(usize, usize, usize)],
        reject: bool,
    ) -> Result<rdocx_oxml::table::CT_Tbl> {
        let span = |index: usize| self.elements[index].start..self.elements[index].end;
        let mut edits = vec![(span(discarded), Vec::new())];
        edits.extend(row_marks.iter().map(|&index| (span(index), Vec::new())));
        for &(owner, mark, before) in snapshots {
            edits.push(if reject {
                (span(owner), self.grid_fragment(before)?)
            } else {
                (span(mark), Vec::new())
            });
        }
        edits.sort_by_key(|(range, _)| (range.start, std::cmp::Reverse(range.end)));
        let mut bytes = Vec::new();
        let mut cursor = self.elements[table].start;
        for (range, replacement) in edits {
            if range.end <= cursor {
                continue;
            }
            if range.start < cursor {
                return Err(Error::Other("full-grid snapshots overlap".into()));
            }
            bytes.extend_from_slice(&self.source[cursor..range.start]);
            bytes.extend_from_slice(&replacement);
            cursor = range.end;
        }
        bytes.extend_from_slice(&self.source[cursor..self.elements[table].end]);
        let closed = crate::document::close_content_fragment_namespaces(
            &bytes,
            &self.source_scope(table).into_iter().collect(),
        )?;
        Ok(rdocx_oxml::table::CT_Tbl::from_xml_fragment_checked(
            &closed,
        )?)
    }

    fn qualify_full_grid(&self, grid_marker: usize) -> Option<FullGridRevision> {
        let grid = self.elements[grid_marker].parent?;
        let table = self.elements[grid].parent?;
        if !self.elements[grid].word
            || self.elements[grid].local != "tblGrid"
            || !self.elements[table].word
            || self.elements[table].local != "tbl"
            || !self.elements[table].modeled
            || self.direct_word_child(table, "tblGrid").ok()? != grid
        {
            return None;
        }
        let attrs = self.ordinary_note_attributes(grid_marker).ok()??;
        let [(ns, name, value)] = attrs.as_slice() else {
            return None;
        };
        if ns != WORD_NS || name != "id" || value.parse::<i32>().ok()? < 0 {
            return None;
        }
        let grid_history = self.full_grid_history(grid, grid_marker, "tblGrid")?;
        let before = self.checked_grid_widths(grid_history.2, None)?;
        let after = self.checked_grid_widths(grid, Some(grid_marker))?;
        if after.len() != before.len() + 1 {
            return None;
        }
        let FullGridRowPair {
            rows,
            row,
            column,
            marks: [deletion, insertion, cell_mark],
        } = self.full_grid_pair(table)?;
        let metadata = self.elements[deletion].revision.as_ref()?;
        let same_author = |index: usize| {
            let item = self.elements[index].revision.as_ref()?;
            (item.author == metadata.author && item.timestamp == metadata.timestamp).then_some(())
        };
        same_author(insertion)?;
        same_author(cell_mark)?;
        let old_row = rows[row];
        let new_row = rows[row + 1];
        let new_cells = self.grid_cells(new_row)?;
        if self.full_grid_payload_has_revisions(new_cells[column], Some(cell_mark)) {
            return None;
        }
        let mut snapshots = vec![grid_history];
        let mut copied_snapshot = None;
        for &old in rows.iter().filter(|&&index| index != new_row) {
            let mut histories = Vec::new();
            for owner in self.grid_cells(old)? {
                let Ok(props) = self.direct_word_child(owner, "tcPr") else {
                    continue;
                };
                if let Ok(marker) = self.direct_word_child(props, "tcPrChange") {
                    let history = self.full_grid_history(props, marker, "tcPr")?;
                    if !self.full_grid_copy_safe(props, &[marker]).ok()?
                        || !self.full_grid_copy_safe(history.2, &[]).ok()?
                    {
                        return None;
                    }
                    if self
                        .ordinary_note_attributes(marker)
                        .ok()??
                        .iter()
                        .any(|(ns, name, _)| {
                            ns != WORD_NS || !matches!(name.as_str(), "id" | "author" | "date")
                        })
                        || self.word_attribute(marker, "author").ok()?? != metadata.author
                        || self.word_attribute(marker, "date").ok()? != metadata.timestamp
                    {
                        return None;
                    }
                    if old == old_row {
                        copied_snapshot = Some(marker);
                    }
                    histories.push(history);
                }
            }
            if histories.len() != 1 {
                return None;
            }
            snapshots.extend(histories);
        }
        let copy_marks = [deletion, insertion, new_cells[column], copied_snapshot?];
        if !self.full_grid_copy_safe(old_row, &copy_marks).ok()?
            || !self.full_grid_copy_safe(new_row, &copy_marks).ok()?
        {
            return None;
        }
        let mut members = vec![deletion, insertion, cell_mark];
        members.extend(snapshots.iter().map(|(_, mark, _)| *mark));
        if !self.full_grid_structure_uncontested(table, &members) {
            return None;
        }
        let a = self
            .full_grid_table_projection(
                table,
                old_row,
                &[deletion, insertion, cell_mark],
                &snapshots,
                false,
            )
            .ok()?;
        let b = self
            .full_grid_table_projection(
                table,
                new_row,
                &[deletion, insertion, cell_mark],
                &snapshots,
                true,
            )
            .ok()?;
        full_grid_geometry_matches(a, b, row, column, &before, &after).then_some(FullGridRevision {
            members,
            copied_rows: [old_row, new_row],
            snapshots,
        })
    }

    fn add_full_grid_revisions(&mut self) {
        let candidates = self
            .elements
            .iter()
            .enumerate()
            .filter_map(|(index, node)| {
                (node.word && node.local == "tblGridChange").then_some(index)
            })
            .collect::<Vec<_>>();
        if candidates.is_empty() {
            return;
        }
        let mut counts = HashMap::new();
        for (index, node) in self.elements.iter().enumerate() {
            if node.word
                && (is_revision_local(&node.local)
                    || matches!(node.local.as_str(), "tcPrChange" | "tblGridChange"))
                && let Ok(Some(id)) = self.word_attribute(index, "id")
                && let Ok(id) = id.parse::<i32>()
            {
                *counts.entry(id).or_insert(0) += 1;
            }
        }
        for candidate in candidates {
            let Some(group) = self.qualify_full_grid(candidate) else {
                continue;
            };
            let Some(ids) = group
                .members
                .iter()
                .map(|&index| {
                    let id = self.word_attribute(index, "id").ok()??.parse().ok()?;
                    (id >= 0 && counts.get(&id) == Some(&1)).then_some(id)
                })
                .collect::<Option<Vec<i32>>>()
            else {
                continue;
            };
            let Some(metadata) = self.elements[group.members[0]].revision.clone() else {
                continue;
            };
            for (&(owner, marker, prior), &id) in group.snapshots.iter().zip(&ids[3..]) {
                self.elements[marker].modeled = true;
                self.elements[marker].revision = Some(RevisionMetadata {
                    kind: RevisionKind::TablePropertyChange,
                    id,
                    author: metadata.author.clone(),
                    timestamp: metadata.timestamp.clone(),
                });
                self.full_grid_snapshots.insert(owner, (marker, prior));
            }
            self.full_grid_copy_rows.extend(group.copied_rows);
            self.full_grid_groups.push(ids);
        }
    }

    fn mask_unqualified_grid_cell_changes(&mut self) {
        let mut opaque_tables = HashSet::new();
        for node in &self.elements {
            if node.word
                && node.local == "tblGridChange"
                && node.revision.is_none()
                && let Some(grid) = node.parent
                && self.elements[grid].word
                && self.elements[grid].local == "tblGrid"
                && let Some(table) = self.elements[grid].parent
                && self.elements[table].word
                && self.elements[table].local == "tbl"
            {
                opaque_tables.insert(table);
            }
        }
        if opaque_tables.is_empty() {
            return;
        }
        for index in 0..self.elements.len() {
            let node = &self.elements[index];
            if !node.word || node.local != "tcPrChange" || node.revision.is_none() {
                continue;
            }
            if node
                .parent
                .is_some_and(|parent| self.full_grid_snapshots.contains_key(&parent))
            {
                continue;
            }
            let mut ancestor = node.parent;
            while let Some(current) = ancestor {
                let el = &self.elements[current];
                if el.word && el.local == "tbl" {
                    if opaque_tables.contains(&current) {
                        self.elements[index].revision = None;
                    }
                    break;
                }
                ancestor = el.parent;
            }
        }
    }

    pub(crate) fn highest_tracked_annotation_id(&self) -> Option<i32> {
        self.elements
            .iter()
            .enumerate()
            .filter(|(_, node)| {
                node.word
                    && matches!(
                        node.local.as_str(),
                        "moveFromRangeStart"
                            | "moveFromRangeEnd"
                            | "moveToRangeStart"
                            | "moveToRangeEnd"
                            | "bookmarkStart"
                            | "bookmarkEnd"
                            | "tblGridChange"
                            | "tcPrChange"
                            | "trPrChange"
                    )
            })
            .filter_map(|(index, _)| {
                self.word_attribute(index, "id")
                    .ok()?
                    .and_then(|id| id.parse::<i32>().ok())
            })
            .max()
    }

    pub(crate) fn used_move_range_names(&self) -> Result<HashSet<String>> {
        let mut names = HashSet::new();
        for (index, node) in self.elements.iter().enumerate() {
            if node.word
                && matches!(
                    node.local.as_str(),
                    "moveFromRangeStart" | "moveToRangeStart"
                )
                && let Some(name) = self.word_attribute(index, "name")?
            {
                names.insert(name);
            }
        }
        Ok(names)
    }

    pub(crate) fn has_move_range_overlap(
        &self,
        owner_start: usize,
        span: Range<usize>,
    ) -> Result<bool> {
        let owner = self
            .elements
            .binary_search_by_key(&owner_start, |node| node.start)
            .map_err(|_| Error::Other("tracked move lost its physical story owner".into()))?;
        let Some(story) = self.owning_story_root(owner) else {
            return Ok(false);
        };
        let story_start = self.elements[story].start;
        let story_end = self.elements[story].end;
        let mut stories = vec![None; self.elements.len()];
        let mut starts = HashMap::<(bool, i32), Vec<usize>>::new();
        let mut ends = HashMap::<(bool, i32), Vec<usize>>::new();
        let mut endpoints = Vec::new();
        for (index, element) in self.elements.iter().enumerate() {
            stories[index] = element.parent.and_then(|parent| stories[parent]);
            if element.word
                && element.modeled
                && matches!(
                    element.local.as_str(),
                    "body" | "hdr" | "ftr" | "comment" | "footnote" | "endnote" | "txbxContent"
                )
            {
                stories[index] = Some(index);
            }
            if element.start < story_start || element.end > story_end {
                continue;
            }
            if stories[index] != Some(story)
                || !element.word
                || !matches!(
                    element.local.as_str(),
                    "moveFromRangeStart"
                        | "moveFromRangeEnd"
                        | "moveToRangeStart"
                        | "moveToRangeEnd"
                )
            {
                continue;
            }
            endpoints.push(index);
            let from = element.local.starts_with("moveFrom");
            let is_start = element.local.ends_with("Start");
            if let Some(id) = self
                .word_attribute(index, "id")?
                .and_then(|v| v.parse::<i32>().ok())
            {
                if is_start {
                    starts.entry((from, id)).or_default().push(index);
                } else {
                    ends.entry((from, id)).or_default().push(index);
                }
            }
        }
        for &ep in &endpoints {
            let el = &self.elements[ep];
            if span.start < el.end && el.start < span.end {
                return Ok(true);
            }
            if span.start == span.end && el.start < span.start && span.start < el.end {
                return Ok(true);
            }
        }
        for ((from, id), start_list) in &starts {
            let Some(end_list) = ends.get(&(*from, *id)) else {
                continue;
            };
            for &s in start_list {
                for &e in end_list {
                    if e > s {
                        let range_start = self.elements[s].start;
                        let range_end = self.elements[e].end;
                        if span.start < range_end && range_start < span.end {
                            return Ok(true);
                        }
                        if span.start == span.end
                            && range_start < span.start
                            && span.start < range_end
                        {
                            return Ok(true);
                        }
                    }
                }
            }
        }
        Ok(false)
    }

    pub(crate) fn highest_opaque_grid_id(&self) -> Option<i32> {
        self.elements
            .iter()
            .enumerate()
            .filter(|(_, node)| {
                node.word
                    && node.revision.is_none()
                    && matches!(node.local.as_str(), "tblGridChange" | "tcPrChange")
            })
            .filter_map(|(index, _)| {
                self.word_attribute(index, "id")
                    .ok()?
                    .and_then(|id| id.parse::<i32>().ok())
            })
            .max()
    }

    fn expand_grid_selection(&self, scope: &RevisionScope<'_>) -> Option<HashSet<i32>> {
        if self.full_grid_groups.is_empty() {
            return None;
        }
        let mut ids = match scope {
            RevisionScope::Id(id) => HashSet::from([*id]),
            RevisionScope::Ids(ids) => (*ids).clone(),
            _ => return None,
        };
        for group in &self.full_grid_groups {
            if group.iter().any(|id| ids.contains(id)) {
                ids.extend(group);
            }
        }
        Some(ids)
    }

    fn expand_tracked_selection(
        &self,
        scope: &RevisionScope<'_>,
        pairs: &[TrackedMovePair],
    ) -> Option<HashSet<i32>> {
        if pairs.is_empty() {
            return self.expand_grid_selection(scope);
        }
        let mut ids = match scope {
            RevisionScope::All => return None,
            RevisionScope::Id(id) => HashSet::from([*id]),
            RevisionScope::Ids(ids) => (*ids).clone(),
            RevisionScope::Author(_) | RevisionScope::DateRange { .. } => {
                let any_partial = pairs.iter().any(|pair| {
                    let matched = pair
                        .member_nodes
                        .iter()
                        .filter(|&&node| {
                            self.elements[node]
                                .revision
                                .as_ref()
                                .is_some_and(|meta| scope.matches(meta))
                        })
                        .count();
                    matched > 0 && matched < pair.member_nodes.len()
                });
                if !any_partial {
                    return None;
                }
                self.elements
                    .iter()
                    .filter_map(|el| el.revision.as_ref())
                    .filter(|meta| scope.matches(meta))
                    .map(|meta| meta.id)
                    .collect()
            }
        };
        loop {
            let before = ids.len();
            for group in &self.full_grid_groups {
                if group.iter().any(|id| ids.contains(id)) {
                    ids.extend(group);
                }
            }
            for pair in pairs {
                if pair.member_ids.iter().any(|id| ids.contains(id)) {
                    ids.extend(&pair.member_ids);
                }
            }
            if ids.len() == before {
                break;
            }
        }
        Some(ids)
    }

    fn owning_story_root(&self, index: usize) -> Option<usize> {
        let mut current = Some(index);
        while let Some(node) = current {
            let el = &self.elements[node];
            if el.word
                && el.modeled
                && matches!(
                    el.local.as_str(),
                    "body" | "hdr" | "ftr" | "comment" | "footnote" | "endnote" | "txbxContent"
                )
            {
                return Some(node);
            }
            current = el.parent;
        }
        None
    }

    fn is_inline_or_tracked_move_endpoint(&self, endpoint: usize) -> bool {
        if self
            .word_attribute(endpoint, "name")
            .ok()
            .flatten()
            .is_some_and(|name| name.starts_with(TRACKED_MOVE_NAME_PREFIX))
        {
            return true;
        }
        let Some(parent) = self.elements[endpoint].parent else {
            return false;
        };
        let parent_el = &self.elements[parent];
        if !parent_el.word || parent_el.local != "p" {
            return false;
        }
        // A paragraph with a moveFrom/moveTo paragraph-mark revision belongs to a block-level
        // paragraph move; an endpoint inside a paragraph without such a mark is an inline move.
        let has_paragraph_move_mark = parent_el
            .children
            .first()
            .copied()
            .filter(|&c| self.elements[c].word && self.elements[c].local == "pPr")
            .and_then(|ppr| {
                self.elements[ppr]
                    .children
                    .iter()
                    .copied()
                    .find(|&c| self.elements[c].word && self.elements[c].local == "rPr")
            })
            .is_some_and(|rpr| {
                self.elements[rpr].children.iter().any(|&c| {
                    self.elements[c].revision.as_ref().is_some_and(|m| {
                        matches!(m.kind, RevisionKind::MoveFrom | RevisionKind::MoveTo)
                    })
                })
            });
        !has_paragraph_move_mark
    }

    fn collect_move_revisions_in(&self, root: usize, target: &mut HashSet<usize>) {
        let end = self.elements[root].end;
        let mut current = root;
        while current < self.elements.len() && self.elements[current].start < end {
            if self.elements[current].revision.is_some() {
                target.insert(current);
            }
            current += 1;
        }
    }

    fn populate_move_state(
        &self,
        resolution: Resolution,
        tracked_pairs: &[TrackedMovePair],
        all_move_endpoints: &[(usize, usize)],
        state: &mut RenderState<'_>,
    ) {
        let mut owned_move_endpoints = HashSet::new();
        for pair in tracked_pairs {
            owned_move_endpoints.extend(pair.ranges);
            if pair.all_selected(self, &state.scope) {
                state.completed_move_ranges.extend(pair.ranges);
                state.qualified_move_revisions.extend(&pair.member_nodes);
                if let Some((source_para, dest_para)) = pair.paragraph_move {
                    let (removed, retained) = if matches!(resolution, Resolution::Accept) {
                        (source_para, dest_para)
                    } else {
                        (dest_para, source_para)
                    };
                    state.paragraph_moves.insert(
                        removed,
                        ParagraphMove {
                            removed,
                            retained,
                            ranges: pair.ranges,
                            revision_count: pair.member_nodes.len(),
                        },
                    );
                }
            }
        }
        for movement in self.qualified_paragraph_moves(resolution, &state.scope) {
            debug_assert_ne!(movement.removed, movement.retained);
            debug_assert!(movement.revision_count >= 4);
            owned_move_endpoints.extend(movement.ranges);
            if state.paragraph_moves.contains_key(&movement.removed) {
                continue;
            }
            state.completed_move_ranges.extend(movement.ranges);
            self.collect_move_revisions_in(movement.removed, &mut state.qualified_move_revisions);
            self.collect_move_revisions_in(movement.retained, &mut state.qualified_move_revisions);
            state.paragraph_moves.insert(movement.removed, movement);
        }
        for &(story, endpoint) in all_move_endpoints {
            if !owned_move_endpoints.contains(&endpoint)
                && self.is_inline_or_tracked_move_endpoint(endpoint)
            {
                state.malformed_move_stories.insert(story);
            }
        }
    }

    fn qualified_tracked_move_pairs(&self) -> (Vec<TrackedMovePair>, Vec<(usize, usize)>) {
        let is_endpoint = |element: &XmlElement| {
            element.word
                && matches!(
                    element.local.as_str(),
                    "moveFromRangeStart"
                        | "moveFromRangeEnd"
                        | "moveToRangeStart"
                        | "moveToRangeEnd"
                )
        };
        if !self.elements.iter().any(is_endpoint) {
            return (Vec::new(), Vec::new());
        }
        const W16DU: &str = "http://schemas.microsoft.com/office/word/2023/wordml/word16du";
        let mut stories = vec![None; self.elements.len()];
        let mut child_slots = vec![0usize; self.elements.len()];
        let mut boundaries = vec![0usize; self.elements.len() + 1];
        let mut all_endpoints = Vec::new();
        let mut all_starts_by_id = HashMap::<(usize, bool, i32), Vec<usize>>::new();
        let mut all_ends_by_id = HashMap::<(usize, bool, i32), Vec<usize>>::new();
        let mut all_starts_by_name = HashMap::<(usize, bool, String), Vec<usize>>::new();
        let mut headers = HashMap::<usize, (usize, bool, i32, Option<String>, bool)>::new();
        let mut start_order = Vec::new();

        for (index, element) in self.elements.iter().enumerate() {
            stories[index] = element.parent.and_then(|parent| stories[parent]);
            if element.word
                && element.modeled
                && matches!(
                    element.local.as_str(),
                    "body" | "hdr" | "ftr" | "comment" | "footnote" | "endnote" | "txbxContent"
                )
            {
                stories[index] = Some(index);
            }
            for (slot, &child) in element.children.iter().enumerate() {
                child_slots[child] = slot;
            }
            let endpoint = is_endpoint(element);
            boundaries[index + 1] = boundaries[index] + usize::from(endpoint);
            if !endpoint {
                continue;
            }
            let Some(story) = stories[index] else {
                continue;
            };
            all_endpoints.push((story, index));
            let from = element.local.starts_with("moveFrom");
            let is_start = element.local.ends_with("Start");
            // Count every endpoint's decoded id/name even if malformed so duplicates always disqualify.
            if let Ok(Some(raw_id)) = self.word_attribute(index, "id")
                && let Ok(parsed_id) = raw_id.parse::<i32>()
            {
                if is_start {
                    all_starts_by_id
                        .entry((story, from, parsed_id))
                        .or_default()
                        .push(index);
                } else {
                    all_ends_by_id
                        .entry((story, from, parsed_id))
                        .or_default()
                        .push(index);
                }
            }
            if is_start && let Ok(Some(decoded_name)) = self.word_attribute(index, "name") {
                all_starts_by_name
                    .entry((story, from, decoded_name))
                    .or_default()
                    .push(index);
            }
            let Some(attributes) = self.ordinary_note_attributes(index).ok().flatten() else {
                continue;
            };
            let id = attributes
                .iter()
                .find(|(ns, key, _)| ns == WORD_NS && key == "id")
                .and_then(|(_, _, value)| value.parse::<i32>().ok());
            let name = attributes
                .iter()
                .find(|(ns, key, _)| ns == WORD_NS && key == "name")
                .map(|(_, _, value)| value.clone());
            let Some(id) = id else {
                continue;
            };
            let valid = attributes.iter().all(|(ns, key, value)| {
                (ns == WORD_NS
                    && (matches!(key.as_str(), "id" | "author")
                        || is_start && key == "name"
                        || key == "date" && Instant::parse(value).is_ok()))
                    || (ns == W16DU && key == "dateUtc" && Instant::parse(value).is_ok())
            }) && element.children.is_empty()
                && (element.empty
                    || self.source[element.open_end..element.close_start]
                        .iter()
                        .all(u8::is_ascii_whitespace));
            headers.insert(index, (story, from, id, name, valid));
            if is_start {
                start_order.push(index);
            }
        }

        // Sweep-line overlap detection per story across all valid matched start/end ranges.
        let mut components = HashMap::<usize, (usize, Vec<usize>)>::new();
        let mut overlapping = HashSet::new();
        for &start in &start_order {
            let (story, from, id, _, _) = &headers[&start];
            let key = (*story, *from, *id);
            let Some(end) = all_ends_by_id
                .get(&key)
                .filter(|items| items.len() == 1)
                .and_then(|items| items.first())
                .copied()
            else {
                continue;
            };
            if all_starts_by_id.get(&key).is_none_or(|v| v.len() != 1) || end <= start {
                continue;
            }
            let entry = components.entry(*story).or_insert((0, Vec::new()));
            if self.elements[start].start >= entry.0 {
                if entry.1.len() > 1 {
                    overlapping.extend(entry.1.iter().copied());
                }
                entry.1.clear();
            }
            entry.0 = entry.0.max(self.elements[end].end);
            entry.1.push(start);
        }
        for (_, members) in components.values() {
            if members.len() > 1 {
                overlapping.extend(members.iter().copied());
            }
        }

        let whitespace = |from: usize, to: usize| {
            self.source
                .get(from..to)
                .is_some_and(|bytes| bytes.iter().all(u8::is_ascii_whitespace))
        };

        let inline_side =
            |start: usize, end: usize, from: bool| -> Option<(Vec<usize>, Vec<i32>)> {
                if end <= start || boundaries[end + 1] - boundaries[start] != 2 {
                    return None;
                }
                let parent = self.elements[start].parent?;
                if self.elements[end].parent != Some(parent) {
                    return None;
                }
                let parent_el = &self.elements[parent];
                if !parent_el.word
                    || !parent_el.modeled
                    || parent_el.local != "p"
                    || !self.semantic_element(parent)
                {
                    return None;
                }
                let s_slot = child_slots[start];
                let e_slot = child_slots[end];
                if e_slot <= s_slot + 1 {
                    return None;
                }
                let expected_kind = if from {
                    RevisionKind::MoveFrom
                } else {
                    RevisionKind::MoveTo
                };
                let mut nodes = Vec::new();
                let mut ids = Vec::new();
                let mut cursor = self.elements[start].end;
                for &child in &parent_el.children[s_slot + 1..e_slot] {
                    let child_el = &self.elements[child];
                    if !whitespace(cursor, child_el.start) || !self.semantic_element(child) {
                        return None;
                    }
                    let meta = child_el.revision.as_ref()?;
                    if meta.kind != expected_kind {
                        return None;
                    }
                    nodes.push(child);
                    ids.push(meta.id);
                    cursor = child_el.end;
                }
                if !whitespace(cursor, self.elements[end].start) || nodes.is_empty() {
                    return None;
                }
                Some((nodes, ids))
            };

        let paragraph_side = |start: usize,
                              end: usize,
                              from: bool|
         -> Option<(usize, usize, Vec<usize>, Vec<i32>)> {
            if end <= start || boundaries[end + 1] - boundaries[start] != 2 {
                return None;
            }
            let start_parent = self.elements[start].parent?;
            let paragraph =
                if self.elements[start_parent].word && self.elements[start_parent].local == "p" {
                    start_parent
                } else {
                    *self.elements[start_parent]
                        .children
                        .get(child_slots[start] + 1)?
                };
            let p_el = &self.elements[paragraph];
            if !p_el.word || !p_el.modeled || p_el.local != "p" || !self.semantic_element(paragraph)
            {
                return None;
            }
            let container = p_el.parent?;
            if self.elements[end].parent != Some(container)
                || self.elements[container]
                    .children
                    .get(child_slots[paragraph] + 1)
                    != Some(&end)
                || !whitespace(p_el.end, self.elements[end].start)
            {
                return None;
            }
            if start_parent != paragraph
                && (start_parent != container || !whitespace(self.elements[start].end, p_el.start))
            {
                return None;
            }
            // Check block container chain.
            let mut block = container;
            loop {
                let owner = &self.elements[block];
                if !owner.word || !owner.modeled || !self.semantic_element(block) {
                    return None;
                }
                match owner.local.as_str() {
                    "sdtContent" => {
                        let sdt = owner.parent?;
                        if !self.elements[sdt].word
                            || !self.elements[sdt].modeled
                            || self.elements[sdt].local != "sdt"
                        {
                            return None;
                        }
                        block = self.elements[sdt].parent?;
                    }
                    "body" | "hdr" | "ftr" | "comment" | "footnote" | "endnote" | "txbxContent"
                    | "tc" => break,
                    _ => return None,
                }
            }
            let ppr = *p_el.children.first()?;
            if !self.elements[ppr].word || self.elements[ppr].local != "pPr" {
                return None;
            }
            if start_parent == paragraph && child_slots[start] != 1 {
                return None;
            }
            // Disallow sectPr or pPrChange inside moved paragraph pPr.
            let mut mark_node = None;
            let expected_kind = if from {
                RevisionKind::MoveFrom
            } else {
                RevisionKind::MoveTo
            };
            for &prop_child in &self.elements[ppr].children {
                let prop = &self.elements[prop_child];
                if prop.word && matches!(prop.local.as_str(), "sectPr" | "pPrChange") {
                    return None;
                }
                if prop.word && prop.local == "rPr" {
                    for &rpr_child in &prop.children {
                        let item = &self.elements[rpr_child];
                        if let Some(meta) = &item.revision
                            && (meta.kind != expected_kind
                                || mark_node.replace(rpr_child).is_some())
                        {
                            return None;
                        }
                    }
                }
            }
            let mark_node = mark_node?;
            let mut nodes = vec![mark_node];
            let mut ids = vec![self.elements[mark_node].revision.as_ref()?.id];
            for &child in &p_el.children {
                if child == ppr || child == start {
                    continue;
                }
                let el = &self.elements[child];
                let meta = el.revision.as_ref()?;
                if meta.kind != expected_kind || !self.semantic_element(child) {
                    return None;
                }
                nodes.push(child);
                ids.push(meta.id);
            }
            // Check no unexpected nested revisions inside P.
            let mut cursor = paragraph;
            let expected_set: HashSet<usize> = nodes.iter().copied().collect();
            while cursor < self.elements.len() && self.elements[cursor].start < p_el.end {
                if self.elements[cursor].revision.is_some() && !expected_set.contains(&cursor) {
                    return None;
                }
                cursor += 1;
            }
            Some((paragraph, container, nodes, ids))
        };

        let mut pairs = Vec::new();
        for start in start_order {
            let (story, from, id, name, valid) = &headers[&start];
            if !from || !valid || overlapping.contains(&start) {
                continue;
            }
            let Some(name) = name.as_ref().filter(|n| !n.is_empty()) else {
                continue;
            };
            if all_starts_by_name
                .get(&(*story, true, name.clone()))
                .is_none_or(|v| v.len() != 1)
            {
                continue;
            }
            let Some(opposite) = all_starts_by_name
                .get(&(*story, false, name.clone()))
                .filter(|v| v.len() == 1)
                .and_then(|v| v.first())
                .copied()
            else {
                continue;
            };
            let Some((_, _, other_id, _, other_valid)) = headers.get(&opposite) else {
                continue;
            };
            if !other_valid || overlapping.contains(&opposite) {
                continue;
            }
            let key = (*story, true, *id);
            let other_key = (*story, false, *other_id);
            if all_starts_by_id.get(&key).is_none_or(|v| v.len() != 1)
                || all_starts_by_id
                    .get(&other_key)
                    .is_none_or(|v| v.len() != 1)
            {
                continue;
            }
            let Some(end) = all_ends_by_id
                .get(&key)
                .filter(|v| v.len() == 1)
                .and_then(|v| v.first())
                .copied()
            else {
                continue;
            };
            let Some(other_end) = all_ends_by_id
                .get(&other_key)
                .filter(|v| v.len() == 1)
                .and_then(|v| v.first())
                .copied()
            else {
                continue;
            };
            if !headers.get(&end).is_some_and(|h| h.4)
                || !headers.get(&other_end).is_some_and(|h| h.4)
            {
                continue;
            }
            if let (Some((from_nodes, from_ids)), Some((to_nodes, to_ids))) = (
                inline_side(start, end, true),
                inline_side(opposite, other_end, false),
            ) {
                let mut member_nodes = from_nodes;
                member_nodes.extend(to_nodes);
                let mut member_ids = from_ids;
                member_ids.extend(to_ids);
                pairs.push(TrackedMovePair {
                    ranges: [start, end, opposite, other_end],
                    member_nodes,
                    member_ids,
                    paragraph_move: None,
                });
                continue;
            }
            if name.starts_with(TRACKED_MOVE_NAME_PREFIX)
                && let (
                    Some((from_para, from_container, from_nodes, from_ids)),
                    Some((to_para, to_container, to_nodes, to_ids)),
                ) = (
                    paragraph_side(start, end, true),
                    paragraph_side(opposite, other_end, false),
                )
                && from_para != to_para
                && from_container == to_container
            {
                let mut member_nodes = from_nodes;
                member_nodes.extend(to_nodes);
                let mut member_ids = from_ids;
                member_ids.extend(to_ids);
                pairs.push(TrackedMovePair {
                    ranges: [start, end, opposite, other_end],
                    member_nodes,
                    member_ids,
                    paragraph_move: Some((from_para, to_para)),
                });
            }
        }
        (pairs, all_endpoints)
    }
}

struct TrackedMovePair {
    ranges: [usize; 4],
    member_nodes: Vec<usize>,
    member_ids: Vec<i32>,
    paragraph_move: Option<(usize, usize)>,
}

impl TrackedMovePair {
    fn all_selected(&self, tree: &XmlTree<'_>, scope: &RevisionScope<'_>) -> bool {
        !self.member_nodes.is_empty()
            && self.member_nodes.iter().all(|&node| {
                tree.elements[node]
                    .revision
                    .as_ref()
                    .is_some_and(|meta| scope.matches(meta))
            })
    }
}

fn full_grid_geometry_matches(
    mut accepted: rdocx_oxml::table::CT_Tbl,
    mut original: rdocx_oxml::table::CT_Tbl,
    row: usize,
    cell: usize,
    before: &[i32],
    after: &[i32],
) -> bool {
    if crate::table::validate_table_topology(&accepted).is_err()
        || crate::table::validate_table_topology(&original).is_err()
        || !accepted.content_controls.is_empty()
        || !original.content_controls.is_empty()
        || accepted.rows.len() != original.rows.len()
        || accepted.rows.get(row).is_none_or(|r| cell >= r.cells.len())
    {
        return false;
    }
    let Ok(positions) = crate::table::row_cell_ranges(&accepted.rows[row], after.len()) else {
        return false;
    };
    let (left, right) = positions[cell];
    if right - left != 1 {
        return false;
    }
    let split = if cell == 0 {
        left
    } else {
        left.saturating_sub(1)
    };
    if split >= before.len()
        || before[split] != after[split].checked_add(after[split + 1]).unwrap_or(0)
        || before[..split] != after[..split]
        || before[split + 1..] != after[split + 2..]
    {
        return false;
    }
    let donor = cell.saturating_sub(1);
    let inserted = accepted.rows[row].cells.remove(cell);
    let Some(inserted_width) = inserted.properties.as_ref().and_then(|p| p.width.as_ref()) else {
        return false;
    };
    if inserted_width.width_type != "dxa" || inserted_width.w != after[left] {
        return false;
    }
    for (index, (active, prior)) in accepted.rows.iter_mut().zip(&mut original.rows).enumerate() {
        let Ok(ranges) = crate::table::row_cell_ranges(prior, before.len()) else {
            return false;
        };
        let Some((affected, &(left, right))) = ranges
            .iter()
            .enumerate()
            .find(|(_, (left, right))| *left <= split && split < *right)
        else {
            return false;
        };
        if active.cells.len() != prior.cells.len() {
            return false;
        }
        let Some(props) = active.cells[affected].properties.as_mut() else {
            return false;
        };
        let prior_props = prior.cells[affected].properties.as_ref();
        if index == row {
            let width = if cell == 0 {
                after[split + 1]
            } else {
                after[split]
            };
            if affected != donor
                || right - left != 1
                || props.grid_span.unwrap_or(1) != 1
                || props
                    .width
                    .as_ref()
                    .is_none_or(|p| p.width_type != "dxa" || p.w != width)
            {
                return false;
            }
            props.width = prior_props.and_then(|p| p.width.clone());
        } else if props.grid_span.map(|span| span as usize) != Some(right - left + 1) {
            return false;
        }
        props.grid_span = prior_props.and_then(|p| p.grid_span);
        if prior_props.is_none() && *props == rdocx_oxml::table::CT_TcPr::default() {
            active.cells[affected].properties = None;
        }
        if index == row {
            // The physical pair and its property snapshots establish the
            // transition. Ordinary edits may change either copy's safe content.
            for (active, prior) in active.cells.iter_mut().zip(&mut prior.cells) {
                active.content.clear();
                prior.content.clear();
            }
        }
        if active != prior {
            return false;
        }
    }
    true
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum RunPropertyState {
    PriorAbsent,
    CurrentAbsent,
    CurrentSelfClosing,
}

// F392 delegates to the existing passive test window. No release observer API.
#[cfg(test)]
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(crate) struct F392GuardWork {
    pub(crate) namespace_new_owned_strings: [usize; 4],
    pub(crate) namespace_owned_capacity: [usize; 4],
    pub(crate) namespace_declaration_clone_calls: [usize; 4],
    pub(crate) namespace_declaration_clone_capacity: [usize; 4],
    pub(crate) namespace_working_map_entries: [usize; 4],
    pub(crate) namespace_working_declaration_entries: [usize; 4],
    pub(crate) namespace_working_map_strings: [usize; 4],
    pub(crate) namespace_working_declaration_strings: [usize; 4],

    pub(crate) discovery_blocks: [usize; 4],
    pub(crate) discovery_seen_name_capacity: [usize; 4],
    pub(crate) discovery_name_copy_bytes: [usize; 4],
    pub(crate) discovery_sections: [usize; 4],
    pub(crate) discovery_references: [usize; 4],
    pub(crate) discovery_relationship_visits: [usize; 4],
    pub(crate) discovery_matching_capacity: [usize; 4],
    pub(crate) discovery_target_bytes: [usize; 4],
    pub(crate) discovery_seen_attempts: [usize; 4],
    pub(crate) discovery_seen_len: [usize; 4],
    pub(crate) discovery_seen_capacity: [usize; 4],
    pub(crate) discovery_stories_len: [usize; 4],
    pub(crate) discovery_stories_capacity: [usize; 4],
    pub(crate) discovery_name_capacity: [usize; 4],
    pub(crate) discovery_kind_mappings: [usize; 4],
    pub(crate) discovery_mapped_len: [usize; 4],
    pub(crate) discovery_mapped_capacity: [usize; 4],
    pub(crate) discovery_excluded_parts: [usize; 4],

    pub(crate) tree_attribute_visits: [usize; 4],
    pub(crate) tree_children_capacity: [usize; 4],
    pub(crate) tree_children_reserved: [usize; 4],
    pub(crate) tree_owned_bytes: [usize; 4],
    pub(crate) tree_owned_capacity: [usize; 4],
    pub(crate) tree_scalar_appended_bytes: [usize; 4],
    pub(crate) scope_live_entries: [usize; 4],
    pub(crate) scope_live_string_capacity: [usize; 4],
    pub(crate) binding_retain_visits: [usize; 4],
    pub(crate) word_attribute_visits: [usize; 4],
    pub(crate) invalid: bool,
    pub(crate) guard_calls: usize,
    pub(crate) guard_ok: usize,
    pub(crate) guard_errors: usize,
    pub(crate) lookups: [usize; 4],
    pub(crate) relationship_visits: [usize; 4],
    pub(crate) links_len: [usize; 4],
    pub(crate) links_capacity: [usize; 4],
    pub(crate) copied_xmls: [usize; 4],
    pub(crate) copied_xml_bytes: [usize; 4],
    pub(crate) copied_xml_capacity: [usize; 4],
    pub(crate) part_name_bytes: [usize; 4],
    pub(crate) parse_attempts: [usize; 4],
    pub(crate) parse_ok: [usize; 4],
    pub(crate) tree_input_bytes: [usize; 4],
    pub(crate) tree_read_attempts: [usize; 4],
    pub(crate) tree_events: [usize; 4],
    pub(crate) tree_advanced_bytes: [usize; 4],
    pub(crate) tree_nodes: [usize; 4],
    pub(crate) tree_child_edges: [usize; 4],
    pub(crate) tree_elements_capacity: [usize; 4],
    pub(crate) tree_stack_capacity: [usize; 4],
    pub(crate) tree_stack_depth: [usize; 4],
    pub(crate) tree_scopes_capacity: [usize; 4],
    pub(crate) tree_buffer_capacity: [usize; 4],
    pub(crate) tree_name_bytes: [usize; 4],
    pub(crate) tree_name_capacity: [usize; 4],
    pub(crate) tree_scalar_bytes: [usize; 4],
    pub(crate) tree_scalar_capacity: [usize; 4],
    pub(crate) namespace_clone_entries: [usize; 4],
    pub(crate) namespace_clone_bytes: [usize; 4],
    pub(crate) namespace_map_capacity: [usize; 4],
    pub(crate) namespace_declaration_capacity: [usize; 4],
    pub(crate) metadata_copy_bytes: [usize; 4],
    pub(crate) word_attribute_calls: [usize; 4],
    pub(crate) word_attribute_ancestors: [usize; 4],
    pub(crate) word_attribute_capacity: [usize; 4],
    pub(crate) word_attribute_reads: [usize; 4],
    pub(crate) word_attribute_bytes: [usize; 4],
    pub(crate) scope_read_attempts: [usize; 4],
    pub(crate) scope_events: [usize; 4],
    pub(crate) scope_advanced_bytes: [usize; 4],
    pub(crate) scope_attribute_visits: [usize; 4],
    pub(crate) binding_clone_entries: [usize; 4],
    pub(crate) binding_clone_bytes: [usize; 4],
    pub(crate) binding_vec_capacity: [usize; 4],
    pub(crate) binding_owned_bytes: [usize; 4],
    pub(crate) binding_owned_capacity: [usize; 4],
    pub(crate) owner_visits: [usize; 4],
    pub(crate) owners_len: [usize; 4],
    pub(crate) owners_capacity: [usize; 4],
    pub(crate) owner_binding_bytes: [usize; 4],
    pub(crate) owner_binding_capacity: [usize; 4],
    pub(crate) duplicate_id_attempts: [usize; 4],
    pub(crate) duplicate_ids_len: [usize; 4],
    pub(crate) duplicate_ids_capacity: [usize; 4],
    pub(crate) normal_calls: [usize; 4],
    pub(crate) normal_owner_visits: [usize; 4],
    pub(crate) normal_entries: [usize; 4],
    pub(crate) part_entries: [usize; 4],
    pub(crate) parts_capacity: [usize; 4],
    pub(crate) part_name_capacity: [usize; 4],
    pub(crate) sort_comparisons: [usize; 4],
    pub(crate) dedup_comparisons: [usize; 4],
    pub(crate) admission_calls: [usize; 4],
    pub(crate) admission_roots: [usize; 4],
    pub(crate) admission_roots_capacity: [usize; 4],
    pub(crate) admission_fold: [usize; 4],
    pub(crate) admission_capacity: [usize; 4],
    pub(crate) inventory_nodes: [usize; 4],
    pub(crate) old_ancestor_visits: [usize; 4],
    pub(crate) sites_len: [usize; 4],
    pub(crate) sites_capacity: [usize; 4],
    pub(crate) site_name_bytes: [usize; 4],
    pub(crate) site_name_capacity: [usize; 4],
    pub(crate) extra_ancestor_visits: [usize; 4],
    pub(crate) new_id_probes: [usize; 4],
    pub(crate) moved_insert_attempts: [usize; 4],
    pub(crate) moved_len: [usize; 4],
    pub(crate) moved_capacity: [usize; 4],
    pub(crate) common_probes: [usize; 4],
    pub(crate) common_insertions: [usize; 4],
    pub(crate) common_len: [usize; 4],
    pub(crate) common_capacity: [usize; 4],
    pub(crate) final_probes: [usize; 4],
}

// One lexical phase/borrow gate shared by the two actual instrumentation sites.
// The supplied numeric statements execute here, without retaining a callback.
#[cfg(test)]
macro_rules! f392_observe {
    ($work:ident, $stage:ident, $body:block) => {
        crate::revision::F404_MOVE_WORK.with(|state| {
            let mut state = state.borrow_mut();
            if let Some(work) = state.as_mut()
                && let Some($stage) = work.f392_phase.checked_sub(1).filter(|stage| *stage < 4)
            {
                let $work = &mut work.f392;
                $body
            }
        });
    };
}
#[cfg(test)]
pub(crate) use f392_observe;

#[cfg(test)]
pub(crate) fn f392_add(value: &mut usize, amount: usize, invalid: &mut bool) {
    match value.checked_add(amount) {
        Some(next) => *value = next,
        None => *invalid = true,
    }
}

// Phase1/2 are actual original/edited note operations,3 candidate inventory,
// and4 the late guard. This is reporting context, never source authority.
#[cfg(test)]
pub(crate) struct F392WorkScope {
    previous: Option<usize>,
    phase: usize,
    success: bool,
}
#[cfg(test)]
impl F392WorkScope {
    pub(crate) fn enter(phase: usize) -> Self {
        let previous = F404_MOVE_WORK.with(|state| {
            let mut state = state.borrow_mut();
            state.as_mut().map(|work| {
                let previous = work.f392_phase;
                work.f392_phase = phase;
                if phase == 4 {
                    f392_add(&mut work.f392.guard_calls, 1, &mut work.f392.invalid);
                }
                previous
            })
        });
        Self {
            previous,
            phase,
            success: false,
        }
    }
    pub(crate) fn success(&mut self) {
        self.success = true;
    }
}
#[cfg(test)]
impl Drop for F392WorkScope {
    fn drop(&mut self) {
        if let Some(previous) = self.previous {
            F404_MOVE_WORK.with(|state| {
                if let Some(work) = state.borrow_mut().as_mut() {
                    if work.f392_phase != self.phase {
                        work.f392.invalid = true;
                    }
                    if self.phase == 4 {
                        let target = if self.success {
                            &mut work.f392.guard_ok
                        } else {
                            &mut work.f392.guard_errors
                        };
                        f392_add(target, 1, &mut work.f392.invalid);
                    }
                    work.f392_phase = previous;
                }
            });
        }
    }
}

#[cfg(test)]
#[derive(Debug, Default)]
pub(crate) struct ParagraphMoveWork {
    pub(crate) f392: F392GuardWork,
    pub(crate) f392_phase: usize,
    f406_calls: usize,
    f406_extract_calls: usize,
    f406_pair_candidates: usize,
    f406_extended_shape_attempts: usize,
    f406_pair_metadata_peak_bytes: usize,
    f406_extract_nodes: usize,
    f406_revision_copies: usize,
    f406_metadata_bytes: usize,
    precheck: usize,
    inventory: usize,
    child_edges: usize,
    boundary_updates: usize,
    endpoints: usize,
    endpoint_memberships: [usize; 3],
    endpoint_name_bytes: usize,
    overlap_steps: usize,
    side_entries: usize,
    side_nodes: usize,
    revision_visits: usize,
    scope_calls: usize,
    attribute_calls: usize,
    ancestor_visits: usize,
    prefix_comparisons: usize,
    cloned_bindings: usize,
    cloned_bytes: usize,
    decoded_bytes: usize,
    array_lengths: [usize; 3],
    collection_lengths: [usize; 8],
    property_peak: usize,
    property_names_peak: usize,
    run_names_peak: usize,
    scope_peak: usize,
    attributes_peak: usize,
    expanded_peak: usize,
    side_revision_counts: Vec<usize>,
    byte_calls: Vec<(usize, usize, usize)>,
}

#[cfg(test)]
thread_local! {
    pub(crate) static F404_MOVE_WORK: std::cell::RefCell<Option<ParagraphMoveWork>> = const { std::cell::RefCell::new(None) };
}

// Passive crate-local access to the existing test observer. No release API.
#[cfg(test)]
pub(crate) fn f406_begin_pair_work() {
    F404_MOVE_WORK.with(|work| {
        assert!(
            work.borrow().is_none(),
            "F406 observer must not replace an active observer"
        );
        *work.borrow_mut() = Some(ParagraphMoveWork::default());
    });
}

#[cfg(test)]
pub(crate) fn f406_take_pair_work() -> Option<[usize; 6]> {
    F404_MOVE_WORK.with(|work| {
        work.borrow_mut().take().map(|work| {
            eprintln!(
                "F406_EXTRACTION calls={} nodes={} revisions={} metadata_bytes={} pair_candidates={} extended_shape_attempts={} pair_metadata_peak_bytes={}",
                work.f406_extract_calls,
                work.f406_extract_nodes,
                work.f406_revision_copies,
                work.f406_metadata_bytes,
                work.f406_pair_candidates,
                work.f406_extended_shape_attempts,
                work.f406_pair_metadata_peak_bytes
            );
            [
                work.f406_calls,
                work.precheck,
                work.side_nodes,
                work.f406_pair_candidates,
                work.f406_extended_shape_attempts,
                work.f406_pair_metadata_peak_bytes,
            ]
        })
    })
}

pub(crate) struct ParagraphMove {
    removed: usize,
    retained: usize,
    ranges: [usize; 4],
    revision_count: usize,
}

struct RenderState<'a> {
    resolution: Resolution,
    scope: RevisionScope<'a>,
    resolved: HashSet<usize>,
    /// True while rendering content that the resolution removes, such as a
    /// removed row. Its paragraph marks need no merge partner.
    discarded: bool,
    leaf_elements: Vec<usize>,
    // Only the public main story can qualify this, after preparing drawing rows.
    complete_prepared_author: bool,
    // Only exact indices returned by successful v3 receiver preparation.
    // Ordinary comparison observations and legacy debts never populate this.
    move_drawing_elements: HashSet<usize>,
    leaf_ranges: Vec<Option<Range<usize>>>,
    leaf_updates: Vec<usize>,
    retiring_simple_fields: HashSet<usize>,
    accepted_run_property_states: HashMap<usize, RunPropertyState>,
    paragraph_moves: HashMap<usize, ParagraphMove>,
    completed_move_ranges: HashSet<usize>,
    qualified_move_revisions: HashSet<usize>,
    malformed_move_stories: HashSet<usize>,
    /// True for elements that hold or enclose any revision, move, retiring
    /// field, or observed comparison leaf. Inactive subtrees copy verbatim.
    subtree_active: Vec<bool>,
    /// Source offsets preserve physical cells even inside nested row controls.
    cell_grid_changes: BTreeMap<usize, (u32, Option<u32>)>,
}

impl RenderState<'_> {
    fn has_cell_grid_edit(&self, element: &XmlElement) -> bool {
        !self.cell_grid_changes.is_empty()
            && self
                .cell_grid_changes
                .range(element.start..element.end)
                .next()
                .is_some()
    }

    /// Validate one freshly rendered append before changing its coordinate frame.
    fn shift_observed_leaves(&mut self, from: usize, offset: usize, length: usize) -> Result<()> {
        for &index in self
            .leaf_updates
            .get(from..)
            .ok_or_else(|| Error::Other("invalid cell observer update mark".into()))?
        {
            let range = self
                .leaf_ranges
                .get_mut(index)
                .ok_or_else(|| Error::Other("invalid cell observer leaf index".into()))?;
            if let Some(range) = range {
                if range.start >= range.end || range.end > length {
                    return Err(Error::Other(
                        "cell observer range escapes its rendered child".into(),
                    ));
                }
                range.start = range
                    .start
                    .checked_add(offset)
                    .ok_or_else(|| Error::Other("cell observer offset overflow".into()))?;
                range.end = range
                    .end
                    .checked_add(offset)
                    .ok_or_else(|| Error::Other("cell observer offset overflow".into()))?;
            }
        }
        Ok(())
    }

    fn shift_leaves(&mut self, from: usize, offset: usize) {
        for &index in &self.leaf_updates[from..] {
            if let Some(range) = &mut self.leaf_ranges[index] {
                range.start += offset;
                range.end += offset;
            }
        }
    }
}

/// Operation-private source transport for the comparison Field publication.
/// Ordinary public revision resolution never creates or carries this observer.
pub(crate) struct NotePublication {
    pub(crate) part_name: String,
    pub(crate) revision_id: i32,
    pub(crate) roots: Vec<Option<Range<usize>>>,
    pub(crate) output: Option<Vec<u8>>,
    source_hash: Option<[u8; 32]>,
}

impl NotePublication {
    pub(crate) fn new(part_name: &str, revision_id: i32, roots: &[Range<usize>]) -> Self {
        Self {
            part_name: part_name.to_owned(),
            revision_id,
            roots: roots.iter().cloned().map(Some).collect(),
            output: None,
            source_hash: None,
        }
    }

    fn validate_source(&self, source: &[u8]) -> Result<()> {
        if self.source_hash != Some(Sha256::digest(source).into()) {
            return Err(Error::Other(
                "note publication transport lost its actual source phase".into(),
            ));
        }
        Ok(())
    }

    pub(crate) fn remove_ranges(
        &mut self,
        part: &str,
        source: &[u8],
        ranges: &[Range<usize>],
    ) -> Result<()> {
        if self.part_name != part {
            return Ok(());
        }
        self.validate_source(source)?;
        let mut previous = 0;
        for range in ranges {
            if range.start >= range.end || range.end > source.len() || range.start < previous {
                return Err(Error::Other(
                    "note publication edits overlap or leave their actual source".into(),
                ));
            }
            previous = range.end;
        }
        for range in self.roots.iter().flatten() {
            if range.start >= range.end || range.end > source.len() {
                return Err(Error::Other(
                    "note publication root is outside its actual source".into(),
                ));
            }
            for edit in ranges {
                if edit.start < range.end
                    && edit.end > range.start
                    && !(edit.start <= range.start && edit.end >= range.end)
                {
                    return Err(Error::Other(
                        "note publication root partially overlaps a retired source owner".into(),
                    ));
                }
            }
        }
        for root in &mut self.roots {
            let Some(range) = root else {
                continue;
            };
            if range.start >= range.end || range.end > source.len() {
                return Err(Error::Other(
                    "note publication root is outside its actual source".into(),
                ));
            }
            let mut removed = false;
            let mut shift = 0;
            for edit in ranges {
                if edit.start <= range.start && edit.end >= range.end {
                    removed = true;
                    break;
                }
                if edit.start < range.end && edit.end > range.start {
                    return Err(Error::Other(
                        "note publication root partially overlaps a retired source owner".into(),
                    ));
                }
                if edit.end <= range.start {
                    shift += edit.len();
                }
            }
            *root = if removed {
                None
            } else {
                Some(range.start - shift..range.end - shift)
            };
        }
        let mut hash = Sha256::new();
        let mut cursor = 0;
        for range in ranges {
            hash.update(&source[cursor..range.start]);
            cursor = range.end;
        }
        hash.update(&source[cursor..]);
        self.source_hash = Some(hash.finalize().into());
        Ok(())
    }
    /// Rebase an actual endpoint-only metadata replacement. Publication roots
    /// may shift or disappear as complete owners, never become guessed slices.
    pub(crate) fn replace_endpoint_ranges(
        &mut self,
        part: &str,
        source: &[u8],
        edits: &[(Range<usize>, Vec<u8>)],
    ) -> Result<()> {
        if self.part_name != part {
            return Ok(());
        }
        self.validate_source(source)?;
        let mut previous = 0;
        for (range, _) in edits {
            if range.start >= range.end || range.end > source.len() || range.start < previous {
                return Err(Error::Other(
                    "note publication endpoint edits overlap or leave their actual source".into(),
                ));
            }
            previous = range.end;
        }
        let mut roots = Vec::with_capacity(self.roots.len());
        for root in &self.roots {
            let Some(range) = root else {
                roots.push(None);
                continue;
            };
            if range.start >= range.end || range.end > source.len() {
                return Err(Error::Other(
                    "note publication root is outside its actual source".into(),
                ));
            }
            let mut removed = 0usize;
            let mut inserted = 0usize;
            let mut discarded = false;
            for (edit, bytes) in edits {
                if edit.start <= range.start && edit.end >= range.end {
                    discarded = true;
                    break;
                }
                if edit.start < range.end && edit.end > range.start {
                    return Err(Error::Other(
                        "note publication root partially overlaps a rewritten endpoint".into(),
                    ));
                }
                if edit.end <= range.start {
                    removed = removed.checked_add(edit.len()).ok_or_else(|| {
                        Error::Other("publication endpoint shift overflow".into())
                    })?;
                    inserted = inserted.checked_add(bytes.len()).ok_or_else(|| {
                        Error::Other("publication endpoint shift overflow".into())
                    })?;
                }
            }
            roots.push(if discarded {
                None
            } else {
                let start = range
                    .start
                    .checked_sub(removed)
                    .and_then(|at| at.checked_add(inserted));
                let end = range
                    .end
                    .checked_sub(removed)
                    .and_then(|at| at.checked_add(inserted));
                Some(
                    start
                        .zip(end)
                        .map(|(start, end)| start..end)
                        .ok_or_else(|| {
                            Error::Other("publication endpoint root shift overflow".into())
                        })?,
                )
            });
        }
        let mut hash = Sha256::new();
        let mut cursor = 0;
        for (range, bytes) in edits {
            hash.update(&source[cursor..range.start]);
            hash.update(bytes);
            cursor = range.end;
        }
        hash.update(&source[cursor..]);
        self.roots = roots;
        self.source_hash = Some(hash.finalize().into());
        Ok(())
    }
}

impl Document {
    /// Accept every modeled revision in the main document and related stories.
    pub fn accept_all(&mut self) -> Result<usize> {
        self.resolve_revisions(Resolution::Accept, RevisionScope::All)
    }

    /// Reject every modeled revision in the main document and related stories.
    pub fn reject_all(&mut self) -> Result<usize> {
        self.resolve_revisions(Resolution::Reject, RevisionScope::All)
    }

    /// Accept every modeled revision written by `author`.
    pub fn accept_revisions_by_author(&mut self, author: &str) -> Result<usize> {
        self.resolve_revisions(Resolution::Accept, RevisionScope::Author(author))
    }

    /// Reject every modeled revision written by `author`.
    pub fn reject_revisions_by_author(&mut self, author: &str) -> Result<usize> {
        self.resolve_revisions(Resolution::Reject, RevisionScope::Author(author))
    }

    /// Accept every modeled revision in the inclusive RFC 3339 instant range.
    pub fn accept_revisions_in_date_range(&mut self, start: &str, end: &str) -> Result<usize> {
        let scope = date_scope(start, end)?;
        self.resolve_revisions(Resolution::Accept, scope)
    }

    /// Reject every modeled revision in the inclusive RFC 3339 instant range.
    pub fn reject_revisions_in_date_range(&mut self, start: &str, end: &str) -> Result<usize> {
        let scope = date_scope(start, end)?;
        self.resolve_revisions(Resolution::Reject, scope)
    }

    /// Accept every modeled revision element carrying `id`.
    pub fn accept_revision_id(&mut self, id: i32) -> Result<usize> {
        self.resolve_revisions(Resolution::Accept, RevisionScope::Id(id))
    }

    /// Reject every modeled revision element carrying `id`.
    pub fn reject_revision_id(&mut self, id: i32) -> Result<usize> {
        self.resolve_revisions(Resolution::Reject, RevisionScope::Id(id))
    }

    /// Accept every modeled revision element whose `w:id` is in `ids`.
    pub(crate) fn accept_revision_ids(&mut self, ids: &HashSet<i32>) -> Result<usize> {
        self.resolve_revisions(Resolution::Accept, RevisionScope::Ids(ids))
    }

    /// Reject every modeled revision element whose `w:id` is in `ids`.
    pub(crate) fn reject_revision_ids(&mut self, ids: &HashSet<i32>) -> Result<usize> {
        self.resolve_revisions(Resolution::Reject, RevisionScope::Ids(ids))
    }

    fn resolve_revisions(
        &mut self,
        resolution: Resolution,
        scope: RevisionScope<'_>,
    ) -> Result<usize> {
        self.resolve_revisions_with_note_publication(resolution, scope, None)
    }

    pub(crate) fn resolve_revisions_with_note_publication(
        &mut self,
        resolution: Resolution,
        scope: RevisionScope<'_>,
        mut publication: Option<&mut NotePublication>,
    ) -> Result<usize> {
        let mut candidate = self.clone_for_staging();
        candidate.prepare_staged_package(None)?;
        let mut drawing_debt = DrawingDebtReceiver::read(&candidate);
        let footnote_custody = crate::comparison::validate_footnote_custody(&candidate, &scope)?;
        let footnote_was_pending = crate::comparison::footnote_work_pending(&candidate)?;
        // Defer discovery errors until the unchanged main renderer has run.
        let ordinary =
            crate::comparison::ordinary_footnote_owners(&candidate, &footnote_custody, &scope);
        if let Some(trace) = publication.as_deref_mut() {
            if candidate.footnotes_part_name.as_deref() != Some(trace.part_name.as_str()) {
                return Err(Error::Other(
                    "publication trace has no positively discovered note part".into(),
                ));
            }
            let bytes = candidate
                .package
                .get_part(&trace.part_name)
                .ok_or_else(|| Error::Other("publication note part is missing".into()))?;
            let roots = trace
                .roots
                .iter()
                .cloned()
                .collect::<Option<Vec<_>>>()
                .ok_or_else(|| Error::Other("publication starts with a missing root".into()))?;
            let mut tree = XmlTree::parse(bytes)?;
            tree.qualify_note_revisions()?;
            publication_root_indices(&tree, resolution, &scope, trace.revision_id, &roots)?;
            trace.source_hash = Some(Sha256::digest(bytes).into());
        }
        let source = candidate
            .package
            .get_part(&candidate.doc_part_name)
            .ok_or_else(|| {
                Error::Other(format!(
                    "missing revision story part {}",
                    candidate.doc_part_name
                ))
            })?
            .to_vec();
        let tree = XmlTree::parse(&source)?;
        let drawing_runs = drawing_debt.prepare_tree(&tree, &candidate.doc_part_name, &scope);
        let drawing_run_count = drawing_runs.len();
        let complete_prepared_author = drawing_run_count != 0
            && drawing_debt.pending.is_none()
            && drawing_debt.selected_locator
            && tree.has_complete_author_selection(&scope);
        let move_drawing_elements =
            drawing_debt.prepared_move_elements(&candidate.doc_part_name, &drawing_runs);
        let (tracked_pairs, all_move_endpoints) = tree.qualified_tracked_move_pairs();
        let expanded_scope = tree.expand_tracked_selection(&scope, &tracked_pairs);
        let main_scope = expanded_scope
            .as_ref()
            .map_or_else(|| scope.clone(), RevisionScope::Ids);
        let mut state = RenderState {
            resolution,
            scope: main_scope,
            resolved: HashSet::new(),
            discarded: false,
            leaf_elements: drawing_runs,
            complete_prepared_author,
            move_drawing_elements,
            leaf_ranges: vec![None; drawing_run_count],
            leaf_updates: Vec::new(),
            retiring_simple_fields: HashSet::new(),
            accepted_run_property_states: HashMap::new(),
            paragraph_moves: HashMap::new(),
            completed_move_ranges: HashSet::new(),
            qualified_move_revisions: HashSet::new(),
            malformed_move_stories: HashSet::new(),
            subtree_active: Vec::new(),
            cell_grid_changes: BTreeMap::new(),
        };
        state.retiring_simple_fields = tree.carried_simple_field_retirements(&state)?;
        tree.populate_move_state(resolution, &tracked_pairs, &all_move_endpoints, &mut state);
        state.subtree_active = tree.compute_subtree_activity(&state);
        let mut output = Vec::with_capacity(source.len());
        output.extend_from_slice(&source[..tree.elements[tree.root].start]);
        let rendered_root = tree.render(tree.root, &mut state, false)?;
        state.shift_leaves(0, output.len());
        output.extend_from_slice(&rendered_root);
        output.extend_from_slice(&source[tree.elements[tree.root].end..]);

        let mut resolved = state.resolved.len();
        if resolved > 0 {
            let staged = CT_Document::from_xml(&output)?;
            staged.to_xml()?;
            drawing_debt.observe_render(
                &candidate.doc_part_name,
                &output,
                std::mem::take(&mut state.leaf_ranges),
            );
            candidate.document = crate::document::DocumentModel::unproved(staged);
            candidate.package.set_part(&candidate.doc_part_name, output);
        }

        let ordinary = ordinary?;
        let (removed_note_revisions, ordinary_owner_removed) =
            crate::comparison::remove_selected_note_definitions(
                &mut candidate,
                &footnote_custody,
                &ordinary,
                matches!(resolution, Resolution::Accept),
                publication.as_deref_mut(),
            )?;
        resolved = resolved
            .checked_add(removed_note_revisions)
            .ok_or_else(|| Error::Other("resolved revision count overflowed".into()))?;
        let story_parts = crate::comparison::revision_story_parts(&candidate)?;
        for (_, part_name) in story_parts {
            let part = candidate
                .package
                .get_part(&part_name)
                .ok_or_else(|| Error::Other(format!("missing revision story part {part_name}")))?
                .to_vec();
            let (updated, count) = if let Some(trace) = publication
                .as_deref_mut()
                .filter(|trace| trace.part_name == part_name)
            {
                trace.validate_source(&part)?;
                let active = trace
                    .roots
                    .iter()
                    .enumerate()
                    .filter_map(|(index, root)| root.clone().map(|root| (index, root)))
                    .collect::<Vec<_>>();
                let (updated, count, mapped) = if active.is_empty() {
                    let (updated, count) = resolve_story_xml_with_drawing_debt(
                        &part,
                        resolution,
                        scope.clone(),
                        &mut drawing_debt,
                        &part_name,
                    )?;
                    (updated, count, Vec::new())
                } else {
                    resolve_story_xml_with_publication_roots(
                        &part,
                        resolution,
                        scope.clone(),
                        trace.revision_id,
                        &active
                            .iter()
                            .map(|(_, root)| root.clone())
                            .collect::<Vec<_>>(),
                        Some((&mut drawing_debt, &part_name)),
                    )?
                };
                if mapped.len() != active.len() {
                    return Err(Error::Other(
                        "publication renderer changed its root inventory".into(),
                    ));
                }
                for ((index, _), root) in active.into_iter().zip(mapped) {
                    trace.roots[index] = root;
                }
                trace.source_hash = Some(Sha256::digest(&updated).into());
                (updated, count)
            } else {
                resolve_story_xml_with_drawing_debt(
                    &part,
                    resolution,
                    scope.clone(),
                    &mut drawing_debt,
                    &part_name,
                )?
            };
            if count > 0 {
                candidate.package.set_part(&part_name, updated);
                resolved = resolved
                    .checked_add(count)
                    .ok_or_else(|| Error::Other("resolved revision count overflowed".to_owned()))?;
            }
        }
        if let Some((record, metadata)) = comment_comparison_record(&candidate)?
            && scope.matches(&metadata)
        {
            let version = record.get("version").and_then(serde_json::Value::as_u64);
            if version == Some(crate::comparison::RETAINED_COMMENT_COMPARISON_VERSION) {
                let original = crate::comparison::retained_comparison_comments(&record)?;
                let clear_bundle = candidate.resolve_retained_comparison_comments(
                    &original,
                    matches!(resolution, Resolution::Accept),
                )?;
                if clear_bundle {
                    crate::comparison::apply_comment_snapshot(
                        &mut candidate,
                        &serde_json::Value::Array(Vec::new()),
                        true,
                    )?;
                }
            } else if matches!(resolution, Resolution::Reject) {
                if let Some(ids) = record
                    .get("added_reply_ids")
                    .and_then(serde_json::Value::as_array)
                {
                    for id in ids.iter().rev() {
                        let id = id
                            .as_i64()
                            .and_then(|id| i32::try_from(id).ok())
                            .ok_or_else(|| {
                                Error::Other("invalid comparison reply identity".into())
                            })?;
                        candidate.remove_comment(id)?;
                    }
                }
                crate::comparison::apply_comment_snapshot(
                    &mut candidate,
                    record.get("original").ok_or_else(|| {
                        Error::Other("missing original comment snapshot".to_owned())
                    })?,
                    version == Some(2),
                )?;
            }
            candidate
                .package
                .remove_part(crate::comparison::COMMENT_COMPARISON_PART);
            candidate
                .package
                .content_types
                .remove_override(crate::comparison::COMMENT_COMPARISON_PART);
            if let Some(relationships) = candidate
                .package
                .get_part_rels_mut(&candidate.doc_part_name)
            {
                relationships.items.retain(|relationship| {
                    relationship.rel_type != crate::comparison::COMMENT_COMPARISON_REL
                        || oxml_opc::OpcPackage::resolve_rel_target(
                            &candidate.doc_part_name,
                            &relationship.target,
                        ) != crate::comparison::COMMENT_COMPARISON_PART
                });
            }
            resolved = resolved
                .checked_add(1)
                .ok_or_else(|| Error::Other("resolved revision count overflowed".to_owned()))?;
        }
        if resolved == 0 {
            if matches!(scope, RevisionScope::All) || drawing_debt.selected_locator {
                if let Some(error) = drawing_debt.pending.take() {
                    return Err(error);
                }
                if matches!(scope, RevisionScope::All) && !drawing_debt.rows.is_empty() {
                    return Err(Error::Other(
                        "drawing inverse story was not actually visited".into(),
                    ));
                }
            }
            return Ok(0);
        }
        crate::comparison::validate_removed_ordinary_note_references(
            &candidate,
            &ordinary,
            matches!(resolution, Resolution::Accept),
        )?;
        crate::comparison::settle_footnote_custody(
            &mut candidate,
            &footnote_custody,
            matches!(resolution, Resolution::Accept),
            footnote_was_pending,
            ordinary_owner_removed,
            publication.as_deref_mut(),
            Some(&mut drawing_debt),
        )?;
        candidate.reconcile_comment_removal(self)?;
        drawing_debt.finish(&mut candidate, resolution, &scope)?;
        candidate = crate::comparison::reopen_staged(candidate)?;
        drawing_debt.validate_final_binding(&candidate)?;
        if let Some(trace) = publication {
            if let Some(bytes) = candidate.package.get_part(&trace.part_name) {
                trace.validate_source(bytes)?;
                trace.output = Some(bytes.to_vec());
            } else if trace.roots.iter().any(Option::is_some) {
                return Err(Error::Other(
                    "publication part disappeared with retained roots".into(),
                ));
            }
        }
        self.commit_staged_mutation(candidate);
        Ok(resolved)
    }
}

#[cfg(test)]
pub(crate) fn resolve_story_xml(
    source: &[u8],
    resolution: Resolution,
    scope: RevisionScope<'_>,
) -> Result<(Vec<u8>, usize)> {
    let (output, count, _) = resolve_story_xml_with_leaf_ranges(source, resolution, scope, &[])?;
    Ok((output, count))
}

fn resolve_story_xml_with_drawing_debt(
    source: &[u8],
    resolution: Resolution,
    scope: RevisionScope<'_>,
    drawing: &mut DrawingDebtReceiver,
    part: &str,
) -> Result<(Vec<u8>, usize)> {
    let mut tree = XmlTree::parse(source)?;
    tree.qualify_note_revisions()?;
    let selected = drawing.prepare_tree(&tree, part, &scope);
    let move_elements = drawing.prepared_move_elements(part, &selected);
    let (output, count, mapped) =
        render_with_source_ranges(&tree, resolution, scope, selected, move_elements)?;
    if count > 0 {
        drawing.observe_render(part, &output, mapped);
    }
    Ok((output, count))
}

/// Transport positively associated whole text leaves through the actual resolver.
/// Indices are local source occurrences. No output correspondence is discovered.
pub(crate) fn resolve_story_xml_with_leaf_ranges(
    source: &[u8],
    resolution: Resolution,
    scope: RevisionScope<'_>,
    leaves: &[Range<usize>],
) -> Result<ResolvedStoryLeaves> {
    let mut tree = XmlTree::parse(source)?;
    tree.qualify_note_revisions()?;
    let mut selected = Vec::with_capacity(leaves.len());
    let mut previous_end = 0;
    for range in leaves {
        if range.start >= range.end || range.end > source.len() || range.start < previous_end {
            return Err(Error::Other(
                "invalid or overlapping comparison leaf ranges".into(),
            ));
        }
        let index = tree
            .elements
            .iter()
            .position(|element| element.start == range.start && element.end == range.end)
            .ok_or_else(|| {
                Error::Other("comparison leaf range is not a whole source element".into())
            })?;
        let element = &tree.elements[index];
        if !element.word
            || !matches!(element.local.as_str(), "t" | "delText")
            || !element.children.is_empty()
            || !element.parent.is_some_and(|parent| {
                tree.elements[parent].word && tree.elements[parent].local == "r"
            })
        {
            return Err(Error::Other(
                "comparison range has no qualified text-leaf owner".into(),
            ));
        }
        selected.push(index);
        previous_end = range.end;
    }
    render_with_source_ranges(&tree, resolution, scope, selected, HashSet::new())
}

/// Transport a positively proved complete field publication, using the actual
/// renderer's ordinary-element hooks after descendant and namespace changes.
pub(crate) fn resolve_story_xml_with_publication_roots(
    source: &[u8],
    resolution: Resolution,
    scope: RevisionScope<'_>,
    publication: i32,
    roots: &[Range<usize>],
    drawing: Option<(&mut DrawingDebtReceiver, &str)>,
) -> Result<ResolvedStoryLeaves> {
    let mut tree = XmlTree::parse(source)?;
    tree.qualify_note_revisions()?;
    let selected = publication_root_indices(&tree, resolution, &scope, publication, roots)?;
    if let Some((drawing, part)) = drawing {
        // This helper's old prerequisite admits note-owned complete Fields.
        // Drawing protocol rows cannot acquire that role. Discovery still
        // reaches the same tree and defers malformed/foreign marker failures.
        let unexpected = drawing.prepare_tree(&tree, part, &scope);
        if !unexpected.is_empty() && drawing.pending.is_none() {
            drawing.pending = Some(Error::Other(
                "drawing inverse cannot borrow note publication ownership".into(),
            ));
        }
    }
    render_with_source_ranges(&tree, resolution, scope, selected, HashSet::new())
}

fn publication_root_indices(
    tree: &XmlTree<'_>,
    resolution: Resolution,
    scope: &RevisionScope<'_>,
    publication: i32,
    roots: &[Range<usize>],
) -> Result<Vec<usize>> {
    let source = tree.source;
    let mut selected = Vec::with_capacity(roots.len());
    let mut previous = 0usize;
    let mut parent = None;
    for range in roots {
        if range.start >= range.end || range.end > source.len() || range.start < previous {
            return Err(Error::Other(
                "invalid or overlapping publication roots".into(),
            ));
        }
        let index = tree
            .elements
            .iter()
            .position(|element| element.start == range.start && element.end == range.end)
            .ok_or_else(|| {
                Error::Other("publication root is not a complete actual element".into())
            })?;
        let element = &tree.elements[index];
        if !element.word
            || !matches!(
                element.local.as_str(),
                "r" | "sdt"
                    | "customXml"
                    | "smartTag"
                    | "dir"
                    | "bdo"
                    | "proofErr"
                    | "permStart"
                    | "permEnd"
                    | "bookmarkStart"
                    | "bookmarkEnd"
                    | "commentRangeStart"
                    | "commentRangeEnd"
                    | "moveFromRangeStart"
                    | "moveFromRangeEnd"
                    | "moveToRangeStart"
                    | "moveToRangeEnd"
                    | "customXmlInsRangeStart"
                    | "customXmlInsRangeEnd"
                    | "customXmlDelRangeStart"
                    | "customXmlDelRangeEnd"
                    | "customXmlMoveFromRangeStart"
                    | "customXmlMoveFromRangeEnd"
                    | "customXmlMoveToRangeStart"
                    | "customXmlMoveToRangeEnd"
            )
        {
            return Err(Error::Other(
                "publication root has no qualified ordinary run-content owner".into(),
            ));
        }
        let actual_parent = element
            .parent
            .ok_or_else(|| Error::Other("publication root lacks a revision owner".into()))?;
        if parent.is_some_and(|parent| parent != actual_parent) {
            return Err(Error::Other(
                "publication roots cross actual revision owners".into(),
            ));
        }
        let metadata = tree.elements[actual_parent]
            .revision
            .as_ref()
            .ok_or_else(|| Error::Other("publication parent is not a modeled revision".into()))?;
        if metadata.id != publication
            || !scope.matches(metadata)
            || !keeps_content(resolution, metadata.kind)
            || !matches!(
                metadata.kind,
                RevisionKind::Insertion | RevisionKind::Deletion
            )
        {
            return Err(Error::Other(
                "publication root belongs to another or discarded revision".into(),
            ));
        }
        parent = Some(actual_parent);
        selected.push(index);
        previous = range.end;
    }
    let parent =
        parent.ok_or_else(|| Error::Other("field publication has no actual roots".into()))?;
    if selected != tree.elements[parent].children {
        return Err(Error::Other(
            "publication root coverage omits or duplicates an actual member".into(),
        ));
    }
    let trivia = |bytes: &[u8]| {
        bytes
            .iter()
            .all(|byte| matches!(byte, b' ' | b'\t' | b'\r' | b'\n'))
    };
    let mut cursor = tree.elements[parent].open_end;
    for index in &selected {
        let element = &tree.elements[*index];
        if !trivia(&source[cursor..element.start]) {
            return Err(Error::Other(
                "publication root gaps contain independent source".into(),
            ));
        }
        cursor = element.end;
    }
    if !trivia(&source[cursor..tree.elements[parent].close_start]) {
        return Err(Error::Other(
            "publication has independent trailing source".into(),
        ));
    }
    fn marker(tree: &XmlTree<'_>, index: usize) -> Result<String> {
        let element = &tree.elements[index];
        let scope = tree
            .source_scope(index)
            .into_iter()
            .collect::<HashMap<_, _>>();
        let mut reader = Reader::from_reader(&tree.source[element.start..element.end]);
        let (Event::Start(root) | Event::Empty(root)) = reader.read_event().map_err(xml_error)?
        else {
            return Err(Error::Other("field marker is missing".into()));
        };
        let mut kind = None;
        for attribute in root.attributes() {
            let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
            let key = std::str::from_utf8(attribute.key.as_ref())
                .map_err(|error| Error::Other(error.to_string()))?;
            if let Some((prefix, local)) = key.split_once(':')
                && scope.get(prefix).is_some_and(|uri| uri == WORD_NS)
                && local == "fldCharType"
            {
                if kind.is_some() {
                    return Err(Error::Other("duplicate qualified field marker kind".into()));
                }
                kind = Some(
                    attribute
                        .decoded_and_normalized_value(XmlVersion::Implicit1_0, root.decoder())
                        .map_err(xml_error)?
                        .into_owned(),
                );
            }
        }
        kind.ok_or_else(|| Error::Other("field marker lacks a qualified kind".into()))
    }
    fn edge(tree: &XmlTree<'_>, run: usize, marker: usize, begin: bool) -> bool {
        let element = &tree.elements[run];
        let properties = element
            .children
            .iter()
            .filter(|index| tree.elements[**index].word && tree.elements[**index].local == "rPr")
            .copied()
            .collect::<Vec<_>>();
        if properties.len() > 1
            || properties
                .first()
                .is_some_and(|property| element.children.first() != Some(property))
        {
            return false;
        }
        let material = &element.children[usize::from(!properties.is_empty())..];
        if (begin && material.first() != Some(&marker))
            || (!begin && material.last() != Some(&marker))
        {
            return false;
        }
        let boundary = if begin {
            properties
                .first()
                .map_or(element.open_end, |index| tree.elements[*index].end)
                ..tree.elements[marker].start
        } else {
            tree.elements[marker].end..element.close_start
        };
        tree.source[boundary]
            .iter()
            .all(|byte| matches!(byte, b' ' | b'\t' | b'\r' | b'\n'))
    }
    let mut depth = 0usize;
    let mut separate = false;
    for (slot, run) in selected.iter().copied().enumerate() {
        if tree.elements[run].local != "r" {
            continue;
        }
        for child in tree.elements[run].children.iter().copied() {
            if !tree.elements[child].word || tree.elements[child].local != "fldChar" {
                continue;
            }
            match marker(tree, child)?.as_str() {
                "begin" => {
                    if depth == 0 && (slot != 0 || !edge(tree, run, child, true)) {
                        return Err(Error::Other(
                            "publication begins with a shared or partial field run".into(),
                        ));
                    }
                    depth = depth
                        .checked_add(1)
                        .ok_or_else(|| Error::Other("publication field depth overflow".into()))?;
                }
                "separate" if depth == 1 => {
                    if separate {
                        return Err(Error::Other(
                            "publication has an ambiguous separate run".into(),
                        ));
                    }
                    separate = true;
                }
                "separate" if depth > 1 => {}
                "end" if depth > 0 => {
                    if depth == 1 && (slot + 1 != selected.len() || !edge(tree, run, child, false))
                    {
                        return Err(Error::Other(
                            "publication ends with a shared or partial field run".into(),
                        ));
                    }
                    depth -= 1;
                }
                _ => {
                    return Err(Error::Other(
                        "publication field markers are unbalanced".into(),
                    ));
                }
            }
        }
    }
    if depth != 0 || !separate {
        return Err(Error::Other(
            "publication lacks one complete actual complex field".into(),
        ));
    }
    Ok(selected)
}

fn render_with_source_ranges(
    tree: &XmlTree<'_>,
    resolution: Resolution,
    scope: RevisionScope<'_>,
    selected: Vec<usize>,
    move_drawing_elements: HashSet<usize>,
) -> Result<ResolvedStoryLeaves> {
    let (tracked_pairs, all_move_endpoints) = tree.qualified_tracked_move_pairs();
    let expanded_scope = tree.expand_tracked_selection(&scope, &tracked_pairs);
    let scope = expanded_scope.as_ref().map_or(scope, RevisionScope::Ids);
    let mut state = RenderState {
        resolution,
        scope,
        resolved: HashSet::new(),
        discarded: false,
        leaf_ranges: vec![None; selected.len()],
        leaf_elements: selected,
        complete_prepared_author: false,
        move_drawing_elements,
        leaf_updates: Vec::new(),
        retiring_simple_fields: HashSet::new(),
        accepted_run_property_states: HashMap::new(),
        paragraph_moves: HashMap::new(),
        completed_move_ranges: HashSet::new(),
        qualified_move_revisions: HashSet::new(),
        malformed_move_stories: HashSet::new(),
        subtree_active: Vec::new(),
        cell_grid_changes: BTreeMap::new(),
    };
    state.retiring_simple_fields = tree.carried_simple_field_retirements(&state)?;
    tree.populate_move_state(resolution, &tracked_pairs, &all_move_endpoints, &mut state);
    state.subtree_active = tree.compute_subtree_activity(&state);
    let mut output = Vec::with_capacity(tree.source.len());
    output.extend_from_slice(&tree.source[..tree.elements[tree.root].start]);
    let root = tree.render(tree.root, &mut state, false)?;
    state.shift_leaves(0, output.len());
    output.extend_from_slice(&root);
    output.extend_from_slice(&tree.source[tree.elements[tree.root].end..]);
    Ok((output, state.resolved.len(), state.leaf_ranges))
}

pub(crate) fn modeled_revision_count(source: &[u8]) -> Result<usize> {
    let mut tree = XmlTree::parse(source)?;
    tree.qualify_note_revisions()?;
    Ok(tree
        .elements
        .iter()
        .filter(|element| element.revision.is_some())
        .count())
}

/// The modeled revision elements of one part in document order: the byte
/// range of each element and its `w:id`. These are the elements that
/// [`modeled_revision_count`] counts.
pub(crate) fn modeled_revision_spans(source: &[u8]) -> Result<Vec<(Range<usize>, i32)>> {
    let mut tree = XmlTree::parse(source)?;
    tree.qualify_note_revisions()?;
    Ok(tree
        .elements
        .iter()
        .filter_map(|element| Some((element.start..element.end, element.revision.as_ref()?.id)))
        .collect())
}

/// List the modeled revisions of one story part in document order.
///
/// These are the elements that resolving the part counts. Each one belongs to
/// the innermost span in `owners` that holds its start tag.
pub(crate) fn story_part_revisions(
    part_name: &str,
    source: &[u8],
    owners: &[(Range<usize>, StoryId)],
) -> Result<Vec<StoryRevision>> {
    let mut tree = XmlTree::parse(source)?;
    tree.qualify_note_revisions()?;
    let facts = tree.snapshot_facts();
    tree.elements
        .iter()
        .enumerate()
        .filter_map(|(index, element)| Some((index, element.start, element.revision.as_ref()?)))
        .map(|(index, start, metadata)| {
            let (_, story) = owners
                .iter()
                .filter(|(span, _)| span.contains(&start))
                .max_by_key(|(span, _)| span.start)
                .ok_or_else(|| {
                    Error::Other(format!(
                        "tracked revision at byte {start} of {part_name} has no story owner"
                    ))
                })?;
            Ok(StoryRevision {
                story: story.clone(),
                id: metadata.id,
                author: metadata.author.clone(),
                timestamp: metadata.timestamp.clone(),
                kind: metadata.kind,
                text: tree.snapshot_text(index, &facts)?,
            })
        })
        .collect()
}

fn date_scope(start: &str, end: &str) -> Result<RevisionScope<'static>> {
    let start = Instant::parse(start)?;
    let end = Instant::parse(end)?;
    if start > end {
        return Err(Error::Other(
            "revision date range starts after it ends".to_owned(),
        ));
    }
    Ok(RevisionScope::DateRange { start, end })
}

pub(crate) fn validate_revision_timestamp(value: &str) -> Result<()> {
    Instant::parse(value).map(|_| ())
}

impl RevisionScope<'_> {
    pub(crate) fn matches(&self, metadata: &RevisionMetadata) -> bool {
        match self {
            Self::All => true,
            Self::Author(author) => metadata.author == *author,
            Self::Id(id) => metadata.id == *id,
            Self::Ids(ids) => ids.contains(&metadata.id),
            Self::DateRange { start, end } => metadata
                .timestamp
                .as_deref()
                .and_then(|value| Instant::parse(value).ok())
                .is_some_and(|instant| *start <= instant && instant <= *end),
        }
    }
}

#[test]
fn whole_paragraph_deletion_spells_retained_insertion_text_for_word() {
    let retained = r#"<w:ins w:id="73" w:author="Earlier"><w:r><w:t xml:space="preserve"> kept </w:t></w:r></w:ins>"#;
    let foreign = r#"<f:inline xmlns:f="urn:other"><w:ins w:id="1778776725728" w:author="Earlier"><w:r><w:t>opaque</w:t></w:r></w:ins></f:inline>"#;
    let linked = retained.replace(r#"id="73""#, r#"id="75""#);
    let aliased = format!(
        r#"<q:ins xmlns:q="{WORD_NS}" xmlns:w="urn:producer" q:id="1778776725727" q:author="Earlier"><q:r><q:t>aliased</q:t><w:t>foreign leaf</w:t></q:r></q:ins>"#
    );
    let lower = r#"<w:hyperlink w:anchor="lower"><w:ins w:id="1778776725729" w:author="Earlier"><w:r><w:t>opaque link</w:t></w:r></w:ins></w:hyperlink>"#;
    let source = format!(
        r#"<w:p>{retained}<w:hyperlink w:anchor="here">{linked}</w:hyperlink>{foreign}{aliased}<w:sdt><w:sdtContent>{lower}</w:sdtContent></w:sdt></w:p>"#
    );
    let tracked = tracked_paragraph_children(
        &source,
        true,
        false,
        &mut |content| Ok(format!("<w:del>{content}</w:del>")),
        None,
    )
    .unwrap();
    for source in [retained, linked.as_str()] {
        assert!(
            tracked.contains(&source.replace("w:t", "w:delText")),
            "{tracked}"
        );
    }
    assert!(tracked.contains(foreign), "{tracked}");
    assert!(tracked.contains(lower), "{tracked}");
    assert!(
        tracked.contains(&aliased.replace("q:t", "q:delText")),
        "{tracked}"
    );
    let inserted = tracked_paragraph_children(
        &source,
        false,
        false,
        &mut |content| Ok(format!("<w:ins>{content}</w:ins>")),
        None,
    )
    .unwrap();
    for source in [retained, linked.as_str(), aliased.as_str()] {
        assert!(inserted.contains(source), "{inserted}");
    }
}

/// Track actual paragraph-content owners without moving a simple field or
/// hyperlink into the narrower run-revision grammar. The adaptor supplies only
/// the caller's paragraph root and canonical writer binding, not a new resolver root.
pub(crate) fn tracked_paragraph_children(
    source: &str,
    deleted: bool,
    inside_hyperlink: bool,
    wrap: &mut impl FnMut(&str) -> Result<String>,
    direct_hyperlink_ranges: Option<&mut Vec<(Range<usize>, Range<usize>)>>,
) -> Result<String> {
    struct Frame {
        owner: usize,
        next: usize,
        cursor: usize,
        groups: Vec<(String, bool)>,
        hyperlink: bool,
        output_start: usize,
        direct_hyperlink_start: Option<usize>,
    }
    fn flush(
        groups: &mut Vec<(String, bool)>,
        output: &mut String,
        wrap: &mut impl FnMut(&str) -> Result<String>,
    ) -> Result<()> {
        if groups.len() > 1
            && let Some((markers, false)) = groups.pop_if(|(_, content)| !*content)
            && let Some((group, _)) = groups.last_mut()
        {
            group.push_str(&markers);
        }
        for (group, _) in groups.drain(..) {
            output.push_str(&wrap(&group)?);
        }
        Ok(())
    }
    let opening = format!("<w:document xmlns:w=\"{WORD_NS}\"><w:body>");
    let input = format!("{opening}{source}</w:body></w:document>");
    let tree = XmlTree::parse(input.as_bytes())?;
    let body = tree.direct_word_child(tree.root, "body")?;
    let [paragraph] = tree.elements[body].children.as_slice() else {
        return Err(Error::Other(
            "whole-paragraph publication needs one actual paragraph".into(),
        ));
    };
    if !tree.elements[*paragraph].word || tree.elements[*paragraph].local != "p" {
        return Err(Error::Other(
            "whole-paragraph publication root is not Word p".into(),
        ));
    }
    let publication_frames = tree.paragraph_publication_frames(body);
    // Source-only paragraph grammar. This does not promote preserved lower
    // hyperlink/control payloads into typed Field or borrowed revision owners.
    let mut inline_source = vec![false; tree.elements.len()];
    let mut hyperlink_source = vec![false; tree.elements.len()];
    for (index, element) in tree.elements.iter().enumerate() {
        inline_source[index] = index == *paragraph
            || element.word
                && element.parent.is_some_and(|parent| {
                    inline_source[parent]
                        && match tree.elements[parent].local.as_str() {
                            "p" | "fldSimple" | "hyperlink" | "sdtContent" => matches!(
                                element.local.as_str(),
                                "r" | "fldSimple" | "hyperlink" | "sdt"
                            ),
                            "sdt" => element.local == "sdtContent",
                            _ => false,
                        }
                });
        hyperlink_source[index] = inline_source[index]
            && (element.local == "hyperlink"
                || element
                    .parent
                    .is_some_and(|parent| hyperlink_source[parent]));
    }
    let mut frames = vec![Frame {
        owner: *paragraph,
        next: 0,
        cursor: tree.elements[*paragraph].open_end,
        groups: Vec::new(),
        hyperlink: inside_hyperlink,
        output_start: 0,
        direct_hyperlink_start: None,
    }];
    let mut output = String::new();
    let mut emitted_hyperlinks = Vec::new();
    while let Some(frame) = frames.last_mut() {
        let owner = &tree.elements[frame.owner];
        let Some(child_index) = owner.children.get(frame.next).copied() else {
            if frame.cursor < owner.close_start {
                frame
                    .groups
                    .push((input[frame.cursor..owner.close_start].to_owned(), false));
            }
            flush(&mut frame.groups, &mut output, wrap)?;
            if frame.owner != *paragraph {
                if owner.local == "hyperlink" && output.len() == frame.output_start {
                    return Err(Error::Other(
                        "comparison cannot track a whole paragraph's empty hyperlink".into(),
                    ));
                }
                output.push_str(&input[owner.close_start..owner.end]);
                if let Some(output_start) = frame.direct_hyperlink_start {
                    let start = owner.start.checked_sub(opening.len()).ok_or_else(|| {
                        Error::Other("tracked hyperlink precedes its source paragraph".into())
                    })?;
                    let end = owner.end.checked_sub(opening.len()).ok_or_else(|| {
                        Error::Other("tracked hyperlink ends before its source paragraph".into())
                    })?;
                    emitted_hyperlinks.push((start..end, output_start..output.len()));
                }
            }
            frames.pop();
            continue;
        };
        frame.next += 1;
        let child = &tree.elements[child_index];
        if frame.cursor < child.start {
            frame
                .groups
                .push((input[frame.cursor..child.start].to_owned(), false));
        }
        frame.cursor = child.end;
        if publication_frames[child_index] {
            if child.local == "hyperlink" && frame.hyperlink {
                return Err(Error::Other(
                    "comparison cannot track nested hyperlinks in a whole paragraph".into(),
                ));
            }
            flush(&mut frame.groups, &mut output, wrap)?;
            if child.empty {
                if child.local == "hyperlink" {
                    return Err(Error::Other(
                        "comparison cannot track a whole paragraph's empty hyperlink".into(),
                    ));
                }
                output.push_str(&input[child.start..child.end]);
                continue;
            }
            let direct_hyperlink_start = (direct_hyperlink_ranges.is_some()
                && child.word
                && child.local == "hyperlink"
                && child.parent == Some(*paragraph))
            .then_some(output.len());
            output.push_str(&input[child.start..child.open_end]);
            let mut next = 0;
            let mut cursor = child.open_end;
            if child.local == "fldSimple" {
                let data = child
                    .children
                    .iter()
                    .copied()
                    .filter(|index| {
                        tree.elements[*index].word && tree.elements[*index].local == "fldData"
                    })
                    .collect::<Vec<_>>();
                if data.len() > 1
                    || data
                        .first()
                        .is_some_and(|index| child.children.first() != Some(index))
                {
                    return Err(Error::Other(
                        "whole-field source has ambiguous or late fldData".into(),
                    ));
                }
                if let Some(data) = data.first() {
                    cursor = tree.elements[*data].end;
                    output.push_str(&input[child.open_end..cursor]);
                    next = 1;
                }
            }
            let hyperlink = frame.hyperlink || child.local == "hyperlink";
            let output_start = output.len();
            frames.push(Frame {
                owner: child_index,
                next,
                cursor,
                groups: Vec::new(),
                hyperlink,
                output_start,
                direct_hyperlink_start,
            });
            continue;
        }
        let end = tree
            .elements
            .partition_point(|element| element.start < child.end);
        let mut renames = Vec::new();
        for index in child_index..end {
            let element = &tree.elements[index];
            if inline_source[index]
                && element.local == "hyperlink"
                && (frame.hyperlink
                    || element
                        .parent
                        .is_some_and(|parent| hyperlink_source[parent]))
            {
                return Err(Error::Other(
                    "comparison cannot track nested hyperlinks in a whole paragraph".into(),
                ));
            }
            if !deleted || !element.word || !matches!(element.local.as_str(), "t" | "instrText") {
                continue;
            }
            let Some(parent) = element.parent else {
                continue;
            };
            let run = &tree.elements[parent];
            if !run.word || run.local != "r" {
                continue;
            }
            if run.modeled && inline_source[parent] {
                renames.push(index);
                continue;
            }
            if element.local != "t" {
                continue;
            }
            let Some(insertion_index) = run.parent else {
                continue;
            };
            let insertion = &tree.elements[insertion_index];
            if !insertion.word
                || insertion.local != "ins"
                || !insertion.parent.is_some_and(|owner| {
                    inline_source[owner] && modeled_child(&tree.elements[owner], true, "ins")
                })
            {
                continue;
            }
            // Word can open these ordinary retained insertion IDs even when
            // they exceed the resolver's i32 range. Recognize text spelling
            // only here, without assigning a resolver identity.
            if (insertion.modeled && run.modeled)
                || (tree
                    .word_attribute(insertion_index, "id")?
                    .is_some_and(|id| {
                        id.bytes().all(|byte| byte.is_ascii_digit())
                            && id.parse::<i64>().is_ok_and(|id| id > i64::from(i32::MAX))
                    })
                    && tree
                        .word_attribute(insertion_index, "author")?
                        .is_some_and(|author| !author.is_empty()))
            {
                renames.push(index);
            }
        }
        let mut raw = input[child.start..child.end].to_owned();
        for index in renames.into_iter().rev() {
            let leaf = &tree.elements[index];
            let local = if leaf.local == "t" {
                "delText"
            } else {
                "delInstrText"
            };
            let mut renamed =
                rename_element(&tree.source[leaf.start..leaf.open_end], &leaf.name, local);
            if !leaf.empty {
                renamed.extend_from_slice(&tree.source[leaf.open_end..leaf.close_start]);
                renamed.extend_from_slice(&rename_element(
                    &tree.source[leaf.close_start..leaf.end],
                    &leaf.name,
                    local,
                ));
            }
            raw.replace_range(
                leaf.start - child.start..leaf.end - child.start,
                std::str::from_utf8(&renamed).map_err(|error| Error::Other(error.to_string()))?,
            );
        }
        let mut destination = tree.source_scope(frame.owner);
        destination.retain(|(prefix, _)| prefix != "w");
        destination.push(("w".to_owned(), WORD_NS.to_owned()));
        let declarations = tree.relocation_namespaces(child_index, &destination);
        // Descendant edits leave this atomic owner's opening unchanged. Close
        // its namespace scope on that tag before appending the edited remainder.
        let opening_len = child.open_end - child.start;
        let mut closed = inject_namespace_declarations(
            &raw.as_bytes()[..opening_len],
            &child.namespace_declarations,
            &declarations,
        );
        closed.extend_from_slice(&raw.as_bytes()[opening_len..]);
        raw = String::from_utf8(closed).map_err(|error| Error::Other(error.to_string()))?;
        let marker = child.word
            && matches!(
                child.local.as_str(),
                "bookmarkStart"
                    | "bookmarkEnd"
                    | "commentRangeStart"
                    | "commentRangeEnd"
                    | "proofErr"
            );
        if let Some((group, content)) = frame.groups.last_mut()
            && !*content
        {
            group.push_str(&raw);
            *content = !marker;
        } else {
            frame.groups.push((raw, !marker));
        }
    }
    if let Some(ranges) = direct_hyperlink_ranges {
        ranges.extend(emitted_hyperlinks);
    }
    Ok(output)
}

#[derive(Default)]
struct CarriedField {
    markers: [Option<usize>; 3],
    edge_runs: [usize; 2],
    parent: Option<usize>,
    domain: usize,
    domain_end: usize,
    simple_fields: Vec<usize>,
    valid: bool,
}

type CarriedFieldSources = (Vec<CarriedField>, Vec<(usize, Option<usize>)>);

/// The coarse source events used to grow a comparison's paragraph range.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum FieldEvent {
    Begin,
    End,
    Owner,
}

pub(crate) fn paragraph_field_events(paragraph: &CT_P) -> Result<Vec<FieldEvent>> {
    let mut source = format!("<w:document xmlns:w=\"{WORD_NS}\"><w:body>").into_bytes();
    paragraph.to_xml(&mut quick_xml::Writer::new(&mut source))?;
    source.extend_from_slice(b"</w:body></w:document>");
    let tree = XmlTree::parse(&source)?;
    let body = tree.direct_word_child(tree.root, "body")?;
    let paragraph = tree.direct_word_child(body, "p")?;
    Ok(tree.paragraph_field_events(paragraph))
}

/// The actual paragraph source must establish carriage before its publisher may
/// leave simple/hyperlink shells outside the selected run wrappers.
pub(crate) fn validate_carried_paragraph_fields(paragraphs: &[&CT_P]) -> Result<()> {
    let mut source = format!("<w:document xmlns:w=\"{WORD_NS}\"><w:body>").into_bytes();
    for paragraph in paragraphs {
        paragraph.to_xml(&mut quick_xml::Writer::new(&mut source))?;
    }
    source.extend_from_slice(b"</w:body></w:document>");
    let tree = XmlTree::parse(&source)?;
    let body = tree.direct_word_child(tree.root, "body")?;
    let publication_frames = tree.paragraph_publication_frames(body);
    let (fields, owners) = tree.carried_field_sources()?;
    for (index, owner) in owners {
        if publication_frames[index]
            && owner.is_none_or(|index| {
                !fields[index].valid || fields[index].markers.iter().any(Option::is_none)
            })
        {
            return Err(Error::Other(
                "whole-paragraph field owner lacks a qualified complete source carrier".into(),
            ));
        }
    }
    Ok(())
}

enum SnapshotFieldTransition {
    Keep,
    Pop(Option<usize>),
    Push(SnapshotField),
}

fn snapshot_field_transition_from(
    current: Option<SnapshotField>,
    head: Option<usize>,
    node: SnapshotNode,
    marker: &str,
) -> SnapshotFieldTransition {
    match marker {
        "begin" => SnapshotFieldTransition::Push(SnapshotField {
            previous: head,
            domain: node.domain,
            end: node.domain_end,
            instructions: current.map_or(0, |field| field.instructions) + 1,
            result: false,
        }),
        "separate" => match current {
            Some(field) if field.domain == node.domain && !field.result => {
                SnapshotFieldTransition::Push(SnapshotField {
                    result: true,
                    instructions: field.instructions - 1,
                    ..field
                })
            }
            _ => SnapshotFieldTransition::Keep,
        },
        "end" => match current {
            Some(field) if field.domain == node.domain => {
                SnapshotFieldTransition::Pop(field.previous)
            }
            _ => SnapshotFieldTransition::Keep,
        },
        _ => SnapshotFieldTransition::Keep,
    }
}

impl<'a> XmlTree<'a> {
    /// Qualify only complete, selected single-paragraph move pairs in this tree.
    /// Unknown metadata declines the new route without adding an earlier error.
    pub(crate) fn qualified_paragraph_moves(
        &self,
        resolution: Resolution,
        scope: &RevisionScope<'_>,
    ) -> Vec<ParagraphMove> {
        #[cfg(test)]
        F404_MOVE_WORK.with(|work| {
            if let Some(work) = work.borrow_mut().as_mut() {
                work.f406_calls += 1;
            }
        });
        let is_endpoint = |element: &XmlElement| {
            element.word
                && matches!(
                    element.local.as_str(),
                    "moveFromRangeStart"
                        | "moveFromRangeEnd"
                        | "moveToRangeStart"
                        | "moveToRangeEnd"
                )
        };
        if !self.elements.iter().any(|element| {
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.precheck += 1;
                }
            });
            is_endpoint(element)
        }) {
            return Vec::new();
        }
        const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
        const W16DU: &str = "http://schemas.microsoft.com/office/word/2023/wordml/word16du";
        let mut stories = vec![None; self.elements.len()];
        let mut child_slots = vec![0; self.elements.len()];
        let mut boundaries = vec![0usize; self.elements.len() + 1];
        #[cfg(test)]
        F404_MOVE_WORK.with(|work| {
            if let Some(work) = work.borrow_mut().as_mut() {
                work.array_lengths = [stories.len(), child_slots.len(), boundaries.len()];
            }
        });

        let mut starts = HashMap::<(usize, bool, i32), Vec<usize>>::new();
        let mut ends = HashMap::<(usize, bool, i32), Vec<usize>>::new();
        let mut names = HashMap::<(usize, bool, String), Vec<usize>>::new();
        let mut headers = HashMap::new();
        let mut start_order = Vec::new();
        for (index, element) in self.elements.iter().enumerate() {
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.inventory += 1;
                }
            });

            stories[index] = element.parent.and_then(|parent| stories[parent]);
            if element.word
                && element.modeled
                && matches!(
                    element.local.as_str(),
                    "body" | "hdr" | "ftr" | "comment" | "footnote" | "endnote" | "txbxContent"
                )
            {
                stories[index] = Some(index);
            }
            for (slot, child) in element.children.iter().enumerate() {
                #[cfg(test)]
                F404_MOVE_WORK.with(|work| {
                    if let Some(work) = work.borrow_mut().as_mut() {
                        work.child_edges += 1;
                    }
                });

                child_slots[*child] = slot;
            }
            let endpoint = is_endpoint(element);
            boundaries[index + 1] = boundaries[index] + usize::from(endpoint);
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.boundary_updates += 1;
                    work.endpoints += usize::from(endpoint);
                }
            });

            if !endpoint {
                continue;
            }
            let Some(story) = stories[index] else {
                continue;
            };
            let from = element.local.starts_with("moveFrom");
            let start = element.local.ends_with("Start");
            let Some(attributes) = self.ordinary_note_attributes(index).ok().flatten() else {
                continue;
            };
            let id = attributes
                .iter()
                .find(|(ns, key, _)| ns == WORD_NS && key == "id")
                .and_then(|(_, _, value)| value.parse::<i32>().ok());
            let name = attributes
                .iter()
                .find(|(ns, key, _)| ns == WORD_NS && key == "name")
                .map(|(_, _, value)| value.clone());
            if start && let Some(name) = &name {
                names
                    .entry((story, from, name.clone()))
                    .or_default()
                    .push(index);
            }
            let Some(id) = id else {
                continue;
            };
            let valid = attributes.iter().all(|(ns, key, value)| {
                (ns == WORD_NS
                    && (matches!(key.as_str(), "id" | "author")
                        || start && key == "name"
                        || key == "date" && Instant::parse(value).is_ok()))
                    || (ns == W16DU && key == "dateUtc" && Instant::parse(value).is_ok())
            }) && element.children.is_empty()
                && (element.empty || {
                    #[cfg(test)]
                    F404_MOVE_WORK.with(|work| {
                        if let Some(work) = work.borrow_mut().as_mut() {
                            work.byte_calls
                                .push((element.open_end, element.close_start, 0));
                        }
                    });
                    self.source[element.open_end..element.close_start]
                        .iter()
                        .all(|byte| {
                            #[cfg(test)]
                            F404_MOVE_WORK.with(|work| {
                                if let Some(work) = work.borrow_mut().as_mut() {
                                    work.byte_calls
                                        .last_mut()
                                        .expect("active endpoint byte call")
                                        .2 += 1;
                                }
                            });
                            byte.is_ascii_whitespace()
                        })
                });
            headers.insert(index, (story, from, id, name, valid));
            if start {
                starts.entry((story, from, id)).or_default().push(index);
                start_order.push(index);
            } else {
                ends.entry((story, from, id)).or_default().push(index);
            }
        }
        #[cfg(test)]
        F404_MOVE_WORK.with(|work| {
            if let Some(work) = work.borrow_mut().as_mut() {
                work.endpoint_memberships = [
                    starts.values().map(Vec::len).sum(),
                    ends.values().map(Vec::len).sum(),
                    names.values().map(Vec::len).sum(),
                ];
                work.endpoint_name_bytes = headers
                    .values()
                    .filter_map(|(_, _, _, name, _)| name.as_ref())
                    .map(String::len)
                    .sum::<usize>()
                    + names.keys().map(|(_, _, name)| name.len()).sum::<usize>();
            }
        });
        // Original element order already sorts starts. Mark whole connected
        // overlap groups without an endpoint-by-paragraph or pairwise scan.
        let mut components = HashMap::<usize, (usize, Vec<usize>)>::new();
        let mut overlapping = HashSet::new();
        for &start in &start_order {
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.overlap_steps += 1;
                }
            });

            let (story, from, id, _, _) = &headers[&start];
            let key = (*story, *from, *id);
            let Some(end) = ends
                .get(&key)
                .filter(|items| items.len() == 1)
                .and_then(|items| items.first())
                .copied()
            else {
                continue;
            };
            if starts[&key].len() != 1 || end <= start {
                continue;
            }
            let entry = components.entry(*story).or_insert((0, Vec::new()));
            if self.elements[start].start >= entry.0 {
                if entry.1.len() > 1 {
                    overlapping.extend(entry.1.iter().copied());
                }
                entry.1.clear();
            }
            entry.0 = entry.0.max(self.elements[end].end);
            entry.1.push(start);
        }
        for (_, members) in components.values() {
            if members.len() > 1 {
                overlapping.extend(members.iter().copied());
            }
        }
        let whitespace = |from: usize, to: usize| {
            self.source.get(from..to).is_some_and(|bytes| {
                #[cfg(test)]
                F404_MOVE_WORK.with(|work| {
                    if let Some(work) = work.borrow_mut().as_mut() {
                        work.byte_calls.push((from, to, 0));
                    }
                });
                bytes.iter().all(|byte| {
                    #[cfg(test)]
                    F404_MOVE_WORK.with(|work| {
                        if let Some(work) = work.borrow_mut().as_mut() {
                            work.byte_calls
                                .last_mut()
                                .expect("active shell byte call")
                                .2 += 1;
                        }
                    });
                    byte.is_ascii_whitespace()
                })
            })
        };
        let plain_children = |index: usize| {
            let element = &self.elements[index];
            let mut at = element.open_end;
            for &child in &element.children {
                if !whitespace(at, self.elements[child].start) {
                    return false;
                }
                at = self.elements[child].end;
            }
            element.empty || whitespace(at, element.close_start)
        };
        let side = |start: usize, end: usize, from: bool| -> Option<(usize, usize, usize)> {
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.side_entries += 1;
                }
            });

            if end <= start || boundaries[end + 1] - boundaries[start] != 2 {
                return None;
            }
            let parent = self.elements[start].parent?;
            let paragraph = if self.elements[parent].word && self.elements[parent].local == "p" {
                parent
            } else {
                *self.elements[parent].children.get(child_slots[start] + 1)?
            };
            let node = &self.elements[paragraph];
            if !node.word || !node.modeled || node.local != "p" || !self.semantic_element(paragraph)
            {
                return None;
            }
            let container = node.parent?;
            if self.elements[end].parent != Some(container)
                || self.elements[container]
                    .children
                    .get(child_slots[paragraph] + 1)
                    != Some(&end)
                || !whitespace(node.end, self.elements[end].start)
            {
                return None;
            }
            if parent != paragraph
                && (parent != container || !whitespace(self.elements[start].end, node.start))
            {
                return None;
            }
            let mut block = container;
            loop {
                let owner = &self.elements[block];
                if !owner.word || !owner.modeled || !self.semantic_element(block) {
                    return None;
                }
                match owner.local.as_str() {
                    "sdtContent" => {
                        let sdt = owner.parent?;
                        if !self.elements[sdt].word
                            || !self.elements[sdt].modeled
                            || self.elements[sdt].local != "sdt"
                        {
                            return None;
                        }
                        block = self.elements[sdt].parent?;
                    }
                    "footnote" | "endnote" => {
                        let attributes = self.ordinary_note_attributes(block).ok().flatten()?;
                        let id = attributes
                            .iter()
                            .find(|(ns, key, _)| ns == WORD_NS && key == "id")
                            .and_then(|(_, _, value)| value.parse::<i32>().ok())?;
                        if id <= 0
                            || attributes.iter().any(|(ns, key, value)| {
                                ns == WORD_NS && key == "type" && value != "normal"
                            })
                        {
                            return None;
                        }
                        break;
                    }
                    "body" | "hdr" | "ftr" | "comment" | "txbxContent" | "tc" => break,
                    _ => return None,
                }
            }
            let attributes = self.ordinary_note_attributes(paragraph).ok().flatten()?;
            if !attributes.iter().all(|(ns, key, _)| {
                (ns == WORD_NS
                    && matches!(key.as_str(), "rsidR" | "rsidRDefault" | "rsidDel" | "rsidP"))
                    || (ns == W14 && matches!(key.as_str(), "paraId" | "textId"))
            }) || !plain_children(paragraph)
            {
                return None;
            }
            let properties = node
                .children
                .iter()
                .copied()
                .filter(|child| self.elements[*child].word && self.elements[*child].local == "pPr")
                .collect::<Vec<_>>();
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.property_peak = work.property_peak.max(properties.len());
                }
            });
            if properties.len() != 1 || node.children.first() != properties.first() {
                return None;
            }
            let properties = properties[0];
            if !self
                .ordinary_note_attributes(properties)
                .ok()
                .flatten()?
                .is_empty()
                || !plain_children(properties)
            {
                return None;
            }
            if parent == paragraph && child_slots[start] != 1 {
                return None;
            }
            let kind = if from {
                RevisionKind::MoveFrom
            } else {
                RevisionKind::MoveTo
            };
            let mut property_names = HashSet::new();
            let mut mark = None;
            for &child in &self.elements[properties].children {
                let property = &self.elements[child];
                if !property.word || !property_names.insert(property.local.as_str()) {
                    #[cfg(test)]
                    F404_MOVE_WORK.with(|work| {
                        if let Some(work) = work.borrow_mut().as_mut() {
                            work.property_names_peak =
                                work.property_names_peak.max(property_names.len());
                        }
                    });
                    return None;
                }
                #[cfg(test)]
                F404_MOVE_WORK.with(|work| {
                    if let Some(work) = work.borrow_mut().as_mut() {
                        work.property_names_peak =
                            work.property_names_peak.max(property_names.len());
                    }
                });

                match property.local.as_str() {
                    "pStyle" => {
                        let attributes = self.ordinary_note_attributes(child).ok().flatten()?;
                        if !property.children.is_empty()
                            || !plain_children(child)
                            || attributes.len() != 1
                            || attributes[0].0 != WORD_NS
                            || attributes[0].1 != "val"
                        {
                            return None;
                        }
                    }
                    "rPr" => {
                        if !self
                            .ordinary_note_attributes(child)
                            .ok()
                            .flatten()?
                            .is_empty()
                            || !plain_children(child)
                        {
                            return None;
                        }
                        let mut run_names = HashSet::new();
                        for &run_child in &property.children {
                            let item = &self.elements[run_child];
                            if !item.word
                                || !run_names.insert(item.local.as_str())
                                || !item.children.is_empty()
                                || !plain_children(run_child)
                            {
                                #[cfg(test)]
                                F404_MOVE_WORK.with(|work| {
                                    if let Some(work) = work.borrow_mut().as_mut() {
                                        work.run_names_peak =
                                            work.run_names_peak.max(run_names.len());
                                    }
                                });
                                return None;
                            }
                            #[cfg(test)]
                            F404_MOVE_WORK.with(|work| {
                                if let Some(work) = work.borrow_mut().as_mut() {
                                    work.run_names_peak = work.run_names_peak.max(run_names.len());
                                }
                            });

                            let attributes =
                                self.ordinary_note_attributes(run_child).ok().flatten()?;
                            if let Some(metadata) = &item.revision {
                                if metadata.kind != kind
                                    || !{
                                        #[cfg(test)]
                                        F404_MOVE_WORK.with(|work| {
                                            if let Some(work) = work.borrow_mut().as_mut() {
                                                work.scope_calls += 1;
                                            }
                                        });
                                        scope.matches(metadata)
                                    }
                                    || mark.replace(run_child).is_some()
                                    || !attributes.iter().all(|(ns, key, _)| {
                                        (ns == WORD_NS
                                            && matches!(key.as_str(), "id" | "author" | "date"))
                                            || (ns == W16DU && key == "dateUtc")
                                    })
                                {
                                    return None;
                                }
                            } else if !matches!(item.local.as_str(), "rStyle" | "b" | "i")
                                || attributes.len() > 1
                                || attributes.iter().any(|(ns, key, value)| {
                                    ns != WORD_NS
                                        || key != "val"
                                        || item.local != "rStyle"
                                            && !matches!(
                                                value.as_str(),
                                                "0" | "1" | "true" | "false" | "on" | "off"
                                            )
                                })
                                || item.local == "rStyle" && attributes.len() != 1
                            {
                                return None;
                            }
                        }
                    }
                    _ => return None,
                }
            }
            mark?;
            let mut content = 0usize;
            for &child in &node.children {
                if child == properties || child == start {
                    continue;
                }
                let element = &self.elements[child];
                let metadata = element.revision.as_ref()?;
                if metadata.kind != kind
                    || !{
                        #[cfg(test)]
                        F404_MOVE_WORK.with(|work| {
                            if let Some(work) = work.borrow_mut().as_mut() {
                                work.scope_calls += 1;
                            }
                        });
                        scope.matches(metadata)
                    }
                    || element.empty
                    || element.children.is_empty()
                {
                    return None;
                }
                content += 1;
            }
            if content == 0 {
                return None;
            }
            let mut revision_count = 0usize;
            let mut current = paragraph;
            while current < self.elements.len() && self.elements[current].start < node.end {
                #[cfg(test)]
                F404_MOVE_WORK.with(|work| {
                    if let Some(work) = work.borrow_mut().as_mut() {
                        work.side_nodes += 1;
                    }
                });

                if let Some(metadata) = &self.elements[current].revision {
                    #[cfg(test)]
                    F404_MOVE_WORK.with(|work| {
                        if let Some(work) = work.borrow_mut().as_mut() {
                            work.revision_visits += 1;
                        }
                    });

                    if !self.semantic_element(current)
                        || !{
                            #[cfg(test)]
                            F404_MOVE_WORK.with(|work| {
                                if let Some(work) = work.borrow_mut().as_mut() {
                                    work.scope_calls += 1;
                                }
                            });
                            scope.matches(metadata)
                        }
                    {
                        return None;
                    }
                    revision_count += 1;
                }
                current += 1;
            }
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.side_revision_counts.push(revision_count);
                }
            });
            Some((paragraph, container, revision_count))
        };
        let mut output = Vec::new();
        #[cfg(test)]
        F404_MOVE_WORK.with(|work| {
            if let Some(work) = work.borrow_mut().as_mut() {
                work.collection_lengths[7] = start_order.len();
            }
        });
        for start in start_order {
            let (story, from, id, name, valid) = &headers[&start];
            if !from || !valid || overlapping.contains(&start) {
                continue;
            }
            let Some(name) = name.as_ref().filter(|name| !name.is_empty()) else {
                continue;
            };
            if names
                .get(&(*story, true, name.clone()))
                .is_none_or(|items| items.len() != 1)
            {
                continue;
            }
            let Some(opposite) = names
                .get(&(*story, false, name.clone()))
                .filter(|items| items.len() == 1)
                .and_then(|items| items.first())
                .copied()
            else {
                continue;
            };
            let Some((_, _, other_id, _, other_valid)) = headers.get(&opposite) else {
                continue;
            };
            if !other_valid || overlapping.contains(&opposite) {
                continue;
            }
            let key = (*story, true, *id);
            let other_key = (*story, false, *other_id);
            let Some(end) = ends
                .get(&key)
                .filter(|items| items.len() == 1)
                .and_then(|items| items.first())
                .copied()
            else {
                continue;
            };
            let Some(other_end) = ends
                .get(&other_key)
                .filter(|items| items.len() == 1)
                .and_then(|items| items.first())
                .copied()
            else {
                continue;
            };
            if starts[&key].len() != 1
                || starts[&other_key].len() != 1
                || !headers[&end].4
                || !headers[&other_end].4
            {
                continue;
            }
            let Some((source, container, source_revision_count)) = side(start, end, true) else {
                continue;
            };
            let Some((destination, other_container, destination_revision_count)) =
                side(opposite, other_end, false)
            else {
                continue;
            };
            if source == destination || container != other_container {
                continue;
            }
            let revision_count = source_revision_count + destination_revision_count;
            let (removed, retained) = if matches!(resolution, Resolution::Accept) {
                (source, destination)
            } else {
                (destination, source)
            };
            output.push(ParagraphMove {
                removed,
                retained,
                ranges: [start, end, opposite, other_end],
                revision_count,
            });
        }
        #[cfg(test)]
        F404_MOVE_WORK.with(|work| {
            if let Some(work) = work.borrow_mut().as_mut() {
                work.collection_lengths = [
                    starts.len(),
                    ends.len(),
                    names.len(),
                    headers.len(),
                    components.len(),
                    overlapping.len(),
                    output.len(),
                    work.collection_lengths[7],
                ];
            }
        });
        output
    }
    // This finite ordinary-owner policy consumes the existing admitted tree.
    // Namespace declarations are context, not semantic owner attributes.
    fn ordinary_note_attributes(&self, index: usize) -> Result<Option<OrdinaryNoteAttributes>> {
        #[cfg(test)]
        F404_MOVE_WORK.with(|work| {
            if let Some(work) = work.borrow_mut().as_mut() {
                work.attribute_calls += 1;
            }
        });
        let scope = self
            .source_scope(index)
            .into_iter()
            .collect::<HashMap<_, _>>();
        #[cfg(test)]
        F404_MOVE_WORK.with(|work| {
            if let Some(work) = work.borrow_mut().as_mut() {
                work.scope_peak = work.scope_peak.max(scope.len());
            }
        });
        let node = &self.elements[index];
        let mut reader = Reader::from_reader(&self.source[node.start..node.open_end]);
        let (Event::Start(start) | Event::Empty(start)) = reader.read_event().map_err(xml_error)?
        else {
            return Ok(None);
        };
        let mut output = Vec::new();
        let mut expanded = HashSet::new();
        for attribute in start.attributes() {
            let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
            let key = std::str::from_utf8(attribute.key.as_ref())
                .map_err(|error| Error::Other(error.to_string()))?;
            let value = attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
                .map_err(|error| Error::Other(error.to_string()))?
                .into_owned();
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.decoded_bytes += value.len();
                }
            });
            if key == "xmlns" || key.starts_with("xmlns:") {
                continue;
            }
            let (namespace, local) = if let Some((prefix, local)) = key.split_once(':') {
                let namespace = if prefix == "xml" {
                    "http://www.w3.org/XML/1998/namespace"
                } else if let Some(uri) = scope.get(prefix) {
                    uri.as_str()
                } else {
                    return Ok(None);
                };
                (namespace.to_owned(), local.to_owned())
            } else {
                (String::new(), key.to_owned())
            };
            if !expanded.insert((namespace.clone(), local.clone())) {
                return Ok(None);
            }
            output.push((namespace, local, value));
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.attributes_peak = work.attributes_peak.max(output.len());
                    work.expanded_peak = work.expanded_peak.max(expanded.len());
                }
            });
        }
        Ok(Some(output))
    }

    pub(crate) fn ordinary_note_reference_revisions(
        &self,
        element: Range<usize>,
        addition: bool,
    ) -> Result<Option<OrdinaryNoteRevisions>> {
        let Some(reference) = self.elements.iter().position(|node| {
            node.word
                && node.local == "footnoteReference"
                && node.start == element.start
                && node.end == element.end
        }) else {
            return Ok(None);
        };
        let Some(run) = self.elements[reference]
            .parent
            .filter(|&parent| self.elements[parent].word && self.elements[parent].local == "r")
        else {
            return Ok(None);
        };
        let mut at = self.elements[run].parent;
        let mut revisions = Vec::new();
        while let Some(index) = at {
            let node = &self.elements[index];
            if node.word && node.local == "p" {
                return Ok((!revisions.is_empty()).then_some(revisions));
            }
            if !node.word || !node.modeled || node.local != if addition { "ins" } else { "del" } {
                return Ok(None);
            }
            let Some(metadata) = node.revision.as_ref() else {
                return Ok(None);
            };
            if metadata.kind
                != if addition {
                    RevisionKind::Insertion
                } else {
                    RevisionKind::Deletion
                }
            {
                return Ok(None);
            }
            let Some(attributes) = self.ordinary_note_attributes(index)? else {
                return Ok(None);
            };
            if !attributes.iter().all(|(ns, key, _)| {
                (ns == WORD_NS && matches!(key.as_str(), "id" | "author" | "date"))
                    || (ns == "http://schemas.microsoft.com/office/word/2023/wordml/word16du"
                        && key == "dateUtc")
            }) {
                return Ok(None);
            }
            revisions.push((node.start..node.end, metadata.clone()));
            at = node.parent;
        }
        Ok(None)
    }

    /// Return actual direction and paragraph only for this direct qualified
    /// reference/run/move-wrapper chain. It creates no pair or source authority.
    pub(crate) fn paired_note_reference_paragraph(
        &self,
        element: Range<usize>,
    ) -> Option<(bool, usize)> {
        let reference = self.elements.iter().position(|node| {
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.f406_extract_nodes += 1;
                }
            });
            node.word
                && node.local == "footnoteReference"
                && node.start == element.start
                && node.end == element.end
        })?;
        let run = self.elements[reference].parent?;
        let run_node = &self.elements[run];
        if !run_node.word || !run_node.modeled || run_node.local != "r" {
            return None;
        }
        let wrapper = run_node.parent?;
        let wrapper_node = &self.elements[wrapper];
        if !wrapper_node.word || !wrapper_node.modeled {
            return None;
        }
        let addition = match (
            wrapper_node.local.as_str(),
            wrapper_node.revision.as_ref()?.kind,
        ) {
            ("moveFrom", RevisionKind::MoveFrom) => false,
            ("moveTo", RevisionKind::MoveTo) => true,
            _ => return None,
        };
        let paragraph = wrapper_node.parent?;
        if !self.elements[paragraph].word || self.elements[paragraph].local != "p" {
            return None;
        }
        Some((addition, paragraph))
    }

    /// Bind a single current reference to the complete qualified pair in this tree.
    /// Pair inventories are obtained by the caller from this same immutable tree.
    pub(crate) fn paired_ordinary_note_reference_revisions(
        &self,
        element: Range<usize>,
        addition: bool,
        pairs: &[ParagraphMove],
    ) -> Option<OrdinaryNoteRevisions> {
        #[cfg(test)]
        F404_MOVE_WORK.with(|work| {
            if let Some(work) = work.borrow_mut().as_mut() {
                work.f406_extract_calls += 1;
            }
        });
        let (actual_addition, paragraph) = self.paired_note_reference_paragraph(element)?;
        if actual_addition != addition {
            return None;
        }
        let mut matching = pairs.iter().filter(|pair| {
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.f406_pair_candidates += 1;
                }
            });
            (if addition {
                pair.retained
            } else {
                pair.removed
            }) == paragraph
        });
        let pair = matching.next()?;
        if matching.next().is_some() {
            return None;
        }
        let mut paragraphs = [pair.removed, pair.retained];
        paragraphs.sort_unstable();
        let mut revisions = Vec::new();
        #[cfg(test)]
        let mut f406_owned_capacity = 0usize;
        for paragraph in paragraphs {
            let end = self.elements[paragraph].end;
            let mut at = paragraph;
            while at < self.elements.len() && self.elements[at].start < end {
                #[cfg(test)]
                F404_MOVE_WORK.with(|work| {
                    if let Some(work) = work.borrow_mut().as_mut() {
                        work.f406_extract_nodes += 1;
                    }
                });
                let node = &self.elements[at];
                if let Some(metadata) = &node.revision {
                    if !self.semantic_element(at) {
                        return None;
                    }
                    #[cfg(test)]
                    F404_MOVE_WORK.with(|work| {
                        if let Some(work) = work.borrow_mut().as_mut() {
                            work.f406_revision_copies += 1;
                            work.f406_metadata_bytes += metadata.author.len()
                                + metadata.timestamp.as_ref().map_or(0, String::len);
                        }
                    });
                    revisions.push((node.start..node.end, metadata.clone()));
                    #[cfg(test)]
                    if let Some((_, copied)) = revisions.last() {
                        f406_owned_capacity += copied.author.capacity()
                            + copied.timestamp.as_ref().map_or(0, String::capacity);
                        let bytes = revisions.capacity()
                            * std::mem::size_of::<(Range<usize>, RevisionMetadata)>()
                            + f406_owned_capacity;
                        F404_MOVE_WORK.with(|work| {
                            if let Some(work) = work.borrow_mut().as_mut() {
                                work.f406_pair_metadata_peak_bytes =
                                    work.f406_pair_metadata_peak_bytes.max(bytes);
                            }
                        });
                    }
                }
                at += 1;
            }
        }
        (revisions.len() == pair.revision_count).then_some(revisions)
    }

    pub(crate) fn ordinary_note_shape(
        &self,
        owner: Range<usize>,
        paired_paragraph_metadata: bool,
    ) -> Result<Option<OrdinaryNoteShape>> {
        #[cfg(test)]
        if paired_paragraph_metadata {
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.f406_extended_shape_attempts += 1;
                }
            });
        }
        const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
        const W16DU: &str = "http://schemas.microsoft.com/office/word/2023/wordml/word16du";
        let Some(root) = self.elements.iter().position(|node| {
            node.start == owner.start
                && node.end == owner.end
                && node.word
                && node.local == "footnote"
        }) else {
            return Ok(None);
        };
        let hex =
            |value: &str| value.len() == 8 && value.bytes().all(|byte| byte.is_ascii_hexdigit());
        let mut roles = HashMap::from([(root, "owner")]);
        let mut paragraphs = Vec::new();
        let mut marks = HashMap::<usize, usize>::new();
        let mut wrappers = Vec::new();
        let mut runs = Vec::new();
        let mut scalars = HashMap::<usize, Vec<usize>>::new();
        let mut marker = None;
        let mut revisions = Vec::new();
        let mut addition = None;
        for (index, node) in self
            .elements
            .iter()
            .enumerate()
            .filter(|(_, node)| node.start >= owner.start && node.end <= owner.end)
        {
            if !node.word {
                return Ok(None);
            }
            let Some(attributes) = self.ordinary_note_attributes(index)? else {
                return Ok(None);
            };
            if !node.empty && !matches!(node.local.as_str(), "t" | "delText") {
                let mut cursor = node.open_end;
                for &child in &node.children {
                    let child = &self.elements[child];
                    if !self.source[cursor..child.start]
                        .iter()
                        .all(|byte| matches!(byte, b' ' | b'\t' | b'\r' | b'\n'))
                    {
                        return Ok(None);
                    }
                    cursor = child.end;
                }
                if !self.source[cursor..node.close_start]
                    .iter()
                    .all(|byte| matches!(byte, b' ' | b'\t' | b'\r' | b'\n'))
                {
                    return Ok(None);
                }
            }
            let parent_role = node.parent.and_then(|parent| roles.get(&parent)).copied();
            let role = if index == root {
                if !attributes.iter().all(|(ns, key, value)| {
                    ns == WORD_NS
                        && match key.as_str() {
                            "id" => value.parse::<i32>().is_ok(),
                            "type" => value == "normal",
                            _ => false,
                        }
                }) || !attributes
                    .iter()
                    .any(|(ns, key, _)| ns == WORD_NS && key == "id")
                {
                    return Ok(None);
                }
                "owner"
            } else {
                match (parent_role, node.local.as_str()) {
                    (Some("owner"), "p") => {
                        if !attributes.iter().all(|(ns, key, value)| {
                            hex(value)
                                && ((ns == WORD_NS
                                    && matches!(
                                        key.as_str(),
                                        "rsidR" | "rsidRDefault" | "rsidRPr"
                                    )
                                    || (ns == WORD_NS
                                        && paired_paragraph_metadata
                                        && matches!(key.as_str(), "rsidDel" | "rsidP")))
                                    || (ns == W14 && matches!(key.as_str(), "paraId" | "textId")))
                        }) {
                            return Ok(None);
                        }
                        paragraphs.push(index);
                        "paragraph"
                    }
                    (Some("paragraph"), "pPr") => {
                        if !attributes.is_empty()
                            || self.elements[node.parent.unwrap()].children.first() != Some(&index)
                        {
                            return Ok(None);
                        }
                        "paragraph_properties"
                    }
                    (Some("paragraph_properties"), "rPr") => {
                        let parent = node.parent.unwrap();
                        if !attributes.is_empty()
                            || self.elements[parent].children.last() != Some(&index)
                        {
                            return Ok(None);
                        }
                        "mark_properties"
                    }
                    (Some("paragraph"), "ins" | "del")
                    | (Some("mark_properties"), "ins" | "del") => {
                        if !attributes.iter().all(|(ns, key, _)| {
                            (ns == WORD_NS && matches!(key.as_str(), "id" | "author" | "date"))
                                || (ns == W16DU && key == "dateUtc")
                        }) {
                            return Ok(None);
                        }
                        let Some(metadata) = node.revision.as_ref() else {
                            return Ok(None);
                        };
                        let direction = match metadata.kind {
                            RevisionKind::Insertion => true,
                            RevisionKind::Deletion => false,
                            _ => return Ok(None),
                        };
                        if addition.is_some_and(|old| old != direction) {
                            return Ok(None);
                        }
                        addition = Some(direction);
                        revisions.push((node.start..node.end, metadata.clone()));
                        if parent_role == Some("mark_properties") {
                            if !node.children.is_empty() {
                                return Ok(None);
                            }
                            let paragraph = self.elements[node.parent.unwrap()]
                                .parent
                                .and_then(|p| self.elements[p].parent)
                                .ok_or_else(|| {
                                    Error::Other("ordinary note mark lost paragraph".into())
                                })?;
                            *marks.entry(paragraph).or_default() += 1;
                            "mark"
                        } else {
                            wrappers.push(index);
                            "content_revision"
                        }
                    }
                    (Some("content_revision"), "r") => {
                        if !attributes.iter().all(|(ns, key, value)| {
                            ns == WORD_NS
                                && matches!(key.as_str(), "rsidR" | "rsidRPr" | "rsidDel")
                                && hex(value)
                        }) {
                            return Ok(None);
                        }
                        runs.push(index);
                        "run"
                    }
                    (Some("run"), "rPr") => {
                        if !attributes.is_empty()
                            || self.elements[node.parent.unwrap()].children.first() != Some(&index)
                        {
                            return Ok(None);
                        }
                        "run_properties"
                    }
                    (Some("paragraph_properties"), "pStyle")
                    | (Some("mark_properties" | "run_properties"), "rStyle") => {
                        let parent = node.parent.unwrap();
                        if self.elements[parent].children.first() != Some(&index)
                            || attributes.len() != 1
                            || attributes[0].0 != WORD_NS
                            || attributes[0].1 != "val"
                        {
                            return Ok(None);
                        }
                        "style"
                    }
                    (Some("mark_properties" | "run_properties"), "b" | "i") => {
                        let parent = node.parent.unwrap();
                        if self.elements[parent]
                            .children
                            .iter()
                            .filter(|&&child| self.elements[child].local == node.local)
                            .count()
                            != 1
                            || !attributes.iter().all(|(ns, key, value)| {
                                ns == WORD_NS
                                    && key == "val"
                                    && matches!(
                                        value.as_str(),
                                        "true" | "false" | "1" | "0" | "on" | "off"
                                    )
                            })
                        {
                            return Ok(None);
                        }
                        "toggle"
                    }
                    (Some("run"), "t" | "delText") => {
                        let run = node.parent.unwrap();
                        let wrapper = self.elements[run].parent.unwrap();
                        if (node.local == "t") != (self.elements[wrapper].local == "ins")
                            || !attributes.iter().all(|(ns, key, value)| {
                                ns == "http://www.w3.org/XML/1998/namespace"
                                    && key == "space"
                                    && matches!(value.as_str(), "preserve" | "default")
                            })
                        {
                            return Ok(None);
                        }
                        let mut reader =
                            Reader::from_reader(&self.source[node.open_end..node.close_start]);
                        loop {
                            match reader.read_event().map_err(xml_error)? {
                                Event::Text(_) | Event::CData(_) => {}
                                Event::GeneralRef(reference) => {
                                    let name = std::str::from_utf8(reference.as_ref())
                                        .map_err(|error| Error::Other(error.to_string()))?;
                                    quick_xml::escape::unescape(&format!("&{name};"))
                                        .map_err(|error| Error::Other(error.to_string()))?;
                                }
                                Event::Eof => break,
                                _ => return Ok(None),
                            }
                        }
                        scalars.entry(run).or_default().push(index);
                        "text"
                    }
                    (Some("run"), "footnoteRef" | "tab" | "br") => {
                        if !attributes.iter().all(|(ns, key, value)| {
                            node.local == "br"
                                && ns == WORD_NS
                                && match key.as_str() {
                                    "type" => {
                                        matches!(value.as_str(), "textWrapping" | "page" | "column")
                                    }
                                    "clear" => {
                                        matches!(value.as_str(), "none" | "left" | "right" | "all")
                                    }
                                    _ => false,
                                }
                        }) {
                            return Ok(None);
                        }
                        if node.local == "footnoteRef" && marker.replace(index).is_some() {
                            return Ok(None);
                        }
                        scalars.entry(node.parent.unwrap()).or_default().push(index);
                        "scalar"
                    }
                    _ => return Ok(None),
                }
            };
            if matches!(role, "style" | "toggle" | "text" | "scalar" | "mark")
                && !node.children.is_empty()
            {
                return Ok(None);
            }
            if matches!(role, "mark_properties" | "run_properties") {
                let mut previous = None;
                for &child in &node.children {
                    let rank = match self.elements[child].local.as_str() {
                        "rStyle" => 0,
                        "b" => 1,
                        "i" => 2,
                        "ins" | "del" => 3,
                        _ => return Ok(None),
                    };
                    if previous.is_some_and(|old| old >= rank) {
                        return Ok(None);
                    }
                    previous = Some(rank);
                }
            }
            roles.insert(index, role);
        }
        if paragraphs.is_empty() || addition.is_none() {
            return Ok(None);
        }
        let grammar = if !marks.is_empty() {
            if paragraphs
                .iter()
                .any(|paragraph| marks.get(paragraph) != Some(&1))
            {
                return Ok(None);
            }
            OrdinaryNoteGrammar::ParagraphMarks
        } else {
            if roles.values().any(|role| *role == "mark_properties")
                || paragraphs.len() != 1
                || marker.is_none()
                || wrappers.is_empty()
                || wrappers.iter().any(|wrapper| {
                    !runs
                        .iter()
                        .filter(|&&run| self.elements[run].parent == Some(*wrapper))
                        .any(|run| scalars.get(run).is_some_and(|items| !items.is_empty()))
                })
            {
                return Ok(None);
            }
            OrdinaryNoteGrammar::TrackedReference
        };
        if let Some(marker) = marker {
            let run = self.elements[marker].parent.unwrap();
            let paragraph = self.elements[self.elements[run].parent.unwrap()]
                .parent
                .unwrap();
            if paragraphs.first() != Some(&paragraph)
                || scalars.get(&run).is_none_or(|items| items.len() != 1)
            {
                return Ok(None);
            }
            if matches!(grammar, OrdinaryNoteGrammar::TrackedReference)
                && runs
                    .iter()
                    .find(|run| scalars.get(run).is_some_and(|items| !items.is_empty()))
                    != Some(&run)
            {
                return Ok(None);
            }
            if self.elements[run]
                .children
                .iter()
                .filter(|&&child| self.elements[child].local == "rPr")
                .flat_map(|&properties| self.elements[properties].children.iter())
                .any(|&child| self.elements[child].local != "rStyle")
            {
                return Ok(None);
            }
        }
        Ok(Some(OrdinaryNoteShape {
            grammar,
            addition: addition.unwrap(),
            revisions,
        }))
    }

    // Physical roots come from the same admitted story inventory as discovery.
    // Fold ordinary modeled ancestry once. Only a positively admitted child
    // story may restart that ancestry across a drawing's opaque envelope.
    pub(crate) fn admitted_story_elements(&self, root_kind: crate::StoryKind) -> Result<Vec<bool>> {
        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            crate::revision::f392_add(&mut w.admission_calls[stage], 1, &mut w.invalid);
        });
        let roots = crate::document::scan_story_owners(self.source, root_kind, true, None)?
            .into_iter()
            .map(|owner| (owner.full.start, owner.full.end))
            .collect::<HashSet<_>>();
        let mut admitted = Vec::with_capacity(self.elements.len());
        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            w.admission_roots[stage] = w.admission_roots[stage].max(roots.len());
            w.admission_roots_capacity[stage] =
                w.admission_roots_capacity[stage].max(roots.capacity());
            w.admission_capacity[stage] = w.admission_capacity[stage].max(admitted.capacity());
        });
        for element in &self.elements {
            #[cfg(test)]
            crate::revision::f392_observe!(w, stage, {
                crate::revision::f392_add(&mut w.admission_fold[stage], 1, &mut w.invalid);
            });

            let actual_root = roots.contains(&(element.start, element.end));
            let parent_admitted = element.parent.is_some_and(|parent| admitted[parent]);
            admitted.push(element.word && element.modeled && (actual_root || parent_admitted));
        }
        Ok(admitted)
    }

    // This removes metadata only. It neither promotes invalid/special note
    // owners to normal nor changes the inherited generic textbox parser policy.
    pub(crate) fn qualify_note_revisions(&mut self) -> Result<()> {
        let root = &self.elements[self.root];
        if !root.word || root.local != "footnotes" {
            return Ok(());
        }
        let admitted = self.admitted_story_elements(crate::StoryKind::Footnote)?;
        for (element, admitted) in self.elements.iter_mut().zip(&admitted) {
            if !admitted {
                element.revision = None;
            }
        }
        self.note_admission = Some(admitted);
        Ok(())
    }

    // Completeness comes from the actual parsed owners in this story.
    // Drawing preparation and exterior observer checks remain separate.
    // RevisionScope::All stays on the normal full-document resolution routes
    // because partial-author exterior admission was scoped strictly to
    // single-author selection over prepared drawing rows without altering
    // full-document accept_all or reject_all semantics.
    fn has_complete_author_selection(&self, scope: &RevisionScope<'_>) -> bool {
        if !matches!(scope, RevisionScope::Author(_)) {
            return false;
        }
        let mut revisions = self
            .elements
            .iter()
            .enumerate()
            .filter_map(|(index, element)| {
                element.revision.as_ref().map(|metadata| (index, metadata))
            })
            .peekable();
        revisions.peek().is_some()
            && revisions
                .all(|(index, metadata)| self.semantic_element(index) && scope.matches(metadata))
    }

    // The revision parser models structural containers, while scalar run
    // content remains raw. Only recognized scalar leaves of an admitted run
    // share its semantic authority. Opaque ancestors do not transmit it.
    pub(crate) fn semantic_element(&self, index: usize) -> bool {
        self.note_admission.as_ref().is_none_or(|admitted| {
            let element = &self.elements[index];
            admitted[index]
                || element.word
                    && element.children.is_empty()
                    && matches!(
                        element.local.as_str(),
                        "t" | "delText" | "instrText" | "delInstrText"
                    )
                    && element.parent.is_some_and(|parent| {
                        admitted[parent]
                            && self.elements[parent].word
                            && self.elements[parent].local == "r"
                    })
        })
    }

    /// Build source context once for the whole snapshot batch. Persistent
    /// scalar field heads share prefixes without copying stacks or source text.
    fn snapshot_facts(&self) -> SnapshotFacts {
        let (stories, ends) = self.paragraph_source_domains();
        let mut facts = SnapshotFacts {
            nodes: Vec::with_capacity(self.elements.len()),
            fields: Vec::new(),
            #[cfg(test)]
            preparation_visits: 0,
            #[cfg(test)]
            owner_visits: std::cell::Cell::new(0),
        };
        for (index, element) in self.elements.iter().enumerate() {
            #[cfg(test)]
            {
                facts.preparation_visits += 1;
            }
            let parent = element.parent.map(|parent| facts.nodes[parent]);
            let story = stories[index].unwrap_or(index);
            let mut node = SnapshotNode {
                story,
                domain: parent.map_or(story, |parent| parent.domain),
                domain_end: parent.map_or(element.end, |parent| parent.domain_end),
                canonical_w: parent.is_some_and(|parent| parent.canonical_w),
                control_parent: element.parent.and_then(|parent| {
                    if matches!(self.elements[parent].local.as_str(), "sdt" | "sdtContent") {
                        facts.nodes[parent].control_parent
                    } else {
                        Some(parent)
                    }
                }),
                admitted: false,
                wrappers: true,
                hidden: parent.is_some_and(|parent| parent.hidden),
                row_removed: element.word
                    && element.local == "tr"
                    && self.snapshot_row_removed(index),
                seed: None,
            };
            for (prefix, uri) in &element.namespace_declarations {
                if prefix == "w" {
                    node.canonical_w = uri == WORD_NS;
                }
            }
            if element.word && element.local == "p" {
                node.domain = story;
                node.domain_end = ends.get(&story).copied().unwrap_or(element.end);
            } else if element.word
                && matches!(
                    element.local.as_str(),
                    "fldSimple" | "hyperlink" | "sdtContent"
                )
            {
                node.domain = index;
                node.domain_end = element.end;
            }
            node.hidden |= node.row_removed
                || element.revision.as_ref().is_some_and(|metadata| {
                    matches!(
                        metadata.kind,
                        RevisionKind::Deletion | RevisionKind::MoveFrom
                    )
                });
            // Story roots may independently model textbox contents. An outer
            // owner's traversal still cannot cross the opaque drawing path.
            if element.word
                && element.modeled
                && matches!(
                    element.local.as_str(),
                    "body" | "hdr" | "ftr" | "comment" | "footnote" | "endnote" | "txbxContent"
                )
            {
                node.admitted = true;
            } else if let Some(parent) = element.parent
                && facts.nodes[parent].admitted
                && let Some(wrappers) = self.snapshot_child(parent, index, &facts, node.canonical_w)
            {
                node.admitted = true;
                node.wrappers = wrappers;
            }
            facts.nodes.push(node);
        }
        let mut heads = HashMap::<usize, Option<usize>>::new();
        let mut undo = Vec::<(usize, Option<usize>)>::new();
        let mut branches = Vec::<(usize, usize)>::new();
        for (index, element) in self.elements.iter().enumerate() {
            #[cfg(test)]
            {
                facts.preparation_visits += 1;
            }
            while branches
                .last()
                .is_some_and(|(end, _)| *end <= element.start)
            {
                let (_, checkpoint) = branches.pop().expect("branch exists");
                while undo.len() > checkpoint {
                    let (story, previous) = undo.pop().expect("undo exists");
                    heads.insert(story, previous);
                }
            }
            let node = facts.nodes[index];
            if !node.admitted {
                continue;
            }
            let mut head = heads.get(&node.story).copied().flatten();
            while let Some(active) = head {
                if facts.fields[active].end > element.start {
                    break;
                }
                head = facts.fields[active].previous;
            }
            let previous = heads.get(&node.story).copied().flatten();
            if head != previous {
                if !branches.is_empty() {
                    undo.push((node.story, previous));
                }
                heads.insert(node.story, head);
            }
            facts.nodes[index].seed = head;
            if element.revision.as_ref().is_some_and(|metadata| {
                matches!(
                    metadata.kind,
                    RevisionKind::Deletion | RevisionKind::MoveFrom
                )
            }) {
                branches.push((element.end, undo.len()));
            }
            if let Some(marker) = element.snapshot_field_marker.as_deref() {
                let next = snapshot_field_transition_from(
                    head.map(|index| facts.fields[index]),
                    head,
                    node,
                    marker,
                );
                let next = match next {
                    SnapshotFieldTransition::Keep => head,
                    SnapshotFieldTransition::Pop(previous) => previous,
                    SnapshotFieldTransition::Push(field) => {
                        let index = facts.fields.len();
                        facts.fields.push(field);
                        Some(index)
                    }
                };
                if next != head {
                    if !branches.is_empty() {
                        undo.push((node.story, head));
                    }
                    heads.insert(node.story, next);
                }
            }
        }
        facts
    }

    /// The same concrete child grammar drives context and owner projection.
    fn snapshot_child(
        &self,
        parent: usize,
        child: usize,
        facts: &SnapshotFacts,
        canonical_w: bool,
    ) -> Option<bool> {
        let element = &self.elements[parent];
        let next = &self.elements[child];
        if !next.word {
            return None;
        }
        let local = next.local.as_str();
        let wrappers = facts.nodes[parent].wrappers;
        let role = if element.local == "sdtContent" {
            facts.nodes[parent]
                .control_parent
                .map(|index| self.elements[index].local.as_str())
                .unwrap_or("")
        } else {
            element.local.as_str()
        };
        if element.local == "sdtContent"
            && matches!(
                role,
                "p" | "hyperlink"
                    | "ins"
                    | "del"
                    | "moveFrom"
                    | "moveTo"
                    | "smartTag"
                    | "customXml"
                    | "fldSimple"
            )
        {
            return matches!(local, "r" | "sdt" | "ins" | "del" | "moveFrom" | "moveTo")
                .then_some(false);
        }
        let admitted = match role {
            "tbl" => matches!(local, "tr" | "sdt"),
            "tr" => matches!(local, "tc" | "sdt"),
            "body" | "hdr" | "ftr" | "comment" | "footnote" | "endnote" | "txbxContent" | "tc" => {
                matches!(local, "p" | "tbl" | "sdt")
            }
            "sdt" => local == "sdtContent",
            "p" | "smartTag" | "customXml" | "fldSimple" => {
                matches!(
                    local,
                    "r" | "hyperlink" | "sdt" | "ins" | "del" | "moveFrom" | "moveTo"
                ) || wrappers
                    && canonical_w
                    && !next.empty
                    && matches!(local, "smartTag" | "customXml" | "fldSimple")
            }
            "hyperlink" | "ins" | "del" | "moveFrom" | "moveTo" => matches!(
                local,
                "r" | "hyperlink" | "sdt" | "ins" | "del" | "moveFrom" | "moveTo"
            ),
            "r" => matches!(local, "t" | "delText" | "tab" | "br" | "cr" | "fldChar"),
            _ => false,
        };
        admitted.then_some(if matches!(local, "p" | "tc" | "tbl") {
            true
        } else {
            wrappers
                && !matches!(
                    local,
                    "sdt" | "sdtContent" | "hyperlink" | "ins" | "del" | "moveFrom" | "moveTo"
                )
        })
    }

    fn snapshot_text(&self, revision: usize, facts: &SnapshotFacts) -> Result<String> {
        let kind = self.elements[revision]
            .revision
            .as_ref()
            .expect("revision index")
            .kind;
        let current = matches!(
            kind,
            RevisionKind::RunPropertyChange
                | RevisionKind::ParagraphPropertyChange
                | RevisionKind::TablePropertyChange
        );
        if kind == RevisionKind::SectionPropertyChange {
            return Ok(String::new());
        }
        let owner = if current {
            let expected = match kind {
                RevisionKind::RunPropertyChange => ("rPr", "r"),
                RevisionKind::ParagraphPropertyChange => ("pPr", "p"),
                RevisionKind::TablePropertyChange => ("tblPr", "tbl"),
                _ => unreachable!("property kind"),
            };
            let Some(properties) = self.elements[revision].parent else {
                return Ok(String::new());
            };
            let Some(owner) = self.elements[properties].parent else {
                return Ok(String::new());
            };
            if !self.elements[properties].word
                || self.elements[properties].local != expected.0
                || !self.elements[owner].word
                || self.elements[owner].local != expected.1
            {
                return Ok(String::new());
            }
            owner
        } else {
            revision
        };
        if !facts.nodes[owner].admitted || current && facts.nodes[owner].hidden {
            return Ok(String::new());
        }
        let table = self.elements[owner].local == "tbl";
        let mut output = String::new();
        let mut pending = vec![(owner, false, 0usize)];
        let mut heads = HashMap::<usize, Option<usize>>::new();
        let mut local_fields = Vec::<SnapshotField>::new();
        let base = facts.fields.len();
        while let Some((index, exiting, table_depth)) = pending.pop() {
            #[cfg(test)]
            {
                facts.owner_visits.set(facts.owner_visits.get() + 1);
            }
            let element = &self.elements[index];
            let node = facts.nodes[index];
            if exiting {
                if table && element.local == "p" {
                    output.push('\t');
                } else if table && element.local == "tr" && table_depth == 1 {
                    output.push('\n');
                }
                continue;
            }
            if current
                && (node.row_removed
                    || index != owner
                        && element.revision.as_ref().is_some_and(|metadata| {
                            matches!(
                                metadata.kind,
                                RevisionKind::Deletion | RevisionKind::MoveFrom
                            )
                        }))
            {
                continue;
            }
            let head = heads.entry(node.story).or_insert(node.seed);
            while let Some(active) = *head {
                let field = if active < base {
                    facts.fields[active]
                } else {
                    local_fields[active - base]
                };
                if field.end > element.start {
                    break;
                }
                *head = field.previous;
            }
            if let Some(marker) = element.snapshot_field_marker.as_deref() {
                let current = head.map(|active| {
                    if active < base {
                        facts.fields[active]
                    } else {
                        local_fields[active - base]
                    }
                });
                let transition = snapshot_field_transition_from(current, *head, node, marker);
                match transition {
                    SnapshotFieldTransition::Keep => {}
                    SnapshotFieldTransition::Pop(previous) => *head = previous,
                    SnapshotFieldTransition::Push(field) => {
                        *head = Some(base + local_fields.len());
                        local_fields.push(field);
                    }
                }
                continue;
            }
            if matches!(
                element.local.as_str(),
                "t" | "delText" | "tab" | "br" | "cr"
            ) {
                let visible = head.is_none_or(|active| {
                    (if active < base {
                        facts.fields[active]
                    } else {
                        local_fields[active - base]
                    })
                    .instructions
                        == 0
                });
                if visible {
                    match element.local.as_str() {
                        "tab" => output.push('\t'),
                        "br" | "cr" => output.push('\n'),
                        _ => output.push_str(&element.snapshot_scalar),
                    }
                }
                continue;
            }
            let depth = table_depth + usize::from(element.local == "tbl");
            pending.push((index, true, depth));
            for child in element.children.iter().rev().copied() {
                if self
                    .snapshot_child(index, child, facts, facts.nodes[child].canonical_w)
                    .is_some()
                {
                    pending.push((child, false, depth));
                }
            }
        }
        Ok(output)
    }

    fn snapshot_row_removed(&self, row: usize) -> bool {
        self.elements[row]
            .children
            .iter()
            .copied()
            .filter(|child| self.elements[*child].word && self.elements[*child].local == "trPr")
            .any(|properties| {
                self.elements[properties].children.iter().any(|child| {
                    self.elements[*child]
                        .revision
                        .as_ref()
                        .is_some_and(|metadata| {
                            matches!(
                                metadata.kind,
                                RevisionKind::Deletion | RevisionKind::MoveFrom
                            )
                        })
                })
            })
    }

    /// Exactly the shells left outside run revisions by paragraph publication.
    /// Every other child, including an SDT or opaque drawing, stays atomic.
    fn paragraph_publication_frames(&self, body: usize) -> Vec<bool> {
        let mut frames = vec![false; self.elements.len()];
        for (index, element) in self.elements.iter().enumerate() {
            frames[index] = element.modeled
                && element.word
                && match element.local.as_str() {
                    "p" => element.parent == Some(body),
                    "fldSimple" | "hyperlink" => {
                        element.parent.is_some_and(|parent| frames[parent])
                    }
                    _ => false,
                };
        }
        frames
    }

    /// Consecutive paragraphs share a structural domain. A nested paragraph,
    /// including an independently modeled textbox, starts its own domain.
    fn paragraph_source_domains(&self) -> (Vec<Option<usize>>, HashMap<usize, usize>) {
        let count = self.elements.len();
        let mut stories = vec![None; count];
        let mut next_domain = count;
        let mut domain_ends = HashMap::new();
        for parent in &self.elements {
            let mut domain = None;
            for child in &parent.children {
                let element = &self.elements[*child];
                if element.modeled && element.word && element.local == "p" {
                    let current = *domain.get_or_insert_with(|| {
                        next_domain += 1;
                        next_domain
                    });
                    stories[*child] = Some(current);
                    domain_ends.insert(current, element.end);
                } else {
                    domain = None;
                }
            }
        }
        for (index, element) in self.elements.iter().enumerate() {
            if stories[index].is_none() {
                stories[index] = element.parent.and_then(|parent| stories[parent]);
            }
        }
        (stories, domain_ends)
    }

    fn field_marker_run(&self, index: usize) -> Option<usize> {
        let element = &self.elements[index];
        if !element.word || element.local != "fldChar" {
            return None;
        }
        element.parent.filter(|parent| {
            let parent = &self.elements[*parent];
            parent.modeled && parent.word && parent.local == "r"
        })
    }

    fn paragraph_field_events(&self, paragraph: usize) -> Vec<FieldEvent> {
        let (stories, _) = self.paragraph_source_domains();
        let mut events = Vec::new();
        for (index, element) in self.elements.iter().enumerate() {
            if stories[index] != stories[paragraph] {
                continue;
            }
            if element.parent == Some(paragraph)
                && element.modeled
                && element.word
                && matches!(element.local.as_str(), "fldSimple" | "hyperlink")
            {
                events.push(FieldEvent::Owner);
            } else if self.field_marker_run(index).is_some() {
                match element.field_marker.as_deref() {
                    Some("begin") => events.push(FieldEvent::Begin),
                    Some("end") => events.push(FieldEvent::End),
                    _ => {}
                }
            }
        }
        events
    }

    /// Inventory actual qualified marker occurrences once. Inline owners can
    /// establish marker domains inside the same structural paragraph domain.
    fn carried_field_sources(&self) -> Result<CarriedFieldSources> {
        let count = self.elements.len();
        let (stories, mut domain_ends) = self.paragraph_source_domains();
        let mut domains = vec![None; count];
        let mut fields = Vec::<CarriedField>::new();
        let mut story_fields = HashMap::<usize, Vec<usize>>::new();
        let mut owners = Vec::new();
        for (index, element) in self.elements.iter().enumerate() {
            domains[index] = if element.modeled && element.word && element.local == "p" {
                stories[index]
            } else {
                element.parent.and_then(|parent| domains[parent])
            };
            let Some(story) = stories[index] else {
                continue;
            };
            let active = story_fields.entry(story).or_default();
            while active
                .last()
                .is_some_and(|field| fields[*field].domain_end <= element.start)
            {
                fields[active.pop().expect("active field")].valid = false;
            }
            if element.modeled
                && element.word
                && matches!(element.local.as_str(), "fldSimple" | "hyperlink")
            {
                let owner = active.last().copied();
                owners.push((index, owner));
                if element.local == "fldSimple"
                    && let Some(owner) = owner
                {
                    fields[owner].simple_fields.push(index);
                }
                domains[index] = Some(index);
                domain_ends.insert(index, element.end);
            } else if element.modeled
                && element.word
                && element.local == "sdtContent"
                && inline_field_control_owner(&self.elements, index)
            {
                domains[index] = Some(index);
                domain_ends.insert(index, element.end);
            }
            let Some(run) = self.field_marker_run(index) else {
                continue;
            };
            let Some(domain) = domains[run] else {
                continue;
            };
            match element.field_marker.as_deref() {
                Some("begin") => {
                    let field = fields.len();
                    fields.push(CarriedField {
                        markers: [Some(index), None, None],
                        edge_runs: [run, run],
                        parent: active.last().copied(),
                        domain,
                        domain_end: domain_ends[&domain],
                        simple_fields: Vec::new(),
                        valid: true,
                    });
                    active.push(field);
                }
                Some("separate") => {
                    if let Some(field) = active.last().copied()
                        && fields[field].domain == domain
                        && fields[field].markers[1].replace(index).is_some()
                    {
                        fields[field].valid = false;
                    }
                }
                Some("end") => {
                    if let Some(field) = active.last().copied() {
                        if fields[field].domain == domain {
                            fields[field].markers[2] = Some(index);
                            fields[field].edge_runs[1] = run;
                            active.pop();
                        } else {
                            for field in active.drain(..) {
                                fields[field].valid = false;
                            }
                        }
                    }
                }
                _ => {
                    for field in active.drain(..) {
                        fields[field].valid = false;
                    }
                }
            }
        }
        for active in story_fields.values() {
            for field in active {
                fields[*field].valid = false;
            }
        }
        for field in &mut fields {
            field.valid &= field.markers.iter().all(Option::is_some);
        }
        for index in 0..fields.len() {
            if let Some(parent) = fields[index].parent
                && !fields[parent].valid
            {
                fields[index].valid = false;
            }
        }
        Ok((fields, owners))
    }

    fn carried_simple_field_retirements(&self, state: &RenderState<'_>) -> Result<HashSet<usize>> {
        let (fields, _) = self.carried_field_sources()?;
        let mut has_simple = fields
            .iter()
            .map(|field| !field.simple_fields.is_empty())
            .collect::<Vec<_>>();
        for index in (0..fields.len()).rev() {
            if has_simple[index]
                && let Some(parent) = fields[index].parent
            {
                has_simple[parent] = true;
            }
        }
        let mut watched = vec![false; fields.len()];
        for (index, field) in fields.iter().enumerate() {
            watched[index] = field.valid
                && field.markers.iter().all(Option::is_some)
                && (has_simple[index] || field.parent.is_some_and(|parent| watched[parent]));
        }
        let mut removed = vec![false; self.elements.len()];
        let mut unclaimed_gaps = vec![false; self.elements.len() + 1];
        for element in &self.elements {
            if element.modeled
                && element.word
                && matches!(
                    element.local.as_str(),
                    "p" | "fldSimple" | "hyperlink" | "sdtContent"
                )
            {
                let mut cursor = element.open_end;
                for child in &element.children {
                    let current = &self.elements[*child];
                    unclaimed_gaps[*child] = !self.source[cursor..current.start]
                        .iter()
                        .all(u8::is_ascii_whitespace);
                    cursor = current.end;
                }
                let end = self
                    .elements
                    .partition_point(|child| child.start < element.end);
                unclaimed_gaps[end] |= !self.source[cursor..element.close_start]
                    .iter()
                    .all(u8::is_ascii_whitespace);
            }
        }
        let mut bad = Vec::with_capacity(self.elements.len() + 1);
        bad.push(0usize);
        for (index, element) in self.elements.iter().enumerate() {
            removed[index] = element.parent.is_some_and(|parent| removed[parent])
                || element.revision.as_ref().is_some_and(|metadata| {
                    state.scope.matches(metadata)
                        && removes_content(state.resolution, metadata.kind)
                })
                || self
                    .selected_owner_markers(index, state)
                    .iter()
                    .any(|marker| {
                        removes_content(
                            state.resolution,
                            self.elements[*marker]
                                .revision
                                .as_ref()
                                .expect("actual marker")
                                .kind,
                        )
                    });
            let unselected_revision = element
                .revision
                .as_ref()
                .is_some_and(|metadata| !state.scope.matches(metadata));
            let live_run =
                element.modeled && element.word && element.local == "r" && !removed[index];
            let unclaimed = !removed[index]
                && !element.modeled
                && element.parent.is_some_and(|parent| {
                    let parent = &self.elements[parent];
                    parent.modeled
                        && parent.word
                        && matches!(
                            parent.local.as_str(),
                            "p" | "fldSimple" | "hyperlink" | "sdtContent"
                        )
                        && !(element.word
                            && element.local == "fldData"
                            && parent.local == "fldSimple")
                });
            bad.push(
                bad[index]
                    .checked_add(usize::from(
                        unselected_revision
                            || live_run
                            || unclaimed
                            || unclaimed_gaps[index] && !removed[index],
                    ))
                    .ok_or_else(|| Error::Other("carrier source budget overflow".into()))?,
            );
        }
        // One bottom-up source-material proof per actual XML owner. Prefix
        // budgets separately cover the physical cross-paragraph carrier interval.
        let mut surviving_material = bad
            .windows(2)
            .map(|pair| pair[0] != pair[1])
            .collect::<Vec<_>>();
        for index in (0..self.elements.len()).rev() {
            if surviving_material[index]
                && let Some(parent) = self.elements[index].parent
            {
                surviving_material[parent] = true;
            }
        }
        let mut retiring = HashSet::new();
        let mut removes_field = vec![false; fields.len()];
        for (index, field) in fields.iter().enumerate() {
            if !watched[index] {
                continue;
            }
            let markers = field
                .markers
                .map(|marker| marker.expect("proved complete carrier"));
            let survival = markers.map(|marker| !removed[marker]);
            if survival == [true; 3] {
                continue;
            }
            let end = self
                .elements
                .partition_point(|element| element.start < self.elements[field.edge_runs[1]].end);
            if survival != [false; 3]
                || bad[end] != bad[field.edge_runs[0]]
                || field
                    .simple_fields
                    .iter()
                    .any(|simple| surviving_material[*simple])
            {
                return Err(Error::Other(format!(
                    "selected revision would break complete field carriage at byte {} or leave surviving payload",
                    self.elements[markers[0]].start
                )));
            }
            removes_field[index] = true;
        }
        for (index, field) in fields.iter().enumerate() {
            if field.parent.is_some_and(|parent| removes_field[parent]) {
                removes_field[index] = true;
            }
            if removes_field[index] {
                retiring.extend(field.simple_fields.iter().copied());
            }
        }
        Ok(retiring)
    }

    pub(crate) fn parse(source: &'a [u8]) -> Result<Self> {
        Self::parse_in_scope(source, &NamespaceScope::new())
    }

    fn parse_in_scope(source: &'a [u8], inherited: &NamespaceScope) -> Result<Self> {
        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            crate::revision::f392_add(&mut w.parse_attempts[stage], 1, &mut w.invalid);
            crate::revision::f392_add(&mut w.tree_input_bytes[stage], source.len(), &mut w.invalid);
        });

        let source_displacement = crate::document::story_xml_source_displacement(source);
        let mut reader = Reader::from_reader(source);
        reader.config_mut().trim_text(false);
        let mut elements: Vec<XmlElement> = Vec::new();
        let mut stack = Vec::new();
        let mut scopes = vec![inherited.clone()];
        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            w.tree_scopes_capacity[stage] = w.tree_scopes_capacity[stage].max(scopes.capacity());
            crate::revision::f392_add(
                &mut w.namespace_clone_entries[stage],
                inherited.len(),
                &mut w.invalid,
            );
            crate::revision::f392_add(
                &mut w.namespace_clone_bytes[stage],
                inherited
                    .iter()
                    .map(|(k, v)| k.len() + v.len())
                    .sum::<usize>(),
                &mut w.invalid,
            );
        });

        let mut drawing_debt = Vec::new();
        let mut drawing_debt_allocation_failed = false;
        let mut root = None;
        let mut buffer = Vec::new();

        let read_result = (|| -> Result<()> {
            loop {
                let before = source_displacement + reader.buffer_position() as usize;

                #[cfg(test)]
                crate::revision::f392_observe!(w, stage, {
                    crate::revision::f392_add(&mut w.tree_read_attempts[stage], 1, &mut w.invalid);
                });
                let event = reader.read_event_into(&mut buffer).map_err(xml_error);
                let after = source_displacement + reader.buffer_position() as usize;

                #[cfg(test)]
                crate::revision::f392_observe!(w, stage, {
                    if let Some(advanced) = after.checked_sub(before) {
                        crate::revision::f392_add(
                            &mut w.tree_advanced_bytes[stage],
                            advanced,
                            &mut w.invalid,
                        );
                    } else {
                        w.invalid = true;
                    }

                    if event.is_ok() {
                        crate::revision::f392_add(&mut w.tree_events[stage], 1, &mut w.invalid);
                    }
                });
                let event = match event {
                    Ok(event) => event,
                    Err(error) => {
                        #[cfg(test)]
                        crate::revision::F404_MOVE_WORK.with(|state| {
                            let mut state = state.borrow_mut();
                            if let Some(work) = state.as_mut()
                                && let Some(stage) =
                                    work.f392_phase.checked_sub(1).filter(|stage| *stage < 4)
                            {
                                let w = &mut work.f392;
                                w.tree_buffer_capacity[stage] =
                                    w.tree_buffer_capacity[stage].max(buffer.capacity());
                            }
                        });
                        return Err(error);
                    }
                };
                match event {
                    Event::Start(start) => {
                        let (scope, declarations) =
                            element_scope(&start, scopes.last().expect("scope exists"))?;
                        let index = push_element(
                            &mut elements,
                            &stack,
                            &start,
                            &scope,
                            declarations,
                            before,
                            after,
                            false,
                        )?;
                        if let Some(locator) = drawing_pending_locator(&start, &scope) {
                            if drawing_debt.try_reserve(1).is_err() {
                                drawing_debt_allocation_failed = true;
                            } else {
                                drawing_debt.push((index, locator));
                            }
                        }
                        root.get_or_insert(index);
                        stack.push(index);
                        scopes.push(scope);
                    }
                    Event::Empty(start) => {
                        let (scope, declarations) =
                            element_scope(&start, scopes.last().expect("scope exists"))?;
                        let index = push_element(
                            &mut elements,
                            &stack,
                            &start,
                            &scope,
                            declarations,
                            before,
                            after,
                            true,
                        )?;
                        if let Some(locator) = drawing_pending_locator(&start, &scope) {
                            if drawing_debt.try_reserve(1).is_err() {
                                drawing_debt_allocation_failed = true;
                            } else {
                                drawing_debt.push((index, locator));
                            }
                        }
                        root.get_or_insert(index);
                    }
                    Event::End(_) => {
                        let index = stack.pop().ok_or_else(|| {
                            Error::Other("XML end element has no matching start".to_owned())
                        })?;
                        scopes.pop();
                        elements[index].close_start = before;
                        elements[index].end = after;
                        let element = &mut elements[index];
                        if matches!(element.local.as_str(), "cellIns" | "cellDel")
                            && element.revision.is_some()
                            && !source[element.open_end..before]
                                .iter()
                                .all(u8::is_ascii_whitespace)
                        {
                            element.modeled = false;
                            element.revision = None;
                        }
                    }
                    Event::Text(ref text) => {
                        if let Some(index) = stack.last().copied()
                            && elements[index].word
                            && matches!(elements[index].local.as_str(), "t" | "delText")
                        {
                            #[cfg(test)]
                            let previous = (
                                elements[index].snapshot_scalar.len(),
                                elements[index].snapshot_scalar.capacity(),
                            );
                            elements[index]
                                .snapshot_scalar
                                .push_str(&oxml_core::xml_text::decode_plain(text));
                            #[cfg(test)]
                            crate::revision::F404_MOVE_WORK.with(|state| {
                                let mut state = state.borrow_mut();
                                if let Some(work) = state.as_mut()
                                    && let Some(stage) =
                                        work.f392_phase.checked_sub(1).filter(|stage| *stage < 4)
                                {
                                    let w = &mut work.f392;
                                    crate::revision::f392_add(
                                        &mut w.tree_scalar_appended_bytes[stage],
                                        elements[index].snapshot_scalar.len() - previous.0,
                                        &mut w.invalid,
                                    );
                                    crate::revision::f392_add(
                                        &mut w.tree_owned_bytes[stage],
                                        elements[index].snapshot_scalar.len() - previous.0,
                                        &mut w.invalid,
                                    );
                                    crate::revision::f392_add(
                                        &mut w.tree_owned_capacity[stage],
                                        elements[index].snapshot_scalar.capacity() - previous.1,
                                        &mut w.invalid,
                                    );
                                }
                            });
                        }
                    }
                    Event::GeneralRef(ref entity) => {
                        if let Some(index) = stack.last().copied()
                            && elements[index].word
                            && matches!(elements[index].local.as_str(), "t" | "delText")
                        {
                            #[cfg(test)]
                            let previous = (
                                elements[index].snapshot_scalar.len(),
                                elements[index].snapshot_scalar.capacity(),
                            );
                            elements[index]
                                .snapshot_scalar
                                .push_str(&oxml_core::xml_text::resolve_entity(entity));
                            #[cfg(test)]
                            crate::revision::F404_MOVE_WORK.with(|state| {
                                let mut state = state.borrow_mut();
                                if let Some(work) = state.as_mut()
                                    && let Some(stage) =
                                        work.f392_phase.checked_sub(1).filter(|stage| *stage < 4)
                                {
                                    let w = &mut work.f392;
                                    crate::revision::f392_add(
                                        &mut w.tree_scalar_appended_bytes[stage],
                                        elements[index].snapshot_scalar.len() - previous.0,
                                        &mut w.invalid,
                                    );
                                    crate::revision::f392_add(
                                        &mut w.tree_owned_bytes[stage],
                                        elements[index].snapshot_scalar.len() - previous.0,
                                        &mut w.invalid,
                                    );
                                    crate::revision::f392_add(
                                        &mut w.tree_owned_capacity[stage],
                                        elements[index].snapshot_scalar.capacity() - previous.1,
                                        &mut w.invalid,
                                    );
                                }
                            });
                        }
                    }
                    Event::CData(ref data) => {
                        if let Some(index) = stack.last().copied()
                            && elements[index].word
                            && matches!(elements[index].local.as_str(), "t" | "delText")
                            && let Ok(text) = data.decode()
                        {
                            #[cfg(test)]
                            let previous = (
                                elements[index].snapshot_scalar.len(),
                                elements[index].snapshot_scalar.capacity(),
                            );
                            elements[index].snapshot_scalar.push_str(&text);
                            #[cfg(test)]
                            crate::revision::F404_MOVE_WORK.with(|state| {
                                let mut state = state.borrow_mut();
                                if let Some(work) = state.as_mut()
                                    && let Some(stage) =
                                        work.f392_phase.checked_sub(1).filter(|stage| *stage < 4)
                                {
                                    let w = &mut work.f392;
                                    crate::revision::f392_add(
                                        &mut w.tree_scalar_appended_bytes[stage],
                                        elements[index].snapshot_scalar.len() - previous.0,
                                        &mut w.invalid,
                                    );
                                    crate::revision::f392_add(
                                        &mut w.tree_owned_bytes[stage],
                                        elements[index].snapshot_scalar.len() - previous.0,
                                        &mut w.invalid,
                                    );
                                    crate::revision::f392_add(
                                        &mut w.tree_owned_capacity[stage],
                                        elements[index].snapshot_scalar.capacity() - previous.1,
                                        &mut w.invalid,
                                    );
                                }
                            });
                        }
                    }
                    Event::Eof => break,
                    _ => {}
                }

                #[cfg(test)]
                crate::revision::f392_observe!(w, stage, {
                    w.tree_stack_capacity[stage] =
                        w.tree_stack_capacity[stage].max(stack.capacity());
                    w.tree_stack_depth[stage] = w.tree_stack_depth[stage].max(stack.len());
                    w.tree_scopes_capacity[stage] =
                        w.tree_scopes_capacity[stage].max(scopes.capacity());
                });

                #[cfg(test)]
                crate::revision::f392_observe!(w, stage, {
                    if let Some(index) = stack.last().copied() {
                        w.tree_scalar_bytes[stage] =
                            w.tree_scalar_bytes[stage].max(elements[index].snapshot_scalar.len());
                        w.tree_scalar_capacity[stage] = w.tree_scalar_capacity[stage]
                            .max(elements[index].snapshot_scalar.capacity());
                    }
                });

                #[cfg(test)]
                crate::revision::f392_observe!(w, stage, {
                    w.tree_buffer_capacity[stage] =
                        w.tree_buffer_capacity[stage].max(buffer.capacity());
                });

                #[cfg(test)]
                crate::revision::f392_observe!(w, stage, {
                    w.scope_live_entries[stage] = w.scope_live_entries[stage]
                        .max(scopes.iter().map(|scope| scope.len()).sum::<usize>());
                    w.scope_live_string_capacity[stage] = w.scope_live_string_capacity[stage].max(
                        scopes
                            .iter()
                            .flat_map(|scope| scope.iter())
                            .map(|(k, v)| k.capacity() + v.capacity())
                            .sum::<usize>(),
                    );
                });
                buffer.clear();
            }

            Ok(())
        })();
        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            w.tree_buffer_capacity[stage] = w.tree_buffer_capacity[stage].max(buffer.capacity());
        });
        read_result?;

        if !stack.is_empty() {
            return Err(Error::Other("XML has unclosed elements".to_owned()));
        }
        let root = root.ok_or_else(|| Error::Other("XML has no root element".to_owned()))?;

        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            crate::revision::f392_add(&mut w.parse_ok[stage], 1, &mut w.invalid);
        });
        let mut tree = Self {
            source,
            elements,
            root,
            note_admission: None,
            drawing_debt,
            drawing_debt_allocation_failed,
            full_grid_groups: Vec::new(),
            full_grid_copy_rows: HashSet::new(),
            full_grid_snapshots: HashMap::new(),
        };
        tree.add_full_grid_revisions();
        tree.mask_unqualified_grid_cell_changes();
        Ok(tree)
    }

    /// Read a selected custody attribute in this tree's actual ancestor scope.
    pub(crate) fn word_attribute(&self, index: usize, wanted: &str) -> Result<Option<String>> {
        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            crate::revision::f392_add(&mut w.word_attribute_calls[stage], 1, &mut w.invalid);
        });

        let mut ancestors = Vec::new();
        let mut current = Some(index);
        while let Some(at) = current {
            ancestors.push(at);
            current = self.elements[at].parent;
        }
        let mut scope = NamespaceScope::new();

        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            crate::revision::f392_add(
                &mut w.word_attribute_ancestors[stage],
                ancestors.len(),
                &mut w.invalid,
            );
            w.word_attribute_capacity[stage] =
                w.word_attribute_capacity[stage].max(ancestors.capacity());
        });
        for at in ancestors.into_iter().rev() {
            #[cfg(test)]
            crate::revision::f392_observe!(w, stage, {
                crate::revision::f392_add(
                    &mut w.namespace_clone_entries[stage],
                    self.elements[at].namespace_declarations.len(),
                    &mut w.invalid,
                );
                crate::revision::f392_add(
                    &mut w.namespace_clone_bytes[stage],
                    self.elements[at]
                        .namespace_declarations
                        .iter()
                        .map(|(k, v)| k.len() + v.len())
                        .sum::<usize>(),
                    &mut w.invalid,
                );
            });
            scope.extend(self.elements[at].namespace_declarations.iter().cloned());

            #[cfg(test)]
            crate::revision::f392_observe!(w, stage, {
                w.namespace_map_capacity[stage] =
                    w.namespace_map_capacity[stage].max(scope.capacity());
            });
        }
        let element = &self.elements[index];
        let mut reader = Reader::from_reader(&self.source[element.start..element.open_end]);

        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            crate::revision::f392_add(&mut w.word_attribute_reads[stage], 1, &mut w.invalid);
        });
        let event = reader
            .read_event()
            .map_err(|error| Error::Other(error.to_string()));

        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            crate::revision::f392_add(
                &mut w.word_attribute_bytes[stage],
                reader.buffer_position() as usize,
                &mut w.invalid,
            );
        });
        let (Event::Start(start) | Event::Empty(start)) = event? else {
            return Err(Error::Other("note custody element has no start".into()));
        };
        for attribute in start.attributes() {
            #[cfg(test)]
            crate::revision::f392_observe!(w, stage, {
                crate::revision::f392_add(&mut w.word_attribute_visits[stage], 1, &mut w.invalid);
            });

            let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
            let key = std::str::from_utf8(attribute.key.as_ref())
                .map_err(|error| Error::Other(error.to_string()))?;
            let Some((prefix, local)) = key.split_once(':') else {
                continue;
            };
            if local == wanted && scope.get(prefix).map(String::as_str) == Some(WORD_NS) {
                let value = attribute
                    .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
                    .map_err(|error| Error::Other(error.to_string()))?
                    .into_owned();

                #[cfg(test)]
                crate::revision::F404_MOVE_WORK.with(|state| {
                    let mut state = state.borrow_mut();
                    if let Some(work) = state.as_mut()
                        && let Some(stage) =
                            work.f392_phase.checked_sub(1).filter(|stage| *stage < 4)
                    {
                        let w = &mut work.f392;
                        crate::revision::f392_add(
                            &mut w.metadata_copy_bytes[stage],
                            value.len(),
                            &mut w.invalid,
                        );
                    }
                });
                return Ok(Some(value));
            }
        }
        Ok(None)
    }

    fn direct_word_child(&self, index: usize, local: &str) -> Result<usize> {
        self.elements[index]
            .children
            .iter()
            .copied()
            .find(|child| self.elements[*child].word && self.elements[*child].local == local)
            .ok_or_else(|| Error::Other(format!("rendered properties have no direct Word {local}")))
    }

    pub(crate) fn source_scope(&self, index: usize) -> NamespaceDeclarations {
        let mut ancestors = Vec::new();
        let mut current = Some(index);
        while let Some(index) = current {
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.ancestor_visits += 1;
                }
            });
            ancestors.push(index);
            current = self.elements[index].parent;
        }
        ancestors
            .into_iter()
            .rev()
            .fold(Vec::new(), |scope, index| {
                merged_namespaces(&scope, &self.elements[index].namespace_declarations)
            })
    }

    /// Relocation preserves the source context, including prefixes used only
    /// in opaque values. A child-local declaration wins over inherited context.
    /// Identical source and destination bindings need no extra declaration.
    fn relocation_namespaces(
        &self,
        index: usize,
        destination: &[(String, String)],
    ) -> NamespaceDeclarations {
        let element = &self.elements[index];
        let source = element
            .parent
            .map(|parent| self.source_scope(parent))
            .unwrap_or_default();
        let mut changed = source
            .into_iter()
            .filter(|(prefix, value)| {
                prefix != "xml"
                    && !element
                        .namespace_declarations
                        .iter()
                        .any(|(name, _)| name == prefix)
                    && !(prefix.is_empty()
                        && value.is_empty()
                        && !destination.iter().any(|(name, _)| name.is_empty()))
                    && !destination
                        .iter()
                        .any(|(name, target)| name == prefix && target == value)
            })
            .collect::<Vec<_>>();
        if !self
            .source_scope(index)
            .iter()
            .any(|(prefix, _)| prefix.is_empty())
            && destination
                .iter()
                .any(|(prefix, value)| prefix.is_empty() && !value.is_empty())
        {
            changed.push((String::new(), String::new()));
        }
        changed.sort();
        changed
    }

    fn selected_run_property_state(
        &self,
        change: usize,
        prior: Option<usize>,
    ) -> Result<Option<RunPropertyState>> {
        let element = &self.elements[change];
        let scope = self.source_scope(change);
        let mut reader = Reader::from_reader(&self.source[element.start..element.open_end]);
        let event = reader.read_event().map_err(xml_error)?;
        let (Event::Start(start) | Event::Empty(start)) = event else {
            return Err(Error::Other("selected revision has no opening".into()));
        };
        let mut value = None;
        for attribute in start.attributes().with_checks(false) {
            let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
            let key = std::str::from_utf8(attribute.key.as_ref())
                .map_err(|error| Error::Other(error.to_string()))?;
            let Some((prefix, "state")) = key.split_once(':') else {
                continue;
            };
            if !scope.iter().any(|(name, uri)| {
                name == prefix && uri == "urn:rdocx:comparison:run-property-provenance:1"
            }) {
                continue;
            }
            if value.is_some() {
                return Err(Error::Other(
                    "selected run-property state is duplicated".into(),
                ));
            }
            let decoded = attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
                .map_err(xml_error)?;
            value = Some(match decoded.as_ref() {
                "prior-absent" => RunPropertyState::PriorAbsent,
                "current-absent" => RunPropertyState::CurrentAbsent,
                "current-self-closing" => RunPropertyState::CurrentSelfClosing,
                _ => {
                    return Err(Error::Other(
                        "selected run-property state is invalid".into(),
                    ));
                }
            });
        }
        let Some(value) = value else { return Ok(None) };
        let owner = element
            .parent
            .ok_or_else(|| Error::Other("run-property state has no owner".into()))?;
        let owner_element = &self.elements[owner];
        let parent = owner_element.parent.map(|parent| &self.elements[parent]);
        let (property, container) = match element.local.as_str() {
            "rPrChange" => ("rPr", "r"),
            "tblPrChange" if value == RunPropertyState::PriorAbsent => ("tblPr", "tbl"),
            _ => {
                return Err(Error::Other(
                    "selected run-property state has an invalid physical envelope".into(),
                ));
            }
        };
        if !element.word
            || !self.semantic_element(change)
            || !owner_element.word
            || owner_element.local != property
            || !parent.is_some_and(|parent| parent.word && parent.local == container)
            || owner_element
                .children
                .iter()
                .filter(|child| {
                    let child = &self.elements[**child];
                    child.word && child.local == element.local
                })
                .count()
                != 1
            || prior.is_none()
        {
            return Err(Error::Other(
                "selected run-property state has an invalid physical envelope".into(),
            ));
        }
        let prior = prior.expect("validated prior operand");
        if element.children.as_slice() != [prior]
            || !self.elements[prior].word
            || self.elements[prior].local != property
        {
            return Err(Error::Other(
                "selected run-property state has no unique prior".into(),
            ));
        }
        if value == RunPropertyState::PriorAbsent {
            let prior = &self.elements[prior];
            let mut reader = Reader::from_reader(&self.source[prior.start..prior.open_end]);
            let (Event::Start(start) | Event::Empty(start)) =
                reader.read_event().map_err(xml_error)?
            else {
                return Err(Error::Other("absent prior has no opening".into()));
            };
            for attribute in start.attributes() {
                let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
                let key = attribute.key.as_ref();
                if !crate::is_xmlns_attribute(key)
                    || attribute
                        .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
                        .map_err(xml_error)?
                        .as_ref()
                        != WORD_NS
                {
                    return Err(Error::Other("absent prior retains attributes".into()));
                }
            }
            if !prior.children.is_empty()
                || (!prior.empty
                    && !self.source[prior.open_end..prior.close_start]
                        .iter()
                        .all(u8::is_ascii_whitespace))
            {
                return Err(Error::Other("absent prior retains content".into()));
            }
        }
        Ok(Some(value))
    }

    fn render_self_closing_run_property_owner(
        &self,
        owner: usize,
        inner: &[u8],
        destination: &[(String, String)],
    ) -> Result<Vec<u8>> {
        if !inner.iter().all(u8::is_ascii_whitespace) {
            return Err(Error::Other(
                "self-closing run properties retain content".into(),
            ));
        }
        let element = &self.elements[owner];
        let declarations = self.relocation_namespaces(owner, destination);
        let mut opening = inject_namespace_declarations(
            &self.source[element.start..element.open_end],
            &element.namespace_declarations,
            &declarations,
        );
        if !element.empty {
            let end = opening.len() - 1;
            opening.splice(end..end, *b"/");
        }
        Ok(opening)
    }

    fn compute_subtree_activity(&self, state: &RenderState<'_>) -> Vec<bool> {
        let mut active = vec![false; self.elements.len()];
        for (idx, element) in self.elements.iter().enumerate() {
            if element.revision.is_some()
                || state.completed_move_ranges.contains(&idx)
                || state.retiring_simple_fields.contains(&idx)
                || state.paragraph_moves.contains_key(&idx)
            {
                active[idx] = true;
            }
        }
        for &leaf in &state.leaf_elements {
            if let Some(slot) = active.get_mut(leaf) {
                *slot = true;
            }
        }
        for idx in (0..self.elements.len()).rev() {
            if active[idx]
                && let Some(parent) = self.elements[idx].parent
            {
                active[parent] = true;
            }
        }
        active
    }

    fn render(
        &self,
        index: usize,
        state: &mut RenderState<'_>,
        convert_deleted_text: bool,
    ) -> Result<Vec<u8>> {
        self.render_with_namespaces(
            index,
            state,
            convert_deleted_text,
            &self.elements[index]
                .parent
                .map(|parent| self.source_scope(parent))
                .unwrap_or_default(),
        )
    }

    fn render_with_namespaces(
        &self,
        index: usize,
        state: &mut RenderState<'_>,
        convert_deleted_text: bool,
        destination: &[(String, String)],
    ) -> Result<Vec<u8>> {
        let element = &self.elements[index];
        let semantic = self.semantic_element(index);
        if state.completed_move_ranges.contains(&index) {
            return Ok(Vec::new());
        }
        if semantic && state.retiring_simple_fields.contains(&index) {
            self.validate_selected_descendants(index, state)?;
            return Ok(Vec::new());
        }
        if semantic
            && matches!(state.resolution, Resolution::Reject)
            && let Some(&(marker, prior)) = self.full_grid_snapshots.get(&index)
            && self.elements[marker]
                .revision
                .as_ref()
                .is_some_and(|metadata| state.scope.matches(metadata))
        {
            state.resolved.insert(marker);
            return self.render_with_namespaces(prior, state, false, destination);
        }
        if let Some(metadata) = &element.revision
            && semantic
            && state.scope.matches(metadata)
        {
            state.resolved.insert(index);
            return self.render_selected_revision(index, metadata.kind, state, destination);
        }

        if semantic && matches!(state.resolution, Resolution::Reject) {
            let changes = self.selected_property_changes(index, state)?;
            if let Some((_, prior)) = changes.first().copied() {
                for (selected, _) in &changes {
                    state.resolved.insert(*selected);
                    self.validate_selected_descendants(*selected, state)?;
                }

                if !state.discarded
                    && state.leaf_elements.iter().any(|leaf| {
                        self.elements[*leaf].start >= element.start
                            && self.elements[*leaf].end <= element.end
                    })
                {
                    return Err(Error::Other(
                        "comparison leaf transport does not admit property replacement".into(),
                    ));
                }
                return self.render_rejected_property_owner(
                    index,
                    prior,
                    &changes,
                    state,
                    destination,
                );
            }
        }

        let markers = if semantic {
            self.selected_owner_markers(index, state)
        } else {
            Vec::new()
        };
        if markers.iter().any(|marker| {
            let kind = self.elements[*marker]
                .revision
                .as_ref()
                .expect("selected marker is a revision")
                .kind;
            removes_content(state.resolution, kind)
        }) {
            if element.local == "numPr" {
                return self.render_rejected_numbering_owner(index, &markers, state, destination);
            }
            self.validate_selected_descendants(index, state)?;
            return Ok(Vec::new());
        }

        if semantic
            && element.word
            && element.local == "tr"
            && self.owned_cells_all_remove(index, state)
        {
            if !state.discarded {
                self.check_cell_cascade_custody(index, state)?;
            }
            self.validate_selected_descendants(index, state)?;
            return Ok(Vec::new());
        }

        self.render_ordinary(index, state, convert_deleted_text, destination)
    }

    fn render_selected_revision(
        &self,
        index: usize,
        kind: RevisionKind,
        state: &mut RenderState<'_>,
        destination: &[(String, String)],
    ) -> Result<Vec<u8>> {
        if self.elements[index].local == "tblGridChange" {
            return Ok(Vec::new());
        }
        if matches!(kind, RevisionKind::MoveFrom | RevisionKind::MoveTo)
            && !state.discarded
            && !state.qualified_move_revisions.contains(&index)
            && !state.malformed_move_stories.is_empty()
            && self
                .owning_story_root(index)
                .is_some_and(|story| state.malformed_move_stories.contains(&story))
        {
            return Err(Error::Other(
                "unmatched or malformed move range cannot be resolved".into(),
            ));
        }
        if is_property_change(kind) {
            let prior = self.prior_property(index, kind)?;
            if matches!(state.resolution, Resolution::Accept) {
                if let Some(value) = self.selected_run_property_state(index, Some(prior))?
                    && !state.discarded
                    && value != RunPropertyState::PriorAbsent
                {
                    state.accepted_run_property_states.insert(
                        self.elements[index]
                            .parent
                            .expect("validated property owner"),
                        value,
                    );
                }
                return Ok(Vec::new());
            }

            let output = self.render_with_namespaces(prior, state, false, destination)?;
            self.selected_run_property_state(index, Some(prior))?;
            return Ok(output);
        }

        if self.is_contextual_marker(index) {
            self.selected_run_property_state(index, None)?;
            return Ok(Vec::new());
        }

        if keeps_content(state.resolution, kind) {
            let output = self.render_inner_with_namespaces(
                index,
                state,
                matches!(state.resolution, Resolution::Reject)
                    && matches!(kind, RevisionKind::Deletion | RevisionKind::MoveFrom),
                destination,
            )?;
            self.selected_run_property_state(index, None)?;
            Ok(output)
        } else {
            self.validate_selected_descendants(index, state)?;
            self.selected_run_property_state(index, None)?;
            Ok(Vec::new())
        }
    }

    fn render_ordinary(
        &self,
        index: usize,
        state: &mut RenderState<'_>,
        convert_deleted_text: bool,
        destination: &[(String, String)],
    ) -> Result<Vec<u8>> {
        let leaf_mark = state.leaf_updates.len();
        let element = &self.elements[index];
        let declarations = self.relocation_namespaces(index, destination);
        if !convert_deleted_text
            && declarations.is_empty()
            && !state.has_cell_grid_edit(element)
            && !state.subtree_active.get(index).copied().unwrap_or(true)
        {
            return Ok(self.source[element.start..element.end].to_vec());
        }
        let current_scope = merged_namespaces(
            &merged_namespaces(destination, &declarations),
            &element.namespace_declarations,
        );
        // Rejected deleted text reads as text again, and a deleted field
        // instruction as an instruction, only in its admitted source role.
        let semantic = self.semantic_element(index);
        let restored_local = match element.local.as_str() {
            "delText" if semantic && convert_deleted_text && element.word => Some("t"),
            "delInstrText" if semantic && convert_deleted_text && element.word => Some("instrText"),
            _ => None,
        };
        if element.empty {
            let raw = &self.source[element.start..element.end];
            let raw =
                inject_namespace_declarations(raw, &element.namespace_declarations, &declarations);
            let output = match restored_local {
                Some(local) => rename_element(&raw, &element.name, local),
                None => raw,
            };
            if !state.discarded
                && let Some(leaf) = state
                    .leaf_elements
                    .iter()
                    .position(|selected| *selected == index)
            {
                state.leaf_ranges[leaf] = Some(0..output.len());
                state.leaf_updates.push(leaf);
            }
            return Ok(output);
        }

        let resolves_property_change = semantic
            && element.word
            && matches!(element.local.as_str(), "pPr" | "trPr" | "tcPr")
            && !self.selected_property_changes(index, state)?.is_empty();
        let removes_empty_property_shell = semantic
            && element.word
            && matches!(
                element.local.as_str(),
                "pPr" | "rPr" | "trPr" | "tcPr" | "numPr"
            )
            && (resolves_property_change
                || self.subtree_contains_selected_contextual_marker(index, state));
        let inner =
            self.render_inner_with_namespaces(index, state, convert_deleted_text, &current_scope)?;
        if let Some(value) = state.accepted_run_property_states.get(&index).copied() {
            match value {
                RunPropertyState::CurrentAbsent => {
                    let mut reader =
                        Reader::from_reader(&self.source[element.start..element.open_end]);
                    let Event::Start(start) = reader.read_event().map_err(xml_error)? else {
                        return Err(Error::Other(
                            "absent current properties have no opening".into(),
                        ));
                    };
                    for attribute in start.attributes() {
                        let attribute =
                            attribute.map_err(|error| Error::Other(error.to_string()))?;
                        let key = attribute.key.as_ref();
                        if !crate::is_xmlns_attribute(key)
                            || attribute
                                .decoded_and_normalized_value(
                                    XmlVersion::Implicit1_0,
                                    start.decoder(),
                                )
                                .map_err(xml_error)?
                                .as_ref()
                                != WORD_NS
                        {
                            return Err(Error::Other(
                                "absent current properties retain attributes".into(),
                            ));
                        }
                    }
                    if !inner.iter().all(u8::is_ascii_whitespace) {
                        return Err(Error::Other(
                            "absent current properties retain content".into(),
                        ));
                    }
                    return Ok(Vec::new());
                }
                RunPropertyState::CurrentSelfClosing => {
                    return self.render_self_closing_run_property_owner(index, &inner, destination);
                }
                RunPropertyState::PriorAbsent => unreachable!(),
            }
        }
        if semantic
            && element.word
            && element.local == "tbl"
            && self.owned_rows_all_remove(index, state)
        {
            if !state.discarded
                && self
                    .owned_structural_members(index, "tr")
                    .into_iter()
                    .any(|row| self.owned_cells_all_remove(row, state))
            {
                self.check_cell_cascade_custody(index, state)?;
                if let Some(body) = element.parent.map(|parent| &self.elements[parent])
                    && body.word
                    && body.local == "body"
                    && body.children.iter().all(|&child| {
                        let sibling = &self.elements[child];
                        child == index || sibling.word && sibling.local == "sectPr"
                    })
                {
                    // Word leaves an empty body paragraph when the only table retires.
                    let prefix = &body.name[..body.name.len() - body.local.len()];
                    return Ok(format!("<{prefix}p/>").into_bytes());
                }
            }
            return Ok(Vec::new());
        }
        if semantic
            && element.word
            && element.local == "hyperlink"
            && inner.iter().all(u8::is_ascii_whitespace)
            && self.owned_content_all_removes(index, state)
        {
            return Ok(Vec::new());
        }
        if removes_empty_property_shell
            && inner.iter().all(u8::is_ascii_whitespace)
            && !self.element_has_attributes(index)?
            && element.namespace_declarations.is_empty()
        {
            return Ok(Vec::new());
        }

        let mut output = Vec::with_capacity(element.end - element.start);
        let open = inject_namespace_declarations(
            &self.source[element.start..element.open_end],
            &element.namespace_declarations,
            &declarations,
        );
        if let Some(local) = restored_local {
            output.extend_from_slice(&rename_element(&open, &element.name, local));
        } else {
            output.extend_from_slice(&open);
        }
        state.shift_leaves(leaf_mark, output.len());
        output.extend_from_slice(&inner);
        let close = &self.source[element.close_start..element.end];
        if let Some(local) = restored_local {
            output.extend_from_slice(&rename_element(close, &element.name, local));
        } else {
            output.extend_from_slice(close);
        }
        if !state.discarded
            && let Some(leaf) = state
                .leaf_elements
                .iter()
                .position(|selected| *selected == index)
        {
            state.leaf_ranges[leaf] = Some(0..output.len());
            state.leaf_updates.push(leaf);
        }
        Ok(output)
    }

    /// Prove the same immediate-cell paragraph chain before any observed render.
    fn observed_cell_merge_chain(
        &self,
        parent: usize,
        child_slot: usize,
        state: &RenderState<'_>,
    ) -> Option<Vec<usize>> {
        if !matches!(state.resolution, Resolution::Accept)
            || !matches!(state.scope, RevisionScope::Ids(_))
            || state.discarded
        {
            return None;
        }
        let cell = self.elements.get(parent)?;
        if !cell.word || cell.local != "tc" || !cell.modeled || !self.semantic_element(parent) {
            return None;
        }
        for &index in &state.leaf_elements {
            let leaf = self.elements.get(index)?;
            let run = self.elements.get(leaf.parent?)?;
            if !leaf.word
                || !matches!(leaf.local.as_str(), "t" | "delText")
                || !leaf.children.is_empty()
                || !run.word
                || run.local != "r"
                || !run.modeled
                || !self.semantic_element(index)
            {
                return None;
            }
        }
        let mut chain = Vec::new();
        for &index in cell.children.get(child_slot..)? {
            let paragraph = self.elements.get(index)?;
            if paragraph.parent != Some(parent)
                || !paragraph.word
                || paragraph.local != "p"
                || !paragraph.modeled
                || !self.semantic_element(index)
            {
                return None;
            }
            if let Some(&previous) = chain.last() {
                let previous: &XmlElement = self.elements.get(previous)?;
                if !self
                    .source
                    .get(previous.end..paragraph.start)?
                    .iter()
                    .all(u8::is_ascii_whitespace)
                {
                    return None;
                }
            }
            let properties = paragraph
                .children
                .iter()
                .copied()
                .filter(|child| self.elements[*child].word && self.elements[*child].local == "pPr")
                .collect::<Vec<_>>();
            if properties.len() > 1
                || properties
                    .first()
                    .is_some_and(|property| paragraph.children.first() != Some(property))
            {
                return None;
            }
            let mut pending = vec![index];
            while let Some(current) = pending.pop() {
                let element = self.elements.get(current)?;
                if element.empty {
                    continue;
                }
                if element.word
                    && matches!(element.local.as_str(), "t" | "delText")
                    && element.children.is_empty()
                    && element.parent.is_some_and(|parent| {
                        self.elements[parent].word && self.elements[parent].local == "r"
                    })
                {
                    continue;
                }
                let mut cursor = element.open_end;
                for &child in &element.children {
                    let child_element = self.elements.get(child)?;
                    if !self
                        .source
                        .get(cursor..child_element.start)?
                        .iter()
                        .all(u8::is_ascii_whitespace)
                    {
                        return None;
                    }
                    cursor = child_element.end;
                    pending.push(child);
                }
                if !self
                    .source
                    .get(cursor..element.close_start)?
                    .iter()
                    .all(u8::is_ascii_whitespace)
                {
                    return None;
                }
            }
            chain.push(index);
            if !self.paragraph_mark_removes(index, state) {
                return (chain.len() > 1).then_some(chain);
            }
        }
        None
    }

    /// A terminal whole-paragraph replacement contributes no observed leaf.
    /// Retain preceding source observations without admitting an in-chain map.
    fn observed_terminal_pair_without_leaves(
        &self,
        parent: usize,
        child_slot: usize,
        state: &RenderState<'_>,
    ) -> Option<[usize; 2]> {
        if !matches!(state.resolution, Resolution::Accept)
            || !matches!(state.scope, RevisionScope::Ids(_))
            || state.discarded
        {
            return None;
        }
        let container = self.elements.get(parent)?;
        if !container.word || !container.modeled || !self.semantic_element(parent) {
            return None;
        }
        match container.local.as_str() {
            "body" => {}
            "sdtContent" => {
                let mut context = parent;
                loop {
                    let content = self.elements.get(context)?;
                    if !content.word
                        || content.local != "sdtContent"
                        || !content.modeled
                        || !self.semantic_element(context)
                    {
                        return None;
                    }
                    let control = self.elements.get(content.parent?)?;
                    if !control.word || control.local != "sdt" || !control.modeled {
                        return None;
                    }
                    let outer = control.parent?;
                    let owner = self.elements.get(outer)?;
                    if !owner.word || !owner.modeled || !self.semantic_element(outer) {
                        return None;
                    }
                    match owner.local.as_str() {
                        "body" | "tc" | "hdr" | "ftr" | "footnote" | "endnote" | "comment" => break,
                        "sdtContent" => context = outer,
                        _ => return None,
                    }
                }
            }
            _ => return None,
        }
        let first = *container.children.get(child_slot)?;
        let second = *container.children.get(child_slot.checked_add(1)?)?;
        let trailing = container.children.get(child_slot.checked_add(2)?..)?;
        if !trailing.is_empty()
            && !(container.local == "body"
                && trailing.len() == 1
                && self.elements[trailing[0]].word
                && self.elements[trailing[0]].local == "sectPr"
                && self.elements[trailing[0]].modeled)
        {
            return None;
        }
        for index in [first, second] {
            let paragraph = self.elements.get(index)?;
            if paragraph.parent != Some(parent)
                || !paragraph.word
                || paragraph.local != "p"
                || !paragraph.modeled
                || !self.semantic_element(index)
            {
                return None;
            }
            let properties = paragraph
                .children
                .iter()
                .copied()
                .filter(|child| self.elements[*child].word && self.elements[*child].local == "pPr")
                .collect::<Vec<_>>();
            if properties.len() > 1
                || properties
                    .first()
                    .is_some_and(|property| paragraph.children.first() != Some(property))
            {
                return None;
            }
            let mut pending = vec![index];
            while let Some(current) = pending.pop() {
                let element = self.elements.get(current)?;
                if !element.word {
                    return None;
                }
                if element.empty {
                    continue;
                }
                if matches!(element.local.as_str(), "t" | "delText")
                    && element.children.is_empty()
                    && element.parent.is_some_and(|parent| {
                        self.elements[parent].word && self.elements[parent].local == "r"
                    })
                {
                    continue;
                }
                let mut cursor = element.open_end;
                for &child in &element.children {
                    let next = self.elements.get(child)?;
                    if !self
                        .source
                        .get(cursor..next.start)?
                        .iter()
                        .all(u8::is_ascii_whitespace)
                    {
                        return None;
                    }
                    cursor = next.end;
                    pending.push(child);
                }
                if !self
                    .source
                    .get(cursor..element.close_start)?
                    .iter()
                    .all(u8::is_ascii_whitespace)
                {
                    return None;
                }
            }
        }
        let marks = self.paragraph_markers(first, state);
        if !marks.iter().any(|mark| {
            self.elements[*mark]
                .revision
                .as_ref()
                .is_some_and(|r| r.kind == RevisionKind::Insertion)
        }) || !marks.iter().any(|mark| {
            self.elements[*mark]
                .revision
                .as_ref()
                .is_some_and(|r| r.kind == RevisionKind::Deletion)
        }) || self.paragraph_mark_removes(second, state)
        {
            return None;
        }
        let left = self.elements.get(first)?;
        let right = self.elements.get(second)?;
        if !self
            .source
            .get(left.end..right.start)?
            .iter()
            .all(u8::is_ascii_whitespace)
        {
            return None;
        }
        let end = trailing
            .first()
            .map_or(container.close_start, |index| self.elements[*index].start);
        if !self
            .source
            .get(right.end..end)?
            .iter()
            .all(u8::is_ascii_whitespace)
        {
            return None;
        }
        if let Some(&section) = trailing.first()
            && !self
                .source
                .get(self.elements[section].end..container.close_start)?
                .iter()
                .all(u8::is_ascii_whitespace)
        {
            return None;
        }
        for &index in &state.leaf_elements {
            let leaf = self.elements.get(index)?;
            let run = self.elements.get(leaf.parent?)?;
            if !leaf.word
                || !matches!(leaf.local.as_str(), "t" | "delText")
                || !leaf.children.is_empty()
                || !run.word
                || run.local != "r"
                || !run.modeled
                || !self.semantic_element(index)
                || leaf.start < right.end && leaf.end > left.start
            {
                return None;
            }
        }
        Some([first, second])
    }

    /// A selected nonterminal whole-paragraph pair contributes no observed leaf.
    /// Both earlier and later observations stay with their actual source runs.
    fn observed_replacement_pair_without_leaves(
        &self,
        parent: usize,
        child_slot: usize,
        state: &RenderState<'_>,
    ) -> Option<[usize; 2]> {
        if !matches!(state.resolution, Resolution::Accept)
            || !matches!(state.scope, RevisionScope::Ids(_))
            || state.discarded
        {
            return None;
        }
        let container = self.elements.get(parent)?;
        if !container.word || !container.modeled || !self.semantic_element(parent) {
            return None;
        }
        match container.local.as_str() {
            "body" => {}
            "sdtContent" => {
                let mut context = parent;
                loop {
                    let content = self.elements.get(context)?;
                    if !content.word
                        || content.local != "sdtContent"
                        || !content.modeled
                        || !self.semantic_element(context)
                    {
                        return None;
                    }
                    let control = self.elements.get(content.parent?)?;
                    if !control.word || control.local != "sdt" || !control.modeled {
                        return None;
                    }
                    let outer = control.parent?;
                    let owner = self.elements.get(outer)?;
                    if !owner.word || !owner.modeled || !self.semantic_element(outer) {
                        return None;
                    }
                    match owner.local.as_str() {
                        "body" | "tc" | "hdr" | "ftr" | "footnote" | "endnote" | "comment" => break,
                        "sdtContent" => context = outer,
                        _ => return None,
                    }
                }
            }
            _ => return None,
        }
        let first = *container.children.get(child_slot)?;
        let second = *container.children.get(child_slot.checked_add(1)?)?;
        let trailing = container.children.get(child_slot.checked_add(2)?..)?;
        let next = *trailing.first()?;
        let following = self.elements.get(next)?;
        if following.parent != Some(parent)
            || !following.word
            || !following.modeled
            || !self.semantic_element(next)
            || !matches!(following.local.as_str(), "p" | "tbl" | "sdt")
        {
            return None;
        }
        for index in [first, second] {
            let paragraph = self.elements.get(index)?;
            if paragraph.parent != Some(parent)
                || !paragraph.word
                || paragraph.local != "p"
                || !paragraph.modeled
                || !self.semantic_element(index)
            {
                return None;
            }
            let properties = paragraph
                .children
                .iter()
                .copied()
                .filter(|child| self.elements[*child].word && self.elements[*child].local == "pPr")
                .collect::<Vec<_>>();
            if properties.len() > 1
                || properties
                    .first()
                    .is_some_and(|property| paragraph.children.first() != Some(property))
            {
                return None;
            }
            let mut pending = vec![index];
            while let Some(current) = pending.pop() {
                let element = self.elements.get(current)?;
                if !element.word {
                    return None;
                }
                if element.empty {
                    continue;
                }
                if matches!(element.local.as_str(), "t" | "delText")
                    && element.children.is_empty()
                    && element.parent.is_some_and(|parent| {
                        self.elements[parent].word && self.elements[parent].local == "r"
                    })
                {
                    continue;
                }
                let mut cursor = element.open_end;
                for &child in &element.children {
                    let next = self.elements.get(child)?;
                    if !self
                        .source
                        .get(cursor..next.start)?
                        .iter()
                        .all(u8::is_ascii_whitespace)
                    {
                        return None;
                    }
                    cursor = next.end;
                    pending.push(child);
                }
                if !self
                    .source
                    .get(cursor..element.close_start)?
                    .iter()
                    .all(u8::is_ascii_whitespace)
                {
                    return None;
                }
            }
        }
        let deleted = self.paragraph_markers(first, state).iter().any(|mark| {
            self.elements[*mark]
                .revision
                .as_ref()
                .is_some_and(|r| r.kind == RevisionKind::Deletion)
        });
        let inserted = self.paragraph_markers(second, state).iter().any(|mark| {
            self.elements[*mark]
                .revision
                .as_ref()
                .is_some_and(|r| r.kind == RevisionKind::Insertion)
        });
        if !deleted || !inserted || self.paragraph_mark_removes(second, state) {
            return None;
        }
        let left = self.elements.get(first)?;
        let right = self.elements.get(second)?;
        if !self
            .source
            .get(left.end..right.start)?
            .iter()
            .all(u8::is_ascii_whitespace)
        {
            return None;
        }
        let end = trailing
            .first()
            .map_or(container.close_start, |index| self.elements[*index].start);
        if !self
            .source
            .get(right.end..end)?
            .iter()
            .all(u8::is_ascii_whitespace)
        {
            return None;
        }
        for &index in &state.leaf_elements {
            let leaf = self.elements.get(index)?;
            let run = self.elements.get(leaf.parent?)?;
            if !leaf.word
                || !matches!(leaf.local.as_str(), "t" | "delText")
                || !leaf.children.is_empty()
                || !run.word
                || run.local != "r"
                || !run.modeled
                || !self.semantic_element(index)
                || leaf.start < right.end && leaf.end > left.start
            {
                return None;
            }
        }
        Some([first, second])
    }

    /// The existing merge renderer owns the map. Only a real, prepared v3
    /// removed move run can earn this extra admission seat, never a leaf alone.
    fn observed_move_drawing_merge(
        &self,
        parent: usize,
        slot: usize,
        state: &RenderState<'_>,
    ) -> Option<[usize; 2]> {
        if state.discarded || state.move_drawing_elements.is_empty() {
            return None;
        }
        let body = self.elements.get(parent)?;
        if !body.word
            || body.local != "body"
            || body.parent != Some(self.root)
            || !self.elements[self.root].word
            || self.elements[self.root].local != "document"
            || !self.semantic_element(parent)
        {
            return None;
        }
        let pair = [
            *body.children.get(slot)?,
            *body.children.get(slot.checked_add(1)?)?,
        ];
        for &index in &pair {
            let paragraph = self.elements.get(index)?;
            if !paragraph.word
                || paragraph.local != "p"
                || paragraph.parent != Some(parent)
                || !self.semantic_element(index)
            {
                return None;
            }
        }
        let first = &self.elements[pair[0]];
        let second = &self.elements[pair[1]];
        if !self.paragraph_mark_removes(pair[0], state)
            || self.paragraph_mark_removes(pair[1], state)
            || !self
                .source
                .get(first.end..second.start)?
                .iter()
                .all(u8::is_ascii_whitespace)
        {
            return None;
        }
        let markers = self.paragraph_markers(pair[0], state);
        let [mark] = markers.as_slice() else {
            return None;
        };
        let metadata = self.elements[*mark].revision.as_ref()?;
        if !matches!(metadata.kind, RevisionKind::MoveFrom | RevisionKind::MoveTo)
            || !removes_content(state.resolution, metadata.kind)
        {
            return None;
        }
        let mut actual_removed_owner = false;
        for &index in &state.leaf_elements {
            let run = self.elements.get(index)?;
            if run.end <= first.start || run.start >= second.end {
                continue;
            }
            // An ordinary scalar or a v1/v2 run anywhere in the merged pair
            // cannot borrow the move's authority. Outside owners stay outside.
            if !state.move_drawing_elements.contains(&index)
                || !run.word
                || run.local != "r"
                || !self.semantic_element(index)
                || run.start < first.start
                || run.end > second.end
            {
                return None;
            }
            let owner = self.elements.get(run.parent?)?;
            if owner.revision.as_ref() != Some(metadata)
                || !self.semantic_element(run.parent?)
                || !owner
                    .parent
                    .is_some_and(|paragraph| pair.contains(&paragraph))
            {
                return None;
            }
            actual_removed_owner = true;
        }
        actual_removed_owner.then_some(pair)
    }

    // This final fallback observes nothing inside the complete control.
    // Existing observer admissions stay first and keep their exact contracts.
    fn observed_exterior_control_chain(
        &self,
        parent: usize,
        child_slot: usize,
        state: &RenderState<'_>,
    ) -> Option<Vec<usize>> {
        if (!matches!(state.scope, RevisionScope::Ids(_)) && !state.complete_prepared_author)
            || state.discarded
            || state.leaf_elements.is_empty()
            || !state.move_drawing_elements.is_empty()
        {
            return None;
        }
        let owner = self.elements.get(parent)?;
        let control_index = owner.parent?;
        let control = self.elements.get(control_index)?;
        let body_index = control.parent?;
        let body = self.elements.get(body_index)?;
        let document = self.elements.get(body.parent?)?;
        if body.parent != Some(self.root)
            || !self.semantic_element(self.root)
            || !body.word
            || body.local != "body"
            || !body.modeled
            || !self.semantic_element(body_index)
            || !document.word
            || document.local != "document"
            || !document.modeled
            || !self.semantic_element(control_index)
        {
            return None;
        }
        if !owner.word
            || owner.local != "sdtContent"
            || !owner.modeled
            || !self.semantic_element(parent)
            || !control.word
            || control.local != "sdt"
            || !control.modeled
            || owner.start >= owner.end
            || owner.end > self.source.len()
        {
            return None;
        }
        self.observations_exterior_to_chain(state, owner.start..owner.end)?;
        let chain = self.observed_exterior_paragraph_chain(parent, child_slot, state)?;
        if matches!(state.resolution, Resolution::Reject) {
            // Reject is admitted only for the actual retained survivor property
            // replacement. Earlier pPr owners still use the original grammar.
            let survivor = self.elements.get(*chain.last()?)?;
            let properties = *survivor.children.first()?;
            let changes = self.selected_property_changes(properties, state).ok()?;
            if changes.len() != 1 {
                return None;
            }
        }
        Some(chain)
    }

    fn observed_exterior_root_body_chain(
        &self,
        parent: usize,
        child_slot: usize,
        state: &RenderState<'_>,
    ) -> Option<Vec<usize>> {
        if (!matches!(state.scope, RevisionScope::Ids(_)) && !state.complete_prepared_author)
            || state.discarded
            || state.leaf_elements.is_empty()
            || !state.move_drawing_elements.is_empty()
        {
            return None;
        }
        let body = self.elements.get(parent)?;
        let document = self.elements.get(self.root)?;
        if body.parent != Some(self.root)
            || !body.word
            || body.local != "body"
            || !body.modeled
            || !self.semantic_element(parent)
            || !document.word
            || document.local != "document"
            || !document.modeled
            || !self.semantic_element(self.root)
        {
            return None;
        }
        let chain = self.observed_exterior_paragraph_chain(parent, child_slot, state)?;
        let first = self.elements.get(*chain.first()?)?;
        let last = self.elements.get(*chain.last()?)?;
        // Check the FULL adjacent chain, not only its first paragraph.
        self.observations_exterior_to_chain(state, first.start..last.end)?;
        Some(chain)
    }

    fn observations_exterior_to_chain(
        &self,
        state: &RenderState<'_>,
        range: Range<usize>,
    ) -> Option<()> {
        if range.start >= range.end || range.end > self.source.len() {
            return None;
        }
        for &index in &state.leaf_elements {
            let observed = self.elements.get(index)?;
            let qualified = match observed.local.as_str() {
                "r" => observed.modeled,
                "t" | "delText" => {
                    observed.children.is_empty()
                        && observed
                            .parent
                            .and_then(|parent| self.elements.get(parent))
                            .is_some_and(|run| run.word && run.local == "r" && run.modeled)
                }
                _ => false,
            };
            if !observed.word
                || !qualified
                || !self.semantic_element(index)
                || observed.start >= observed.end
                || observed.end > self.source.len()
                || !(observed.end <= range.start || observed.start >= range.end)
            {
                return None;
            }
            let mut ancestor = Some(index);
            while let Some(index) = ancestor {
                let element = self.elements.get(index)?;
                if element.revision.as_ref().is_some_and(|revision| {
                    matches!(revision.kind, RevisionKind::MoveFrom | RevisionKind::MoveTo)
                }) {
                    return None;
                }
                ancestor = element.parent;
            }
        }
        Some(())
    }

    fn observed_exterior_paragraph_chain(
        &self,
        parent: usize,
        child_slot: usize,
        state: &RenderState<'_>,
    ) -> Option<Vec<usize>> {
        let owner = self.elements.get(parent)?;
        let root_body = owner.word && owner.local == "body" && owner.parent == Some(self.root);
        let reject_control = owner.word
            && owner.local == "sdtContent"
            && matches!(state.resolution, Resolution::Reject);
        let mut chain = Vec::new();
        for &index in owner.children.get(child_slot..)? {
            let paragraph = self.elements.get(index)?;
            if paragraph.parent != Some(parent)
                || !paragraph.word
                || paragraph.local != "p"
                || !paragraph.modeled
                || !self.semantic_element(index)
                || state.paragraph_moves.contains_key(&index)
            {
                return None;
            }
            if let Some(&previous) = chain.last() {
                let previous: &XmlElement = self.elements.get(previous)?;
                if !self
                    .source
                    .get(previous.end..paragraph.start)?
                    .iter()
                    .all(u8::is_ascii_whitespace)
                {
                    return None;
                }
            }
            let attributes = self.ordinary_note_attributes(index).ok().flatten()?;
            if attributes.iter().any(|(namespace, local, _)| {
                !(namespace == WORD_NS
                    && matches!(local.as_str(), "rsidR" | "rsidRDefault" | "rsidP")
                    || namespace == "http://schemas.microsoft.com/office/word/2010/wordml"
                        && matches!(local.as_str(), "paraId" | "textId"))
            }) {
                return None;
            }
            let properties = paragraph
                .children
                .iter()
                .copied()
                .filter(|child| self.elements[*child].word && self.elements[*child].local == "pPr")
                .collect::<Vec<_>>();
            if properties.len() != 1 || paragraph.children.first() != properties.first() {
                return None;
            }
            // The merge keeps the first paragraph's shell and discards every
            // later paragraph's shell and pPr. Admit only the actual finite
            // property grammar, with no opaque attributes or gaps.
            let retained = !self.paragraph_mark_removes(index, state);
            let retained_root_reject =
                root_body && retained && matches!(state.resolution, Resolution::Reject);
            let mut pending = vec![properties[0]];
            while let Some(property) = pending.pop() {
                let element = self.elements.get(property)?;
                if !element.word {
                    return None;
                }
                let allowed = match element.local.as_str() {
                    "pPr" if retained_root_reject => {
                        &["pStyle", "rPr", "keepNext", "pageBreakBefore", "numPr"][..]
                    }
                    "pPr" if root_body => &["pStyle", "rPr", "keepNext", "pageBreakBefore"][..],
                    "numPr" if retained_root_reject => &["ilvl", "numId"][..],
                    "ilvl" | "numId" if retained_root_reject => &[][..],
                    "pPr" if reject_control && retained => {
                        if element.parent.is_some_and(|parent| {
                            self.elements[parent].word && self.elements[parent].local == "pPrChange"
                        }) {
                            &["pStyle", "tabs"][..]
                        } else {
                            &["pStyle", "tabs", "rPr", "pPrChange"][..]
                        }
                    }
                    "pPr" => &["pStyle", "tabs", "rPr"][..],
                    "pPrChange" if reject_control && retained => &["pPr"][..],
                    "keepNext" | "pageBreakBefore" if root_body => &[][..],
                    "tabs" => &["tab"][..],
                    "rPr" => &["ins", "del"][..],
                    "pStyle" | "tab" | "ins" | "del" => &[][..],
                    _ => return None,
                };
                if element
                    .children
                    .iter()
                    .any(|child| !allowed.contains(&self.elements[*child].local.as_str()))
                {
                    return None;
                }
                if root_body {
                    let mut names = HashSet::new();
                    if element
                        .children
                        .iter()
                        .any(|child| !names.insert(self.elements[*child].local.as_str()))
                    {
                        return None;
                    }
                }
                if element.local == "numPr"
                    && (element.children.len() != 2
                        || self.elements[element.children[0]].local != "ilvl"
                        || self.elements[element.children[1]].local != "numId")
                {
                    return None;
                }
                if element.local == "pPrChange"
                    && (element.children.len() != 1
                        || !element.revision.as_ref().is_some_and(|revision| {
                            revision.kind == RevisionKind::ParagraphPropertyChange
                                && state.scope.matches(revision)
                        }))
                {
                    return None;
                }
                let attributes = self.ordinary_note_attributes(property).ok().flatten()?;
                if matches!(element.local.as_str(), "ilvl" | "numId")
                    && (attributes.len() != 1
                        || attributes[0].0 != WORD_NS
                        || attributes[0].1 != "val")
                {
                    return None;
                }
                if matches!(element.local.as_str(), "keepNext" | "pageBreakBefore")
                    && attributes.iter().any(|(_, _, value)| {
                        !matches!(value.as_str(), "0" | "1" | "true" | "false" | "on" | "off")
                    })
                {
                    return None;
                }
                if attributes.iter().any(|(namespace, local, _)| {
                    namespace != WORD_NS
                        || !match element.local.as_str() {
                            "keepNext" | "pageBreakBefore" if root_body => local == "val",
                            "ilvl" | "numId" if retained_root_reject => local == "val",
                            "pStyle" => local == "val",
                            "tab" => matches!(local.as_str(), "val" | "leader" | "pos"),
                            "ins" | "del" | "pPrChange" => {
                                matches!(local.as_str(), "id" | "author" | "date")
                            }
                            _ => false,
                        }
                }) {
                    return None;
                }
                if matches!(element.local.as_str(), "ins" | "del")
                    && !element
                        .revision
                        .as_ref()
                        .is_some_and(|revision| state.scope.matches(revision))
                {
                    return None;
                }
                let mut cursor = element.open_end;
                for &child in &element.children {
                    let child = self.elements.get(child)?;
                    if !self
                        .source
                        .get(cursor..child.start)?
                        .iter()
                        .all(u8::is_ascii_whitespace)
                    {
                        return None;
                    }
                    cursor = child.end;
                }
                if !element.empty
                    && !self
                        .source
                        .get(cursor..element.close_start)?
                        .iter()
                        .all(u8::is_ascii_whitespace)
                {
                    return None;
                }
                pending.extend(element.children.iter().copied());
            }
            let mut cursor = paragraph.open_end;
            for &child in &paragraph.children {
                let child = self.elements.get(child)?;
                if !self
                    .source
                    .get(cursor..child.start)?
                    .iter()
                    .all(u8::is_ascii_whitespace)
                {
                    return None;
                }
                cursor = child.end;
            }
            if !self
                .source
                .get(cursor..paragraph.close_start)?
                .iter()
                .all(u8::is_ascii_whitespace)
            {
                return None;
            }
            chain.push(index);
            if !self.paragraph_mark_removes(index, state) {
                return (chain.len() > 1).then_some(chain);
            }
        }
        None
    }

    // This observer exception reaches the existing ordinary before-table
    // validator with the original state. It does not prove content empty or
    // render anything here: validate_removed_paragraphs must decide that once.
    fn observed_paragraph_before_retained_table(
        &self,
        parent: usize,
        child_slot: usize,
        state: &RenderState<'_>,
    ) -> bool {
        if !matches!(state.resolution, Resolution::Reject)
            || (!matches!(state.scope, RevisionScope::Ids(_)) && !state.complete_prepared_author)
            || state.discarded
            || state.leaf_elements.is_empty()
            || !state.move_drawing_elements.is_empty()
        {
            return false;
        }
        let Some(body) = self.elements.get(parent) else {
            return false;
        };
        let Some(document) = self.elements.get(self.root) else {
            return false;
        };
        if body.parent != Some(self.root)
            || !body.word
            || body.local != "body"
            || !body.modeled
            || !self.semantic_element(parent)
            || !document.word
            || document.local != "document"
            || !document.modeled
            || !self.semantic_element(self.root)
        {
            return false;
        }
        let Some(&paragraph_index) = body.children.get(child_slot) else {
            return false;
        };
        let Some(&table_index) = body.children.get(child_slot + 1) else {
            return false;
        };
        let paragraph = &self.elements[paragraph_index];
        let table = &self.elements[table_index];
        if paragraph.parent != Some(parent)
            || !paragraph.word
            || paragraph.local != "p"
            || !paragraph.modeled
            || !self.semantic_element(paragraph_index)
            || !self.paragraph_mark_removes(paragraph_index, state)
            || state.paragraph_moves.contains_key(&paragraph_index)
            || table.parent != Some(parent)
            || !table.word
            || table.local != "tbl"
            || !table.modeled
            || !self.semantic_element(table_index)
            || !self
                .source
                .get(paragraph.end..table.start)
                .is_some_and(|gap| gap.iter().all(u8::is_ascii_whitespace))
            || self
                .observations_exterior_to_chain(state, paragraph.start..paragraph.end)
                .is_none()
        {
            return false;
        }
        let mut rows = Vec::new();
        for &child in &table.children {
            self.collect_owned_rows(child, &mut rows);
        }
        !rows.is_empty()
            && rows.iter().all(|&row| {
                let element = &self.elements[row];
                element.parent == Some(table_index)
                    && element.word
                    && element.local == "tr"
                    && element.modeled
                    && self.semantic_element(row)
                    && self.selected_owner_markers(row, state).is_empty()
            })
    }

    fn render_inner_with_namespaces(
        &self,
        index: usize,
        state: &mut RenderState<'_>,
        convert_deleted_text: bool,
        destination: &[(String, String)],
    ) -> Result<Vec<u8>> {
        let element = &self.elements[index];
        if element.word && element.local == "tr" && !state.discarded {
            let changes = self.selected_cell_grid_changes(index, state)?;
            state.cell_grid_changes.extend(changes);
        }
        let mut output = Vec::with_capacity(element.close_start.saturating_sub(element.open_end));
        let mut cursor = element.open_end;
        let mut child_index = 0;
        while child_index < element.children.len() {
            let child = element.children[child_index];
            let child_element = &self.elements[child];
            output.extend_from_slice(&self.source[cursor..child_element.start]);
            if !convert_deleted_text
                && !state.has_cell_grid_edit(child_element)
                && !state.subtree_active.get(child).copied().unwrap_or(true)
                && self.relocation_namespaces(child, destination).is_empty()
            {
                output.extend_from_slice(&self.source[child_element.start..child_element.end]);
                cursor = child_element.end;
                child_index += 1;
                continue;
            }
            if !state.discarded && state.paragraph_moves.contains_key(&child) {
                self.validate_selected_descendants(child, state)?;
                cursor = child_element.end;
                child_index += 1;
                continue;
            }
            if self.semantic_element(child)
                && child_element.word
                && child_element.local == "p"
                && !state.discarded
                && self.paragraph_mark_removes(child, state)
            {
                if !state.leaf_elements.is_empty()
                    && !self.observed_paragraph_before_retained_table(index, child_index, state)
                {
                    let paragraphs = self
                        .observed_cell_merge_chain(index, child_index, state)
                        .or_else(|| {
                            self.observed_terminal_pair_without_leaves(index, child_index, state)
                                .map(Vec::from)
                        })
                        .or_else(|| {
                            self.observed_replacement_pair_without_leaves(index, child_index, state)
                                .map(Vec::from)
                        })
                        .or_else(|| {
                            self.observed_move_drawing_merge(index, child_index, state)
                                .map(Vec::from)
                        })
                        .or_else(|| self.observed_exterior_control_chain(index, child_index, state))
                        .or_else(|| {
                            self.observed_exterior_root_body_chain(index, child_index, state)
                        })
                        .ok_or_else(|| {
                            Error::Other(
                                "comparison leaf transport does not admit paragraph merging".into(),
                            )
                        })?;
                    for pair in paragraphs.windows(2) {
                        output.extend_from_slice(
                            &self.source[self.elements[pair[0]].end..self.elements[pair[1]].start],
                        );
                    }
                    let mark = state.leaf_updates.len();
                    let rendered =
                        self.render_merged_paragraphs(&paragraphs, state, destination)?;
                    state.shift_observed_leaves(mark, output.len(), rendered.len())?;
                    output.extend_from_slice(&rendered);
                    cursor = self.elements[*paragraphs.last().expect("proved cell chain")].end;
                    child_index = child_index
                        .checked_add(paragraphs.len())
                        .ok_or_else(|| Error::Other("cell chain index overflow".into()))?;
                    continue;
                }
                let mut paragraphs = vec![child];
                // A table whose every row is removed is crossed, so the
                // paragraphs on either side of it merge. Rendering it resolves
                // its row markers and yields no bytes.
                let mut siblings = vec![child];
                let mut next_index = child_index + 1;
                // A table that stays leaves the paragraphs nothing to merge
                // into, so they go, which needs them to keep no content.
                let mut before_table = false;
                loop {
                    let next = element.children.get(next_index).copied().ok_or_else(|| {
                        Error::Other("cannot remove the final paragraph mark".to_owned())
                    })?;
                    let next_element = &self.elements[next];
                    if self.semantic_element(next)
                        && next_element.word
                        && next_element.local == "tbl"
                    {
                        if !self.owned_rows_all_remove(next, state) {
                            before_table = true;
                            break;
                        }
                        siblings.push(next);
                        next_index += 1;
                        continue;
                    }
                    if !self.semantic_element(next)
                        || !next_element.word
                        || next_element.local != "p"
                    {
                        return Err(Error::Other(
                            "paragraph mark removal requires an adjacent paragraph".to_owned(),
                        ));
                    }
                    siblings.push(next);
                    next_index += 1;
                    paragraphs.push(next);
                    if !self.paragraph_mark_removes(next, state) {
                        break;
                    }
                }
                for pair in siblings.windows(2) {
                    output.extend_from_slice(
                        &self.source[self.elements[pair[0]].end..self.elements[pair[1]].start],
                    );
                    if self.elements[pair[1]].local == "tbl" {
                        self.render(pair[1], state, false)?;
                    }
                }
                if before_table {
                    self.validate_removed_paragraphs(&paragraphs, state)?;
                } else {
                    output.extend_from_slice(&self.render_merged_paragraphs(
                        &paragraphs,
                        state,
                        destination,
                    )?);
                }
                cursor = self.elements[*siblings.last().expect("paragraph chain exists")].end;
                child_index = next_index;
                continue;
            }
            let leaf_mark = state.leaf_updates.len();
            let mut rendered =
                self.render_with_namespaces(child, state, convert_deleted_text, destination)?;
            if let Some((span, width)) = state.cell_grid_changes.remove(&child_element.start) {
                if state.leaf_updates.len() != leaf_mark {
                    return Err(Error::Other(
                        "comparison leaf transport does not admit cell-grid changes".into(),
                    ));
                }
                let scope = destination.iter().cloned().collect();
                rendered = resize_tracked_cell_grid(&rendered, &scope, span, width)?;
            }
            state.shift_leaves(leaf_mark, output.len());
            output.extend_from_slice(&rendered);
            cursor = child_element.end;
            child_index += 1;
        }
        output.extend_from_slice(&self.source[cursor..element.close_start]);
        Ok(output)
    }

    fn selected_property_changes(
        &self,
        index: usize,
        state: &RenderState<'_>,
    ) -> Result<Vec<(usize, usize)>> {
        let element = &self.elements[index];
        let (expected_kind, expected_local) = match element.local.as_str() {
            "rPr" => (RevisionKind::RunPropertyChange, "rPrChange"),
            "pPr" => (RevisionKind::ParagraphPropertyChange, "pPrChange"),
            "tblPr" => (RevisionKind::TablePropertyChange, "tblPrChange"),
            "trPr" => (RevisionKind::TablePropertyChange, "trPrChange"),
            "tcPr" => (RevisionKind::TablePropertyChange, "tcPrChange"),
            "sectPr" => (RevisionKind::SectionPropertyChange, "sectPrChange"),
            _ => return Ok(Vec::new()),
        };
        element
            .children
            .iter()
            .filter_map(|child| {
                let child_el = &self.elements[*child];
                let metadata = child_el.revision.as_ref()?;
                (child_el.word
                    && child_el.local == expected_local
                    && metadata.kind == expected_kind
                    && state.scope.matches(metadata))
                .then_some(*child)
            })
            .map(|change| {
                self.prior_property(change, expected_kind)
                    .map(|prior| (change, prior))
            })
            .collect()
    }

    fn render_rejected_property_owner(
        &self,
        owner: usize,
        prior: usize,
        selected: &[(usize, usize)],
        state: &mut RenderState<'_>,
        destination: &[(String, String)],
    ) -> Result<Vec<u8>> {
        let mut prior_xml = self.render_with_namespaces(prior, state, false, destination)?;
        let prior_scope = rendered_namespace_scope(&prior_xml, destination, None)?;
        if let Some(markers) =
            self.legacy_mark_markers(owner, prior, state, &prior_xml, destination)?
            && !markers.is_empty()
        {
            prior_xml = insert_first_children(&prior_xml, "rPr", &markers, destination)?;
        }
        let selected_changes = selected;
        let selected = selected_changes
            .iter()
            .map(|(change, _)| *change)
            .collect::<HashSet<_>>();
        let retained = self.render_retained_owner_children(
            owner,
            Some(prior),
            &selected,
            state,
            &prior_scope,
        )?;
        let mut property_state = None;
        for &(change, prior) in selected_changes {
            if let Some(value) = self.selected_run_property_state(change, Some(prior))? {
                property_state = Some(value);
            }
        }
        if property_state == Some(RunPropertyState::PriorAbsent) {
            let element = &self.elements[owner];
            let mut reader = Reader::from_reader(&self.source[element.start..element.open_end]);
            let Event::Start(start) = reader.read_event().map_err(xml_error)? else {
                return Err(Error::Other("absent prior owner has no opening".into()));
            };
            for attribute in start.attributes() {
                let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
                let key = attribute.key.as_ref();
                if !crate::is_xmlns_attribute(key)
                    || attribute
                        .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
                        .map_err(xml_error)?
                        .as_ref()
                        != WORD_NS
                {
                    return Err(Error::Other("absent prior owner retains attributes".into()));
                }
            }
            if !retained.is_empty() {
                return Err(Error::Other("absent prior owner retains content".into()));
            }
            // The shared residual knows the typed property's supported slots
            // and its protected child attributes. Keep exact child subtrees;
            // omit only the selected change and real outer ASCII separators.
            let mut current = self.source[element.start..element.open_end].to_vec();
            let mut cursor = element.open_end;
            for &child in &element.children {
                let child_element = &self.elements[child];
                let gap = &self.source[cursor..child_element.start];
                if !gap.iter().all(u8::is_ascii_whitespace) {
                    current.extend_from_slice(gap);
                }
                if child != selected_changes[0].0 {
                    current.extend_from_slice(&self.source[child_element.start..child_element.end]);
                }
                cursor = child_element.end;
            }
            let gap = &self.source[cursor..element.close_start];
            if !gap.iter().all(u8::is_ascii_whitespace) {
                current.extend_from_slice(gap);
            }
            current.extend_from_slice(&self.source[element.close_start..element.end]);
            let inherited = element
                .parent
                .map(|parent| self.source_scope(parent))
                .unwrap_or_default();
            if !rdocx_oxml::properties::protected_source_residual(&current, &inherited)?.is_empty()
            {
                return Err(Error::Other(
                    "absent prior owner retains protected source".into(),
                ));
            }
            return Ok(Vec::new());
        }
        let prior_element = &self.elements[prior];
        if prior_element.word
            && matches!(prior_element.local.as_str(), "pPr" | "trPr" | "tcPr")
            && retained.is_empty()
            && !self.element_has_attributes(prior)?
            && (prior_element.empty
                || self.source[prior_element.open_end..prior_element.close_start]
                    .iter()
                    .all(u8::is_ascii_whitespace))
        {
            return Ok(Vec::new());
        }
        if prior_element.word && prior_element.local == "rPr" && !retained.is_empty() {
            let tree = XmlTree::parse_in_scope(&prior_xml, &prior_scope.iter().cloned().collect())?;
            // Retained markers precede any still-unselected prior rPrChange.
            if let Ok(change) = tree.direct_word_child(tree.root, "rPrChange") {
                let at = tree.elements[change].start;
                let mut output = prior_xml[..at].to_vec();
                output.extend_from_slice(&retained);
                output.extend_from_slice(&prior_xml[at..]);
                return Ok(output);
            }
        }
        append_children_to_element(&prior_xml, &retained)
    }

    fn element_has_attributes(&self, index: usize) -> Result<bool> {
        let element = &self.elements[index];
        let mut reader = Reader::from_reader(&self.source[element.start..element.open_end]);
        let mut buffer = Vec::new();
        match reader.read_event_into(&mut buffer).map_err(xml_error)? {
            Event::Start(start) | Event::Empty(start) => Ok(start.attributes().next().is_some()),
            _ => Err(Error::Other(
                "property owner XML has no start element".to_owned(),
            )),
        }
    }

    fn render_rejected_numbering_owner(
        &self,
        owner: usize,
        selected: &[usize],
        state: &mut RenderState<'_>,
        destination: &[(String, String)],
    ) -> Result<Vec<u8>> {
        let selected_order = selected;
        let selected = selected.iter().copied().collect::<HashSet<_>>();
        for marker in &selected {
            state.resolved.insert(*marker);
            self.validate_selected_descendants(*marker, state)?;
        }
        let element = &self.elements[owner];
        let declarations = self.relocation_namespaces(owner, destination);
        let current_scope = merged_namespaces(
            &merged_namespaces(destination, &declarations),
            &element.namespace_declarations,
        );
        let retained =
            self.render_retained_owner_children(owner, None, &selected, state, &current_scope)?;
        for &marker in selected_order {
            self.selected_run_property_state(marker, None)?;
        }
        if retained.is_empty() {
            return Ok(Vec::new());
        }
        let mut output = inject_namespace_declarations(
            &self.source[element.start..element.open_end],
            &element.namespace_declarations,
            &declarations,
        );
        output.extend_from_slice(&retained);
        output.extend_from_slice(&self.source[element.close_start..element.end]);
        Ok(output)
    }

    /// The prior mark `w:rPr` of an older rdocx `w:pPrChange`, and the
    /// paragraph-mark markers of the current mark that the rejection leaves
    /// in place, which go first in the prior mark.
    ///
    /// Those redlines put the prior mark formatting in the prior properties,
    /// where it replaces the current mark formatting. A mark formatting change
    /// left in place has no owner then, so it is refused.
    fn legacy_mark_markers(
        &self,
        owner: usize,
        prior: usize,
        state: &mut RenderState<'_>,
        prior_xml: &[u8],
        destination: &[(String, String)],
    ) -> Result<Option<Vec<u8>>> {
        let mark = |properties: usize| {
            self.elements[properties]
                .children
                .iter()
                .copied()
                .find(|child| self.elements[*child].word && self.elements[*child].local == "rPr")
        };
        let owner_element = &self.elements[owner];
        if !owner_element.word || owner_element.local != "pPr" {
            return Ok(None);
        }
        let (Some(current), Some(_)) = (mark(owner), mark(prior)) else {
            return Ok(None);
        };
        let namespaces = rendered_namespace_scope(prior_xml, destination, Some("rPr"))?;
        let mut markers = Vec::new();
        for child in &self.elements[current].children {
            let rendered = self.render_with_namespaces(*child, state, false, &namespaces)?;
            match &self.elements[*child].revision {
                Some(metadata)
                    if matches!(
                        metadata.kind,
                        RevisionKind::Insertion
                            | RevisionKind::Deletion
                            | RevisionKind::MoveFrom
                            | RevisionKind::MoveTo
                    ) =>
                {
                    markers.extend_from_slice(&rendered);
                }
                Some(metadata)
                    if metadata.kind == RevisionKind::RunPropertyChange
                        && !state.scope.matches(metadata) =>
                {
                    return Err(Error::Other(
                        "rejecting a paragraph property change whose prior properties hold the \
                         mark formatting cannot keep a mark formatting change"
                            .to_owned(),
                    ));
                }
                _ => {}
            }
        }
        Ok(Some(markers))
    }

    fn prior_represents_current_opaque_children(
        &self,
        owner: usize,
        prior: usize,
        selected: &HashSet<usize>,
    ) -> bool {
        let element = &self.elements[owner];
        let previous = &self.elements[prior];
        if !element.word
            || element.local != "pPr"
            || !previous.word
            || previous.local != "pPr"
            || selected.len() != 1
        {
            return false;
        }
        let Some(&change) = selected.iter().next() else {
            return false;
        };
        let Some(change_element) = self.elements.get(change) else {
            return false;
        };
        if !change_element.word
            || change_element.local != "pPrChange"
            || change_element.parent != Some(owner)
            || change_element.children.as_slice() != [prior]
            || previous.parent != Some(change)
            || !change_element
                .revision
                .as_ref()
                .is_some_and(|metadata| metadata.kind == RevisionKind::ParagraphPropertyChange)
        {
            return false;
        }
        let plain_gaps = |index: usize| {
            let element = &self.elements[index];
            let mut cursor = element.open_end;
            for child in &element.children {
                let child = &self.elements[*child];
                if !self
                    .source
                    .get(cursor..child.start)
                    .is_some_and(|gap| gap.iter().all(u8::is_ascii_whitespace))
                {
                    return false;
                }
                cursor = child.end;
            }
            self.source
                .get(cursor..element.close_start)
                .is_some_and(|gap| gap.iter().all(u8::is_ascii_whitespace))
        };
        if !plain_gaps(owner) || !plain_gaps(prior) {
            return false;
        }
        let mut current = element
            .children
            .iter()
            .copied()
            .filter(|index| !self.elements[*index].word);
        let mut old = previous
            .children
            .iter()
            .copied()
            .filter(|index| !self.elements[*index].word);
        let mut nonempty = false;
        loop {
            match (current.next(), old.next()) {
                (Some(current), Some(old)) => {
                    let current_element = &self.elements[current];
                    let old_element = &self.elements[old];
                    if current_element.revision.is_some()
                        || old_element.revision.is_some()
                        || self.subtree_contains_revision(current)
                        || self.subtree_contains_revision(old)
                        || self.source[current_element.start..current_element.end]
                            != self.source[old_element.start..old_element.end]
                        || self.source_scope(current) != self.source_scope(old)
                    {
                        return false;
                    }
                    nonempty = true;
                }
                (None, None) => return nonempty,
                _ => return false,
            }
        }
    }

    /// Render the children of a property owner that its rejected prior value
    /// does not replace.
    ///
    /// A `w:pPrChange` holds only the prior base paragraph properties, so the
    /// paragraph mark `w:rPr` and the `w:sectPr` stay and resolve their own
    /// revisions. Older rdocx redlines put the prior mark formatting in the
    /// prior properties, and that `w:rPr` replaces the current one, see
    /// [`Self::legacy_mark_markers`].
    fn render_retained_owner_children(
        &self,
        owner: usize,
        prior: Option<usize>,
        selected: &HashSet<usize>,
        state: &mut RenderState<'_>,
        destination: &[(String, String)],
    ) -> Result<Vec<u8>> {
        let element = &self.elements[owner];
        // A complete prior rPr replaces run or paragraph-mark formatting,
        // including opaque children. Independently scoped revision markers
        // remain current children and resolve through the normal selection.
        let replaces_run_properties = prior.is_some() && element.word && element.local == "rPr";
        let prior_represents_opaque = prior.is_some_and(|prior| {
            self.prior_represents_current_opaque_children(owner, prior, selected)
        });
        let mut output = Vec::new();
        for child in &element.children {
            let child_element = &self.elements[*child];
            if replaces_run_properties
                && child_element.revision.is_none()
                && !retained_revision_local(&element.local, &child_element.local)
            {
                continue;
            }
            if let Some(prior) = prior
                && element.word
                && element.local == "pPr"
                && child_element.word
                && matches!(child_element.local.as_str(), "rPr" | "sectPr")
            {
                let replaced = child_element.local == "rPr"
                    && self.elements[prior].children.iter().any(|replacement| {
                        self.elements[*replacement].word
                            && self.elements[*replacement].local == "rPr"
                    });
                if !replaced {
                    output.extend_from_slice(&self.render_with_namespaces(
                        *child,
                        state,
                        false,
                        destination,
                    )?);
                }
                continue;
            }
            if !selected.contains(child)
                && (child_element.revision.is_some()
                    || !child_element.word
                    || retained_revision_local(&element.local, &child_element.local)
                    || self.subtree_contains_revision(*child))
            {
                // Keep the exact old fallible render and its state effects.
                // Only its successful copy can be redundant with the prior.
                let rendered = self.render_with_namespaces(*child, state, false, destination)?;
                if !prior_represents_opaque || child_element.word {
                    output.extend_from_slice(&rendered);
                }
            }
        }
        Ok(output)
    }

    fn subtree_contains_revision(&self, index: usize) -> bool {
        self.elements[index].children.iter().any(|child| {
            self.elements[*child].revision.is_some() || self.subtree_contains_revision(*child)
        })
    }

    fn subtree_contains_selected_contextual_marker(
        &self,
        index: usize,
        state: &RenderState<'_>,
    ) -> bool {
        self.elements[index].children.iter().any(|child| {
            self.elements[*child]
                .revision
                .as_ref()
                .is_some_and(|metadata| {
                    matches!(
                        metadata.kind,
                        RevisionKind::Insertion
                            | RevisionKind::Deletion
                            | RevisionKind::MoveFrom
                            | RevisionKind::MoveTo
                    ) && state.scope.matches(metadata)
                })
                || self.subtree_contains_selected_contextual_marker(*child, state)
        })
    }

    fn cell_removes(&self, cell: usize, state: &RenderState<'_>) -> bool {
        self.selected_owner_markers(cell, state)
            .iter()
            .any(|&marker| {
                self.elements[marker]
                    .revision
                    .as_ref()
                    .is_some_and(|revision| removes_content(state.resolution, revision.kind))
            })
    }

    fn owned_structural_members(&self, owner: usize, member: &str) -> Vec<usize> {
        let mut pending = self.elements[owner]
            .children
            .iter()
            .rev()
            .copied()
            .collect::<Vec<_>>();
        let mut members = Vec::new();
        while let Some(index) = pending.pop() {
            let element = &self.elements[index];
            if !element.modeled || !element.word {
                continue;
            }
            match element.local.as_str() {
                local if local == member => members.push(index),
                "sdt" => {
                    if let Ok(content) = self.direct_word_child(index, "sdtContent") {
                        pending.extend(self.elements[content].children.iter().rev().copied());
                    }
                }
                _ => {}
            }
        }
        members
    }

    fn owned_cells_all_remove(&self, row: usize, state: &RenderState<'_>) -> bool {
        let cells = self.owned_structural_members(row, "tc");
        !cells.is_empty() && cells.into_iter().all(|cell| self.cell_removes(cell, state))
    }

    fn selected_cell_grid_changes(
        &self,
        row: usize,
        state: &RenderState<'_>,
    ) -> Result<BTreeMap<usize, (u32, Option<u32>)>> {
        let cells = self.owned_structural_members(row, "tc");
        let removed = cells
            .iter()
            .map(|&cell| self.cell_removes(cell, state))
            .collect::<Vec<_>>();
        if !removed.iter().any(|removed| *removed) {
            return Ok(BTreeMap::new());
        }
        let word_number = |owner, property, local| -> Result<Option<u32>> {
            self.direct_word_child(owner, property)
                .ok()
                .map(|child| self.word_attribute(child, local))
                .transpose()?
                .flatten()
                .map(|value| {
                    value.parse().map_err(|_| {
                        Error::Other("tracked cell geometry is outside its integer range".into())
                    })
                })
                .transpose()
        };
        let mut geometry = Vec::with_capacity(cells.len());
        for (&cell, removed) in cells.iter().zip(removed) {
            let span = self
                .direct_word_child(cell, "tcPr")
                .ok()
                .map(|properties| word_number(properties, "gridSpan", "val"))
                .transpose()?
                .flatten()
                .unwrap_or(1);
            geometry.push((span, removed));
        }
        let projected = rdocx_oxml::table::project_tracked_cell_spans(&geometry)
            .ok_or_else(|| Error::Other("tracked cell grid spans cannot be projected".into()))?;
        let mut column = self
            .direct_word_child(row, "trPr")
            .ok()
            .map(|properties| word_number(properties, "gridBefore", "val"))
            .transpose()?
            .flatten()
            .unwrap_or(0) as usize;
        let mut parent = self.elements[row].parent;
        let grid = loop {
            let Some(index) = parent else { break None };
            let element = &self.elements[index];
            if element.word && element.local == "tbl" {
                break self.direct_word_child(index, "tblGrid").ok();
            }
            parent = element.parent;
        };
        let columns = if let Some(grid) = grid {
            self.elements[grid]
                .children
                .iter()
                .copied()
                .filter(|&child| {
                    self.elements[child].word && self.elements[child].local == "gridCol"
                })
                .map(|child| {
                    self.word_attribute(child, "w")?
                        .map(|value| {
                            value.parse::<u32>().map_err(|_| {
                                Error::Other(
                                    "tracked table grid width is outside its integer range".into(),
                                )
                            })
                        })
                        .transpose()
                        .map(|width| width.unwrap_or(0))
                })
                .collect::<Result<Vec<_>>>()?
        } else {
            Vec::new()
        };
        let mut changes = BTreeMap::new();
        for ((cell, (prior, _)), projected) in cells.into_iter().zip(geometry).zip(projected) {
            let Some(span) = projected else { continue };
            let end = column
                .checked_add(span as usize)
                .ok_or_else(|| Error::Other("tracked cell grid boundary overflow".into()))?;
            if prior != span {
                let width = columns
                    .get(column..end)
                    .filter(|widths| widths.iter().all(|width| *width != 0))
                    .and_then(|widths| {
                        widths
                            .iter()
                            .try_fold(0_u32, |sum, width| sum.checked_add(*width))
                    });
                changes.insert(self.elements[cell].start, (span, width));
            }
            column = end;
        }
        Ok(changes)
    }

    fn owned_rows_all_remove(&self, index: usize, state: &RenderState<'_>) -> bool {
        let row_marker_removes = |row| {
            self.selected_owner_markers(row, state)
                .iter()
                .any(|marker| {
                    self.elements[*marker]
                        .revision
                        .as_ref()
                        .is_some_and(|revision| removes_content(state.resolution, revision.kind))
                })
        };
        let admitted = self.owned_structural_members(index, "tr");
        if admitted
            .iter()
            .any(|&row| self.owned_cells_all_remove(row, state))
        {
            return admitted
                .into_iter()
                .all(|row| self.owned_cells_all_remove(row, state) || row_marker_removes(row));
        }
        let mut legacy = Vec::new();
        for child in &self.elements[index].children {
            self.collect_owned_rows(*child, &mut legacy);
        }
        !legacy.is_empty() && legacy.into_iter().all(row_marker_removes)
    }

    fn check_cell_cascade_custody(&self, root: usize, state: &RenderState<'_>) -> Result<()> {
        let opaque = || {
            Error::Other("tracked cell resolution cannot remove its last structural member while preserving an opaque sibling".into())
        };
        let mut pending = vec![(root, "", "tr")];
        while let Some((index, parent, member)) = pending.pop() {
            let owner = &self.elements[index];
            let explicit_row_removal = owner.local == "tr"
                && self
                    .selected_owner_markers(index, state)
                    .iter()
                    .any(|&mark| {
                        self.elements[mark]
                            .revision
                            .as_ref()
                            .is_some_and(|revision| {
                                removes_content(state.resolution, revision.kind)
                            })
                    });
            if explicit_row_removal || owner.local == "tc" && self.cell_removes(index, state) {
                // This physical payload has its own selected removal marker.
                continue;
            }
            if !self.cell_cascade_attributes_are_owned(index, parent)? {
                return Err(opaque());
            }
            let member = if owner.local == "tr" { "tc" } else { member };
            let mut cursor = owner.open_end;
            let mut singleton_slots = HashSet::new();
            for &child in &owner.children {
                let element = &self.elements[child];
                if !self.source[cursor..element.start]
                    .iter()
                    .all(u8::is_ascii_whitespace)
                    || !element.word
                    || !cell_cascade_allows_child(&owner.local, &element.local, member)
                {
                    return Err(opaque());
                }
                if let Some(slot) = cell_cascade_singleton_slot(&owner.local, &element.local)
                    && !singleton_slots.insert(slot)
                {
                    return Err(opaque());
                }
                pending.push((child, owner.local.as_str(), member));
                cursor = element.end;
            }
            if !self.source[cursor..owner.close_start]
                .iter()
                .all(u8::is_ascii_whitespace)
            {
                return Err(opaque());
            }
        }
        Ok(())
    }

    fn cell_cascade_attributes_are_owned(&self, index: usize, parent: &str) -> Result<bool> {
        let element = &self.elements[index];
        let scope = self.source_scope(index);
        let mut reader = Reader::from_reader(&self.source[element.start..element.open_end]);
        let (Event::Start(start) | Event::Empty(start)) = reader.read_event().map_err(xml_error)?
        else {
            return Ok(false);
        };
        for attribute in start.attributes() {
            let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
            let key = attribute.key.as_ref();
            if crate::is_xmlns_attribute(key) {
                continue;
            }
            let qualified =
                std::str::from_utf8(key).map_err(|error| Error::Other(error.to_string()))?;
            let Some((prefix, local)) = qualified.split_once(':') else {
                return Ok(false);
            };
            let namespace = scope
                .iter()
                .find(|(name, _)| name == prefix)
                .map(|(_, namespace)| namespace.as_str());
            let owned = match namespace {
                Some(WORD_NS) if element.local == "tr" => {
                    matches!(local, "rsidR" | "rsidRPr" | "rsidDel" | "rsidTr")
                }
                Some(WORD_NS) => {
                    let value = attribute
                        .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
                        .map_err(xml_error)?;
                    structural_shell_property_is_modeled(
                        parent.as_bytes(),
                        element.local.as_bytes(),
                        Some((local.as_bytes(), &value)),
                    )
                }
                Some("http://schemas.microsoft.com/office/word/2010/wordml") => {
                    element.local == "tr" && matches!(local, "paraId" | "textId")
                }
                _ => false,
            };
            if !owned {
                return Ok(false);
            }
        }
        Ok(true)
    }

    /// Whether the resolution removes every child of a hyperlink, each a
    /// revision wrapper, which would leave the hyperlink empty. Word reads a
    /// hyperlink as a field, and an empty one shows nothing.
    fn owned_content_all_removes(&self, index: usize, state: &RenderState<'_>) -> bool {
        let children = &self.elements[index].children;
        !children.is_empty()
            && children.iter().all(|child| {
                state.retiring_simple_fields.contains(child)
                    || self.elements[*child]
                        .revision
                        .as_ref()
                        .is_some_and(|metadata| {
                            state.scope.matches(metadata)
                                && removes_content(state.resolution, metadata.kind)
                        })
            })
    }

    fn collect_owned_rows(&self, index: usize, rows: &mut Vec<usize>) {
        let element = &self.elements[index];
        if element.word && element.local == "tbl" {
            return;
        }
        if element.word && element.local == "tr" {
            rows.push(index);
            return;
        }
        for child in &element.children {
            self.collect_owned_rows(*child, rows);
        }
    }

    fn prior_property(&self, change: usize, kind: RevisionKind) -> Result<usize> {
        let expected = match (kind, self.elements[change].local.as_str()) {
            (RevisionKind::RunPropertyChange, "rPrChange") => "rPr",
            (RevisionKind::ParagraphPropertyChange, "pPrChange") => "pPr",
            (RevisionKind::TablePropertyChange, "tblPrChange") => "tblPr",
            (RevisionKind::TablePropertyChange, "trPrChange") => "trPr",
            (RevisionKind::TablePropertyChange, "tcPrChange") => "tcPr",
            (RevisionKind::SectionPropertyChange, "sectPrChange") => "sectPr",
            _ => {
                return Err(Error::Other(
                    "selected revision is not a property change".to_owned(),
                ));
            }
        };
        let children = &self.elements[change].children;
        if children.len() != 1 {
            return Err(Error::Other(format!(
                "selected property revision requires exactly one prior w:{expected} value"
            )));
        }
        children
            .first()
            .copied()
            .filter(|prior| self.elements[*prior].word && self.elements[*prior].local == expected)
            .ok_or_else(|| {
                Error::Other(format!(
                    "selected property revision requires a prior w:{expected} value"
                ))
            })
    }

    fn selected_owner_markers(&self, index: usize, state: &RenderState<'_>) -> Vec<usize> {
        let owner = &self.elements[index];
        let property_local = match owner.local.as_str() {
            "r" => "rPr",
            "tr" => "trPr",
            "tc" => "tcPr",
            "numPr" => "numPr",
            _ => return Vec::new(),
        };
        let property = if owner.local == "numPr" {
            index
        } else {
            let Some(property) = owner.children.iter().find(|child| {
                self.elements[**child].word && self.elements[**child].local == property_local
            }) else {
                return Vec::new();
            };
            *property
        };
        self.elements[property]
            .children
            .iter()
            .filter_map(|child| {
                let metadata = self.elements[*child].revision.as_ref()?;
                (matches!(
                    metadata.kind,
                    RevisionKind::Insertion
                        | RevisionKind::Deletion
                        | RevisionKind::MoveFrom
                        | RevisionKind::MoveTo
                ) && state.scope.matches(metadata))
                .then_some(*child)
            })
            .collect()
    }

    fn is_contextual_marker(&self, index: usize) -> bool {
        self.elements[index].parent.is_some_and(|parent| {
            matches!(
                self.elements[parent].local.as_str(),
                "rPr" | "trPr" | "tcPr" | "numPr"
            )
        })
    }

    fn validate_selected_descendants(
        &self,
        index: usize,
        state: &mut RenderState<'_>,
    ) -> Result<()> {
        let discarded = std::mem::replace(&mut state.discarded, true);
        let validated = self.elements[index]
            .children
            .iter()
            .try_for_each(|child| self.render(*child, state, false).map(drop));
        state.discarded = discarded;
        validated
    }

    fn paragraph_mark_removes(&self, index: usize, state: &RenderState<'_>) -> bool {
        self.paragraph_markers(index, state).iter().any(|marker| {
            let kind = self.elements[*marker]
                .revision
                .as_ref()
                .expect("paragraph marker is a revision")
                .kind;
            removes_content(state.resolution, kind)
        })
    }

    fn paragraph_markers(&self, index: usize, state: &RenderState<'_>) -> Vec<usize> {
        let paragraph = &self.elements[index];
        let Some(properties) = paragraph
            .children
            .iter()
            .find(|child| self.elements[**child].word && self.elements[**child].local == "pPr")
        else {
            return Vec::new();
        };
        let Some(run_properties) = self.elements[*properties]
            .children
            .iter()
            .find(|child| self.elements[**child].word && self.elements[**child].local == "rPr")
        else {
            return Vec::new();
        };
        self.elements[*run_properties]
            .children
            .iter()
            .filter_map(|child| {
                let metadata = self.elements[*child].revision.as_ref()?;
                (matches!(
                    metadata.kind,
                    RevisionKind::Insertion
                        | RevisionKind::Deletion
                        | RevisionKind::MoveFrom
                        | RevisionKind::MoveTo
                ) && state.scope.matches(metadata))
                .then_some(*child)
            })
            .collect()
    }

    /// Resolve paragraphs whose marks are removed before a table that stays,
    /// and which go. Nothing of them but proofing marks may remain.
    fn validate_removed_paragraphs(
        &self,
        paragraphs: &[usize],
        state: &mut RenderState<'_>,
    ) -> Result<()> {
        for paragraph in paragraphs {
            let owner = &self.elements[*paragraph];
            let mut cursor = owner.open_end;
            for child in &owner.children {
                let element = &self.elements[*child];
                if !self.source[cursor..element.start]
                    .iter()
                    .all(u8::is_ascii_whitespace)
                {
                    return Err(Error::Other(
                        "paragraph mark removal before a table requires a paragraph with no content left".to_owned(),
                    ));
                }
                cursor = element.end;
            }
            if !self.source[cursor..owner.close_start]
                .iter()
                .all(u8::is_ascii_whitespace)
            {
                return Err(Error::Other(
                    "paragraph mark removal before a table requires a paragraph with no content left".to_owned(),
                ));
            }
            for child in &owner.children {
                let child_element = &self.elements[*child];
                if child_element.word && child_element.local == "pPr" {
                    self.validate_selected_descendants(*child, state)?;
                } else if !self.render(*child, state, false)?.is_empty()
                    && !(child_element.word && child_element.local == "proofErr")
                {
                    return Err(Error::Other(
                        "paragraph mark removal before a table requires a paragraph with no \
                         content left"
                            .to_owned(),
                    ));
                }
            }
        }
        Ok(())
    }

    fn render_merged_paragraphs(
        &self,
        paragraphs: &[usize],
        state: &mut RenderState<'_>,
        destination: &[(String, String)],
    ) -> Result<Vec<u8>> {
        let current = paragraphs[0];
        let next = *paragraphs.last().expect("paragraph chain exists");
        let current_element = &self.elements[current];
        let next_element = &self.elements[next];
        let declarations = self.relocation_namespaces(current, destination);
        let current_scope = merged_namespaces(
            &merged_namespaces(destination, &declarations),
            &current_element.namespace_declarations,
        );
        let mut output = inject_namespace_declarations(
            &self.source[current_element.start..current_element.open_end],
            &current_element.namespace_declarations,
            &declarations,
        );
        if !state.leaf_elements.is_empty() {
            if let Some(properties) = next_element
                .children
                .iter()
                .find(|child| self.elements[**child].word && self.elements[**child].local == "pPr")
            {
                let mark = state.leaf_updates.len();
                let rendered =
                    self.render_with_namespaces(*properties, state, false, &current_scope)?;
                state.shift_observed_leaves(mark, output.len(), rendered.len())?;
                output.extend_from_slice(&rendered);
            }
            for &paragraph in paragraphs {
                for &child in &self.elements[paragraph].children {
                    let child_element = &self.elements[child];
                    if child_element.word && child_element.local == "pPr" {
                        if paragraph != next {
                            self.validate_selected_descendants(child, state)?;
                        }
                    } else {
                        let mark = state.leaf_updates.len();
                        let rendered =
                            self.render_with_namespaces(child, state, false, &current_scope)?;
                        state.shift_observed_leaves(mark, output.len(), rendered.len())?;
                        output.extend_from_slice(&rendered);
                    }
                }
            }
            output
                .extend_from_slice(&self.source[current_element.close_start..current_element.end]);
            return Ok(output);
        }
        if let Some(properties) = next_element
            .children
            .iter()
            .find(|child| self.elements[**child].word && self.elements[**child].local == "pPr")
        {
            output.extend_from_slice(&self.render_with_namespaces(
                *properties,
                state,
                false,
                &current_scope,
            )?);
        }
        for paragraph in paragraphs {
            for child in &self.elements[*paragraph].children {
                let child_element = &self.elements[*child];
                if child_element.word && child_element.local == "pPr" {
                    if *paragraph != next {
                        self.validate_selected_descendants(*child, state)?;
                    }
                } else {
                    output.extend_from_slice(&self.render_with_namespaces(
                        *child,
                        state,
                        false,
                        &current_scope,
                    )?);
                }
            }
        }
        output.extend_from_slice(&self.source[current_element.close_start..current_element.end]);
        Ok(output)
    }
}

fn rendered_namespace_scope(
    xml: &[u8],
    destination: &[(String, String)],
    local: Option<&str>,
) -> Result<NamespaceDeclarations> {
    if xml.is_empty() {
        return Ok(destination.to_vec());
    }
    let tree = XmlTree::parse_in_scope(xml, &destination.iter().cloned().collect())?;
    let index = match local {
        Some(local) => tree.direct_word_child(tree.root, local)?,
        None => tree.root,
    };
    Ok(merged_namespaces(destination, &tree.source_scope(index)))
}

fn push_element(
    elements: &mut Vec<XmlElement>,
    stack: &[usize],
    start: &BytesStart<'_>,
    scope: &NamespaceScope,
    namespace_declarations: NamespaceDeclarations,
    offset: usize,
    end: usize,
    empty: bool,
) -> Result<usize> {
    let name = std::str::from_utf8(start.name().as_ref())
        .map_err(|error| Error::Other(error.to_string()))?
        .to_owned();
    let local = std::str::from_utf8(start.local_name().as_ref())
        .map_err(|error| Error::Other(error.to_string()))?
        .to_owned();

    #[cfg(test)]
    crate::revision::f392_observe!(w, stage, {
        crate::revision::f392_add(
            &mut w.tree_name_bytes[stage],
            name.len() + local.len(),
            &mut w.invalid,
        );
        crate::revision::f392_add(
            &mut w.tree_name_capacity[stage],
            name.capacity() + local.capacity(),
            &mut w.invalid,
        );
    });
    let word = element_namespace(&name, scope) == Some(WORD_NS);
    let parent = stack.last().copied();
    let mut modeled = (word && local == "txbxContent")
        || parent.map_or(
            word && matches!(
                local.as_str(),
                "document" | "hdr" | "ftr" | "comments" | "footnotes" | "endnotes"
            ),
            |parent| modeled_child(&elements[parent], word, &local),
        );
    if word && local == "fldSimple" {
        modeled = parent.is_some_and(|index| {
            let parent = &elements[index];
            parent.modeled
                && parent.word
                && match parent.local.as_str() {
                    "p" | "fldSimple" | "hyperlink" => true,
                    "sdtContent" => inline_field_control_owner(elements, index),
                    _ => false,
                }
        });
    }
    let revision = modeled
        .then(|| revision_metadata(start, &local, scope))
        .transpose()?
        .flatten();
    if modeled && is_revision_local(&local) && revision.is_none() {
        modeled = false;
    }
    let mut snapshot_field_marker = None;
    if word
        && local == "fldChar"
        && parent.is_some_and(|parent| elements[parent].word && elements[parent].local == "r")
    {
        for attribute in start.attributes() {
            #[cfg(test)]
            crate::revision::f392_observe!(w, stage, {
                crate::revision::f392_add(&mut w.tree_attribute_visits[stage], 1, &mut w.invalid);
            });

            let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
            let key = std::str::from_utf8(attribute.key.as_ref())
                .map_err(|error| Error::Other(error.to_string()))?;
            if let Some((prefix, "fldCharType")) = key.split_once(':')
                && scope.get(prefix).is_some_and(|uri| uri == WORD_NS)
            {
                if snapshot_field_marker.is_some() {
                    snapshot_field_marker = Some(String::new());
                    break;
                }
                snapshot_field_marker = match attribute
                    .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
                {
                    Ok(value) => Some(value.into_owned()),
                    Err(error) if parent.is_some_and(|parent| elements[parent].modeled) => {
                        return Err(xml_error(error));
                    }
                    // Read-only observations do not add resolver errors for an
                    // otherwise opaque run. Its existing admission stays intact.
                    Err(_) => None,
                };
            }
        }
    }
    let index = elements.len();
    elements.push(XmlElement {
        start: offset,
        open_end: end,
        close_start: end,
        end,
        name,
        local,
        word,
        modeled,
        empty,
        parent,
        children: Vec::new(),
        revision,
        namespace_declarations,
        field_marker: parent
            .filter(|parent| elements[*parent].modeled)
            .and(snapshot_field_marker.clone()),
        snapshot_field_marker,
        snapshot_scalar: String::new(),
    });
    if let Some(parent) = parent {
        #[cfg(test)]
        let previous_capacity = elements[parent].children.capacity();
        elements[parent].children.push(index);

        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            crate::revision::f392_add(
                &mut w.tree_children_reserved[stage],
                elements[parent].children.capacity() - previous_capacity,
                &mut w.invalid,
            );
        });

        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            w.tree_children_capacity[stage] =
                w.tree_children_capacity[stage].max(elements[parent].children.capacity());
        });

        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            crate::revision::f392_add(&mut w.tree_child_edges[stage], 1, &mut w.invalid);
        });
    }

    #[cfg(test)]
    crate::revision::f392_observe!(w, stage, {
        crate::revision::f392_add(&mut w.tree_nodes[stage], 1, &mut w.invalid);
        w.tree_elements_capacity[stage] = w.tree_elements_capacity[stage].max(elements.capacity());
        w.namespace_declaration_capacity[stage] = w.namespace_declaration_capacity[stage]
            .max(elements[index].namespace_declarations.capacity());
    });

    #[cfg(test)]
    crate::revision::f392_observe!(w, stage, {
        let element = &elements[index];
        let metadata_bytes = element.revision.as_ref().map_or(0, |m| {
            m.author.len() + m.timestamp.as_ref().map_or(0, String::len)
        });
        let metadata_capacity = element.revision.as_ref().map_or(0, |m| {
            m.author.capacity() + m.timestamp.as_ref().map_or(0, String::capacity)
        });
        let marker_bytes = element.field_marker.as_ref().map_or(0, String::len)
            + element
                .snapshot_field_marker
                .as_ref()
                .map_or(0, String::len);
        let marker_capacity = element.field_marker.as_ref().map_or(0, String::capacity)
            + element
                .snapshot_field_marker
                .as_ref()
                .map_or(0, String::capacity);
        crate::revision::f392_add(
            &mut w.tree_owned_bytes[stage],
            element.name.len() + element.local.len() + metadata_bytes + marker_bytes,
            &mut w.invalid,
        );
        crate::revision::f392_add(
            &mut w.tree_owned_capacity[stage],
            element.name.capacity()
                + element.local.capacity()
                + metadata_capacity
                + marker_capacity,
            &mut w.invalid,
        );
    });
    Ok(index)
}

fn element_scope(
    start: &BytesStart<'_>,
    inherited: &NamespaceScope,
) -> Result<(NamespaceScope, NamespaceDeclarations)> {
    let mut scope = inherited.clone();
    let mut declarations = Vec::new();
    #[cfg(test)]
    crate::revision::f392_observe!(w, stage, {
        w.namespace_working_map_entries[stage] =
            w.namespace_working_map_entries[stage].max(scope.len());
        w.namespace_working_map_strings[stage] = w.namespace_working_map_strings[stage].max(
            scope
                .iter()
                .map(|(key, value)| key.capacity() + value.capacity())
                .sum::<usize>(),
        );
    });

    #[cfg(test)]
    crate::revision::f392_observe!(w, stage, {
        crate::revision::f392_add(
            &mut w.namespace_clone_entries[stage],
            inherited.len(),
            &mut w.invalid,
        );
        crate::revision::f392_add(
            &mut w.namespace_clone_bytes[stage],
            inherited
                .iter()
                .map(|(k, v)| k.len() + v.len())
                .sum::<usize>(),
            &mut w.invalid,
        );
        w.namespace_map_capacity[stage] = w.namespace_map_capacity[stage].max(scope.capacity());
    });

    for attribute in start.attributes() {
        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            crate::revision::f392_add(&mut w.tree_attribute_visits[stage], 1, &mut w.invalid);
        });

        let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
        let key = std::str::from_utf8(attribute.key.as_ref())
            .map_err(|error| Error::Other(error.to_string()))?;
        if key == "xmlns" || key.starts_with("xmlns:") {
            let prefix = key.strip_prefix("xmlns:").unwrap_or("").to_owned();
            #[cfg(test)]
            crate::revision::f392_observe!(w, stage, {
                crate::revision::f392_add(
                    &mut w.namespace_new_owned_strings[stage],
                    1,
                    &mut w.invalid,
                );
                crate::revision::f392_add(
                    &mut w.metadata_copy_bytes[stage],
                    prefix.len(),
                    &mut w.invalid,
                );
                crate::revision::f392_add(
                    &mut w.namespace_owned_capacity[stage],
                    prefix.capacity(),
                    &mut w.invalid,
                );
            });

            let value = attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
                .map_err(xml_error)?
                .into_owned();

            #[cfg(test)]
            crate::revision::f392_observe!(w, stage, {
                crate::revision::f392_add(
                    &mut w.namespace_new_owned_strings[stage],
                    1,
                    &mut w.invalid,
                );
                crate::revision::f392_add(
                    &mut w.metadata_copy_bytes[stage],
                    value.len(),
                    &mut w.invalid,
                );
                crate::revision::f392_add(
                    &mut w.namespace_owned_capacity[stage],
                    value.capacity(),
                    &mut w.invalid,
                );
            });
            let map_prefix = prefix.clone();
            let map_value = value.clone();

            #[cfg(test)]
            crate::revision::f392_observe!(w, stage, {
                crate::revision::f392_add(
                    &mut w.namespace_declaration_clone_calls[stage],
                    2,
                    &mut w.invalid,
                );
                crate::revision::f392_add(
                    &mut w.namespace_declaration_clone_capacity[stage],
                    map_prefix.capacity() + map_value.capacity(),
                    &mut w.invalid,
                );
                crate::revision::f392_add(&mut w.namespace_clone_entries[stage], 1, &mut w.invalid);
                crate::revision::f392_add(
                    &mut w.namespace_clone_bytes[stage],
                    map_prefix.len() + map_value.len(),
                    &mut w.invalid,
                );
            });
            scope.insert(map_prefix, map_value);
            declarations.push((prefix, value));
            #[cfg(test)]
            crate::revision::f392_observe!(w, stage, {
                w.namespace_working_map_entries[stage] =
                    w.namespace_working_map_entries[stage].max(scope.len());
                w.namespace_working_declaration_entries[stage] =
                    w.namespace_working_declaration_entries[stage].max(declarations.len());
                w.namespace_working_map_strings[stage] = w.namespace_working_map_strings[stage]
                    .max(
                        scope
                            .iter()
                            .map(|(key, value)| key.capacity() + value.capacity())
                            .sum::<usize>(),
                    );
                w.namespace_working_declaration_strings[stage] =
                    w.namespace_working_declaration_strings[stage].max(
                        declarations
                            .iter()
                            .map(|(key, value)| key.capacity() + value.capacity())
                            .sum::<usize>(),
                    );
            });

            #[cfg(test)]
            crate::revision::f392_observe!(w, stage, {
                w.namespace_map_capacity[stage] =
                    w.namespace_map_capacity[stage].max(scope.capacity());
                w.namespace_declaration_capacity[stage] =
                    w.namespace_declaration_capacity[stage].max(declarations.capacity());
            });
        }
    }
    Ok((scope, declarations))
}

fn inline_field_control_owner(elements: &[XmlElement], mut index: usize) -> bool {
    loop {
        let element = &elements[index];
        if !element.modeled || !element.word {
            return false;
        }
        match element.local.as_str() {
            "p" | "fldSimple" | "hyperlink" => return true,
            "sdt" | "sdtContent" | "ins" | "del" | "moveFrom" | "moveTo" => {}
            _ => return false,
        }
        let Some(parent) = element.parent else {
            return false;
        };
        index = parent;
    }
}

// Controls only own members from the table or row whose content they wrap.
fn cell_cascade_allows_child(owner: &str, child: &str, member: &str) -> bool {
    match (owner, child) {
        ("tbl", "tblPr" | "tblGrid" | "tr" | "sdt")
        | ("tr", "trPr" | "tc" | "sdt")
        | ("sdt", "sdtPr" | "sdtContent") => true,
        ("sdtContent", _) => child == "sdt" || child == member,
        _ => structural_shell_property_is_modeled(owner.as_bytes(), child.as_bytes(), None),
    }
}

// These collections can contain repeated structural members. Property slots are
// single assignments, including alternate spellings for the same side or type.
fn cell_cascade_singleton_slot<'a>(owner: &str, child: &'a str) -> Option<&'a str> {
    match (owner, child) {
        ("tbl", "tr" | "sdt")
        | ("tr", "tc" | "sdt")
        | ("sdtContent", _)
        | ("tblGrid", "gridCol") => None,
        ("tblBorders" | "tblCellMar", "start") => Some("left"),
        ("tblBorders" | "tblCellMar", "end") => Some("right"),
        ("sdtPr", leaf) if !matches!(leaf, "alias" | "tag" | "id" | "dataBinding") => {
            Some("control type")
        }
        _ => Some(child),
    }
}

fn modeled_child(parent: &XmlElement, word: bool, local: &str) -> bool {
    if !parent.modeled || !word {
        return false;
    }
    match parent.local.as_str() {
        "document" => local == "body",
        "body" => matches!(local, "p" | "tbl" | "sdt" | "sectPr"),
        "hdr" | "ftr" | "comment" | "footnote" | "endnote" | "txbxContent" => {
            matches!(local, "p" | "tbl" | "sdt")
        }
        "comments" => local == "comment",
        "footnotes" => local == "footnote",
        "endnotes" => local == "endnote",
        "p" => matches!(
            local,
            "pPr" | "r" | "hyperlink" | "sdt" | "ins" | "del" | "moveFrom" | "moveTo"
        ),
        "hyperlink" => matches!(local, "r" | "ins" | "del" | "moveFrom" | "moveTo"),
        "fldSimple" => matches!(
            local,
            "r" | "fldSimple" | "hyperlink" | "sdt" | "ins" | "del" | "moveFrom" | "moveTo"
        ),
        "pPr" => matches!(local, "rPr" | "numPr" | "sectPr" | "pPrChange"),
        "r" => local == "rPr",
        "rPr" => matches!(local, "ins" | "del" | "moveFrom" | "moveTo" | "rPrChange"),
        "tbl" => matches!(local, "tblPr" | "tblGrid" | "tr" | "sdt"),
        "tblPr" => local == "tblPrChange",
        "tr" => matches!(local, "trPr" | "tc" | "sdt"),
        "trPr" => matches!(local, "ins" | "del" | "moveFrom" | "moveTo" | "trPrChange"),
        "tc" => matches!(local, "tcPr" | "p" | "tbl" | "sdt"),
        "tcPr" => matches!(local, "cellIns" | "cellDel" | "tcPrChange"),
        "sdt" => matches!(local, "sdtPr" | "sdtContent"),
        "sdtContent" => matches!(
            local,
            "p" | "tbl"
                | "tr"
                | "tc"
                | "r"
                | "sdt"
                | "ins"
                | "del"
                | "moveFrom"
                | "moveTo"
                | "rPrChange"
                | "pPrChange"
                | "tblPrChange"
                | "sectPrChange"
        ),
        "sectPr" => local == "sectPrChange",
        "numPr" => local == "ins",
        "ins" | "del" | "moveFrom" | "moveTo" => matches!(
            local,
            "r" | "hyperlink" | "ins" | "del" | "moveFrom" | "moveTo"
        ),
        "rPrChange" | "pPrChange" | "tblPrChange" | "trPrChange" | "tcPrChange"
        | "sectPrChange" => false,
        _ => false,
    }
}

fn merged_namespaces(
    inherited: &[(String, String)],
    local: &[(String, String)],
) -> Vec<(String, String)> {
    #[cfg(test)]
    F404_MOVE_WORK.with(|work| {
        if let Some(work) = work.borrow_mut().as_mut() {
            work.cloned_bindings += inherited.len();
            work.cloned_bytes += inherited
                .iter()
                .map(|(prefix, value)| prefix.len() + value.len())
                .sum::<usize>();
        }
    });
    let mut merged = inherited.to_vec();
    for (prefix, value) in local {
        if let Some((_, existing)) = merged.iter_mut().find(|(name, _)| {
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.prefix_comparisons += 1;
                }
            });
            name == prefix
        }) {
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.cloned_bytes += value.len();
                }
            });
            *existing = value.clone();
        } else {
            #[cfg(test)]
            F404_MOVE_WORK.with(|work| {
                if let Some(work) = work.borrow_mut().as_mut() {
                    work.cloned_bindings += 1;
                    work.cloned_bytes += prefix.len() + value.len();
                }
            });
            merged.push((prefix.clone(), value.clone()));
        }
    }
    merged
}

/// Insert children at the actual direct Word property owner, keeping its QName.
fn insert_first_children(
    xml: &[u8],
    local: &str,
    children: &[u8],
    destination: &[(String, String)],
) -> Result<Vec<u8>> {
    let tree = XmlTree::parse_in_scope(xml, &destination.iter().cloned().collect())?;
    let index = tree.direct_word_child(tree.root, local)?;
    let element = &tree.elements[index];
    let mut output = Vec::with_capacity(xml.len() + children.len() + element.name.len() + 3);
    if element.empty {
        output.extend_from_slice(&xml[..element.open_end - 2]);
        output.push(b'>');
        output.extend_from_slice(children);
        output.extend_from_slice(format!("</{}>", element.name).as_bytes());
    } else {
        output.extend_from_slice(&xml[..element.open_end]);
        output.extend_from_slice(children);
    }
    output.extend_from_slice(&xml[element.open_end..]);
    Ok(output)
}

/// Change only the qualified width and span of a surviving tracked cell.
pub(crate) fn resize_tracked_cell_grid(
    source: &[u8],
    scope: &HashMap<String, String>,
    span: u32,
    width: Option<u32>,
) -> Result<Vec<u8>> {
    let tree = XmlTree::parse_in_scope(source, scope)?;
    let cell = &tree.elements[tree.root];
    if !cell.word || cell.local != "tc" || span == 0 {
        return Err(Error::Other(
            "tracked cell resize needs a positive span and physical cell".into(),
        ));
    }
    let generated = |name: &str, attr: &str, value: u32, other: &str| {
        format!(r#"<w:{name} xmlns:w="{WORD_NS}" w:{attr}="{value}"{other}/>"#).into_bytes()
    };
    let mut payload = Vec::new();
    let Ok(props) = tree.direct_word_child(tree.root, "tcPr") else {
        if let Some(width) = width {
            payload.extend(generated("tcW", "w", width, r#" w:type="dxa""#));
        }
        if span > 1 {
            payload.extend(generated("gridSpan", "val", span, ""));
        }
        let mut output = source.to_vec();
        let properties = [
            format!(r#"<w:tcPr xmlns:w="{WORD_NS}">"#).as_bytes(),
            &payload,
            b"</w:tcPr>",
        ]
        .concat();
        output.splice(cell.open_end..cell.open_end, properties);
        return Ok(output);
    };
    let prop = &tree.elements[props];
    let width_node = tree.direct_word_child(props, "tcW").ok();
    let span_node = tree.direct_word_child(props, "gridSpan").ok();
    let property_start = tree
        .direct_word_child(props, "cnfStyle")
        .ok()
        .map_or(prop.open_end, |index| tree.elements[index].end);
    let mut edits = Vec::new();
    let mut add = Vec::new();
    if let Some(width) = width {
        if let Some(node) = width_node {
            let kind = tracked_grid_attribute(&tree, scope, node, "type")?;
            if kind.as_ref().is_some_and(|(_, value)| value == "dxa") {
                let (range, _) =
                    tracked_grid_attribute(&tree, scope, node, "w")?.ok_or_else(|| {
                        Error::Other("tracked cell width has no qualified value".into())
                    })?;
                edits.push((range, width.to_string().into_bytes()));
            }
        } else {
            add.extend(generated("tcW", "w", width, r#" w:type="dxa""#));
        }
    }
    if let Some(node) = span_node {
        if span == 1 {
            let node = &tree.elements[node];
            edits.push((node.start..node.end, Vec::new()));
        } else {
            let (range, _) = tracked_grid_attribute(&tree, scope, node, "val")?
                .ok_or_else(|| Error::Other("tracked cell span has no qualified value".into()))?;
            edits.push((range, span.to_string().into_bytes()));
        }
    } else if span > 1 {
        let new_span = generated("gridSpan", "val", span, "");
        if let Some(node) = width_node {
            let after = tree.elements[node].end;
            edits.push((after..after, new_span));
        } else {
            add.extend(new_span);
        }
    }
    let mut updated = source.to_vec();
    if prop.empty {
        let expanded = append_children_to_element(&source[prop.start..prop.end], &add)?;
        updated.splice(prop.start..prop.end, expanded);
    } else {
        if !add.is_empty() {
            edits.push((property_start..property_start, add));
        }
        edits.sort_by_key(|(span, _)| span.start);
        for (span, replacement) in edits.into_iter().rev() {
            updated.splice(span, replacement);
        }
    }
    Ok(updated)
}

fn tracked_grid_attribute(
    tree: &XmlTree<'_>,
    inherited: &HashMap<String, String>,
    node: usize,
    local: &str,
) -> Result<Option<(Range<usize>, String)>> {
    let element = &tree.elements[node];
    let raw = &tree.source[element.start..element.open_end];
    let mut scope = inherited.clone();
    scope.extend(tree.source_scope(node));
    let mut reader = Reader::from_reader(raw);
    let (Event::Start(start) | Event::Empty(start)) = reader.read_event().map_err(xml_error)?
    else {
        return Err(Error::Other(
            "tracked cell geometry has no start element".into(),
        ));
    };
    for attribute in start.attributes() {
        let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
        let key = std::str::from_utf8(attribute.key.as_ref())
            .map_err(|error| Error::Other(error.to_string()))?;
        if key.split_once(':').is_some_and(|(prefix, name)| {
            name == local
                && scope
                    .get(prefix)
                    .is_some_and(|namespace| namespace == WORD_NS)
        }) {
            let (start, end) =
                crate::document::story_attribute_value_span(raw, attribute.key.as_ref())
                    .ok_or_else(|| {
                        Error::Other("tracked cell geometry has no attribute value".into())
                    })?;
            let value = attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                .map_err(xml_error)?
                .into_owned();
            return Ok(Some((element.start + start..element.start + end, value)));
        }
    }
    Ok(None)
}

pub(crate) fn append_children_to_element(element_xml: &[u8], children: &[u8]) -> Result<Vec<u8>> {
    if children.is_empty() {
        return Ok(element_xml.to_vec());
    }

    let mut reader = Reader::from_reader(element_xml);
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let displacement = crate::document::story_xml_source_displacement(element_xml);
    loop {
        let before = displacement + reader.buffer_position() as usize;
        match reader.read_event_into(&mut buffer).map_err(xml_error)? {
            Event::Start(_) => {
                depth += 1;
            }
            Event::Empty(element) if depth == 0 => {
                let end = displacement + reader.buffer_position() as usize;
                let slash = element_xml[..end]
                    .iter()
                    .rposition(|byte| *byte == b'/')
                    .ok_or_else(|| {
                        Error::Other("empty XML element has no closing slash".to_owned())
                    })?;
                let name = element.name();
                let mut output = element_xml[..slash].to_vec();
                output.push(b'>');
                output.extend_from_slice(children);
                output.extend_from_slice(b"</");
                output.extend_from_slice(name.as_ref());
                output.push(b'>');
                output.extend_from_slice(&element_xml[end..]);
                return Ok(output);
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    let mut output = element_xml[..before].to_vec();
                    output.extend_from_slice(children);
                    output.extend_from_slice(&element_xml[before..]);
                    return Ok(output);
                }
            }
            Event::Eof => {
                return Err(Error::Other(
                    "property XML ended before its root element closed".to_owned(),
                ));
            }
            _ => {}
        }
        buffer.clear();
    }
}

fn retained_revision_local(owner: &str, child: &str) -> bool {
    match owner {
        "pPr" => child == "pPrChange",
        "rPr" => matches!(child, "rPrChange" | "ins" | "del"),
        "tblPr" => child == "tblPrChange",
        "trPr" => matches!(child, "trPrChange" | "ins" | "del" | "moveFrom" | "moveTo"),
        "tcPr" => matches!(child, "tcPrChange" | "cellIns" | "cellDel"),
        "sectPr" => child == "sectPrChange",
        "numPr" => child == "ins",
        _ => false,
    }
}

fn inject_namespace_declarations(
    open: &[u8],
    local: &[(String, String)],
    promoted: &[(String, String)],
) -> Vec<u8> {
    let missing = promoted
        .iter()
        .filter(|(prefix, _)| !local.iter().any(|(name, _)| name == prefix))
        .collect::<Vec<_>>();
    if missing.is_empty() {
        return open.to_vec();
    }

    let insertion = open
        .iter()
        .rposition(|byte| *byte == b'>')
        .map(|position| {
            if position > 0 && open[position - 1] == b'/' {
                position - 1
            } else {
                position
            }
        })
        .unwrap_or(open.len());
    let mut output = Vec::with_capacity(open.len() + missing.len() * 24);
    output.extend_from_slice(&open[..insertion]);
    for (prefix, value) in missing {
        if prefix.is_empty() {
            output.extend_from_slice(b" xmlns=\"");
        } else {
            output.extend_from_slice(b" xmlns:");
            output.extend_from_slice(prefix.as_bytes());
            output.extend_from_slice(b"=\"");
        }
        write_xml_attribute_value(&mut output, value);
        output.push(b'"');
    }
    output.extend_from_slice(&open[insertion..]);
    output
}

fn write_xml_attribute_value(output: &mut Vec<u8>, value: &str) {
    for byte in value.bytes() {
        match byte {
            b'&' => output.extend_from_slice(b"&amp;"),
            b'<' => output.extend_from_slice(b"&lt;"),
            b'"' => output.extend_from_slice(b"&quot;"),
            b'\r' => output.extend_from_slice(b"&#xD;"),
            b'\n' => output.extend_from_slice(b"&#xA;"),
            b'\t' => output.extend_from_slice(b"&#x9;"),
            _ => output.push(byte),
        }
    }
}

fn element_namespace<'a>(name: &str, scope: &'a NamespaceScope) -> Option<&'a str> {
    let prefix = name.split_once(':').map(|(prefix, _)| prefix).unwrap_or("");
    scope.get(prefix).map(String::as_str)
}

fn revision_metadata(
    start: &BytesStart<'_>,
    local: &str,
    scope: &NamespaceScope,
) -> Result<Option<RevisionMetadata>> {
    let kind = match local {
        "ins" | "cellIns" => RevisionKind::Insertion,
        "del" | "cellDel" => RevisionKind::Deletion,
        "moveFrom" => RevisionKind::MoveFrom,
        "moveTo" => RevisionKind::MoveTo,
        "rPrChange" => RevisionKind::RunPropertyChange,
        "pPrChange" => RevisionKind::ParagraphPropertyChange,
        "tblPrChange" | "trPrChange" | "tcPrChange" => RevisionKind::TablePropertyChange,
        "sectPrChange" => RevisionKind::SectionPropertyChange,
        _ => return Ok(None),
    };
    let mut id = None;
    let mut author = None;
    let mut timestamp = None;
    for attribute in start.attributes() {
        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            crate::revision::f392_add(&mut w.tree_attribute_visits[stage], 1, &mut w.invalid);
        });

        let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
        let key = std::str::from_utf8(attribute.key.as_ref())
            .map_err(|error| Error::Other(error.to_string()))?;
        let Some((prefix, local)) = key.split_once(':') else {
            continue;
        };
        if scope.get(prefix).map(String::as_str) != Some(WORD_NS) {
            continue;
        }
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
            .map_err(xml_error)?
            .into_owned();
        #[cfg(test)]
        crate::revision::f392_observe!(w, stage, {
            crate::revision::f392_add(
                &mut w.metadata_copy_bytes[stage],
                value.len(),
                &mut w.invalid,
            );
        });
        match local {
            "id" => id = value.parse().ok(),
            "author" => author = Some(value),
            "date" => timestamp = Some(value),
            _ => {}
        }
    }
    Ok(id.zip(author).map(|(id, author)| RevisionMetadata {
        kind,
        id,
        author,
        timestamp,
    }))
}

fn is_revision_local(local: &str) -> bool {
    matches!(
        local,
        "ins"
            | "del"
            | "moveFrom"
            | "moveTo"
            | "rPrChange"
            | "pPrChange"
            | "tblPrChange"
            | "trPrChange"
            | "tcPrChange"
            | "sectPrChange"
            | "cellIns"
            | "cellDel"
    )
}

fn is_property_change(kind: RevisionKind) -> bool {
    matches!(
        kind,
        RevisionKind::RunPropertyChange
            | RevisionKind::ParagraphPropertyChange
            | RevisionKind::TablePropertyChange
            | RevisionKind::SectionPropertyChange
    )
}

fn keeps_content(resolution: Resolution, kind: RevisionKind) -> bool {
    !removes_content(resolution, kind)
}

fn removes_content(resolution: Resolution, kind: RevisionKind) -> bool {
    match resolution {
        Resolution::Accept => matches!(kind, RevisionKind::Deletion | RevisionKind::MoveFrom),
        Resolution::Reject => matches!(kind, RevisionKind::Insertion | RevisionKind::MoveTo),
    }
}

fn rename_element(raw: &[u8], qualified_name: &str, local: &str) -> Vec<u8> {
    let replacement = qualified_name
        .split_once(':')
        .map(|(prefix, _)| format!("{prefix}:{local}"))
        .unwrap_or_else(|| local.to_owned());
    let mut output = raw.to_vec();
    if let Some(position) = raw
        .windows(qualified_name.len())
        .position(|window| window == qualified_name.as_bytes())
    {
        output.splice(
            position..position + qualified_name.len(),
            replacement.as_bytes().iter().copied(),
        );
    }
    output
}

fn xml_error(error: quick_xml::Error) -> Error {
    Error::Other(format!("revision XML transformation failed: {error}"))
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Instant {
    seconds: i64,
    fraction: String,
}

impl Instant {
    fn parse(value: &str) -> Result<Self> {
        parse_rfc3339(value)
            .ok_or_else(|| Error::Other(format!("invalid RFC 3339 revision timestamp: {value}")))
    }

    pub(crate) fn collaboration_utc_value(mut self) -> Result<(String, crate::FieldDateTime)> {
        let digits = self.fraction.len();
        // Keep whole seconds, milliseconds and microseconds readable by the
        // established core property date readers. Retain finer precision.
        let width = match digits {
            1..=3 => 3,
            4..=6 => 6,
            _ => digits,
        };
        self.fraction
            .extend(std::iter::repeat_n('0', width - digits));
        self.utc_xml_value()
    }

    pub(crate) fn utc_xml_value(&self) -> Result<(String, crate::FieldDateTime)> {
        // Invert days_from_civil on the UTC day, independent of the local offset.
        let days = self.seconds.div_euclid(86_400) + 719_468;
        let era = days.div_euclid(146_097);
        let day_of_era = days.rem_euclid(146_097);
        let year_of_era =
            (day_of_era - day_of_era / 1460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
        let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
        let month_from_march = (5 * day_of_year + 2) / 153;
        let day = day_of_year - (153 * month_from_march + 2) / 5 + 1;
        let month = (month_from_march + 2) % 12 + 1;
        let year = year_of_era + 400 * era + i64::from(month <= 2);
        if !(1..=9999).contains(&year) {
            return Err(Error::Other(
                "comment UTC date falls outside the Word date range".into(),
            ));
        }
        let clock = self.seconds.rem_euclid(86_400);
        let hour = clock / 3600;
        let minute = clock / 60 % 60;
        let second = clock % 60;
        let mut utc = format!("{year:04}-{month:02}-{day:02}T{hour:02}:{minute:02}:{second:02}");
        if !self.fraction.is_empty() {
            utc.push('.');
            utc.push_str(&self.fraction);
        }
        utc.push('Z');
        let civil = crate::FieldDateTime {
            year: year as i32,
            month: month as u8,
            day: day as u8,
            hour: hour as u8,
            minute: minute as u8,
            second: second as u8,
        };
        Ok((utc, civil))
    }
}

pub(crate) fn parse_rfc3339(value: &str) -> Option<Instant> {
    let separator = value
        .as_bytes()
        .iter()
        .position(|byte| matches!(byte, b'T' | b't'))?;
    if value.as_bytes()[separator + 1..]
        .iter()
        .any(|byte| matches!(byte, b'T' | b't'))
    {
        return None;
    }
    let date = &value[..separator];
    let time_and_zone = &value[separator + 1..];
    let date = date.as_bytes();
    if date.len() != 10
        || date[4] != b'-'
        || date[7] != b'-'
        || !date[..4].iter().all(u8::is_ascii_digit)
        || !date[5..7].iter().all(u8::is_ascii_digit)
        || !date[8..].iter().all(u8::is_ascii_digit)
    {
        return None;
    }
    let year: i64 = std::str::from_utf8(&date[..4]).ok()?.parse().ok()?;
    let month: u32 = std::str::from_utf8(&date[5..7]).ok()?.parse().ok()?;
    let day: u32 = std::str::from_utf8(&date[8..]).ok()?.parse().ok()?;
    if !(1..=12).contains(&month) || day == 0 || day > days_in_month(year, month) {
        return None;
    }

    let (time, offset_seconds) = if let Some(time) = time_and_zone
        .strip_suffix('Z')
        .or_else(|| time_and_zone.strip_suffix('z'))
    {
        (time, 0i64)
    } else {
        if time_and_zone.len() < 6 {
            return None;
        }
        let position = time_and_zone.len() - 6;
        let sign = if time_and_zone.as_bytes()[position] == b'+' {
            1i64
        } else if time_and_zone.as_bytes()[position] == b'-' {
            -1i64
        } else {
            return None;
        };
        let offset = &time_and_zone[position + 1..];
        if offset.len() != 5
            || offset.as_bytes()[2] != b':'
            || !offset[..2].bytes().all(|byte| byte.is_ascii_digit())
            || !offset[3..].bytes().all(|byte| byte.is_ascii_digit())
        {
            return None;
        }
        let (hours, minutes) = offset.split_once(':')?;
        let hours: i64 = hours.parse().ok()?;
        let minutes: i64 = minutes.parse().ok()?;
        if hours > 23 || minutes > 59 {
            return None;
        }
        (
            &time_and_zone[..position],
            sign * (hours * 3600 + minutes * 60),
        )
    };

    let (clock, fraction) = time
        .split_once('.')
        .map_or((time, ""), |(clock, fraction)| (clock, fraction));
    let clock = clock.as_bytes();
    if clock.len() != 8
        || clock[2] != b':'
        || clock[5] != b':'
        || !clock[..2].iter().all(u8::is_ascii_digit)
        || !clock[3..5].iter().all(u8::is_ascii_digit)
        || !clock[6..].iter().all(u8::is_ascii_digit)
        || (time.contains('.')
            && (fraction.is_empty() || !fraction.bytes().all(|byte| byte.is_ascii_digit())))
    {
        return None;
    }
    let hour: i64 = std::str::from_utf8(&clock[..2]).ok()?.parse().ok()?;
    let minute: i64 = std::str::from_utf8(&clock[3..5]).ok()?.parse().ok()?;
    let second: i64 = std::str::from_utf8(&clock[6..]).ok()?.parse().ok()?;
    if hour > 23 || minute > 59 || second > 59 {
        return None;
    }
    let days = days_from_civil(year, month, day);
    let seconds = days
        .checked_mul(86_400)?
        .checked_add(hour.checked_mul(3600)?)?
        .checked_add(minute.checked_mul(60)?)?
        .checked_add(second)?
        .checked_sub(offset_seconds)?;
    Some(Instant {
        seconds,
        fraction: fraction.trim_end_matches('0').to_owned(),
    })
}

impl Ord for Instant {
    fn cmp(&self, other: &Self) -> std::cmp::Ordering {
        self.seconds.cmp(&other.seconds).then_with(|| {
            let length = self.fraction.len().max(other.fraction.len());
            (0..length)
                .map(|index| {
                    self.fraction
                        .as_bytes()
                        .get(index)
                        .copied()
                        .unwrap_or(b'0')
                        .cmp(
                            &other
                                .fraction
                                .as_bytes()
                                .get(index)
                                .copied()
                                .unwrap_or(b'0'),
                        )
                })
                .find(|ordering| !ordering.is_eq())
                .unwrap_or(std::cmp::Ordering::Equal)
        })
    }
}

impl PartialOrd for Instant {
    fn partial_cmp(&self, other: &Self) -> Option<std::cmp::Ordering> {
        Some(self.cmp(other))
    }
}

fn days_in_month(year: i64, month: u32) -> u32 {
    match month {
        2 if year % 4 == 0 && (year % 100 != 0 || year % 400 == 0) => 29,
        2 => 28,
        4 | 6 | 9 | 11 => 30,
        _ => 31,
    }
}

fn days_from_civil(year: i64, month: u32, day: u32) -> i64 {
    let year = year - i64::from(month <= 2);
    let era = if year >= 0 { year } else { year - 399 } / 400;
    let year_of_era = year - era * 400;
    let month = i64::from(month);
    let day_of_year = (153 * (month + if month > 2 { -3 } else { 9 }) + 2) / 5 + i64::from(day) - 1;
    let day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    era * 146_097 + day_of_era - 719_468
}

#[cfg(test)]
#[test]
fn carried_simple_fields_preserve_schema_and_selected_source_custody() {
    let document = |body: &str| {
        format!("<w:document xmlns:w=\"{WORD_NS}\"><w:body>{body}</w:body></w:document>")
    };
    let fixture = |kind: &str, plain: &str| {
        let text = if kind == "del" { "delText" } else { "t" };
        document(&format!(
            r#"<w:p><w:{kind} w:id="10" w:author="New"><w:r><w:fldChar w:fldCharType="begin"/><w:instrText>TOC</w:instrText><w:fldChar w:fldCharType="separate"/></w:r></w:{kind}><w:fldSimple w:instr="PAGEREF target" w:dirty="off" xmlns:x="urn:producer" x:note="kept"><w:fldData>QUJD</w:fldData><w:{kind} w:id="11" w:author="New"><w:r><w:{text}>1</w:{text}></w:r></w:{kind}></w:fldSimple>{plain}<w:{kind} w:id="12" w:author="New"><w:r><w:fldChar w:fldCharType="end"/></w:r></w:{kind}></w:p>"#
        ))
    };
    for (kind, action) in [("del", Resolution::Accept), ("ins", Resolution::Reject)] {
        let source = fixture(kind, "");
        for id in [10, 12] {
            let error =
                resolve_story_xml(source.as_bytes(), action, RevisionScope::Id(id)).unwrap_err();
            assert!(
                error.to_string().contains("break complete field carriage"),
                "{error}"
            );
        }
        let boundary = HashSet::from([10, 12]);
        assert!(
            resolve_story_xml(source.as_bytes(), action, RevisionScope::Ids(&boundary)).is_err()
        );
        let (cache_only, count) =
            resolve_story_xml(source.as_bytes(), action, RevisionScope::Id(11)).unwrap();
        assert_eq!(count, 1);
        let cache_only = std::str::from_utf8(&cache_only).unwrap();
        assert!(cache_only.contains("fldSimple"));
        assert!(cache_only.contains("PAGEREF target"));
        assert!(cache_only.contains("x:note=\"kept\""));
        assert!(cache_only.contains("QUJD"));
        assert!(!cache_only.contains(">1<"));
        let (removed, count) =
            resolve_story_xml(source.as_bytes(), action, RevisionScope::Author("New")).unwrap();
        assert_eq!(count, 3);
        let removed = std::str::from_utf8(&removed).unwrap();
        assert!(!removed.contains("fldSimple"));
        assert!(!removed.contains("fldChar"));
        let plain = fixture(kind, "<w:r><w:t>unselected</w:t></w:r>");
        assert!(resolve_story_xml(plain.as_bytes(), action, RevisionScope::All).is_err());
    }
    let nested = document(
        r#"<w:p><w:del w:id="1" w:author="Outer"><w:r><w:fldChar w:fldCharType="begin"/><w:instrText>TOC</w:instrText><w:fldChar w:fldCharType="separate"/></w:r></w:del><w:del w:id="2" w:author="Inner"><w:r><w:fldChar w:fldCharType="begin"/><w:instrText>QUOTE</w:instrText><w:fldChar w:fldCharType="separate"/></w:r></w:del><w:fldSimple w:instr="PAGE"><w:del w:id="3" w:author="Inner"><w:r><w:delText>1</w:delText></w:r></w:del></w:fldSimple><w:del w:id="4" w:author="Inner"><w:r><w:fldChar w:fldCharType="end"/></w:r></w:del><w:del w:id="5" w:author="Outer"><w:r><w:fldChar w:fldCharType="end"/></w:r></w:del></w:p>"#,
    );
    let (inner_removed, count) = resolve_story_xml(
        nested.as_bytes(),
        Resolution::Accept,
        RevisionScope::Author("Inner"),
    )
    .unwrap();
    assert_eq!(count, 3);
    let inner_removed = std::str::from_utf8(&inner_removed).unwrap();
    assert!(!inner_removed.contains("fldSimple"));
    assert!(inner_removed.contains("TOC"));
    assert!(
        resolve_story_xml(nested.as_bytes(), Resolution::Accept, RevisionScope::Id(2)).is_err()
    );
    let prior = fixture(
        "del",
        "<w:ins w:id=\"99\" w:author=\"Prior\"><w:r><w:t>prior</w:t></w:r></w:ins>",
    );
    assert!(
        resolve_story_xml(
            prior.as_bytes(),
            Resolution::Accept,
            RevisionScope::Author("New")
        )
        .is_err()
    );

    let complete = fixture("del", "");
    for attribute in [
        "",
        "w:fldCharType=\"unknown\"",
        "xmlns:x=\"urn:foreign\" x:fldCharType=\"separate\"",
    ] {
        let imported = complete.replace("w:fldCharType=\"separate\"", attribute);
        let tree = XmlTree::parse(imported.as_bytes()).unwrap();
        let (fields, _) = tree.carried_field_sources().unwrap();
        assert!(!fields[0].valid);
        let unrelated = imported.replace("</w:body>", "<w:p><w:ins w:id=\"80\" w:author=\"Other\"><w:r><w:t>outside</w:t></w:r></w:ins></w:p></w:body>");
        let (kept, count) = resolve_story_xml(
            unrelated.as_bytes(),
            Resolution::Accept,
            RevisionScope::Id(80),
        )
        .unwrap();
        assert_eq!(count, 1);
        let expected_body = imported
            .split("<w:body>")
            .nth(1)
            .unwrap()
            .split("</w:body>")
            .next()
            .unwrap();
        assert!(std::str::from_utf8(&kept).unwrap().contains(expected_body));
    }
    let foreign_marker = complete.replace(
        "<w:instrText>TOC</w:instrText>",
        "<w:instrText>TOC</w:instrText><x:fldChar xmlns:x=\"urn:foreign\" x:fldCharType=\"end\"/>",
    );
    assert!(
        XmlTree::parse(foreign_marker.as_bytes())
            .unwrap()
            .carried_field_sources()
            .unwrap()
            .0[0]
            .valid
    );
    let body = complete
        .split("<w:body>")
        .nth(1)
        .unwrap()
        .split("</w:body>")
        .next()
        .unwrap();
    for related in [
        format!("<w:hdr xmlns:w=\"{WORD_NS}\">{body}</w:hdr>"),
        format!(
            "<w:footnotes xmlns:w=\"{WORD_NS}\"><w:footnote w:id=\"2\">{body}</w:footnote></w:footnotes>"
        ),
    ] {
        let (removed, count) =
            resolve_story_xml(related.as_bytes(), Resolution::Accept, RevisionScope::All).unwrap();
        assert_eq!(count, 3);
        assert!(!std::str::from_utf8(&removed).unwrap().contains("fldSimple"));
    }
    let source = format!(
        r#"<w:p><w:r><w:t>before</w:t></w:r><q:fldSimple xmlns:q="{WORD_NS}" xmlns:w="urn:foreign" q:instr="PAGE" q:dirty="off" w:note="root"><q:fldData>QUJD</q:fldData><q:r><q:t w:note="leaf">1</q:t></q:r><q:fldSimple q:instr="DATE"><q:r><q:t>nested</q:t></q:r></q:fldSimple></q:fldSimple></w:p>"#
    );
    let mut id = 0;
    let tracked = tracked_paragraph_children(
        &source,
        true,
        false,
        &mut |content| {
            id += 1;
            Ok(format!(
                "<w:del xmlns:w=\"{WORD_NS}\" w:id=\"{id}\" w:author=\"New\">{content}</w:del>"
            ))
        },
        None,
    )
    .unwrap();
    let tracked = document(&format!("<w:p>{tracked}</w:p>"));
    let tree = XmlTree::parse(tracked.as_bytes()).unwrap();
    for (index, element) in tree.elements.iter().enumerate() {
        if element.word && element.local == "fldSimple" {
            let parent = &tree.elements[element.parent.unwrap()];
            assert!(!matches!(
                parent.local.as_str(),
                "ins" | "del" | "moveFrom" | "moveTo"
            ));
        }
        if element.word
            && element.local == "delText"
            && tree.source[element.start..element.end]
                .windows(4)
                .any(|bytes| bytes == b"leaf")
        {
            assert!(
                tree.source_scope(index)
                    .iter()
                    .any(|(prefix, uri)| prefix == "w" && uri == "urn:foreign")
            );
        }
    }
    assert!(tracked.contains("q:dirty=\"off\""));
    assert!(tracked.contains("q:instr=\"PAGE\""));
    assert!(tracked.contains("<q:fldData>QUJD</q:fldData>"));
    for atomic in [
        r#"<q:r w:note="q:t > &lt;q:t&gt;"><q:t w:note="q:t">value<!-- marker > --><![CDATA[x > y]]></q:t><q:instrText>PAGE &amp; q:t</q:instrText><q:t/></q:r>"#,
        r#"<q:r w:note="empty"/>"#,
    ] {
        let source = format!(
            r#"<w:p><q:fldSimple xmlns:q="{WORD_NS}" xmlns:w="urn:producer" q:instr="PAGE">{atomic}</q:fldSimple></w:p>"#
        );
        let tracked = tracked_paragraph_children(
            &source,
            true,
            false,
            &mut |content| {
                Ok(format!(
                    "<w:del xmlns:w=\"{WORD_NS}\" w:id=\"1\" w:author=\"New\">{content}</w:del>"
                ))
            },
            None,
        )
        .unwrap();
        let tracked = document(&format!("<w:p>{tracked}</w:p>"));
        let tree = XmlTree::parse(tracked.as_bytes()).unwrap();
        let (index, run) = tree
            .elements
            .iter()
            .enumerate()
            .find(|(_, element)| element.word && element.local == "r")
            .unwrap();
        let opening = std::str::from_utf8(&tree.source[run.start..run.open_end]).unwrap();
        assert!(opening.contains("xmlns:w=\"urn:producer\""), "{tracked}");
        assert!(
            tree.source_scope(index)
                .iter()
                .any(|(prefix, uri)| { prefix == "w" && uri == "urn:producer" })
        );
        if !run.empty {
            assert_eq!(&tree.source[run.close_start..run.end], b"</q:r>");
            assert!(opening.contains(r#"w:note="q:t > &lt;q:t&gt;""#));
            assert!(tracked.contains(
                r#"<q:delText w:note="q:t">value<!-- marker > --><![CDATA[x > y]]></q:delText>"#
            ));
            assert!(tracked.contains("<q:delInstrText>PAGE &amp; q:t</q:delInstrText>"));
            assert!(tracked.contains("<q:delText/>"));
        } else {
            assert!(opening.contains("w:note=\"empty\""));
            assert!(opening.ends_with("/>"));
        }
    }
    let same_scope = tracked_paragraph_children(
        "<w:p><w:r><w:t>plain</w:t></w:r></w:p>",
        true,
        false,
        &mut |content| Ok(format!("<w:del>{content}</w:del>")),
        None,
    )
    .unwrap();
    assert_eq!(
        same_scope,
        "<w:del><w:r><w:delText>plain</w:delText></w:r></w:del>"
    );
    // A textbox re-entry recognized by the all-story scanner is still opaque
    // to the enclosing paragraph publisher's local inline ownership.
    let pict = r#"<w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>opaque-text</w:t><w:instrText>opaque-code</w:instrText></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>"#;
    let source = format!("<w:p><w:r>{pict}<w:t>outer</w:t></w:r></w:p>");
    let tracked = tracked_paragraph_children(
        &source,
        true,
        false,
        &mut |content| Ok(format!("<w:del>{content}</w:del>")),
        None,
    )
    .unwrap();
    assert!(tracked.contains(pict), "opaque host changed: {tracked}");
    assert!(
        tracked.contains("<w:delText>outer</w:delText>"),
        "{tracked}"
    );
    let boxed = document(&format!(
        r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText>TOC</w:instrText><w:fldChar w:fldCharType="separate"/>{}</w:r><w:fldSimple w:instr="PAGE"><w:r><w:t>body</w:t></w:r></w:fldSimple><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
        pict.replace(
            "<w:r><w:t>opaque-text</w:t><w:instrText>opaque-code</w:instrText></w:r>",
            "<w:fldSimple w:instr=\"PAGE\"><w:r><w:t>box</w:t></w:r></w:fldSimple>"
        )
    ));
    let boxed_tree = XmlTree::parse(boxed.as_bytes()).unwrap();
    let (_, owners) = boxed_tree.carried_field_sources().unwrap();
    let simple = owners
        .iter()
        .filter(|(index, _)| boxed_tree.elements[*index].local == "fldSimple")
        .collect::<Vec<_>>();
    assert_eq!(simple.len(), 2);
    assert!(simple[0].1.is_none(), "textbox borrowed body carrier");
    assert!(simple[1].1.is_some(), "direct body field lost carrier");
    let imported_boxed = CT_Document::from_xml(boxed.as_bytes()).unwrap();
    let boxed_paragraphs = imported_boxed.body.paragraphs().collect::<Vec<_>>();
    validate_carried_paragraph_fields(&boxed_paragraphs).unwrap();
    let atomic = document(
        r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText>TOC</w:instrText><w:fldChar w:fldCharType="separate"/></w:r><w:fldSimple w:instr="PAGE"><w:r><w:t>body</w:t></w:r></w:fldSimple><w:r><w:fldChar w:fldCharType="end"/></w:r><w:sdt><w:sdtPr/><w:sdtContent><w:fldSimple w:instr="PAGE"><w:r><w:t>atomic</w:t></w:r></w:fldSimple></w:sdtContent></w:sdt></w:p>"#,
    );
    let imported_atomic = CT_Document::from_xml(atomic.as_bytes()).unwrap();
    let atomic_paragraphs = imported_atomic.body.paragraphs().collect::<Vec<_>>();
    validate_carried_paragraph_fields(&atomic_paragraphs).unwrap();
    validate_carried_paragraph_fields(&[]).unwrap();
    let standalone = document("<w:p><w:fldSimple w:instr=\"PAGE\"/></w:p>");
    let imported_standalone = CT_Document::from_xml(standalone.as_bytes()).unwrap();
    let standalone_paragraphs = imported_standalone.body.paragraphs().collect::<Vec<_>>();
    assert!(validate_carried_paragraph_fields(&standalone_paragraphs).is_err());
    let body = boxed_tree
        .direct_word_child(boxed_tree.root, "body")
        .unwrap();
    let paragraph = boxed_tree.direct_word_child(body, "p").unwrap();
    assert_eq!(
        boxed_tree.paragraph_field_events(paragraph),
        [FieldEvent::Begin, FieldEvent::Owner, FieldEvent::End]
    );
    for (hidden, expected) in [
        (
            r#"<x:wrapper><w:fldChar w:fldCharType="end"/></x:wrapper><x:fldChar w:fldCharType="end"/><w:fldChar x:fldCharType="end"/>"#,
            vec![FieldEvent::Begin, FieldEvent::Owner, FieldEvent::End],
        ),
        (
            r#"<w:fldChar w:fldCharType="end"/>"#,
            vec![
                FieldEvent::Begin,
                FieldEvent::End,
                FieldEvent::Owner,
                FieldEvent::End,
            ],
        ),
    ] {
        let source = document(&format!(
            r#"<w:p xmlns:q="{WORD_NS}" xmlns:x="urn:foreign"><q:r><q:fldChar q:fldCharType="b&#101;gin"/><q:fldChar q:fldCharType="separate"/>{hidden}</q:r><x:fldSimple/><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple><q:r><q:fldChar q:fldCharType="end"/></q:r></w:p>"#
        ));
        let tree = XmlTree::parse(source.as_bytes()).unwrap();
        let body = tree.direct_word_child(tree.root, "body").unwrap();
        let paragraph = tree.direct_word_child(body, "p").unwrap();
        assert_eq!(tree.paragraph_field_events(paragraph), expected);
    }

    let simple = "<w:fldSimple w:instr=\"PAGE\"><w:r><w:t>1</w:t></w:r></w:fldSimple>";
    for depth in [16, 32] {
        let result = format!(
            "{}{}{}",
            "<w:fldSimple w:instr=\"QUOTE\">".repeat(depth),
            simple,
            "</w:fldSimple>".repeat(depth)
        );
        let source = document(&format!("<w:p>{result}</w:p>"));
        CT_Document::from_xml(source.as_bytes()).unwrap();
        let tracked = tracked_paragraph_children(
            &format!("<w:p>{result}</w:p>"),
            false,
            false,
            &mut |content| Ok(format!("<w:ins>{content}</w:ins>")),
            None,
        )
        .unwrap();
        assert_eq!(tracked.matches("<w:fldSimple ").count(), depth + 1);
        assert!(!tracked.contains("<w:ins><w:fldSimple"));
    }
    let too_deep = document(&format!(
        "<w:p>{}<w:r><w:t>x</w:t></w:r>{}</w:p>",
        "<w:sdt><w:sdtContent>".repeat(257),
        "</w:sdtContent></w:sdt>".repeat(257)
    ));
    assert!(CT_Document::from_xml(too_deep.as_bytes()).is_err());
    let nested_link = "<w:p><w:hyperlink w:anchor=\"a\"><w:fldSimple w:instr=\"PAGE\"><w:hyperlink w:anchor=\"b\"><w:r><w:t>x</w:t></w:r></w:hyperlink></w:fldSimple></w:hyperlink></w:p>";
    assert!(
        tracked_paragraph_children(
            nested_link,
            false,
            false,
            &mut |content| Ok(content.to_owned()),
            None
        )
        .is_err()
    );
}

#[cfg(test)]
#[test]
fn tracked_hyperlink_ranges_bind_equal_roots_to_actual_output_and_do_not_leak_on_error() {
    let source = format!(
        r#"<w:p xmlns:q="{WORD_NS}"><w:r><w:t>lead</w:t></w:r><q:hyperlink q:anchor='same'><q:r><q:t>same</q:t></q:r></q:hyperlink><w:fldSimple w:instr='DATE'><w:hyperlink w:anchor='nested'><w:r><w:t>nested</w:t></w:r></w:hyperlink></w:fldSimple><q:hyperlink q:anchor='same'><q:r><q:t>same</q:t></q:r></q:hyperlink></w:p>"#
    );
    let mut ranges = Vec::new();
    let mut id = 0;
    let output = tracked_paragraph_children(
        &source,
        false,
        false,
        &mut |content| {
            id += 1;
            Ok(format!(
                "<w:ins w:id='{id}' w:author='test'>{content}</w:ins>"
            ))
        },
        Some(&mut ranges),
    )
    .unwrap();
    assert_eq!(ranges.len(), 2, "nested Field result is not a direct root");
    assert!(ranges[0].0.start > 0 && ranges[0].1.start > 0);
    assert!(ranges[0].0.end < ranges[1].0.start);
    assert!(ranges[0].1.end < ranges[1].1.start);
    assert_eq!(&source[ranges[0].0.clone()], &source[ranges[1].0.clone()]);
    let mut prior_id = None;
    for (input, emitted) in &ranges {
        let original = &source[input.clone()];
        let actual = &output[emitted.clone()];
        assert!(original.starts_with("<q:hyperlink q:anchor='same'>"));
        assert!(original.ends_with("</q:hyperlink>"));
        assert!(actual.starts_with("<q:hyperlink q:anchor='same'>"));
        assert!(actual.ends_with("</q:hyperlink>"));
        assert!(actual.contains("<q:r><q:t>same</q:t></q:r>"));
        let actual_document = format!(
            "<w:document xmlns:w=\"{WORD_NS}\" xmlns:q=\"{WORD_NS}\"><w:body><w:p>{actual}</w:p></w:body></w:document>"
        );
        let tree = XmlTree::parse(actual_document.as_bytes()).unwrap();
        let revision = tree
            .elements
            .iter()
            .find_map(|element| element.revision.as_ref())
            .expect("current wrapped group");
        assert_eq!(revision.kind, RevisionKind::Insertion);
        let current_id = revision.id;
        assert_ne!(prior_id.as_ref(), Some(&current_id));
        prior_id = Some(current_id);
    }
    let without_receipt = tracked_paragraph_children(
        &source,
        false,
        false,
        &mut {
            let mut id = 0;
            move |content: &str| {
                id += 1;
                Ok(format!(
                    "<w:ins w:id='{id}' w:author='test'>{content}</w:ins>"
                ))
            }
        },
        None,
    )
    .unwrap();
    assert_eq!(
        output, without_receipt,
        "observation does not change publication"
    );

    let source = "<w:p><w:hyperlink w:anchor='one'><w:r><w:t>one</w:t></w:r></w:hyperlink><w:hyperlink w:anchor='two'><w:r><w:t>two</w:t></w:r></w:hyperlink></w:p>";
    let mut ranges = vec![(0..0, 0..0)];
    let before = ranges.clone();
    let mut groups = 0;
    let result = tracked_paragraph_children(
        source,
        false,
        false,
        &mut |content| {
            groups += 1;
            if groups == 2 {
                return Err(Error::Other("actual later wrapped group failed".into()));
            }
            Ok(format!("<w:ins w:id='1' w:author='test'>{content}</w:ins>"))
        },
        Some(&mut ranges),
    );
    assert!(
        matches!(result, Err(Error::Other(message)) if message == "actual later wrapped group failed")
    );
    assert_eq!(groups, 2);
    assert_eq!(
        ranges, before,
        "a completed first root cannot escape a later error"
    );
}

#[cfg(test)]
fn issue434_snapshot_texts(body: &str) -> Vec<(RevisionKind, String)> {
    let source = format!(
        r#"<w:document xmlns:w="{WORD_NS}" xmlns:a="{WORD_NS}" xmlns:x="urn:foreign"><w:body>{body}</w:body></w:document>"#
    );
    let tree = XmlTree::parse(source.as_bytes()).unwrap();
    let facts = tree.snapshot_facts();
    tree.elements
        .iter()
        .enumerate()
        .filter_map(|(index, element)| {
            element
                .revision
                .as_ref()
                .map(|metadata| (metadata.kind, tree.snapshot_text(index, &facts).unwrap()))
        })
        .collect()
}

#[test]
fn issue434_snapshot_scalars_current_properties_and_opaque_paths() {
    let revisions = issue434_snapshot_texts(
        r#"<w:p><w:pPr><w:pPrChange w:id="1" w:author="A"><w:pPr><w:r><w:t>old poison</w:t></w:r></w:pPr></w:pPrChange></w:pPr><w:r><w:rPr><w:rPrChange w:id="2" w:author="A"><w:rPr/></w:rPrChange></w:rPr><w:t> A &amp; B&#x43; <![CDATA[<raw>]]>&unknown;</w:t><w:tab/><w:br/><w:cr/><w:drawing><w:txbxContent><w:p><w:r><w:t>drawing poison</w:t></w:r></w:p></w:txbxContent></w:drawing><x:t>foreign poison</x:t><w:sym w:char="0041"/></w:r><w:del w:id="3" w:author="A"><w:r><w:delText>removed</w:delText></w:r></w:del><w:ins w:id="4" w:author="A"><a:r><a:t>new</a:t></a:r></w:ins></w:p>"#,
    );
    let scalar = " A & BC <raw>&unknown;\t\n\n";
    assert_eq!(
        revisions,
        vec![
            (
                RevisionKind::ParagraphPropertyChange,
                format!("{scalar}new")
            ),
            (RevisionKind::RunPropertyChange, scalar.into()),
            (RevisionKind::Deletion, "removed".into()),
            (RevisionKind::Insertion, "new".into()),
        ]
    );
}

#[test]
fn issue434_snapshot_move_mark_section_and_empty_kinds() {
    let revisions = issue434_snapshot_texts(
        r#"<w:p><w:pPr><w:rPr><w:del w:id="1" w:author="A"/></w:rPr><w:pPrChange w:id="2" w:author="A"><w:pPr/></w:pPrChange><w:sectPr><w:sectPrChange w:id="3" w:author="A"><w:sectPr/></w:sectPrChange></w:sectPr></w:pPr><w:r><w:t>retained</w:t></w:r><w:moveFrom w:id="4" w:author="A"><w:r><w:t>from</w:t></w:r></w:moveFrom><w:moveTo w:id="5" w:author="A"><w:r><w:t>to</w:t></w:r></w:moveTo><w:ins w:id="6" w:author="A"/></w:p>"#,
    );
    assert_eq!(
        revisions,
        vec![
            (RevisionKind::Deletion, String::new()),
            (RevisionKind::ParagraphPropertyChange, "retainedto".into()),
            (RevisionKind::SectionPropertyChange, String::new()),
            (RevisionKind::MoveFrom, "from".into()),
            (RevisionKind::MoveTo, "to".into()),
            (RevisionKind::Insertion, String::new()),
        ]
    );
}

#[test]
fn issue434_snapshot_table_separators_nested_controls_and_removed_rows() {
    let revisions = issue434_snapshot_texts(
        r#"<w:tbl><w:tblPr><w:tblPrChange w:id="1" w:author="A"><w:tblPr/></w:tblPrChange></w:tblPr><w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p><w:sdt><w:sdtContent><w:p><w:r><w:t>B</w:t></w:r></w:p></w:sdtContent></w:sdt><w:tbl><w:tr><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:tc><w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:trPr><w:del w:id="2" w:author="A"/></w:trPr><w:tc><w:p><w:r><w:t>removed row</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:trPr><w:moveFrom w:id="3" w:author="A"/></w:trPr><w:tc><w:p><w:r><w:t>moved row</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
    );
    assert_eq!(
        revisions[0],
        (RevisionKind::TablePropertyChange, "A\tB\tC\tD\t\n".into())
    );
    assert_eq!(revisions[1].1, "");
    assert_eq!(revisions[2].1, "");
}

#[test]
fn issue434_snapshot_stored_field_caches_and_wrapper_frontiers() {
    let revisions = issue434_snapshot_texts(
        r#"<w:p><w:pPr><w:pPrChange w:id="1" w:author="A"><w:pPr/></w:pPrChange></w:pPr><w:smartTag><w:r><w:t>smart</w:t></w:r><w:customXml><w:r><w:t>custom</w:t></w:r></w:customXml></w:smartTag><w:fldSimple w:instr="instruction poison"><w:r><w:t>simple</w:t></w:r></w:fldSimple><w:r><w:fldChar w:fldCharType="begin"/><w:instrText>outer poison</w:instrText><w:t>instruction text poison</w:t></w:r><w:r><w:fldChar w:fldCharType="separate"/><w:t>outer</w:t><w:fldChar w:fldCharType="begin"/><w:instrText>inner poison</w:instrText><w:fldChar w:fldCharType="separate"/><w:t>inner</w:t><w:fldChar w:fldCharType="end"/><w:fldChar w:fldCharType="end"/></w:r><w:r><w:fldChar w:fldCharType="begin"/><w:t>no cache poison</w:t><w:fldChar w:fldCharType="end"/></w:r><w:hyperlink><w:smartTag><w:r><w:t>opaque nested wrapper</w:t></w:r></w:smartTag><w:r><w:t>link</w:t></w:r></w:hyperlink><w:sdt><w:sdtContent><w:r><w:t>control</w:t></w:r><w:customXml><w:r><w:t>opaque control wrapper</w:t></w:r></w:customXml></w:sdtContent></w:sdt><x:customXml><w:r><w:t>foreign</w:t></w:r></x:customXml><x:opaque><w:r><w:t>opaque</w:t></w:r></x:opaque></w:p>"#,
    );
    assert_eq!(revisions[0].1, "smartcustomsimpleouterinnerlinkcontrol");
}

#[test]
fn issue434_snapshot_raw_wrapper_requires_base_canonical_writer_binding() {
    let source = format!(
        r#"<a:document xmlns:a="{WORD_NS}"><a:body><a:p><a:pPr><a:pPrChange a:id="1" a:author="A"><a:pPr/></a:pPrChange></a:pPr><a:r><a:t>direct</a:t></a:r><a:smartTag><a:r><a:t>excluded</a:t></a:r></a:smartTag><a:customXml xmlns:w="{WORD_NS}"><a:r><a:t>included</a:t></a:r></a:customXml></a:p></a:body></a:document>"#
    );
    let tree = XmlTree::parse(source.as_bytes()).unwrap();
    let facts = tree.snapshot_facts();
    let index = tree
        .elements
        .iter()
        .position(|element| element.revision.is_some())
        .unwrap();
    assert_eq!(tree.snapshot_text(index, &facts).unwrap(), "directincluded");
}

#[test]
fn issue434_snapshot_field_context_precedes_selected_owner() {
    let revisions = issue434_snapshot_texts(
        r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText>CODE</w:instrText></w:r></w:p><w:p><w:r><w:rPr><w:rPrChange w:id="1" w:author="A"><w:rPr/></w:rPrChange></w:rPr><w:t>instruction poison</w:t></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:rPrChange w:id="2" w:author="A"><w:rPr/></w:rPrChange></w:rPr><w:t>cache</w:t></w:r><w:ins w:id="3" w:author="A"><w:r><w:t>inserted cache</w:t></w:r></w:ins><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
    );
    assert_eq!(
        revisions
            .iter()
            .map(|(_, text)| text.as_str())
            .collect::<Vec<_>>(),
        ["", "cache", "inserted cache"]
    );
}

#[test]
fn issue434_snapshot_nested_field_result_cannot_escape_outer_instruction() {
    let revisions = issue434_snapshot_texts(
        r#"<w:p><w:pPr><w:pPrChange w:id="1" w:author="A"><w:pPr/></w:pPrChange></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:sdt><w:sdtContent><w:r><w:fldChar w:fldCharType="end"/><w:t>bad domain poison</w:t></w:r></w:sdtContent></w:sdt><w:r><w:fldChar w:fldCharType="begin"/><w:fldChar w:fldCharType="separate"/><w:t>inner instruction poison</w:t><w:fldChar w:fldCharType="end"/><w:fldChar w:fldCharType="separate"/><w:t>outer cache</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
    );
    assert_eq!(revisions[0].1, "outer cache");
}

#[test]
fn issue434_snapshot_property_owner_in_removed_ancestor_is_empty() {
    let revisions = issue434_snapshot_texts(
        r#"<w:p><w:del w:id="1" w:author="A"><w:r><w:rPr><w:rPrChange w:id="2" w:author="A"><w:rPr/></w:rPrChange></w:rPr><w:delText>removed</w:delText></w:r></w:del></w:p><w:tbl><w:tr><w:trPr><w:del w:id="3" w:author="A"/></w:trPr><w:tc><w:p><w:pPr><w:pPrChange w:id="4" w:author="A"><w:pPr/></w:pPrChange></w:pPr><w:r><w:t>removed row</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
    );
    assert_eq!(
        revisions
            .iter()
            .map(|(_, text)| text.as_str())
            .collect::<Vec<_>>(),
        ["removed", "", "", ""]
    );
}

#[test]
fn issue434_snapshot_story_roots_share_owned_projection_and_order() {
    use crate::StoryKind;
    let body = r#"<w:p><w:del w:id="1" w:author="A"><w:r><w:delText>old</w:delText></w:r></w:del><w:ins w:id="2" w:author="A"><w:r><w:t>new</w:t></w:r></w:ins></w:p>"#;
    for (kind, opening, closing) in [
        (
            StoryKind::Body,
            "<w:document><w:body>",
            "</w:body></w:document>",
        ),
        (StoryKind::Header, "<w:hdr>", "</w:hdr>"),
        (StoryKind::Footer, "<w:ftr>", "</w:ftr>"),
        (
            StoryKind::Footnote,
            "<w:footnotes><w:footnote w:id=\"1\">",
            "</w:footnote></w:footnotes>",
        ),
        (
            StoryKind::Endnote,
            "<w:endnotes><w:endnote w:id=\"1\">",
            "</w:endnote></w:endnotes>",
        ),
        (
            StoryKind::Comment,
            "<w:comments><w:comment w:id=\"1\">",
            "</w:comment></w:comments>",
        ),
        (StoryKind::TextBox, "<w:txbxContent>", "</w:txbxContent>"),
    ] {
        let raw = format!("{opening}{body}{closing}").replacen(
            '>',
            &format!(" xmlns:w=\"{WORD_NS}\">"),
            1,
        );
        let story = StoryId::new(kind, "/word/test.xml", 0);
        let snapshots = story_part_revisions(
            "/word/test.xml",
            raw.as_bytes(),
            &[(0..raw.len(), story.clone())],
        )
        .unwrap();
        assert_eq!(
            snapshots
                .iter()
                .map(|revision| revision.text())
                .collect::<Vec<_>>(),
            ["old", "new"],
            "{kind:?}: {raw}"
        );
        assert!(snapshots.iter().all(|revision| revision.story() == &story));
    }
}

#[test]
fn issue434_snapshot_private_package_revision_has_empty_text() {
    use base64::Engine;
    let mut document = Document::new();
    let record = br#"{"id":7,"author":"A","timestamp":"2026-11-03T00:00:00Z"}"#;
    let encoded = base64::engine::general_purpose::STANDARD.encode(record);
    document.package.set_part(
        crate::comparison::COMMENT_COMPARISON_PART,
        format!(
            "{}{}{}",
            crate::comparison::COMMENT_COMPARISON_OPEN,
            encoded,
            crate::comparison::COMMENT_COMPARISON_CLOSE
        )
        .into_bytes(),
    );
    let revision = comment_comparison_revision(&document, StoryId::body())
        .unwrap()
        .unwrap();
    assert_eq!(revision.id(), 7);
    assert_eq!(revision.text(), "");
}

#[test]
fn issue434_snapshot_controls_keep_destination_grammar() {
    let revisions = issue434_snapshot_texts(
        r#"<w:tbl><w:tblPr><w:tblPrChange w:id="1" w:author="A"><w:tblPr/></w:tblPrChange></w:tblPr><w:sdt><w:sdtContent><w:p><w:r><w:t>wrong table-control child</w:t></w:r></w:p><w:tr><w:sdt><w:sdtContent><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:sdtContent></w:sdt></w:tr></w:sdtContent></w:sdt></w:tbl><w:p><w:pPr><w:pPrChange w:id="2" w:author="A"><w:pPr/></w:pPrChange></w:pPr><w:sdt><w:sdtContent><w:p><w:r><w:t>wrong inline child</w:t></w:r></w:p><w:r><w:t>inline</w:t></w:r></w:sdtContent></w:sdt></w:p>"#,
    );
    assert_eq!(revisions[0].1, "cell\t\n");
    assert_eq!(revisions[1].1, "inline");
}

#[test]
fn issue434_snapshot_nested_revision_local_payload_is_not_ancestor_hidden() {
    let revisions = issue434_snapshot_texts(
        r#"<w:p><w:del w:id="1" w:author="A"><w:r><w:delText>outer</w:delText></w:r><w:del w:id="2" w:author="A"><w:r><w:delText>inner</w:delText></w:r></w:del></w:del></w:p>"#,
    );
    assert_eq!(
        revisions
            .iter()
            .map(|(_, text)| text.as_str())
            .collect::<Vec<_>>(),
        ["outerinner", "inner"]
    );
}

#[test]
fn issue434_misplaced_properties_and_paragraph_mark_have_no_run_owner() {
    let texts = issue434_snapshot_texts(
        r#"<w:p><w:pPr><w:rPr><w:rPrChange w:id="4" w:author="A"><w:rPr/></w:rPrChange></w:rPr></w:pPr><w:sdt><w:sdtContent><w:rPrChange w:id="1" w:author="A"><w:rPr/></w:rPrChange><w:pPrChange w:id="2" w:author="A"><w:pPr/></w:pPrChange><w:tblPrChange w:id="3" w:author="A"><w:tblPr/></w:tblPrChange><w:r><w:t>unrelated control text</w:t></w:r></w:sdtContent></w:sdt></w:p>"#,
    );
    assert_eq!(texts.len(), 4);
    assert!(texts.iter().all(|(_, text)| text.is_empty()));
}

#[test]
fn issue434_disjoint_revision_projection_prepares_context_once() {
    for n in [1000, 2000] {
        let body = (0..n)
            .map(|id| {
                format!(
                    r#"<w:p><w:ins w:id="{id}" w:author="A"><w:r><w:t>x</w:t></w:r></w:ins></w:p>"#
                )
            })
            .collect::<String>();
        let source =
            format!(r#"<w:document xmlns:w="{WORD_NS}"><w:body>{body}</w:body></w:document>"#);
        let tree = XmlTree::parse(source.as_bytes()).unwrap();
        let facts = tree.snapshot_facts();
        let texts = tree
            .elements
            .iter()
            .enumerate()
            .filter_map(|(index, element)| {
                element
                    .revision
                    .as_ref()
                    .map(|_| tree.snapshot_text(index, &facts).unwrap())
            })
            .collect::<Vec<_>>();
        assert_eq!(texts.len(), n);
        assert!(texts.iter().all(|text| text == "x"));
        assert_eq!(facts.preparation_visits, 2 * tree.elements.len());
        assert_eq!(
            facts.owner_visits.get(),
            5 * n,
            "owner walks never replay earlier paragraphs"
        );
        assert!(facts.fields.is_empty());
        let story = StoryId::body();
        let snapshots = story_part_revisions(
            "/word/document.xml",
            source.as_bytes(),
            &[(0..source.len(), story)],
        )
        .unwrap();
        assert_eq!(
            snapshots
                .iter()
                .map(StoryRevision::text)
                .collect::<Vec<_>>(),
            texts
        );
    }
}

#[test]
fn issue434_field_checkpoint_deletion_forks_preserve_current_and_local_modes() {
    let texts = issue434_snapshot_texts(
        r#"<w:p><w:del w:id="1" w:author="A"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:ins w:id="2" w:author="A"><w:r><w:t>inner instruction poison</w:t></w:r></w:ins></w:del><w:ins w:id="3" w:author="A"><w:r><w:t>outside visible</w:t></w:r></w:ins><w:ins w:id="4" w:author="A"><w:del w:id="5" w:author="A"><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:del><w:r><w:t>outer local instruction poison</w:t></w:r></w:ins><w:ins w:id="6" w:author="A"><w:r><w:t>later visible</w:t></w:r></w:ins></w:p>"#,
    );
    assert_eq!(
        texts
            .iter()
            .map(|(_, text)| text.as_str())
            .collect::<Vec<_>>(),
        ["", "", "outside visible", "", "", "later visible"]
    );
}

#[test]
fn issue430_note_publication_removal_transport_preserves_ranges_and_classifies_drop() {
    let source = b"AAfirstBBsecondCC";
    let mut trace = NotePublication::new("/word/footnotes.xml", 7, &[2..7, 9..15]);
    trace.source_hash = Some(Sha256::digest(source).into());
    trace
        .remove_ranges("/word/footnotes.xml", source, std::slice::from_ref(&(0..2)))
        .unwrap();
    assert_eq!(trace.roots, vec![Some(0..5), Some(7..13)]);
    trace
        .remove_ranges(
            "/word/footnotes.xml",
            b"firstBBsecondCC",
            std::slice::from_ref(&(0..5)),
        )
        .unwrap();
    assert_eq!(trace.roots, vec![None, Some(2..8)]);
    trace.validate_source(b"BBsecondCC").unwrap();
    let roots = trace.roots.clone();
    let hash = trace.source_hash;
    assert!(
        trace
            .remove_ranges(
                "/word/footnotes.xml",
                b"BBsecondCC",
                std::slice::from_ref(&(3..4))
            )
            .is_err()
    );
    assert_eq!(trace.roots, roots);
    assert_eq!(trace.source_hash, hash);
    assert!(
        trace
            .remove_ranges(
                "/word/footnotes.xml",
                b"XXsecondCC",
                std::slice::from_ref(&(0..2))
            )
            .is_err()
    );
    assert_eq!(trace.roots, roots);
    assert_eq!(trace.source_hash, hash);
    assert!(
        trace
            .remove_ranges("/word/footnotes.xml", b"BBsecondCC", &[0..2, 1..2])
            .is_err()
    );
    assert_eq!(trace.roots, roots);
    assert_eq!(trace.source_hash, hash);
}

#[cfg(test)]
#[test]
fn fx309_revision_tree_joins_physical_story_ranges_with_bom() {
    let raw = r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:ins w:id="7" w:author="A"><w:r><w:t>π</w:t></w:r></w:ins></w:p></w:hdr>"#.as_bytes();
    for bom in [false, true] {
        let mut source = if bom {
            b"\xef\xbb\xbf".to_vec()
        } else {
            Vec::new()
        };
        source.extend_from_slice(raw);
        let tree = XmlTree::parse(&source).unwrap();
        let root = &tree.elements[tree.root];
        assert_eq!(root.start, if bom { 3 } else { 0 });
        assert_eq!(root.end, source.len());
        assert_eq!(&source[root.start..root.end], raw);
        let admitted = tree
            .admitted_story_elements(crate::StoryKind::Header)
            .unwrap();
        assert!(admitted[tree.root]);
        let (index, insertion) = tree
            .elements
            .iter()
            .enumerate()
            .find(|(_, n)| n.word && n.local == "ins")
            .unwrap();
        assert!(admitted[index]);
        assert!(source[insertion.start..insertion.end].starts_with(b"<w:ins "));
        assert!(source[insertion.start..insertion.end].ends_with(b"</w:ins>"));
        assert_eq!(
            tree.word_attribute(index, "id").unwrap().as_deref(),
            Some("7")
        );
        eprintln!(
            "FX309 revision bom={bom} stage=original tree bytes story-join and attribute verified"
        );
    }
}

#[test]
fn fx287_note_publication_endpoint_rewrite_preserves_payload_ranges_and_is_atomic() {
    let part = "/word/footnotes.xml";
    let source = b"AAfirstBBsecondCC";
    let mut trace = NotePublication::new(part, 7, &[2..7, 9..15]);
    trace.source_hash = Some(Sha256::digest(source).into());
    trace
        .replace_endpoint_ranges(
            part,
            source,
            &[(0..2, b"AAAA".to_vec()), (7..9, b"B".to_vec())],
        )
        .unwrap();
    assert_eq!(trace.roots, [Some(4..9), Some(10..16)]);
    let rewritten = b"AAAAfirstBsecondCC";
    trace.validate_source(rewritten).unwrap();
    let roots = trace.roots.clone();
    let hash = trace.source_hash;
    for (actual, edits) in [
        (rewritten.as_slice(), vec![(5..6, b"X".to_vec())]),
        (
            rewritten.as_slice(),
            vec![(0..2, Vec::new()), (1..3, Vec::new())],
        ),
        (b"WRONGfirstBsecondCC".as_slice(), vec![(0..2, Vec::new())]),
    ] {
        assert!(trace.replace_endpoint_ranges(part, actual, &edits).is_err());
        assert_eq!(trace.roots, roots);
        assert_eq!(trace.source_hash, hash);
    }
}

#[cfg(test)]
#[test]
fn cell_alignment_observer_same_cell_merge_component() {
    let xml = format!(
        r#"<w:document xmlns:w="{}" xmlns:x="urn:F388"><w:body><w:tbl><w:tr><w:tc><w:p><w:pPr><w:rPr><w:del w:id="41" w:author="F388" w:date="2026-11-16T00:00:00Z"/></w:rPr></w:pPr><w:r><w:t x:unknown="first">same</w:t></w:r><w:del w:id="42" w:author="F388" w:date="2026-11-16T00:00:00Z"><w:r><w:delText x:unknown="removed">Gone</w:delText></w:r></w:del></w:p> <w:p><w:r><w:t x:unknown="second">same</w:t></w:r></w:p><w:p><w:r><w:t x:unknown="later">Later.</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>"#,
        WORD_NS
    );
    let tree = XmlTree::parse(xml.as_bytes()).unwrap();
    let leaves = tree
        .elements
        .iter()
        .filter(|element| element.word && matches!(element.local.as_str(), "t" | "delText"))
        .map(|element| element.start..element.end)
        .collect::<Vec<_>>();
    assert_eq!(
        leaves.len(),
        4,
        "actual qualified physical text occurrences"
    );
    let ids = HashSet::from([41, 42]);
    let ordinary =
        resolve_story_xml(xml.as_bytes(), Resolution::Accept, RevisionScope::Ids(&ids)).unwrap();
    assert_eq!(
        ordinary.1, 2,
        "actual paragraph mark and text deletion selected"
    );
    let observed = resolve_story_xml_with_leaf_ranges(
        xml.as_bytes(),
        Resolution::Accept,
        RevisionScope::Ids(&ids),
        &leaves,
    );
    eprintln!("F388_OBSERVER_COMPONENT source={xml} leaves={leaves:?} result={observed:?}");
    let (output, count, mapped) =
        observed.expect("supported same-tc Accept/Ids merge must preserve actual leaf ranges");
    assert_eq!(
        (output.clone(), count),
        ordinary,
        "ordinary renderer bytes unchanged"
    );
    assert_eq!(mapped.len(), 4);
    assert!(mapped[1].is_none(), "removed actual source leaf");
    for (index, owner) in [(0, "first"), (2, "second"), (3, "later")] {
        let range = mapped[index]
            .clone()
            .expect("retained occurrence has output interval");
        let leaf = std::str::from_utf8(&output[range]).unwrap();
        assert!(leaf.starts_with("<w:t"));
        assert!(leaf.ends_with("</w:t>"));
        assert!(
            leaf.contains(&format!("x:unknown=\"{owner}\"")),
            "{owner}: {leaf}"
        );
    }
    let resolved = XmlTree::parse(&output).unwrap();
    assert_eq!(
        resolved
            .elements
            .iter()
            .filter(|element| element.word && element.local == "p")
            .count(),
        2
    );
}

#[cfg(test)]
#[test]
fn cell_alignment_observer_rejects_other_scopes_parents_and_source_gaps() {
    let first = r#"<w:p><w:pPr><w:rPr><w:del w:id="7" w:author="F388" w:date="2026-11-16T00:00:00Z"/></w:rPr></w:pPr><w:r><w:t>First.</w:t></w:r></w:p>"#;
    let last = "<w:p><w:r><w:t>Last.</w:t></w:r></w:p>";
    let wrap = |inside: &str, cell: bool| {
        format!(
            r#"<w:document xmlns:w="{WORD_NS}" xmlns:x="urn:F388"><w:body>{inside}</w:body></w:document>"#,
            inside = if cell {
                format!("<w:tbl><w:tr><w:tc>{inside}</w:tc></w:tr></w:tbl>")
            } else {
                inside.to_owned()
            }
        )
    };
    let leaves = |xml: &str| {
        XmlTree::parse(xml.as_bytes())
            .unwrap()
            .elements
            .iter()
            .filter(|e| e.word && matches!(e.local.as_str(), "t" | "delText"))
            .map(|e| e.start..e.end)
            .collect::<Vec<_>>()
    };
    let ids = HashSet::from([7]);
    let xml = wrap(&format!("{first}{last}"), true);
    for scope in [
        RevisionScope::All,
        RevisionScope::Id(7),
        RevisionScope::Author("F388"),
        date_scope("2026-11-16T00:00:00Z", "2026-11-16T00:00:00Z").unwrap(),
    ] {
        let error = resolve_story_xml_with_leaf_ranges(
            xml.as_bytes(),
            Resolution::Accept,
            scope,
            &leaves(&xml),
        )
        .unwrap_err();
        assert_eq!(
            error.to_string(),
            "comparison leaf transport does not admit paragraph merging"
        );
    }
    let rejected = xml.replace("<w:del w:id=\"7\"", "<w:ins w:id=\"7\"");
    let error = resolve_story_xml_with_leaf_ranges(
        rejected.as_bytes(),
        Resolution::Reject,
        RevisionScope::Ids(&ids),
        &leaves(&rejected),
    )
    .unwrap_err();
    assert_eq!(
        error.to_string(),
        "comparison leaf transport does not admit paragraph merging"
    );
    for (name, inside, cell) in [
        ("body-parent", format!("{first}{last}"), false),
        (
            "retained-table",
            format!("{first}<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>{last}"),
            true,
        ),
        (
            "sibling-comment",
            format!("{first}<!--unsafe-->{last}"),
            true,
        ),
        ("sibling-pi", format!("{first}<?unsafe no?>{last}"), true),
        (
            "inner-comment",
            format!(
                "{}{last}",
                first.replace("</w:r></w:p>", "</w:r><!--unsafe--></w:p>")
            ),
            true,
        ),
        (
            "inner-cdata",
            format!(
                "{}{last}",
                first.replace("</w:r></w:p>", "</w:r><![CDATA[unsafe]]></w:p>")
            ),
            true,
        ),
        (
            "inner-text",
            format!(
                "{}{last}",
                first.replace("</w:r></w:p>", "</w:r>unsafe</w:p>")
            ),
            true,
        ),
        (
            "opaque-parent",
            format!(
                "{}{last}",
                first.replace(
                    "<w:r><w:t>First.</w:t></w:r>",
                    "<x:opaque><w:r><w:t>First.</w:t></w:r></x:opaque>"
                )
            ),
            true,
        ),
        ("missing-partner", first.to_owned(), true),
    ] {
        let xml = wrap(&inside, cell);
        if name == "opaque-parent" {
            let ordinary =
                resolve_story_xml(xml.as_bytes(), Resolution::Accept, RevisionScope::Ids(&ids))
                    .expect("ordinary opaque owner remains admitted");
            let expected = wrap(
                "<w:p><x:opaque><w:r><w:t>First.</w:t></w:r></x:opaque><w:r><w:t>Last.</w:t></w:r></w:p>",
                true,
            );
            assert_eq!(
                ordinary,
                (expected.into_bytes(), 1),
                "same input ordinary empty-observer bytes and selected count"
            );
        }
        let error = resolve_story_xml_with_leaf_ranges(
            xml.as_bytes(),
            Resolution::Accept,
            RevisionScope::Ids(&ids),
            &leaves(&xml),
        )
        .unwrap_err();
        assert_eq!(
            error.to_string(),
            "comparison leaf transport does not admit paragraph merging",
            "{name}: {error}"
        );
    }
    let xml=wrap(&format!("{}{last}",first.replace("<w:r><w:t>First.</w:t></w:r>","<w:ins w:id=\"8\" w:author=\"F388\" w:date=\"2026-11-16T00:00:00Z\"><w:r><w:t>First.</w:t></w:r></w:ins>")),true);
    let tree = XmlTree::parse(xml.as_bytes()).unwrap();
    let root = tree
        .elements
        .iter()
        .find(|element| {
            element.word
                && element.local == "r"
                && element.parent.is_some_and(|parent| {
                    tree.elements[parent]
                        .revision
                        .as_ref()
                        .is_some_and(|r| r.id == 8)
                })
        })
        .unwrap();
    let error = resolve_story_xml_with_publication_roots(
        xml.as_bytes(),
        Resolution::Accept,
        RevisionScope::Ids(&HashSet::from([7, 8])),
        8,
        std::slice::from_ref(&(root.start..root.end)),
        None,
    )
    .unwrap_err();
    assert_eq!(
        error.to_string(),
        "publication lacks one complete actual complex field",
        "ordinary run input fails its existing complete-field prerequisite"
    );
    let field = rdocx_oxml::text::Field::from_raw(
        "DATE",
        rdocx_oxml::text::FieldForm::Complex,
        vec![rdocx_oxml::text::CT_R::new("Field cache")],
    )
    .unwrap();
    assert!(field.is_complex());
    let mut run = rdocx_oxml::text::CT_R::new("");
    run.content = vec![rdocx_oxml::text::RunContent::Field(field)];
    let mut paragraph = CT_P::new();
    paragraph.runs.push(run);
    let mut writer = quick_xml::Writer::new(Vec::new());
    paragraph.to_xml(&mut writer).unwrap();
    let serialized = String::from_utf8(writer.into_inner()).unwrap();
    let produced = wrap(&serialized, true);
    let produced_tree = XmlTree::parse(produced.as_bytes()).unwrap();
    let produced_paragraphs = produced_tree
        .elements
        .iter()
        .filter(|e| e.word && e.local == "p")
        .collect::<Vec<_>>();
    assert_eq!(produced_paragraphs.len(), 1);
    let produced_paragraph = produced_paragraphs[0];
    let emitted = &produced[produced_paragraph.open_end..produced_paragraph.close_start];
    let xml = wrap(&format!("{}{last}", first.replace("<w:r><w:t>First.</w:t></w:r>",
        &format!("<w:ins w:id=\"8\" w:author=\"F388\" w:date=\"2026-11-16T00:00:00Z\">{emitted}</w:ins>"))), true);
    let tree = XmlTree::parse(xml.as_bytes()).unwrap();
    let owners = tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| {
            e.word && e.local == "ins" && e.revision.as_ref().is_some_and(|r| r.id == 8)
        })
        .map(|(i, _)| i)
        .collect::<Vec<_>>();
    assert_eq!(owners.len(), 1);
    let owner = &tree.elements[owners[0]];
    let roots = owner
        .children
        .iter()
        .map(|i| {
            let e = &tree.elements[*i];
            assert!(
                e.word && e.local == "r",
                "actual normal field serialization roots"
            );
            assert_eq!(e.parent, Some(owners[0]));
            e.start..e.end
        })
        .collect::<Vec<_>>();
    assert!(!roots.is_empty());
    let selected_ids = HashSet::from([7, 8]);
    let selected = publication_root_indices(
        &tree,
        Resolution::Accept,
        &RevisionScope::Ids(&selected_ids),
        8,
        &roots,
    )
    .expect("genuine normal complete field qualifies before its observer refusal");
    assert_eq!(selected.len(), roots.len());
    assert!(!selected.is_empty());
    assert!(selected.iter().all(|i| tree.elements[*i].local == "r"));
    let error = resolve_story_xml_with_publication_roots(
        xml.as_bytes(),
        Resolution::Accept,
        RevisionScope::Ids(&selected_ids),
        8,
        &roots,
        None,
    )
    .unwrap_err();
    assert_eq!(
        error.to_string(),
        "comparison leaf transport does not admit paragraph merging",
        "qualified complete-field nontext roots reach the bounded merge refusal"
    );
}

#[cfg(test)]
#[test]
fn cell_alignment_observer_keeps_reject_property_replacement_refusal() {
    let xml = format!(
        r#"<w:document xmlns:w="{WORD_NS}" xmlns:x="urn:F388"><w:body><w:p><w:pPr><x:opaque><w:r><w:t>Held</w:t></w:r></x:opaque><w:pPrChange w:id="17" w:author="F388" w:date="2026-11-16T00:00:00Z"><w:pPr/></w:pPrChange></w:pPr><w:r><w:t>Body.</w:t></w:r></w:p></w:body></w:document>"#
    );
    let tree = XmlTree::parse(xml.as_bytes()).unwrap();
    let leaf = tree
        .elements
        .iter()
        .find(|element| {
            element.word
                && element.local == "t"
                && &xml[element.open_end..element.close_start] == "Held"
        })
        .unwrap();
    let error = resolve_story_xml_with_leaf_ranges(
        xml.as_bytes(),
        Resolution::Reject,
        RevisionScope::Ids(&HashSet::from([17])),
        std::slice::from_ref(&(leaf.start..leaf.end)),
    )
    .unwrap_err();
    assert_eq!(
        error.to_string(),
        "comparison leaf transport does not admit property replacement"
    );
}
#[cfg(test)]
#[test]
fn paragraph_move_keeps_the_retained_shell_and_neighbors_accept_direct() {
    let source = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:pPr><w:pStyle w:val="Source"/><w:rPr><w:moveFrom w:id="20" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom></w:p><w:moveFromRangeEnd w:id="10"/><w:p><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/><w:rPr><w:moveTo w:id="22" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;
    let source = source.to_owned();
    let source_tree = XmlTree::parse(source.as_bytes()).expect("F404 literal source parses");
    assert_eq!(
        source_tree
            .elements
            .iter()
            .filter(|e| e.revision.is_some())
            .count(),
        4
    );
    assert_eq!(
        source_tree
            .elements
            .iter()
            .filter(|e| e.word
                && matches!(
                    e.local.as_str(),
                    "moveFromRangeStart"
                        | "moveFromRangeEnd"
                        | "moveToRangeStart"
                        | "moveToRangeEnd"
                ))
            .count(),
        4
    );
    let mut seed = Document::new();
    seed.package
        .set_part("/word/document.xml", source.as_bytes().to_vec());
    let mut package_bytes = std::io::Cursor::new(Vec::new());
    seed.package
        .write_to(&mut package_bytes)
        .expect("F404 real OPC package serializes");
    let input = package_bytes.into_inner();
    let mut document = Document::from_bytes(&input).expect("F404 public no-note input opens");
    assert_eq!(
        document
            .story_revisions()
            .expect("F404 public revision list")
            .len(),
        4
    );
    println!("F404 ACCEPT-direct SETUP actual package open and four revision occurrences");
    let result = document.accept_all();
    println!("F404 ACCEPT-direct actual Result: {result:?}");
    assert_eq!(
        result.expect("F404 public resolution must succeed, refusal is not support"),
        4
    );
    assert!(
        document
            .story_revisions()
            .expect("F404 resolved revisions")
            .is_empty()
    );
    assert_eq!(
        document
            .paragraphs()
            .iter()
            .map(|p| p.text())
            .collect::<Vec<_>>(),
        vec!["amber", "cobalt", "A", "jade"]
    );
    let saved = document.to_bytes().expect("F404 resolved public save");
    let package = oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(&saved))
        .expect("F404 saved package reads");
    let xml = package
        .get_part("/word/document.xml")
        .expect("F404 saved main part");
    let tree = XmlTree::parse(xml).expect("F404 saved main parses");
    let body = tree.direct_word_child(tree.root, "body").unwrap();
    let paragraphs = tree.elements[body]
        .children
        .iter()
        .copied()
        .filter(|i| tree.elements[*i].word && tree.elements[*i].local == "p")
        .collect::<Vec<_>>();
    assert_eq!(paragraphs.len(), 4);
    assert_eq!(
        tree.word_attribute(paragraphs[2], "rsidR")
            .unwrap()
            .as_deref(),
        Some("00000022")
    );
    let style = tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, element)| element.word && element.local == "pStyle")
        .map(|(index, _)| tree.word_attribute(index, "val").unwrap())
        .collect::<Vec<_>>();
    assert_eq!(
        style,
        vec![Some("Destination".to_owned())],
        "retained paragraph keeps its own style"
    );
    assert!(
        xml.windows(b"<x:keep x:val=\"unchanged\"/>".len())
            .any(|bytes| bytes == b"<x:keep x:val=\"unchanged\"/>"),
        "opaque sentinel payload remains exact"
    );
    assert!(
        tree.elements
            .iter()
            .all(|element| element.revision.is_none())
    );
    assert!(!tree.elements.iter().any(|element| element.word
        && matches!(
            element.local.as_str(),
            "moveFromRangeStart" | "moveFromRangeEnd" | "moveToRangeStart" | "moveToRangeEnd"
        )));
    let mut reopened = Document::from_bytes(&saved).expect("F404 resolved output reopens");
    assert_eq!(
        reopened
            .paragraphs()
            .iter()
            .map(|p| p.text())
            .collect::<Vec<_>>(),
        vec!["amber", "cobalt", "A", "jade"]
    );
    assert!(
        reopened
            .story_revisions()
            .expect("F404 reopened revision list")
            .is_empty()
    );
    assert_eq!(
        reopened
            .accept_all()
            .expect("F404 repeated public resolution"),
        0
    );
    println!(
        "F404 ACCEPT-direct PASS count4 own-shell exact sentinel retirement save/reopen repeat0"
    );
}

#[cfg(test)]
#[test]
fn paragraph_move_keeps_the_retained_shell_and_neighbors_accept_inline_alias() {
    let source = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:pPr><w:pStyle w:val="Source"/><w:rPr><w:moveFrom w:id="20" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom></w:p><w:moveFromRangeEnd w:id="10"/><w:p><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/><w:rPr><w:moveTo w:id="22" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;
    let source = source
        .replace(
            r#"<w:moveFromRangeStart w:id="10" w:name="F404-pair"/>"#,
            "",
        )
        .replace(r#"<w:moveToRangeStart w:id="11" w:name="F404-pair"/>"#, "")
        .replace(
            r#"</w:pPr><w:moveFrom w:id="21""#,
            r#"</w:pPr><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:moveFrom w:id="21""#,
        )
        .replace(
            r#"</w:pPr><w:moveTo w:id="23""#,
            r#"</w:pPr><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:moveTo w:id="23""#,
        )
        .replace("xmlns:w=", "xmlns:q=")
        .replace("w:", "q:");
    let source_tree = XmlTree::parse(source.as_bytes()).expect("F404 literal source parses");
    assert_eq!(
        source_tree
            .elements
            .iter()
            .filter(|e| e.revision.is_some())
            .count(),
        4
    );
    assert_eq!(
        source_tree
            .elements
            .iter()
            .filter(|e| e.word
                && matches!(
                    e.local.as_str(),
                    "moveFromRangeStart"
                        | "moveFromRangeEnd"
                        | "moveToRangeStart"
                        | "moveToRangeEnd"
                ))
            .count(),
        4
    );
    let mut seed = Document::new();
    seed.package
        .set_part("/word/document.xml", source.as_bytes().to_vec());
    let mut package_bytes = std::io::Cursor::new(Vec::new());
    seed.package
        .write_to(&mut package_bytes)
        .expect("F404 real OPC package serializes");
    let input = package_bytes.into_inner();
    let mut document = Document::from_bytes(&input).expect("F404 public no-note input opens");
    assert_eq!(
        document
            .story_revisions()
            .expect("F404 public revision list")
            .len(),
        4
    );
    println!("F404 ACCEPT-inline_alias SETUP actual package open and four revision occurrences");
    let result = document.accept_all();
    println!("F404 ACCEPT-inline_alias actual Result: {result:?}");
    assert_eq!(
        result.expect("F404 public resolution must succeed, refusal is not support"),
        4
    );
    assert!(
        document
            .story_revisions()
            .expect("F404 resolved revisions")
            .is_empty()
    );
    assert_eq!(
        document
            .paragraphs()
            .iter()
            .map(|p| p.text())
            .collect::<Vec<_>>(),
        vec!["amber", "cobalt", "A", "jade"]
    );
    let saved = document.to_bytes().expect("F404 resolved public save");
    let package = oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(&saved))
        .expect("F404 saved package reads");
    let xml = package
        .get_part("/word/document.xml")
        .expect("F404 saved main part");
    let tree = XmlTree::parse(xml).expect("F404 saved main parses");
    let body = tree.direct_word_child(tree.root, "body").unwrap();
    let paragraphs = tree.elements[body]
        .children
        .iter()
        .copied()
        .filter(|i| tree.elements[*i].word && tree.elements[*i].local == "p")
        .collect::<Vec<_>>();
    assert_eq!(paragraphs.len(), 4);
    assert_eq!(
        tree.word_attribute(paragraphs[2], "rsidR")
            .unwrap()
            .as_deref(),
        Some("00000022")
    );
    let style = tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, element)| element.word && element.local == "pStyle")
        .map(|(index, _)| tree.word_attribute(index, "val").unwrap())
        .collect::<Vec<_>>();
    assert_eq!(
        style,
        vec![Some("Destination".to_owned())],
        "retained paragraph keeps its own style"
    );
    assert!(
        xml.windows(b"<x:keep x:val=\"unchanged\"/>".len())
            .any(|bytes| bytes == b"<x:keep x:val=\"unchanged\"/>"),
        "opaque sentinel payload remains exact"
    );
    assert!(
        tree.elements
            .iter()
            .all(|element| element.revision.is_none())
    );
    assert!(!tree.elements.iter().any(|element| element.word
        && matches!(
            element.local.as_str(),
            "moveFromRangeStart" | "moveFromRangeEnd" | "moveToRangeStart" | "moveToRangeEnd"
        )));
    let mut reopened = Document::from_bytes(&saved).expect("F404 resolved output reopens");
    assert_eq!(
        reopened
            .paragraphs()
            .iter()
            .map(|p| p.text())
            .collect::<Vec<_>>(),
        vec!["amber", "cobalt", "A", "jade"]
    );
    assert!(
        reopened
            .story_revisions()
            .expect("F404 reopened revision list")
            .is_empty()
    );
    assert_eq!(
        reopened
            .accept_all()
            .expect("F404 repeated public resolution"),
        0
    );
    println!(
        "F404 ACCEPT-inline_alias PASS count4 own-shell exact sentinel retirement save/reopen repeat0"
    );
}

#[cfg(test)]
#[test]
fn paragraph_move_keeps_the_retained_shell_and_neighbors_reject_direct() {
    let source = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:pPr><w:pStyle w:val="Source"/><w:rPr><w:moveFrom w:id="20" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom></w:p><w:moveFromRangeEnd w:id="10"/><w:p><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/><w:rPr><w:moveTo w:id="22" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;
    let source = source.to_owned();
    let source_tree = XmlTree::parse(source.as_bytes()).expect("F404 literal source parses");
    assert_eq!(
        source_tree
            .elements
            .iter()
            .filter(|e| e.revision.is_some())
            .count(),
        4
    );
    assert_eq!(
        source_tree
            .elements
            .iter()
            .filter(|e| e.word
                && matches!(
                    e.local.as_str(),
                    "moveFromRangeStart"
                        | "moveFromRangeEnd"
                        | "moveToRangeStart"
                        | "moveToRangeEnd"
                ))
            .count(),
        4
    );
    let mut seed = Document::new();
    seed.package
        .set_part("/word/document.xml", source.as_bytes().to_vec());
    let mut package_bytes = std::io::Cursor::new(Vec::new());
    seed.package
        .write_to(&mut package_bytes)
        .expect("F404 real OPC package serializes");
    let input = package_bytes.into_inner();
    let mut document = Document::from_bytes(&input).expect("F404 public no-note input opens");
    assert_eq!(
        document
            .story_revisions()
            .expect("F404 public revision list")
            .len(),
        4
    );
    println!("F404 REJECT-direct SETUP actual package open and four revision occurrences");
    let result = document.reject_all();
    println!("F404 REJECT-direct actual Result: {result:?}");
    assert_eq!(
        result.expect("F404 public resolution must succeed, refusal is not support"),
        4
    );
    assert!(
        document
            .story_revisions()
            .expect("F404 resolved revisions")
            .is_empty()
    );
    assert_eq!(
        document
            .paragraphs()
            .iter()
            .map(|p| p.text())
            .collect::<Vec<_>>(),
        vec!["amber", "A", "cobalt", "jade"]
    );
    let saved = document.to_bytes().expect("F404 resolved public save");
    let package = oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(&saved))
        .expect("F404 saved package reads");
    let xml = package
        .get_part("/word/document.xml")
        .expect("F404 saved main part");
    let tree = XmlTree::parse(xml).expect("F404 saved main parses");
    let body = tree.direct_word_child(tree.root, "body").unwrap();
    let paragraphs = tree.elements[body]
        .children
        .iter()
        .copied()
        .filter(|i| tree.elements[*i].word && tree.elements[*i].local == "p")
        .collect::<Vec<_>>();
    assert_eq!(paragraphs.len(), 4);
    assert_eq!(
        tree.word_attribute(paragraphs[1], "rsidR")
            .unwrap()
            .as_deref(),
        Some("00000011")
    );
    let style = tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, element)| element.word && element.local == "pStyle")
        .map(|(index, _)| tree.word_attribute(index, "val").unwrap())
        .collect::<Vec<_>>();
    assert_eq!(
        style,
        vec![Some("Source".to_owned())],
        "retained paragraph keeps its own style"
    );
    assert!(
        xml.windows(b"<x:keep x:val=\"unchanged\"/>".len())
            .any(|bytes| bytes == b"<x:keep x:val=\"unchanged\"/>"),
        "opaque sentinel payload remains exact"
    );
    assert!(
        tree.elements
            .iter()
            .all(|element| element.revision.is_none())
    );
    assert!(!tree.elements.iter().any(|element| element.word
        && matches!(
            element.local.as_str(),
            "moveFromRangeStart" | "moveFromRangeEnd" | "moveToRangeStart" | "moveToRangeEnd"
        )));
    let mut reopened = Document::from_bytes(&saved).expect("F404 resolved output reopens");
    assert_eq!(
        reopened
            .paragraphs()
            .iter()
            .map(|p| p.text())
            .collect::<Vec<_>>(),
        vec!["amber", "A", "cobalt", "jade"]
    );
    assert!(
        reopened
            .story_revisions()
            .expect("F404 reopened revision list")
            .is_empty()
    );
    assert_eq!(
        reopened
            .reject_all()
            .expect("F404 repeated public resolution"),
        0
    );
    println!(
        "F404 REJECT-direct PASS count4 own-shell exact sentinel retirement save/reopen repeat0"
    );
}

#[cfg(test)]
#[test]
fn paragraph_move_keeps_the_retained_shell_and_neighbors_reject_inline_alias() {
    let source = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:pPr><w:pStyle w:val="Source"/><w:rPr><w:moveFrom w:id="20" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom></w:p><w:moveFromRangeEnd w:id="10"/><w:p><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/><w:rPr><w:moveTo w:id="22" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;
    let source = source
        .replace(
            r#"<w:moveFromRangeStart w:id="10" w:name="F404-pair"/>"#,
            "",
        )
        .replace(r#"<w:moveToRangeStart w:id="11" w:name="F404-pair"/>"#, "")
        .replace(
            r#"</w:pPr><w:moveFrom w:id="21""#,
            r#"</w:pPr><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:moveFrom w:id="21""#,
        )
        .replace(
            r#"</w:pPr><w:moveTo w:id="23""#,
            r#"</w:pPr><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:moveTo w:id="23""#,
        )
        .replace("xmlns:w=", "xmlns:q=")
        .replace("w:", "q:");
    let source_tree = XmlTree::parse(source.as_bytes()).expect("F404 literal source parses");
    assert_eq!(
        source_tree
            .elements
            .iter()
            .filter(|e| e.revision.is_some())
            .count(),
        4
    );
    assert_eq!(
        source_tree
            .elements
            .iter()
            .filter(|e| e.word
                && matches!(
                    e.local.as_str(),
                    "moveFromRangeStart"
                        | "moveFromRangeEnd"
                        | "moveToRangeStart"
                        | "moveToRangeEnd"
                ))
            .count(),
        4
    );
    let mut seed = Document::new();
    seed.package
        .set_part("/word/document.xml", source.as_bytes().to_vec());
    let mut package_bytes = std::io::Cursor::new(Vec::new());
    seed.package
        .write_to(&mut package_bytes)
        .expect("F404 real OPC package serializes");
    let input = package_bytes.into_inner();
    let mut document = Document::from_bytes(&input).expect("F404 public no-note input opens");
    assert_eq!(
        document
            .story_revisions()
            .expect("F404 public revision list")
            .len(),
        4
    );
    println!("F404 REJECT-inline_alias SETUP actual package open and four revision occurrences");
    let result = document.reject_all();
    println!("F404 REJECT-inline_alias actual Result: {result:?}");
    assert_eq!(
        result.expect("F404 public resolution must succeed, refusal is not support"),
        4
    );
    assert!(
        document
            .story_revisions()
            .expect("F404 resolved revisions")
            .is_empty()
    );
    assert_eq!(
        document
            .paragraphs()
            .iter()
            .map(|p| p.text())
            .collect::<Vec<_>>(),
        vec!["amber", "A", "cobalt", "jade"]
    );
    let saved = document.to_bytes().expect("F404 resolved public save");
    let package = oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(&saved))
        .expect("F404 saved package reads");
    let xml = package
        .get_part("/word/document.xml")
        .expect("F404 saved main part");
    let tree = XmlTree::parse(xml).expect("F404 saved main parses");
    let body = tree.direct_word_child(tree.root, "body").unwrap();
    let paragraphs = tree.elements[body]
        .children
        .iter()
        .copied()
        .filter(|i| tree.elements[*i].word && tree.elements[*i].local == "p")
        .collect::<Vec<_>>();
    assert_eq!(paragraphs.len(), 4);
    assert_eq!(
        tree.word_attribute(paragraphs[1], "rsidR")
            .unwrap()
            .as_deref(),
        Some("00000011")
    );
    let style = tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, element)| element.word && element.local == "pStyle")
        .map(|(index, _)| tree.word_attribute(index, "val").unwrap())
        .collect::<Vec<_>>();
    assert_eq!(
        style,
        vec![Some("Source".to_owned())],
        "retained paragraph keeps its own style"
    );
    assert!(
        xml.windows(b"<x:keep x:val=\"unchanged\"/>".len())
            .any(|bytes| bytes == b"<x:keep x:val=\"unchanged\"/>"),
        "opaque sentinel payload remains exact"
    );
    assert!(
        tree.elements
            .iter()
            .all(|element| element.revision.is_none())
    );
    assert!(!tree.elements.iter().any(|element| element.word
        && matches!(
            element.local.as_str(),
            "moveFromRangeStart" | "moveFromRangeEnd" | "moveToRangeStart" | "moveToRangeEnd"
        )));
    let mut reopened = Document::from_bytes(&saved).expect("F404 resolved output reopens");
    assert_eq!(
        reopened
            .paragraphs()
            .iter()
            .map(|p| p.text())
            .collect::<Vec<_>>(),
        vec!["amber", "A", "cobalt", "jade"]
    );
    assert!(
        reopened
            .story_revisions()
            .expect("F404 reopened revision list")
            .is_empty()
    );
    assert_eq!(
        reopened
            .reject_all()
            .expect("F404 repeated public resolution"),
        0
    );
    println!(
        "F404 REJECT-inline_alias PASS count4 own-shell exact sentinel retirement save/reopen repeat0"
    );
}

#[cfg(test)]
#[test]
#[ignore = "private frozen Word fixture, mandatory LOCAL --ignored"]
fn word_paragraph_move_resolves_native_paired_endpoints_accept() {
    let path = std::env::var_os("F404_WORD_MAIN_XML")
        .expect("F404_WORD_MAIN_XML is mandatory frozen private native input");
    let source = std::fs::read(path).expect("F404 private Word main input reads");
    let hash = Sha256::digest(&source)
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect::<String>();
    assert_eq!(
        hash,
        "a44054dc97012374f05b56db9c8fd0b7494ffb7894c5db4013118b8960a067f6"
    );
    assert_eq!(source.len(), 4689);
    let input_tree = XmlTree::parse(&source).expect("F404 genuine Word main parses");
    let body = input_tree
        .direct_word_child(input_tree.root, "body")
        .unwrap();
    let input_paragraphs = input_tree.elements[body]
        .children
        .iter()
        .copied()
        .filter(|i| input_tree.elements[*i].word && input_tree.elements[*i].local == "p")
        .collect::<Vec<_>>();
    assert_eq!(input_paragraphs.len(), 5);
    assert_eq!(
        input_tree
            .elements
            .iter()
            .filter_map(|element| element.revision.as_ref().map(|revision| revision.id))
            .collect::<Vec<_>>(),
        vec![0, 2, 5, 7]
    );
    assert_eq!(
        input_tree
            .elements
            .iter()
            .enumerate()
            .filter(|(_, element)| element.word && element.local == "footnoteReference")
            .map(|(index, _)| input_tree.word_attribute(index, "id").unwrap())
            .collect::<Vec<_>>(),
        vec![Some("1".to_owned()), Some("2".to_owned())]
    );
    assert_eq!(
        input_tree
            .elements
            .iter()
            .filter(|element| element.word
                && matches!(
                    element.local.as_str(),
                    "moveFromRangeStart"
                        | "moveFromRangeEnd"
                        | "moveToRangeStart"
                        | "moveToRangeEnd"
                ))
            .count(),
        4
    );
    println!("F404 WORD-accept SETUP exact native main SHA, physical ids0/2/5/7 and refs1/2");
    let result = resolve_story_xml(&source, Resolution::Accept, RevisionScope::All);
    if let Err(error) = &result {
        println!("F404 WORD-accept actual renderer error: {error}");
    }
    let (output, count) =
        result.expect("F404 genuine Word main resolution must succeed, no note-owner claim");
    assert_eq!(count, 4);
    let parsed = CT_Document::from_xml(&output).expect("F404 resolved genuine main typed parse");
    assert_eq!(
        parsed
            .body
            .paragraphs()
            .map(|paragraph| paragraph.text())
            .collect::<Vec<_>>(),
        vec![
            "F392 unchanged leading sentinel, amber.",
            "F392 unchanged middle sentinel, cobalt.",
            "F392 sentence A carries its own note.",
            "F392 unchanged trailing sentinel, jade."
        ]
    );
    let tree = XmlTree::parse(&output).expect("F404 resolved genuine main physical parse");
    let body = tree.direct_word_child(tree.root, "body").unwrap();
    let paragraphs = tree.elements[body]
        .children
        .iter()
        .copied()
        .filter(|i| tree.elements[*i].word && tree.elements[*i].local == "p")
        .collect::<Vec<_>>();
    assert_eq!(paragraphs.len(), 4);
    for (old_slot, new_slot) in [(0, 0), (2, 1), (4, 3)] {
        let old = &input_tree.elements[input_paragraphs[old_slot]];
        let new = &tree.elements[paragraphs[new_slot]];
        assert!(
            source[old.start..old.end] == output[new.start..new.end],
            "F404 native untouched sentinel bytes must remain exact, metadata not printed"
        );
    }
    let retained_input = &input_tree.elements[input_paragraphs[3]];
    let retained_output = &tree.elements[paragraphs[2]];
    assert!(
        source[retained_input.start..retained_input.open_end]
            == output[retained_output.start..retained_output.open_end],
        "F404 native retained paragraph keeps its own exact opening"
    );
    assert_eq!(
        tree.elements
            .iter()
            .enumerate()
            .filter(|(_, element)| element.word && element.local == "footnoteReference")
            .map(|(index, _)| tree.word_attribute(index, "id").unwrap())
            .collect::<Vec<_>>(),
        vec![Some("2".to_owned())]
    );
    let mut reference_positions = Vec::new();
    for (reference_index, reference) in tree.elements.iter().enumerate() {
        if !reference.word || reference.local != "footnoteReference" {
            continue;
        }
        let mut ancestor = reference.parent;
        let paragraph = loop {
            let index =
                ancestor.expect("F404 every native reference must have a paragraph ancestor");
            let element = &tree.elements[index];
            if element.word && element.local == "p" {
                break index;
            }
            ancestor = element.parent;
        };
        let paragraph_slot = paragraphs
            .iter()
            .position(|index| *index == paragraph)
            .expect("F404 reference must belong to a direct retained main paragraph");
        let mut text_before = String::new();
        for (text_index, text) in tree.elements.iter().enumerate() {
            if !text.word
                || !matches!(text.local.as_str(), "t" | "delText")
                || !tree.semantic_element(text_index)
                || text.end > reference.start
            {
                continue;
            }
            let mut text_ancestor = text.parent;
            while let Some(index) = text_ancestor {
                let element = &tree.elements[index];
                if element.word && element.local == "p" {
                    if index == paragraph {
                        text_before.push_str(&text.snapshot_scalar);
                    }
                    break;
                }
                text_ancestor = element.parent;
            }
        }
        assert_eq!(
            text_before, "F392 sentence A carries its own note",
            "F404 physical reference follows the independently literal qualified sentence prefix"
        );
        reference_positions.push((
            paragraph_slot,
            tree.word_attribute(reference_index, "id").unwrap(),
            text_before.chars().count(),
        ));
    }
    assert_eq!(
        reference_positions,
        vec![(2, Some("2".to_owned()), 36)],
        "F404 exactly one reference stays in the literal retained paragraph at offset36, none outside"
    );
    let old_section = input_tree
        .elements
        .iter()
        .find(|element| element.word && element.local == "sectPr")
        .expect("F404 native final section");
    let new_section = tree
        .elements
        .iter()
        .find(|element| element.word && element.local == "sectPr")
        .expect("F404 retained native final section");
    assert!(
        source[old_section.start..old_section.end] == output[new_section.start..new_section.end],
        "F404 native final section bytes exact"
    );
    assert!(
        tree.elements
            .iter()
            .all(|element| element.revision.is_none())
    );
    assert!(!tree.elements.iter().any(|element| element.word
        && matches!(
            element.local.as_str(),
            "moveFromRangeStart" | "moveFromRangeEnd" | "moveToRangeStart" | "moveToRangeEnd"
        )));
    let (repeated, repeated_count) =
        resolve_story_xml(&output, Resolution::Accept, RevisionScope::All)
            .expect("F404 repeated main-only resolution");
    assert_eq!(repeated_count, 0);
    assert!(
        repeated == output,
        "F404 resolved native main bytes unchanged on repeat"
    );
    println!(
        "F404 WORD-accept PASS main-only count4 retained ref2 exact sentinels/shell/section zero revisions/ranges repeat0"
    );
}

#[cfg(test)]
#[test]
#[ignore = "private frozen Word fixture, mandatory LOCAL --ignored"]
fn word_paragraph_move_resolves_native_paired_endpoints_reject() {
    let path = std::env::var_os("F404_WORD_MAIN_XML")
        .expect("F404_WORD_MAIN_XML is mandatory frozen private native input");
    let source = std::fs::read(path).expect("F404 private Word main input reads");
    let hash = Sha256::digest(&source)
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect::<String>();
    assert_eq!(
        hash,
        "a44054dc97012374f05b56db9c8fd0b7494ffb7894c5db4013118b8960a067f6"
    );
    assert_eq!(source.len(), 4689);
    let input_tree = XmlTree::parse(&source).expect("F404 genuine Word main parses");
    let body = input_tree
        .direct_word_child(input_tree.root, "body")
        .unwrap();
    let input_paragraphs = input_tree.elements[body]
        .children
        .iter()
        .copied()
        .filter(|i| input_tree.elements[*i].word && input_tree.elements[*i].local == "p")
        .collect::<Vec<_>>();
    assert_eq!(input_paragraphs.len(), 5);
    assert_eq!(
        input_tree
            .elements
            .iter()
            .filter_map(|element| element.revision.as_ref().map(|revision| revision.id))
            .collect::<Vec<_>>(),
        vec![0, 2, 5, 7]
    );
    assert_eq!(
        input_tree
            .elements
            .iter()
            .enumerate()
            .filter(|(_, element)| element.word && element.local == "footnoteReference")
            .map(|(index, _)| input_tree.word_attribute(index, "id").unwrap())
            .collect::<Vec<_>>(),
        vec![Some("1".to_owned()), Some("2".to_owned())]
    );
    assert_eq!(
        input_tree
            .elements
            .iter()
            .filter(|element| element.word
                && matches!(
                    element.local.as_str(),
                    "moveFromRangeStart"
                        | "moveFromRangeEnd"
                        | "moveToRangeStart"
                        | "moveToRangeEnd"
                ))
            .count(),
        4
    );
    println!("F404 WORD-reject SETUP exact native main SHA, physical ids0/2/5/7 and refs1/2");
    let result = resolve_story_xml(&source, Resolution::Reject, RevisionScope::All);
    if let Err(error) = &result {
        println!("F404 WORD-reject actual renderer error: {error}");
    }
    let (output, count) =
        result.expect("F404 genuine Word main resolution must succeed, no note-owner claim");
    assert_eq!(count, 4);
    let parsed = CT_Document::from_xml(&output).expect("F404 resolved genuine main typed parse");
    assert_eq!(
        parsed
            .body
            .paragraphs()
            .map(|paragraph| paragraph.text())
            .collect::<Vec<_>>(),
        vec![
            "F392 unchanged leading sentinel, amber.",
            "F392 sentence A carries its own note.",
            "F392 unchanged middle sentinel, cobalt.",
            "F392 unchanged trailing sentinel, jade."
        ]
    );
    let tree = XmlTree::parse(&output).expect("F404 resolved genuine main physical parse");
    let body = tree.direct_word_child(tree.root, "body").unwrap();
    let paragraphs = tree.elements[body]
        .children
        .iter()
        .copied()
        .filter(|i| tree.elements[*i].word && tree.elements[*i].local == "p")
        .collect::<Vec<_>>();
    assert_eq!(paragraphs.len(), 4);
    for (old_slot, new_slot) in [(0, 0), (2, 2), (4, 3)] {
        let old = &input_tree.elements[input_paragraphs[old_slot]];
        let new = &tree.elements[paragraphs[new_slot]];
        assert!(
            source[old.start..old.end] == output[new.start..new.end],
            "F404 native untouched sentinel bytes must remain exact, metadata not printed"
        );
    }
    let retained_input = &input_tree.elements[input_paragraphs[1]];
    let retained_output = &tree.elements[paragraphs[1]];
    assert!(
        source[retained_input.start..retained_input.open_end]
            == output[retained_output.start..retained_output.open_end],
        "F404 native retained paragraph keeps its own exact opening"
    );
    assert_eq!(
        tree.elements
            .iter()
            .enumerate()
            .filter(|(_, element)| element.word && element.local == "footnoteReference")
            .map(|(index, _)| tree.word_attribute(index, "id").unwrap())
            .collect::<Vec<_>>(),
        vec![Some("1".to_owned())]
    );
    let mut reference_positions = Vec::new();
    for (reference_index, reference) in tree.elements.iter().enumerate() {
        if !reference.word || reference.local != "footnoteReference" {
            continue;
        }
        let mut ancestor = reference.parent;
        let paragraph = loop {
            let index =
                ancestor.expect("F404 every native reference must have a paragraph ancestor");
            let element = &tree.elements[index];
            if element.word && element.local == "p" {
                break index;
            }
            ancestor = element.parent;
        };
        let paragraph_slot = paragraphs
            .iter()
            .position(|index| *index == paragraph)
            .expect("F404 reference must belong to a direct retained main paragraph");
        let mut text_before = String::new();
        for (text_index, text) in tree.elements.iter().enumerate() {
            if !text.word
                || !matches!(text.local.as_str(), "t" | "delText")
                || !tree.semantic_element(text_index)
                || text.end > reference.start
            {
                continue;
            }
            let mut text_ancestor = text.parent;
            while let Some(index) = text_ancestor {
                let element = &tree.elements[index];
                if element.word && element.local == "p" {
                    if index == paragraph {
                        text_before.push_str(&text.snapshot_scalar);
                    }
                    break;
                }
                text_ancestor = element.parent;
            }
        }
        assert_eq!(
            text_before, "F392 sentence A carries its own note",
            "F404 physical reference follows the independently literal qualified sentence prefix"
        );
        reference_positions.push((
            paragraph_slot,
            tree.word_attribute(reference_index, "id").unwrap(),
            text_before.chars().count(),
        ));
    }
    assert_eq!(
        reference_positions,
        vec![(1, Some("1".to_owned()), 36)],
        "F404 exactly one reference stays in the literal retained paragraph at offset36, none outside"
    );
    let old_section = input_tree
        .elements
        .iter()
        .find(|element| element.word && element.local == "sectPr")
        .expect("F404 native final section");
    let new_section = tree
        .elements
        .iter()
        .find(|element| element.word && element.local == "sectPr")
        .expect("F404 retained native final section");
    assert!(
        source[old_section.start..old_section.end] == output[new_section.start..new_section.end],
        "F404 native final section bytes exact"
    );
    assert!(
        tree.elements
            .iter()
            .all(|element| element.revision.is_none())
    );
    assert!(!tree.elements.iter().any(|element| element.word
        && matches!(
            element.local.as_str(),
            "moveFromRangeStart" | "moveFromRangeEnd" | "moveToRangeStart" | "moveToRangeEnd"
        )));
    let (repeated, repeated_count) =
        resolve_story_xml(&output, Resolution::Reject, RevisionScope::All)
            .expect("F404 repeated main-only resolution");
    assert_eq!(repeated_count, 0);
    assert!(
        repeated == output,
        "F404 resolved native main bytes unchanged on repeat"
    );
    println!(
        "F404 WORD-reject PASS main-only count4 retained ref1 exact sentinels/shell/section zero revisions/ranges repeat0"
    );
}

#[cfg(test)]
#[test]
fn paragraph_move_selection_and_unproved_boundaries_keep_old_decisions() {
    let source = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:pPr><w:pStyle w:val="Source"/><w:rPr><w:moveFrom w:id="20" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom></w:p><w:moveFromRangeEnd w:id="10"/><w:p><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/><w:rPr><w:moveTo w:id="22" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;
    for resolution in [Resolution::Accept, Resolution::Reject] {
        for scope in [
            RevisionScope::Author("Other"),
            date_scope("2027-01-01T00:00:00Z", "2027-01-02T00:00:00Z").unwrap(),
        ] {
            let (output, count) = resolve_story_xml(source.as_bytes(), resolution, scope)
                .expect("F404 unselected whole pair remains pending");
            assert_eq!(count, 0);
            assert!(
                output == source.as_bytes(),
                "F404 nonmatching scope preserves exact pending bytes"
            );
        }
    }
    for (resolution, mark) in [(Resolution::Accept, 20), (Resolution::Reject, 22)] {
        let error =
            resolve_story_xml(source.as_bytes(), resolution, RevisionScope::Id(mark)).unwrap_err();
        assert_eq!(
            error.to_string(),
            "paragraph mark removal requires an adjacent paragraph",
            "F404 incomplete mark-only selection keeps exact old refusal"
        );
    }
    for (label, variant) in [
        (
            "missing opposite end",
            source.replace(r#"<w:moveToRangeEnd w:id="11"/>"#, ""),
        ),
        (
            "name mismatch",
            source.replace(
                r#"<w:moveToRangeStart w:id="11" w:name="F404-pair"/>"#,
                r#"<w:moveToRangeStart w:id="11" w:name="Other-pair"/>"#,
            ),
        ),
        (
            "foreign source end",
            source.replace(
                r#"<w:moveFromRangeEnd w:id="10"/>"#,
                r#"<x:moveFromRangeEnd w:id="10"/>"#,
            ),
        ),
        (
            "independent opaque boundary",
            source.replace(
                r#"<w:moveFromRangeEnd w:id="10"/>"#,
                r#"<x:boundary x:val="held"/><w:moveFromRangeEnd w:id="10"/>"#,
            ),
        ),
    ] {
        let error = resolve_story_xml(variant.as_bytes(), Resolution::Accept, RevisionScope::All)
            .unwrap_err();
        assert_eq!(
            error.to_string(),
            "paragraph mark removal requires an adjacent paragraph",
            "F404 {label} must keep old unproved decision"
        );
    }
    println!("F404 scope/boundary controls PASS exact unchanged bytes and old adjacency errors");
}

#[cfg(test)]
#[test]
fn paragraph_move_does_not_change_ordinary_deleted_or_terminal_marks() {
    let source = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:rPr><w:del w:id="9" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:r><w:t>left</w:t></w:r></w:p><w:p><w:r><w:t>right</w:t></w:r></w:p></w:body></w:document>"#;
    for (resolution, expected) in [
        (Resolution::Accept, vec!["leftright"]),
        (Resolution::Reject, vec!["left", "right"]),
    ] {
        let (output, count) = resolve_story_xml(source.as_bytes(), resolution, RevisionScope::All)
            .expect("F404 old ordinary deleted mark resolves");
        assert_eq!(count, 1);
        let parsed = CT_Document::from_xml(&output).unwrap();
        assert_eq!(
            parsed
                .body
                .paragraphs()
                .map(|paragraph| paragraph.text())
                .collect::<Vec<_>>(),
            expected
        );
    }
    let terminal = source.replace("<w:p><w:r><w:t>right</w:t></w:r></w:p>", "");
    let error =
        resolve_story_xml(terminal.as_bytes(), Resolution::Accept, RevisionScope::All).unwrap_err();
    assert_eq!(error.to_string(), "cannot remove the final paragraph mark");
    println!("F404 ordinary deleted/terminal controls PASS old merge and exact terminal refusal");
}

#[cfg(test)]
#[test]
fn paragraph_move_inventory_has_bounded_work() {
    assert_eq!(
        std::mem::size_of::<ParagraphMove>(),
        7 * std::mem::size_of::<usize>()
    );
    fn fixture(
        k: usize,
        u: usize,
        j: usize,
        pairs: usize,
        axis: &str,
        padding: &str,
        repeated: bool,
    ) -> String {
        let base = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:pPr><w:pStyle w:val="Source"/><w:rPr><w:moveFrom w:id="20" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom></w:p><w:moveFromRangeEnd w:id="10"/><w:p><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/><w:rPr><w:moveTo w:id="22" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;
        let from = r#"<w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom>"#;
        let to = r#"<w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo>"#;
        let mut unit = base
            .replacen(from, &from.repeat(k), 1)
            .replacen(to, &to.repeat(k), 1);
        let inside = if axis == "endpoint" { padding } else { "" };
        unit = unit.replacen(
            r#"<w:moveFromRangeEnd w:id="10"/>"#,
            &format!(r#"<w:moveFromRangeEnd w:id="10">{inside}</w:moveFromRangeEnd>"#),
            1,
        );
        if axis == "shell" {
            unit = unit.replacen("</w:pPr>", &format!("</w:pPr>{padding}"), 1);
        }
        if axis == "adjacent" {
            unit = unit.replacen(
                "</w:p><w:moveFromRangeEnd",
                &format!("</w:p>{padding}<w:moveFromRangeEnd"),
                1,
            );
        }
        if repeated {
            for id in [20, 21, 22, 23] {
                unit = unit.replace(&format!(r#"w:id="{id}""#), r#"w:id="42""#);
            }
        }
        let opening = unit.split_once("<w:body>").unwrap().0;
        let body = unit
            .split_once("<w:body>")
            .unwrap()
            .1
            .strip_suffix("</w:body></w:document>")
            .unwrap();
        let mut bodies = String::new();
        for pair in 0..pairs {
            let mut next = body.to_owned();
            if pairs > 1 {
                next = next
                    .replace("F404-pair", &format!("F404-pair-{pair}"))
                    .replace(r#"w:id="10""#, &format!(r#"w:id="{}""#, 10 + pair * 2))
                    .replace(r#"w:id="11""#, &format!(r#"w:id="{}""#, 11 + pair * 2));
            }
            bodies.push_str(&next);
        }
        let declarations = (0..j)
            .map(|i| format!(r#" xmlns:n{i:02}="urn:j:{i:02}""#))
            .collect::<String>();
        let opening = format!("{}{declarations}>", opening.strip_suffix('>').unwrap());
        format!(
            "{opening}<w:body>{}{bodies}</w:body></w:document>",
            "<w:p><w:r><w:t>unrelated</w:t></w:r></w:p>".repeat(u)
        )
    }
    fn measure(source: &str, scope: RevisionScope<'_>) -> (usize, ParagraphMoveWork, Vec<usize>) {
        let tree = XmlTree::parse(source.as_bytes())
            .expect("A10 literal input parses before observations");
        let e = tree.elements.len();
        F404_MOVE_WORK.with(|work| {
            assert!(
                work.borrow_mut()
                    .replace(ParagraphMoveWork::default())
                    .is_none()
            )
        });
        let pairs = tree.qualified_paragraph_moves(Resolution::Accept, &scope);
        let work = F404_MOVE_WORK.with(|work| work.borrow_mut().take().unwrap());
        let counts = pairs
            .iter()
            .map(|pair| pair.revision_count)
            .collect::<Vec<_>>();
        println!("F404 A10 actual e={e} counts={counts:?} work={work:?}");
        (e, work, counts)
    }
    fn admitted(source: &str) -> Document {
        let mut seed = Document::new();
        seed.package
            .set_part("/word/document.xml", source.as_bytes().to_vec());
        let mut bytes = std::io::Cursor::new(Vec::new());
        seed.package
            .write_to(&mut bytes)
            .expect("A10 real package writes");
        Document::from_bytes(&bytes.into_inner()).expect("A10 real public package opens")
    }
    fn both(source: &str, k: usize, repeated: bool, pairs: usize) {
        let wanted_count = 2 * (k + 1) * pairs;
        for accept in [true, false] {
            let resolution = if accept {
                Resolution::Accept
            } else {
                Resolution::Reject
            };
            let scope = if repeated {
                RevisionScope::Id(42)
            } else {
                RevisionScope::All
            };
            let (private, count) = resolve_story_xml(source.as_bytes(), resolution, scope)
                .expect("A10 private supported resolution");
            assert_eq!(count, wanted_count);
            let mut document = admitted(source);
            assert_eq!(document.story_revisions().unwrap().len(), wanted_count);
            let actual = match (accept, repeated) {
                (true, false) => document.accept_all(),
                (false, false) => document.reject_all(),
                (true, true) => document.accept_revision_id(42),
                (false, true) => document.reject_revision_id(42),
            }
            .expect("A10 public supported resolution, not arbitrary Err");
            assert_eq!(actual, wanted_count);
            let words = if accept {
                vec![
                    "amber".to_owned(),
                    "cobalt".to_owned(),
                    "A".repeat(k),
                    "jade".to_owned(),
                ]
            } else {
                vec![
                    "amber".to_owned(),
                    "A".repeat(k),
                    "cobalt".to_owned(),
                    "jade".to_owned(),
                ]
            };
            let words = (0..pairs).flat_map(|_| words.clone()).collect::<Vec<_>>();
            assert_eq!(
                document
                    .paragraphs()
                    .iter()
                    .map(|p| p.text())
                    .collect::<Vec<_>>(),
                words
            );
            let saved = document.to_bytes().unwrap();
            let mut reopened =
                Document::from_bytes(&saved).expect("A10 real saved package reopens");
            assert_eq!(
                reopened
                    .paragraphs()
                    .iter()
                    .map(|p| p.text())
                    .collect::<Vec<_>>(),
                words
            );
            let package = oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(&saved)).unwrap();
            let public = package.get_part("/word/document.xml").unwrap();
            for xml in [&private[..], public] {
                let tree = XmlTree::parse(xml).unwrap();
                assert!(tree.elements.iter().all(|e| e.revision.is_none()));
                assert!(!tree.elements.iter().any(|e| e.word
                    && matches!(
                        e.local.as_str(),
                        "moveFromRangeStart"
                            | "moveFromRangeEnd"
                            | "moveToRangeStart"
                            | "moveToRangeEnd"
                    )));
                let styles = tree
                    .elements
                    .iter()
                    .enumerate()
                    .filter(|(_, e)| e.word && e.local == "pStyle")
                    .map(|(i, _)| {
                        let ppr = tree.elements[i].parent.unwrap();
                        let paragraph = tree.elements[ppr].parent.unwrap();
                        assert_eq!(
                            tree.word_attribute(paragraph, "rsidR").unwrap().as_deref(),
                            Some(if accept { "00000022" } else { "00000011" })
                        );
                        tree.word_attribute(i, "val").unwrap().unwrap()
                    })
                    .collect::<Vec<_>>();
                assert_eq!(
                    styles,
                    vec![if accept { "Destination" } else { "Source" }; pairs]
                );
                assert_eq!(
                    xml.windows(b"<x:keep x:val=\"unchanged\"/>".len())
                        .filter(|part| *part == b"<x:keep x:val=\"unchanged\"/>")
                        .count(),
                    pairs
                );
            }
            assert!(reopened.story_revisions().unwrap().is_empty());
            let before_repeat = reopened.to_bytes().unwrap();
            assert_eq!(
                if accept {
                    reopened.accept_all()
                } else {
                    reopened.reject_all()
                }
                .unwrap(),
                0
            );
            assert_eq!(reopened.to_bytes().unwrap(), before_repeat);
            let (again, count) =
                resolve_story_xml(&private, resolution, RevisionScope::All).unwrap();
            assert_eq!(count, 0);
            assert_eq!(again, private);
        }
    }
    for (k, wanted) in [(1, 4), (8, 18), (64, 130)] {
        let source = fixture(k, 0, 0, 1, "", "", false);
        let (e, work, counts) = measure(&source, RevisionScope::All);
        assert_eq!(e, 26 + 6 * k);
        assert_eq!(counts, [wanted]);
        assert_eq!(work.side_revision_counts, [k + 1, k + 1]);
        assert_eq!(work.revision_visits, wanted);
        assert_eq!(work.side_nodes, 10 + 6 * k);
        assert_eq!(work.scope_calls, 4 * (k + 1));
        assert_eq!(work.array_lengths, [e, e, e + 1]);
        assert_eq!(work.inventory, e);
        assert_eq!(work.child_edges, e - 1);
        assert_eq!(work.boundary_updates, e);
        assert_eq!(work.endpoints, 4);
        assert_eq!(work.endpoint_memberships, [2, 2, 2]);
        assert_eq!(work.endpoint_name_bytes, 36);
        assert_eq!(work.side_entries, 2);
        assert_eq!(work.collection_lengths, [2, 2, 2, 4, 1, 0, 1, 2]);
        assert_eq!(
            (
                work.property_peak,
                work.property_names_peak,
                work.run_names_peak
            ),
            (1, 2, 1)
        );
        both(&source, k, false, 1);
        println!("F404 A10 K{k} PASS actual count{wanted} private/public A/R, own shells, repeat0");
    }
    let repeated = fixture(64, 0, 0, 1, "", "", true);
    assert_eq!(measure(&repeated, RevisionScope::Id(42)).2, [130]);
    both(&repeated, 64, true, 1);
    for u in [0, 32, 256] {
        let source = fixture(64, u, 0, 1, "", "", false);
        let (e, work, counts) = measure(&source, RevisionScope::All);
        assert_eq!(e, 410 + 3 * u);
        assert_eq!(counts, [130]);
        assert_eq!(work.precheck, 7 + 3 * u);
        assert_eq!(work.inventory, e);
        assert_eq!(work.child_edges, e - 1);
        assert_eq!(work.side_nodes, 394);
        assert_eq!(work.scope_calls, 260);
        let no_endpoints = source
            .replace(
                r#"<w:moveFromRangeStart w:id="10" w:name="F404-pair"/>"#,
                "",
            )
            .replace(r#"<w:moveFromRangeEnd w:id="10"></w:moveFromRangeEnd>"#, "")
            .replace(r#"<w:moveToRangeStart w:id="11" w:name="F404-pair"/>"#, "")
            .replace(r#"<w:moveToRangeEnd w:id="11"/>"#, "");
        let (e0, empty, counts) = measure(&no_endpoints, RevisionScope::All);
        assert_eq!(e0, e - 4);
        assert!(counts.is_empty());
        assert_eq!(empty.precheck, e0);
        assert_eq!(empty.array_lengths, [0; 3]);
        assert_eq!(empty.collection_lengths, [0; 8]);
        assert_eq!(
            (
                empty.inventory,
                empty.child_edges,
                empty.endpoints,
                empty.attribute_calls,
                empty.side_entries
            ),
            (0, 0, 0, 0, 0)
        );
        assert!(empty.byte_calls.is_empty());
    }
    let source = fixture(1, 0, 0, 1, "", "", false);
    let one_endpoint = source
        .replace(r#"<w:moveFromRangeEnd w:id="10"></w:moveFromRangeEnd>"#, "")
        .replace(r#"<w:moveToRangeStart w:id="11" w:name="F404-pair"/>"#, "")
        .replace(r#"<w:moveToRangeEnd w:id="11"/>"#, "");
    let (e, work, counts) = measure(&one_endpoint, RevisionScope::All);
    assert_eq!(e, 29);
    assert!(counts.is_empty());
    assert_eq!(work.endpoints, 1);
    assert_eq!(work.array_lengths, [29, 29, 30]);
    assert_eq!(work.attribute_calls, 1);
    assert_eq!(work.side_entries, 0);
    assert_eq!(work.collection_lengths, [1, 0, 1, 1, 0, 0, 0, 1]);
    let overlapping = source
        .replace(r#"<w:moveFromRangeEnd w:id="10"></w:moveFromRangeEnd>"#, "")
        .replace(
            r#"<w:moveToRangeEnd w:id="11"/>"#,
            r#"<w:moveFromRangeEnd w:id="10"></w:moveFromRangeEnd><w:moveToRangeEnd w:id="11"/>"#,
        );
    let (e, work, counts) = measure(&overlapping, RevisionScope::All);
    assert_eq!(e, 32);
    assert!(counts.is_empty());
    assert_eq!(work.endpoints, 4);
    assert_eq!(work.overlap_steps, 2);
    assert_eq!(work.collection_lengths[5], 2);
    assert_eq!(work.attribute_calls, 4);
    assert_eq!(work.side_entries, 0);
    for (j, comparisons) in [(0, 14), (8, 630), (32, 7854)] {
        let source = fixture(1, 0, j, 1, "", "", false);
        let (e, work, counts) = measure(&source, RevisionScope::All);
        assert_eq!(e, 32);
        assert_eq!(counts, [4]);
        assert_eq!(work.attribute_calls, 14);
        assert_eq!(work.ancestor_visits, 58);
        assert_eq!(work.prefix_comparisons, comparisons);
        assert_eq!(work.cloned_bindings, 58 * (j + 2));
        let binding_bytes = 1 + WORD_NS.len() + 1 + "urn:F404:sentinel".len() + j * (3 + 8);
        assert_eq!(work.cloned_bytes, 58 * binding_bytes);
        assert_eq!(work.decoded_bytes, 111);
        assert_eq!(
            (work.scope_peak, work.attributes_peak, work.expanded_peak),
            (j + 2, 3, 3)
        );
        both(&source, 1, false, 1);
    }
    for pairs in [1, 2, 4] {
        let source = fixture(1, 0, 0, pairs, "", "", false);
        let (e, work, counts) = measure(&source, RevisionScope::All);
        assert_eq!(e, 2 + 30 * pairs);
        assert_eq!(counts, vec![4; pairs]);
        assert_eq!(work.inventory, e);
        assert_eq!(work.endpoints, 4 * pairs);
        assert_eq!(work.overlap_steps, 2 * pairs);
        assert_eq!(work.side_entries, 2 * pairs);
        assert_eq!(work.side_nodes, 16 * pairs);
        assert_eq!(work.attribute_calls, 14 * pairs);
        both(&source, 1, false, pairs);
    }
    for axis in ["endpoint", "shell", "adjacent"] {
        let mut baseline = None;
        for n in [0, 8, 256] {
            let source = fixture(1, 0, 0, 1, axis, &" ".repeat(n), false);
            let (e, work, counts) = measure(&source, RevisionScope::All);
            assert_eq!(e, 32);
            assert_eq!(counts, [4]);
            let visits = work
                .byte_calls
                .iter()
                .map(|(_, _, visits)| visits)
                .sum::<usize>();
            let zero = *baseline.get_or_insert(visits);
            assert_eq!(visits - zero, n);
            assert_eq!(
                work.byte_calls
                    .iter()
                    .filter(|(start, end, _)| end - start == n && n != 0)
                    .map(|(_, _, visits)| *visits)
                    .collect::<Vec<_>>(),
                if n == 0 { vec![] } else { vec![n] }
            );
            both(&source, 1, false, 1);
            println!("F404 A10 padding {axis}/{n} PASS actual byte visits{visits}");
        }
    }
    let negative = fixture(
        1,
        0,
        0,
        1,
        "adjacent",
        &format!("{}X{}", " ".repeat(8), " ".repeat(256)),
        false,
    );
    let (e, work, counts) = measure(&negative, RevisionScope::All);
    assert_eq!(e, 32);
    assert!(counts.is_empty());
    assert_eq!(work.side_entries, 1);
    assert_eq!(work.collection_lengths[6], 0);
    assert_eq!(
        work.byte_calls
            .iter()
            .filter(|(a, b, _)| b - a == 265)
            .map(|(_, _, n)| *n)
            .collect::<Vec<_>>(),
        [9]
    );
    assert_eq!(
        work.side_nodes, 0,
        "failed adjacent source gap prevents later subtree and destination walk"
    );
    let source = fixture(64, 0, 0, 1, "", "", false);
    for resolution in [Resolution::Accept, Resolution::Reject] {
        for scope in [
            RevisionScope::Author("Other"),
            date_scope("2027-01-01T00:00:00Z", "2027-01-02T00:00:00Z").unwrap(),
        ] {
            let (_, work, counts) = measure(&source, scope.clone());
            assert!(counts.is_empty());
            assert_eq!(work.side_entries, 1);
            assert_eq!(work.scope_calls, 1);
            assert_eq!(work.side_nodes, 0);
            let (output, count) = resolve_story_xml(source.as_bytes(), resolution, scope).unwrap();
            assert_eq!(count, 0);
            assert_eq!(output, source.as_bytes());
        }
        let mark = if matches!(resolution, Resolution::Accept) {
            20
        } else {
            22
        };
        assert_eq!(
            resolve_story_xml(source.as_bytes(), resolution, RevisionScope::Id(mark))
                .unwrap_err()
                .to_string(),
            "paragraph mark removal requires an adjacent paragraph"
        );
    }
    println!(
        "F404 A10 COMPLETE real K/U/J/pairs/padding/early-stop/repeated-ID/nonmatch/partial-scope controls"
    );
}

#[cfg(test)]
#[test]
fn paragraph_move_selection_keeps_incomplete_ranges_pending() {
    let source = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:pPr><w:pStyle w:val="Source"/><w:rPr><w:moveFrom w:id="20" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom></w:p><w:moveFromRangeEnd w:id="10"/><w:p><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/><w:rPr><w:moveTo w:id="22" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;

    let ids = HashSet::from([20, 21, 22, 23]);
    for resolution in [Resolution::Accept, Resolution::Reject] {
        let resolution_label = if matches!(resolution, Resolution::Accept) {
            "Accept"
        } else {
            "Reject"
        };
        for (label, scope) in [
            ("all", RevisionScope::All),
            ("author", RevisionScope::Author("F404")),
            (
                "inclusive-date",
                date_scope("2026-01-01T00:00:00Z", "2026-01-01T00:00:00Z").unwrap(),
            ),
            ("ids", RevisionScope::Ids(&ids)),
        ] {
            let tree = XmlTree::parse(source.as_bytes()).unwrap();
            assert_eq!(
                tree.qualified_paragraph_moves(resolution, &scope).len(),
                1,
                "{label}"
            );
            let (output, count) = resolve_story_xml(source.as_bytes(), resolution, scope)
                .expect("complete selector applies");
            assert_eq!(count, 4, "{label}");
            let expected = if matches!(resolution, Resolution::Accept) {
                vec!["amber", "cobalt", "A", "jade"]
            } else {
                vec!["amber", "A", "cobalt", "jade"]
            };
            assert_eq!(
                CT_Document::from_xml(&output)
                    .unwrap()
                    .body
                    .paragraphs()
                    .map(|p| p.text())
                    .collect::<Vec<_>>(),
                expected
            );
            let parsed = XmlTree::parse(&output).unwrap();
            assert!(parsed.elements.iter().all(|e| e.revision.is_none()));
            assert!(
                !parsed
                    .elements
                    .iter()
                    .any(|e| e.word && e.local.contains("Range"))
            );
            let mut seed = Document::new();
            seed.package
                .set_part("/word/document.xml", source.as_bytes().to_vec());
            let mut zip = std::io::Cursor::new(Vec::new());
            seed.package.write_to(&mut zip).unwrap();
            let mut public = Document::from_bytes(&zip.into_inner()).unwrap();
            let actual = match (matches!(resolution, Resolution::Accept), label) {
                (true, "all") => public.accept_all(),
                (false, "all") => public.reject_all(),
                (true, "author") => public.accept_revisions_by_author("F404"),
                (false, "author") => public.reject_revisions_by_author("F404"),
                (true, "inclusive-date") => public
                    .accept_revisions_in_date_range("2026-01-01T00:00:00Z", "2026-01-01T00:00:00Z"),
                (false, "inclusive-date") => public
                    .reject_revisions_in_date_range("2026-01-01T00:00:00Z", "2026-01-01T00:00:00Z"),
                (true, "ids") => public.accept_revision_ids(&ids),
                (false, "ids") => public.reject_revision_ids(&ids),
                _ => unreachable!(),
            };
            assert_eq!(actual.unwrap(), 4, "public {label}");
            let saved = public.to_bytes().unwrap();
            let mut reopened = Document::from_bytes(&saved).unwrap();
            assert_eq!(
                reopened
                    .paragraphs()
                    .iter()
                    .map(|p| p.text())
                    .collect::<Vec<_>>(),
                expected
            );
            assert!(reopened.story_revisions().unwrap().is_empty());
            assert_eq!(
                if matches!(resolution, Resolution::Accept) {
                    reopened.accept_all()
                } else {
                    reopened.reject_all()
                }
                .unwrap(),
                0
            );
            println!(
                "F404 A3 complete {label} {resolution_label} PASS count4 public/reopen/repeat0"
            );
        }
        for selected in [21, 23] {
            let (output, count) =
                resolve_story_xml(source.as_bytes(), resolution, RevisionScope::Id(selected))
                    .unwrap();
            assert_eq!(count, 1);
            let pending = XmlTree::parse(&output).unwrap();
            assert_eq!(
                pending
                    .elements
                    .iter()
                    .filter_map(|e| e.revision.as_ref().map(|m| m.id))
                    .collect::<Vec<_>>(),
                if selected == 21 {
                    vec![20, 22, 23]
                } else {
                    vec![20, 21, 22]
                }
            );
            let original = XmlTree::parse(source.as_bytes()).unwrap();
            let old_ranges = original
                .elements
                .iter()
                .filter(|e| e.word && e.local.contains("Range"))
                .map(|e| &source.as_bytes()[e.start..e.end])
                .collect::<Vec<_>>();
            let new_ranges = pending
                .elements
                .iter()
                .filter(|e| e.word && e.local.contains("Range"))
                .map(|e| &output[e.start..e.end])
                .collect::<Vec<_>>();
            assert_eq!(
                new_ranges, old_ranges,
                "partial content selection cannot retire endpoints"
            );
            println!(
                "F404 A3 content-only {selected} {resolution_label} PASS count1 four exact pending ranges"
            );
        }
        let mixed = source.replacen(
            "w:id=\"23\" w:author=\"F404\"",
            "w:id=\"23\" w:author=\"Other\"",
            1,
        );
        assert!(
            XmlTree::parse(mixed.as_bytes())
                .unwrap()
                .qualified_paragraph_moves(resolution, &RevisionScope::Author("F404"))
                .is_empty()
        );
        let error = resolve_story_xml(mixed.as_bytes(), resolution, RevisionScope::Author("F404"))
            .unwrap_err();
        assert_eq!(
            error.to_string(),
            "paragraph mark removal requires an adjacent paragraph"
        );
        let outside_date = source.replacen(
            "w:id=\"23\" w:author=\"F404\" w:date=\"2026-01-01T00:00:00Z\"",
            "w:id=\"23\" w:author=\"F404\" w:date=\"2026-01-02T00:00:00Z\"",
            1,
        );
        assert_eq!(
            resolve_story_xml(
                outside_date.as_bytes(),
                resolution,
                date_scope("2026-01-01T00:00:00Z", "2026-01-01T00:00:00Z").unwrap()
            )
            .unwrap_err()
            .to_string(),
            "paragraph mark removal requires an adjacent paragraph"
        );
    }
    println!("F404 A3 incomplete author/date predicates PASS exact old adjacency");
}

#[cfg(test)]
#[test]
fn paragraph_move_requires_unique_qualified_range_ownership() {
    let source = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:pPr><w:pStyle w:val="Source"/><w:rPr><w:moveFrom w:id="20" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom></w:p><w:moveFromRangeEnd w:id="10"/><w:p><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/><w:rPr><w:moveTo w:id="22" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;

    let from_end = r#"<w:moveFromRangeEnd w:id="10"/>"#;
    let to_end = r#"<w:moveToRangeEnd w:id="11"/>"#;
    let from_start = r#"<w:moveFromRangeStart w:id="10" w:name="F404-pair"/>"#;
    let legacy_missing_end_accept = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/></w:pPr><w:r><w:t>A</w:t></w:r></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;
    // One independent decision per input and direction, Accept then Reject.
    let legacy_success = [
        ("missing-source-start", [false, false]),
        ("missing-source-end", [true, false]),
        ("duplicate-end", [false, false]),
        ("duplicate-name", [false, false]),
        ("foreign-end", [false, false]),
        ("local-shadow", [false, false]),
        ("foreign-id", [false, false]),
        ("unknown-range-attribute", [false, false]),
        ("non-whitespace-end", [false, false]),
        ("crossed-ranges", [false, false]),
        ("bookmark-neighbor", [false, false]),
        ("permission-neighbor", [false, false]),
        ("comment-gap", [false, false]),
        ("pi-gap", [false, false]),
        ("opaque-shell", [false, false]),
        ("numbering-shell", [false, false]),
        ("section-shell", [false, false]),
        ("duplicate-style", [false, false]),
    ];
    let variants = vec![
        ("missing-source-start", source.replace(from_start, "")),
        ("missing-source-end", source.replace(from_end, "")),
        (
            "duplicate-end",
            source.replace(from_end, &format!("{from_end}{from_end}")),
        ),
        (
            "duplicate-name",
            source.replace(
                from_start,
                &format!("{from_start}<w:moveFromRangeStart w:id=\"12\" w:name=\"F404-pair\"/>"),
            ),
        ),
        (
            "foreign-end",
            source.replace(from_end, r#"<x:moveFromRangeEnd w:id="10"/>"#),
        ),
        (
            "local-shadow",
            source.replace(
                from_end,
                r#"<w:moveFromRangeEnd xmlns:w="urn:F404:foreign" w:id="10"/>"#,
            ),
        ),
        (
            "foreign-id",
            source.replace(from_end, r#"<w:moveFromRangeEnd x:id="10"/>"#),
        ),
        (
            "unknown-range-attribute",
            source.replace(
                from_start,
                r#"<w:moveFromRangeStart w:id="10" w:name="F404-pair" x:opaque="keep"/>"#,
            ),
        ),
        (
            "non-whitespace-end",
            source.replace(
                from_end,
                r#"<w:moveFromRangeEnd w:id="10">X</w:moveFromRangeEnd>"#,
            ),
        ),
        (
            "crossed-ranges",
            source
                .replace(from_end, "F404_SWAP_END")
                .replace(to_end, from_end)
                .replace("F404_SWAP_END", to_end),
        ),
        (
            "bookmark-neighbor",
            source.replace(
                from_end,
                &format!(r#"<w:bookmarkStart w:id="88" w:name="independent"/>{from_end}"#),
            ),
        ),
        (
            "permission-neighbor",
            source.replace(from_end, &format!(r#"<w:permStart w:id="88"/>{from_end}"#)),
        ),
        (
            "comment-gap",
            source.replace(from_end, &format!("<!--F404 independent-->{from_end}")),
        ),
        (
            "pi-gap",
            source.replace(from_end, &format!("<?f404 independent?>{from_end}")),
        ),
        (
            "opaque-shell",
            source.replacen("</w:pPr>", "</w:pPr><x:keep x:val=\"owned\"/>", 1),
        ),
        (
            "numbering-shell",
            source.replacen(
                "<w:pStyle w:val=\"Source\"/>",
                "<w:pStyle w:val=\"Source\"/><w:numPr><w:numId w:val=\"1\"/></w:numPr>",
                1,
            ),
        ),
        (
            "section-shell",
            source.replacen("</w:rPr></w:pPr>", "</w:rPr><w:sectPr/></w:pPr>", 1),
        ),
        (
            "duplicate-style",
            source.replacen(
                "<w:pStyle w:val=\"Source\"/>",
                "<w:pStyle w:val=\"Source\"/><w:pStyle w:val=\"Other\"/>",
                1,
            ),
        ),
    ];
    for (label, variant) in variants {
        let original = variant.as_bytes().to_vec();
        let tree = XmlTree::parse(&original)
            .expect("grammar input itself parses before old renderer decision");
        for resolution in [Resolution::Accept, Resolution::Reject] {
            let resolution_label = if matches!(resolution, Resolution::Accept) {
                "Accept"
            } else {
                "Reject"
            };
            assert!(
                tree.qualified_paragraph_moves(resolution, &RevisionScope::All)
                    .is_empty(),
                "{label}"
            );
            let expected_success = legacy_success
                .iter()
                .find(|(case, _)| *case == label)
                .expect("every grammar input has its explicit legacy decision")
                .1[usize::from(matches!(resolution, Resolution::Reject))];
            let actual = resolve_story_xml(&original, resolution, RevisionScope::All);
            if expected_success {
                assert_eq!(label, "missing-source-end");
                assert!(matches!(resolution, Resolution::Accept));
                let (output, count) = actual.expect(
                    "old generic adjacent merge remains successful when the source end is absent",
                );
                assert_eq!(
                    count, 4,
                    "four actual old selected mark/content occurrences"
                );
                assert_eq!(
                    output,
                    legacy_missing_end_accept.as_bytes(),
                    "independent complete old-renderer XML, no paired endpoint cleanup"
                );
                let resolved = XmlTree::parse(&output).unwrap();
                assert!(
                    resolved
                        .elements
                        .iter()
                        .all(|element| element.revision.is_none())
                );
                assert_eq!(
                    resolved
                        .elements
                        .iter()
                        .enumerate()
                        .filter(|(_, element)| element.word
                            && matches!(
                                element.local.as_str(),
                                "moveFromRangeStart"
                                    | "moveFromRangeEnd"
                                    | "moveToRangeStart"
                                    | "moveToRangeEnd"
                            ))
                        .map(|(index, element)| (
                            element.local.as_str(),
                            resolved.word_attribute(index, "id").unwrap()
                        ))
                        .collect::<Vec<_>>(),
                    vec![
                        ("moveFromRangeStart", Some("10".to_owned())),
                        ("moveToRangeStart", Some("11".to_owned())),
                        ("moveToRangeEnd", Some("11".to_owned()))
                    ]
                );
                let original_ranges = tree
                    .elements
                    .iter()
                    .filter(|element| {
                        element.word
                            && matches!(
                                element.local.as_str(),
                                "moveFromRangeStart"
                                    | "moveFromRangeEnd"
                                    | "moveToRangeStart"
                                    | "moveToRangeEnd"
                            )
                    })
                    .map(|element| &original[element.start..element.end])
                    .collect::<Vec<_>>();
                let retained_ranges = resolved
                    .elements
                    .iter()
                    .filter(|element| {
                        element.word
                            && matches!(
                                element.local.as_str(),
                                "moveFromRangeStart"
                                    | "moveFromRangeEnd"
                                    | "moveToRangeStart"
                                    | "moveToRangeEnd"
                            )
                    })
                    .map(|element| &output[element.start..element.end])
                    .collect::<Vec<_>>();
                assert_eq!(
                    retained_ranges, original_ranges,
                    "declined new proof cannot retire any input endpoint"
                );
                assert_eq!(
                    CT_Document::from_xml(&output)
                        .unwrap()
                        .body
                        .paragraphs()
                        .map(|paragraph| paragraph.text())
                        .collect::<Vec<_>>(),
                    vec!["amber", "cobalt", "A", "jade"]
                );
            } else {
                let error = actual.expect_err(
                    "this exact old removing-side next sibling is not an adjacent paragraph",
                );
                assert!(
                    matches!(&error,Error::Other(cause) if cause=="paragraph mark removal requires an adjacent paragraph")
                );
                assert_eq!(
                    error.to_string(),
                    "paragraph mark removal requires an adjacent paragraph",
                    "{label} {resolution_label}"
                );
            }
            assert_eq!(variant.as_bytes(), original, "immutable input");
            println!(
                "F404 A4 {label} {resolution_label} PASS proof declined and explicit legacy_success={expected_success}"
            );
        }
        let (unchanged, count) = resolve_story_xml(
            &original,
            Resolution::Accept,
            RevisionScope::Author("Nobody"),
        )
        .unwrap();
        assert_eq!(count, 0);
        assert_eq!(
            unchanged, original,
            "{label} unselected bytes including opaque/ranges remain exact"
        );
    }
    let supported = source.replacen(
        "</w:rPr></w:pPr>",
        "<w:rStyle w:val=\"Passive\"/><w:b w:val=\"off\"/><w:i/></w:rPr></w:pPr>",
        1,
    );
    for resolution in [Resolution::Accept, Resolution::Reject] {
        let resolution_label = if matches!(resolution, Resolution::Accept) {
            "Accept"
        } else {
            "Reject"
        };
        assert_eq!(
            XmlTree::parse(supported.as_bytes())
                .unwrap()
                .qualified_paragraph_moves(resolution, &RevisionScope::All)
                .len(),
            1
        );
        let (output, count) =
            resolve_story_xml(supported.as_bytes(), resolution, RevisionScope::All).unwrap();
        assert_eq!(count, 4);
        println!("F404 A4 finite passive shell {resolution_label} PASS count4");
        if matches!(resolution, Resolution::Reject) {
            assert!(
                output
                    .windows(b"<w:rStyle w:val=\"Passive\"/><w:b w:val=\"off\"/><w:i/>".len())
                    .any(|b| b == b"<w:rStyle w:val=\"Passive\"/><w:b w:val=\"off\"/><w:i/>")
            );
        }
    }
    let aliased=source.replacen(from_start,&format!(r#"<q:moveFromRangeStart xmlns:q="{WORD_NS}" xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du" w:id="10" w:name="F404-pair" w16du:dateUtc="2026-01-01T00:00:00Z"/>"#),1).replacen(from_end,&format!(r#"<moveFromRangeEnd xmlns="{WORD_NS}" w:id="10"/>"#),1);
    let default_payload=source.replacen("<w:r><w:delText>A</w:delText></w:r>",r#"<w:r xmlns="urn:F404:source-default"><w:delText>A</w:delText><keep p="literal&amp;opaque"/><!--F404 payload--><?f404 payload?></w:r>"#,1).replacen("<w:r><w:t>A</w:t></w:r>",r#"<w:r xmlns="urn:F404:destination-default"><w:t>A</w:t><keep p="literal&amp;opaque"/><!--F404 payload--><?f404 payload?></w:r>"#,1);
    for (label, fixture) in [
        ("qualified-alias-default-dateUtc", aliased),
        ("default-shadow-opaque-payload", default_payload),
    ] {
        for resolution in [Resolution::Accept, Resolution::Reject] {
            let tree = XmlTree::parse(fixture.as_bytes()).unwrap();
            assert_eq!(
                tree.qualified_paragraph_moves(resolution, &RevisionScope::All)
                    .len(),
                1
            );
            let (output, count) =
                resolve_story_xml(fixture.as_bytes(), resolution, RevisionScope::All).unwrap();
            assert_eq!(count, 4);
            let parsed = XmlTree::parse(&output).unwrap();
            assert!(parsed.elements.iter().all(|e| e.revision.is_none()));
            if label == "default-shadow-opaque-payload" {
                let payload_namespace = if matches!(resolution, Resolution::Accept) {
                    "urn:F404:destination-default"
                } else {
                    "urn:F404:source-default"
                };
                let keeps = parsed
                    .elements
                    .iter()
                    .enumerate()
                    .filter(|(index, e)| {
                        let prefix = e.name.split_once(':').map_or("", |(prefix, _)| prefix);
                        !e.word
                            && e.local == "keep"
                            && parsed
                                .source_scope(*index)
                                .iter()
                                .any(|(binding, uri)| binding == prefix && uri == payload_namespace)
                    })
                    .collect::<Vec<_>>();
                assert_eq!(
                    output
                        .windows(b"<x:keep x:val=\"unchanged\"/>".len())
                        .filter(|bytes| *bytes == b"<x:keep x:val=\"unchanged\"/>")
                        .count(),
                    1,
                    "the unrelated sentinel remains independently exact once"
                );
                assert_eq!(keeps.len(), 1);
                let scope = parsed
                    .source_scope(keeps[0].0)
                    .into_iter()
                    .collect::<HashMap<_, _>>();
                assert_eq!(
                    scope.get("").map(String::as_str),
                    Some(if matches!(resolution, Resolution::Accept) {
                        "urn:F404:destination-default"
                    } else {
                        "urn:F404:source-default"
                    })
                );
                assert_eq!(
                    &output[keeps[0].1.start..keeps[0].1.end],
                    b"<keep p=\"literal&amp;opaque\"/>"
                );
                assert!(
                    output
                        .windows(b"<!--F404 payload--><?f404 payload?>".len())
                        .any(|b| b == b"<!--F404 payload--><?f404 payload?>")
                );
            }
            println!(
                "F404 A4 {label} PASS count4 qualified ranges and retained namespace/opaque custody"
            );
        }
    }
}

#[cfg(test)]
#[test]
fn paragraph_move_uses_its_immediate_block_owner() {
    let source = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:pPr><w:pStyle w:val="Source"/><w:rPr><w:moveFrom w:id="20" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom></w:p><w:moveFromRangeEnd w:id="10"/><w:p><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/><w:rPr><w:moveTo w:id="22" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;

    let earlier = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/><w:rPr><w:moveTo w:id="22" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:pPr><w:pStyle w:val="Source"/><w:rPr><w:moveFrom w:id="20" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom></w:p><w:moveFromRangeEnd w:id="10"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;

    let pending = XmlTree::parse(earlier.as_bytes()).expect("Q1337 actual earlier-move XML");
    assert_eq!(
        pending
            .elements
            .iter()
            .filter_map(|e| e.revision.as_ref().map(|m| m.id))
            .collect::<Vec<_>>(),
        vec![22, 23, 20, 21]
    );
    let source_paragraph = pending
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| e.word && e.local == "p")
        .find_map(|(i, _)| {
            (pending.word_attribute(i, "rsidR").unwrap().as_deref() == Some("00000011"))
                .then_some(i)
        })
        .unwrap();
    let destination_paragraph = pending
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| e.word && e.local == "p")
        .find_map(|(i, _)| {
            (pending.word_attribute(i, "rsidR").unwrap().as_deref() == Some("00000022"))
                .then_some(i)
        })
        .unwrap();
    assert!(
        pending.elements[destination_paragraph].start < pending.elements[source_paragraph].start,
        "actual physical destination precedes source, independently of resolution choice"
    );
    assert_eq!(
        pending
            .elements
            .iter()
            .enumerate()
            .filter(|(_, e)| e.word
                && matches!(
                    e.local.as_str(),
                    "moveFromRangeStart"
                        | "moveFromRangeEnd"
                        | "moveToRangeStart"
                        | "moveToRangeEnd"
                ))
            .map(|(i, e)| (e.local.as_str(), pending.word_attribute(i, "id").unwrap()))
            .collect::<Vec<_>>(),
        vec![
            ("moveToRangeStart", Some("11".to_owned())),
            ("moveToRangeEnd", Some("11".to_owned())),
            ("moveFromRangeStart", Some("10".to_owned())),
            ("moveFromRangeEnd", Some("10".to_owned()))
        ]
    );
    let pending_bytes = earlier.as_bytes().to_vec();
    for (resolution, accepting, expected, retained_slot, retained_rsid, retained_style) in [
        (
            Resolution::Accept,
            true,
            vec!["amber", "A", "cobalt", "jade"],
            1,
            "00000022",
            "Destination",
        ),
        (
            Resolution::Reject,
            false,
            vec!["amber", "cobalt", "A", "jade"],
            2,
            "00000011",
            "Source",
        ),
    ] {
        let pairs = pending.qualified_paragraph_moves(resolution, &RevisionScope::All);
        assert_eq!(
            pairs.len(),
            1,
            "Q1337 actual earlier pair must qualify before rendering"
        );
        assert_eq!(
            pairs[0].removed,
            if accepting {
                source_paragraph
            } else {
                destination_paragraph
            }
        );
        assert_eq!(
            pairs[0].retained,
            if accepting {
                destination_paragraph
            } else {
                source_paragraph
            }
        );
        assert_eq!(pairs[0].revision_count, 4);
        assert_eq!(
            pairs[0]
                .ranges
                .iter()
                .copied()
                .collect::<HashSet<_>>()
                .len(),
            4
        );
        let (rendered, count) =
            resolve_story_xml(earlier.as_bytes(), resolution, RevisionScope::All)
                .expect("Q1337 private earlier-move resolution");
        assert_eq!(count, 4);
        assert_eq!(
            CT_Document::from_xml(&rendered)
                .unwrap()
                .body
                .paragraphs()
                .map(|p| p.text())
                .collect::<Vec<_>>(),
            expected
        );
        let mut seed = Document::new();
        seed.package
            .set_part("/word/document.xml", earlier.as_bytes().to_vec());
        let mut zip = std::io::Cursor::new(Vec::new());
        seed.package.write_to(&mut zip).unwrap();
        let input = zip.into_inner();
        let mut document =
            Document::from_bytes(&input).expect("Q1337 real earlier-move public package admission");
        assert_eq!(document.story_revisions().unwrap().len(), 4);
        assert_eq!(
            if accepting {
                document.accept_all()
            } else {
                document.reject_all()
            }
            .expect("Q1337 required earlier public resolution, not arbitrary Err"),
            4
        );
        assert_eq!(
            document
                .paragraphs()
                .iter()
                .map(|p| p.text())
                .collect::<Vec<_>>(),
            expected
        );
        assert!(document.story_revisions().unwrap().is_empty());
        let saved = document.to_bytes().unwrap();
        let mut reopened = Document::from_bytes(&saved).unwrap();
        assert_eq!(
            reopened
                .paragraphs()
                .iter()
                .map(|p| p.text())
                .collect::<Vec<_>>(),
            expected
        );
        assert!(reopened.story_revisions().unwrap().is_empty());
        let package = oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(&saved)).unwrap();
        let xml = package.get_part("/word/document.xml").unwrap();
        let tree = XmlTree::parse(xml).unwrap();
        let body = tree.direct_word_child(tree.root, "body").unwrap();
        let paragraphs = tree.elements[body]
            .children
            .iter()
            .copied()
            .filter(|i| tree.elements[*i].word && tree.elements[*i].local == "p")
            .collect::<Vec<_>>();
        assert_eq!(paragraphs.len(), 4);
        assert_eq!(
            tree.word_attribute(paragraphs[retained_slot], "rsidR")
                .unwrap()
                .as_deref(),
            Some(retained_rsid)
        );
        let styles = tree
            .elements
            .iter()
            .enumerate()
            .filter(|(_, e)| e.word && e.local == "pStyle")
            .map(|(i, _)| tree.word_attribute(i, "val").unwrap())
            .collect::<Vec<_>>();
        assert_eq!(styles, vec![Some(retained_style.to_owned())]);
        for neighbor in [
            r#"<w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p>"#,
            r#"<w:p><w:r><w:t>cobalt</w:t></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>jade</w:t></w:r></w:p>"#,
        ] {
            assert_eq!(
                xml.windows(neighbor.len())
                    .filter(|b| *b == neighbor.as_bytes())
                    .count(),
                1,
                "Q1337 each literal untouched neighbor/opaque owner remains exact once"
            );
            assert_eq!(
                rendered
                    .windows(neighbor.len())
                    .filter(|b| *b == neighbor.as_bytes())
                    .count(),
                1,
                "Q1337 private renderer preserves same neighbors"
            );
        }
        assert!(tree.elements.iter().all(|e| e.revision.is_none()));
        assert!(!tree.elements.iter().any(|e| e.word
            && matches!(
                e.local.as_str(),
                "moveFromRangeStart" | "moveFromRangeEnd" | "moveToRangeStart" | "moveToRangeEnd"
            )));
        let before_repeat = reopened.to_bytes().unwrap();
        assert_eq!(
            if accepting {
                reopened.accept_all()
            } else {
                reopened.reject_all()
            }
            .unwrap(),
            0
        );
        assert_eq!(
            reopened.to_bytes().unwrap(),
            before_repeat,
            "Q1337 repeat has no output delta"
        );
        assert_eq!(
            earlier.as_bytes(),
            pending_bytes,
            "input literal not rewritten by either renderer"
        );
        println!(
            "F404 Q1337 earlier accepting={accepting} PASS physical to-before-from, count4 own shell exact neighbors/reopen/repeat0"
        );
    }

    let body_start = source.find("<w:body>").unwrap() + "<w:body>".len();
    let body_end = source.find("</w:body>").unwrap();
    let inner = &source[body_start..body_end];
    let contexts = vec![
        (
            "block-control",
            format!(
                r#"<w:document xmlns:w="{WORD_NS}" xmlns:x="urn:F404:sentinel"><w:body><w:sdt><w:sdtPr/><w:sdtContent>{inner}</w:sdtContent></w:sdt></w:body></w:document>"#
            ),
        ),
        (
            "cell",
            format!(
                r#"<w:document xmlns:w="{WORD_NS}" xmlns:x="urn:F404:sentinel"><w:body><w:tbl><w:tr><w:tc>{inner}</w:tc></w:tr></w:tbl></w:body></w:document>"#
            ),
        ),
        (
            "header",
            format!(r#"<w:hdr xmlns:w="{WORD_NS}" xmlns:x="urn:F404:sentinel">{inner}</w:hdr>"#),
        ),
        (
            "footer",
            format!(r#"<w:ftr xmlns:w="{WORD_NS}" xmlns:x="urn:F404:sentinel">{inner}</w:ftr>"#),
        ),
        (
            "comment",
            format!(
                r#"<w:comments xmlns:w="{WORD_NS}" xmlns:x="urn:F404:sentinel"><w:comment w:id="1">{inner}</w:comment></w:comments>"#
            ),
        ),
        (
            "normal-footnote",
            format!(
                r#"<w:footnotes xmlns:w="{WORD_NS}" xmlns:x="urn:F404:sentinel"><w:footnote w:id="1">{inner}</w:footnote></w:footnotes>"#
            ),
        ),
        (
            "normal-endnote",
            format!(
                r#"<w:endnotes xmlns:w="{WORD_NS}" xmlns:x="urn:F404:sentinel"><w:endnote w:id="1">{inner}</w:endnote></w:endnotes>"#
            ),
        ),
        (
            "textbox",
            format!(
                r#"<w:txbxContent xmlns:w="{WORD_NS}" xmlns:x="urn:F404:sentinel">{inner}</w:txbxContent>"#
            ),
        ),
    ];
    for (label, fixture) in contexts {
        for resolution in [Resolution::Accept, Resolution::Reject] {
            let resolution_label = if matches!(resolution, Resolution::Accept) {
                "Accept"
            } else {
                "Reject"
            };
            let tree = XmlTree::parse(fixture.as_bytes()).unwrap();
            assert_eq!(
                tree.qualified_paragraph_moves(resolution, &RevisionScope::All)
                    .len(),
                1,
                "{label}"
            );
            let (output, count) =
                resolve_story_xml(fixture.as_bytes(), resolution, RevisionScope::All)
                    .expect("same admitted immediate block owner resolves");
            assert_eq!(count, 4, "{label}");
            let tree = XmlTree::parse(&output).unwrap();
            assert_eq!(
                tree.elements
                    .iter()
                    .filter(|e| e.word && e.local == "p")
                    .count(),
                4,
                "{label}"
            );
            assert!(tree.elements.iter().all(|e| e.revision.is_none()));
            assert!(
                !tree
                    .elements
                    .iter()
                    .any(|e| e.word && e.local.contains("Range"))
            );
            let text = tree
                .elements
                .iter()
                .filter(|e| e.word && matches!(e.local.as_str(), "t" | "delText"))
                .map(|e| e.snapshot_scalar.as_str())
                .collect::<Vec<_>>();
            assert_eq!(
                text,
                if matches!(resolution, Resolution::Accept) {
                    vec!["amber", "cobalt", "A", "jade"]
                } else {
                    vec!["amber", "A", "cobalt", "jade"]
                }
            );
            println!("F404 A5 {label} {resolution_label} PASS count4 own immediate owner");
        }
    }
    let from_start = inner.find("<w:moveFromRangeStart").unwrap();
    let from_end =
        inner.find("<w:moveFromRangeEnd").unwrap() + r#"<w:moveFromRangeEnd w:id="10"/>"#.len();
    let to_start = inner.find("<w:moveToRangeStart").unwrap();
    let to_end =
        inner.find("<w:moveToRangeEnd").unwrap() + r#"<w:moveToRangeEnd w:id="11"/>"#.len();
    let from = &inner[from_start..from_end];
    let to = &inner[to_start..to_end];
    for (label, fixture) in [
        (
            "different-cells",
            format!(
                r#"<w:document xmlns:w="{WORD_NS}"><w:body><w:tbl><w:tr><w:tc>{from}<w:p/></w:tc><w:tc>{to}<w:p/></w:tc></w:tr></w:tbl></w:body></w:document>"#
            ),
        ),
        (
            "different-notes",
            format!(
                r#"<w:footnotes xmlns:w="{WORD_NS}"><w:footnote w:id="1">{from}<w:p/></w:footnote><w:footnote w:id="2">{to}<w:p/></w:footnote></w:footnotes>"#
            ),
        ),
        (
            "different-textboxes",
            format!(
                r#"<w:document xmlns:w="{WORD_NS}"><w:body><w:p><w:r><w:drawing><w:txbxContent>{from}<w:p/></w:txbxContent><w:txbxContent>{to}<w:p/></w:txbxContent></w:drawing></w:r></w:p></w:body></w:document>"#
            ),
        ),
    ] {
        let tree = XmlTree::parse(fixture.as_bytes()).unwrap();
        for resolution in [Resolution::Accept, Resolution::Reject] {
            let resolution_label = if matches!(resolution, Resolution::Accept) {
                "Accept"
            } else {
                "Reject"
            };
            assert!(
                tree.qualified_paragraph_moves(resolution, &RevisionScope::All)
                    .is_empty(),
                "{label}"
            );
            assert_eq!(
                resolve_story_xml(fixture.as_bytes(), resolution, RevisionScope::All)
                    .unwrap_err()
                    .to_string(),
                "paragraph mark removal requires an adjacent paragraph",
                "{label}"
            );
            println!("F404 A5 different owner {label} {resolution_label} PASS old adjacency");
        }
    }
    let inline = format!(
        r#"<w:document xmlns:w="{WORD_NS}" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:sdt><w:sdtContent>{inner}</w:sdtContent></w:sdt></w:p></w:body></w:document>"#
    );
    let tree = XmlTree::parse(inline.as_bytes()).unwrap();
    assert!(
        tree.qualified_paragraph_moves(Resolution::Accept, &RevisionScope::All)
            .is_empty(),
        "inline control is not a block owner"
    );

    assert_eq!(
        resolve_story_xml(inline.as_bytes(), Resolution::Accept, RevisionScope::All)
            .unwrap_err()
            .to_string(),
        "paragraph mark removal requires an adjacent paragraph"
    );
    let row_only = format!(
        r#"<w:document xmlns:w="{WORD_NS}" xmlns:x="urn:F404:sentinel"><w:body><w:tbl><w:sdt><w:sdtContent>{inner}</w:sdtContent></w:sdt></w:tbl></w:body></w:document>"#
    );
    assert!(
        XmlTree::parse(row_only.as_bytes())
            .unwrap()
            .qualified_paragraph_moves(Resolution::Accept, &RevisionScope::All)
            .is_empty()
    );
    assert_eq!(
        resolve_story_xml(row_only.as_bytes(), Resolution::Accept, RevisionScope::All)
            .unwrap_err()
            .to_string(),
        "paragraph mark removal requires an adjacent paragraph"
    );
    let special = format!(
        r#"<w:footnotes xmlns:w="{WORD_NS}" xmlns:x="urn:F404:sentinel"><w:footnote w:id="-1" w:type="separator">{inner}</w:footnote></w:footnotes>"#
    );
    let mut special_tree = XmlTree::parse(special.as_bytes()).unwrap();
    special_tree.qualify_note_revisions().unwrap();
    for resolution in [Resolution::Accept, Resolution::Reject] {
        assert!(
            special_tree
                .qualified_paragraph_moves(resolution, &RevisionScope::All)
                .is_empty(),
            "special separator never gains the new normal-owner paired proof"
        );
        let error=resolve_story_xml(special.as_bytes(),resolution,RevisionScope::All).expect_err("existing direct special-note removing mark still meets its actual range-end sibling");
        assert!(
            matches!(&error,Error::Other(cause) if cause=="paragraph mark removal requires an adjacent paragraph")
        );
        assert_eq!(
            error.to_string(),
            "paragraph mark removal requires an adjacent paragraph"
        );
    }
    for (root, kind, ctype, reference) in [
        (
            "hdr",
            "header",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
            "headerReference",
        ),
        (
            "ftr",
            "footer",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml",
            "footerReference",
        ),
    ] {
        let name = format!("/word/{kind}404.xml");
        let related = format!(
            r#"<w:{root} xmlns:w="{WORD_NS}" xmlns:x="urn:F404:sentinel">{inner}</w:{root}>"#
        );
        let main = format!(
            r#"<w:document xmlns:w="{WORD_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:t>Main untouched</w:t></w:r></w:p><w:sectPr><w:{reference} w:type="default" r:id="rIdF404Related"/></w:sectPr></w:body></w:document>"#
        );
        let mut seed = Document::new();
        seed.package
            .set_part("/word/document.xml", main.into_bytes());
        seed.package.set_part(&name, related.into_bytes());
        seed.package.content_types.add_override(&name, ctype);
        seed.package
            .get_or_create_part_rels("/word/document.xml")
            .add_with_id(
                "rIdF404Related",
                &format!(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}"
                ),
                &format!("{kind}404.xml"),
            );
        let mut zip = std::io::Cursor::new(Vec::new());
        seed.package.write_to(&mut zip).unwrap();
        let input = zip.into_inner();
        for resolution in [Resolution::Accept, Resolution::Reject] {
            let resolution_label = if matches!(resolution, Resolution::Accept) {
                "Accept"
            } else {
                "Reject"
            };
            let mut doc = Document::from_bytes(&input).expect("actual related-part package opens");
            assert_eq!(doc.story_revisions().unwrap().len(), 4);
            assert_eq!(
                if matches!(resolution, Resolution::Accept) {
                    doc.accept_all()
                } else {
                    doc.reject_all()
                }
                .unwrap(),
                4
            );
            assert_eq!(doc.paragraph(0).unwrap().text(), "Main untouched");
            let saved = doc.to_bytes().unwrap();
            let mut reopened = Document::from_bytes(&saved).unwrap();
            assert!(reopened.story_revisions().unwrap().is_empty());
            let part = reopened
                .package
                .get_part(&name)
                .expect("actual related part retained");
            let parsed = XmlTree::parse(part).unwrap();
            assert_eq!(
                parsed
                    .elements
                    .iter()
                    .filter(|e| e.word && e.local == "p")
                    .count(),
                4
            );
            assert_eq!(
                parsed
                    .elements
                    .iter()
                    .filter(|e| e.word && matches!(e.local.as_str(), "t" | "delText"))
                    .map(|e| e.snapshot_scalar.as_str())
                    .collect::<Vec<_>>(),
                if matches!(resolution, Resolution::Accept) {
                    vec!["amber", "cobalt", "A", "jade"]
                } else {
                    vec!["amber", "A", "cobalt", "jade"]
                }
            );
            assert!(parsed.elements.iter().all(|e| e.revision.is_none()));
            assert!(
                !parsed
                    .elements
                    .iter()
                    .any(|e| e.word && e.local.contains("Range"))
            );

            assert_eq!(
                if matches!(resolution, Resolution::Accept) {
                    reopened.accept_all()
                } else {
                    reopened.reject_all()
                }
                .unwrap(),
                0
            );
            println!(
                "F404 A5 public related {kind} {resolution_label} PASS count4 main untouched/reopen/repeat0"
            );
        }
    }
}

#[cfg(test)]
#[test]
fn paragraph_move_does_not_skip_independent_boundaries() {
    let source = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:pPr><w:pStyle w:val="Source"/><w:rPr><w:moveFrom w:id="20" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom></w:p><w:moveFromRangeEnd w:id="10"/><w:p><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/><w:rPr><w:moveTo w:id="22" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;

    let table = r#"<w:tbl><w:tr><w:tc><w:p><w:r><w:t>table sentinel</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let deleted = table.replacen(
        "<w:tr>",
        r#"<w:tr><w:trPr><w:del w:id="90" w:author="F404"/></w:trPr>"#,
        1,
    );
    let middle = "<w:p><w:r><w:t>cobalt</w:t></w:r></w:p>";
    for (label, fixture, extra) in [
        ("retained", table.to_owned(), 0),
        ("row-deleted", deleted, 1),
    ] {
        let input = source.replacen(middle, &format!("{fixture}{middle}"), 1);
        for resolution in [Resolution::Accept, Resolution::Reject] {
            let resolution_label = if matches!(resolution, Resolution::Accept) {
                "Accept"
            } else {
                "Reject"
            };
            let tree = XmlTree::parse(input.as_bytes()).unwrap();
            assert_eq!(
                tree.qualified_paragraph_moves(resolution, &RevisionScope::All)
                    .len(),
                1
            );
            let (output, count) =
                resolve_story_xml(input.as_bytes(), resolution, RevisionScope::All).unwrap();
            assert_eq!(count, 4 + extra);
            let tree = XmlTree::parse(&output).unwrap();
            let expected_tables =
                usize::from(!(extra == 1 && matches!(resolution, Resolution::Accept)));
            assert_eq!(
                tree.elements
                    .iter()
                    .filter(|e| e.word && e.local == "tbl")
                    .count(),
                expected_tables
            );
            if expected_tables == 1 {
                assert!(
                    output.windows(table.len()).any(|b| b == table.as_bytes()),
                    "unrelated table bytes exact"
                );
            }
            assert!(
                !tree
                    .elements
                    .iter()
                    .any(|e| e.word && e.local.contains("Range"))
            );
            println!(
                "F404 A6 {label} {resolution_label} PASS tables{expected_tables} count{count}"
            );
        }
    }
    let ordinary = r#"<w:p><w:pPr><w:rPr><w:del w:id="91" w:author="F404"/></w:rPr></w:pPr><w:r><w:t>left</w:t></w:r></w:p>"#;
    let next = "<w:p><w:r><w:t>right</w:t></w:r></w:p>";
    let with_removed = format!(
        r#"<w:document xmlns:w="{WORD_NS}"><w:body>{ordinary}<w:tbl><w:tr><w:trPr><w:del w:id="90" w:author="F404"/></w:trPr><w:tc><w:p><w:r><w:t>gone table</w:t></w:r></w:p></w:tc></w:tr></w:tbl>{next}</w:body></w:document>"#
    );
    let (output, count) = resolve_story_xml(
        with_removed.as_bytes(),
        Resolution::Accept,
        RevisionScope::All,
    )
    .unwrap();
    assert_eq!(count, 2);
    assert_eq!(
        CT_Document::from_xml(&output)
            .unwrap()
            .body
            .paragraphs()
            .map(|p| p.text())
            .collect::<Vec<_>>(),
        vec!["leftright"]
    );
    let retained = format!(
        r#"<w:document xmlns:w="{WORD_NS}"><w:body>{ordinary}{table}{next}</w:body></w:document>"#
    );
    let error =
        resolve_story_xml(retained.as_bytes(), Resolution::Accept, RevisionScope::All).unwrap_err();
    assert_eq!(
        error.to_string(),
        "paragraph mark removal before a table requires a paragraph with no content left"
    );
    let terminal=source.replacen("<w:p><w:r><w:t>jade</w:t></w:r></w:p>",r#"<w:p><w:pPr><w:rPr><w:del w:id="91" w:author="F404"/></w:rPr></w:pPr><w:r><w:t>jade</w:t></w:r></w:p>"#,1);
    assert_eq!(
        resolve_story_xml(terminal.as_bytes(), Resolution::Accept, RevisionScope::All)
            .unwrap_err()
            .to_string(),
        "cannot remove the final paragraph mark"
    );
    let gap = source.replacen(
        "<w:p><w:r><w:t>cobalt",
        "\n<!--F404 outside pair--><?f404 outside?><w:p><w:r><w:t>cobalt",
        1,
    );
    for resolution in [Resolution::Accept, Resolution::Reject] {
        let resolution_label = if matches!(resolution, Resolution::Accept) {
            "Accept"
        } else {
            "Reject"
        };
        let (output, count) =
            resolve_story_xml(gap.as_bytes(), resolution, RevisionScope::All).unwrap();
        assert_eq!(count, 4);
        assert!(
            output
                .windows(b"\n<!--F404 outside pair--><?f404 outside?>".len())
                .any(|b| b == b"\n<!--F404 outside pair--><?f404 outside?>")
        );
        println!("F404 A6 outside raw gap {resolution_label} PASS exact comment/PI/whitespace");
    }
}

#[cfg(test)]
#[test]
fn paragraph_move_transports_only_qualified_retained_leaves() {
    let source = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:pPr><w:pStyle w:val="Source"/><w:rPr><w:moveFrom w:id="20" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom></w:p><w:moveFromRangeEnd w:id="10"/><w:p><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/><w:rPr><w:moveTo w:id="22" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;

    let source=source.replacen("<w:r><w:delText>A</w:delText></w:r>",r#"<w:r xmlns:x="urn:F404:source-leaf"><w:delText x:owner="source">A&amp;S</w:delText></w:r>"#,1)
        .replacen("<w:r><w:t>A</w:t></w:r>",r#"<w:r xmlns:x="urn:F404:destination-leaf"><w:t x:owner="destination">A&amp;D</w:t></w:r>"#,1);
    let tree = XmlTree::parse(source.as_bytes()).unwrap();
    let indexes = tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| e.word && matches!(e.local.as_str(), "t" | "delText"))
        .map(|(i, _)| i)
        .collect::<Vec<_>>();
    assert_eq!(indexes.len(), 5);
    let leaves = indexes
        .iter()
        .map(|i| tree.elements[*i].start..tree.elements[*i].end)
        .collect::<Vec<_>>();
    assert!(leaves.iter().all(|r| !r.is_empty()));
    for resolution in [Resolution::Accept, Resolution::Reject] {
        let resolution_label = if matches!(resolution, Resolution::Accept) {
            "Accept"
        } else {
            "Reject"
        };
        let plain = resolve_story_xml(source.as_bytes(), resolution, RevisionScope::All).unwrap();
        let (output, count, mapped) = resolve_story_xml_with_leaf_ranges(
            source.as_bytes(),
            resolution,
            RevisionScope::All,
            &leaves,
        )
        .unwrap();
        assert_eq!((output.clone(), count), plain);
        assert_eq!(count, 4);
        assert_eq!(mapped.len(), 5);
        let removed = if matches!(resolution, Resolution::Accept) {
            1
        } else {
            3
        };
        let parsed = XmlTree::parse(&output).unwrap();
        for (slot, range) in mapped.iter().enumerate() {
            if slot == removed {
                assert!(range.is_none(), "removed actual whole source leaf");
                continue;
            }
            let range = range
                .clone()
                .expect("retained actual scalar leaf has exact interval");
            let (index, leaf) = parsed
                .elements
                .iter()
                .enumerate()
                .find(|(_, e)| e.start == range.start && e.end == range.end)
                .unwrap();
            assert!(leaf.word && leaf.local == "t");
            assert_eq!(
                leaf.snapshot_scalar,
                match slot {
                    0 => "amber",
                    1 => "A&S",
                    2 => "cobalt",
                    3 => "A&D",
                    4 => "jade",
                    _ => unreachable!(),
                }
            );
            if matches!(slot, 1 | 3) {
                let scope = parsed
                    .source_scope(index)
                    .into_iter()
                    .collect::<HashMap<_, _>>();
                assert_eq!(
                    scope.get("x").map(String::as_str),
                    Some(if slot == 1 {
                        "urn:F404:source-leaf"
                    } else {
                        "urn:F404:destination-leaf"
                    })
                );
                assert!(
                    output[range]
                        .windows(b"A&amp;".len())
                        .any(|b| b == b"A&amp;")
                );
            } else {
                assert_eq!(&output[range], &source.as_bytes()[leaves[slot].clone()]);
            }
        }
        let bad = vec![leaves[0].clone(), leaves[0].clone()];
        assert_eq!(
            resolve_story_xml_with_leaf_ranges(
                source.as_bytes(),
                resolution,
                RevisionScope::All,
                &bad
            )
            .unwrap_err()
            .to_string(),
            "invalid or overlapping comparison leaf ranges"
        );
        let partial = std::iter::once(leaves[0].start + 1..leaves[0].end).collect::<Vec<_>>();
        assert_eq!(
            resolve_story_xml_with_leaf_ranges(
                source.as_bytes(),
                resolution,
                RevisionScope::All,
                &partial
            )
            .unwrap_err()
            .to_string(),
            "comparison leaf range is not a whole source element"
        );
        let paragraph = tree
            .elements
            .iter()
            .find(|e| e.word && e.local == "p")
            .unwrap();
        let owner = std::iter::once(paragraph.start..paragraph.end).collect::<Vec<_>>();
        assert_eq!(
            resolve_story_xml_with_leaf_ranges(
                source.as_bytes(),
                resolution,
                RevisionScope::All,
                &owner
            )
            .unwrap_err()
            .to_string(),
            "comparison range has no qualified text-leaf owner"
        );

        let competing=source.replacen("<w:body>",r#"<w:body><w:p><w:r><w:rPr><w:rPrChange w:id="88" w:author="F404"/></w:rPr><w:t>earlier malformed property</w:t></w:r></w:p>"#,1);
        assert_eq!(
            resolve_story_xml_with_leaf_ranges(
                competing.as_bytes(),
                resolution,
                RevisionScope::All,
                std::slice::from_ref(&(0..0))
            )
            .unwrap_err()
            .to_string(),
            "invalid or overlapping comparison leaf ranges",
            "old leaf setup precedes selected property and pair rendering"
        );
        println!(
            "F404 A7 {resolution_label} PASS five nonempty physical leaves retained/removed/namespace/offset and setup refusals"
        );
    }
}

#[cfg(test)]
#[test]
fn paragraph_move_keeps_independent_publication_root_transport() {
    let source = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:pPr><w:pStyle w:val="Source"/><w:rPr><w:moveFrom w:id="20" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom></w:p><w:moveFromRangeEnd w:id="10"/><w:p><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/><w:rPr><w:moveTo w:id="22" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;

    let runs = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> CUSTOM </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r xmlns:z="urn:F404:publication"><w:t z:owner="independent">published</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    for (resolution, kind) in [(Resolution::Accept, "ins"), (Resolution::Reject, "del")] {
        let resolution_label = if matches!(resolution, Resolution::Accept) {
            "Accept"
        } else {
            "Reject"
        };
        let fixture=source.replacen("<w:r><w:t>amber</w:t></w:r>",&format!(r#"<w:r><w:t>amber</w:t></w:r><w:{kind} w:id="80" w:author="F404">{runs}</w:{kind}>"#),1);
        let tree = XmlTree::parse(fixture.as_bytes()).unwrap();
        let parent = tree
            .elements
            .iter()
            .position(|e| e.revision.as_ref().is_some_and(|m| m.id == 80))
            .unwrap();
        let roots = tree.elements[parent]
            .children
            .iter()
            .map(|i| tree.elements[*i].start..tree.elements[*i].end)
            .collect::<Vec<_>>();
        assert_eq!(roots.len(), 5);
        assert!(roots.iter().all(|r| !r.is_empty()));
        let plain = resolve_story_xml(fixture.as_bytes(), resolution, RevisionScope::All).unwrap();
        let (output, count, mapped) = resolve_story_xml_with_publication_roots(
            fixture.as_bytes(),
            resolution,
            RevisionScope::All,
            80,
            &roots,
            None,
        )
        .unwrap();
        assert_eq!((output.clone(), count), plain);
        assert_eq!(count, 5);
        assert_eq!(mapped.len(), 5);
        for (old, new) in roots.iter().zip(&mapped) {
            let new = new
                .clone()
                .expect("all five actual independent field roots retained");
            assert_eq!(&output[new], &fixture.as_bytes()[old.clone()]);
        }
        let parsed = XmlTree::parse(&output).unwrap();
        assert!(parsed.elements.iter().all(|e| e.revision.is_none()));
        assert!(
            !parsed
                .elements
                .iter()
                .any(|e| e.word && e.local.contains("Range"))
        );
        assert_eq!(
            resolve_story_xml_with_publication_roots(
                fixture.as_bytes(),
                resolution,
                RevisionScope::All,
                81,
                &roots,
                None
            )
            .unwrap_err()
            .to_string(),
            "publication root belongs to another or discarded revision"
        );
        assert_eq!(
            resolve_story_xml_with_publication_roots(
                fixture.as_bytes(),
                resolution,
                RevisionScope::All,
                80,
                &roots[..4],
                None
            )
            .unwrap_err()
            .to_string(),
            "publication root coverage omits or duplicates an actual member"
        );
        let overlap = vec![roots[0].clone(), roots[0].clone()];
        assert_eq!(
            resolve_story_xml_with_publication_roots(
                fixture.as_bytes(),
                resolution,
                RevisionScope::All,
                80,
                &overlap,
                None
            )
            .unwrap_err()
            .to_string(),
            "invalid or overlapping publication roots"
        );

        let other = tree
            .elements
            .iter()
            .position(|e| e.revision.as_ref().is_some_and(|m| m.id == 21))
            .unwrap();
        let other_run = tree.elements[other].children[0];
        let cross = vec![
            roots[0].clone(),
            tree.elements[other_run].start..tree.elements[other_run].end,
        ];
        assert_eq!(
            resolve_story_xml_with_publication_roots(
                fixture.as_bytes(),
                resolution,
                RevisionScope::All,
                80,
                &cross,
                None
            )
            .unwrap_err()
            .to_string(),
            "publication roots cross actual revision owners"
        );
        let competing=fixture.replacen("<w:body>",r#"<w:body><w:p><w:r><w:rPr><w:rPrChange w:id="88" w:author="F404"/></w:rPr><w:t>earlier malformed property</w:t></w:r></w:p>"#,1);
        assert_eq!(
            resolve_story_xml_with_publication_roots(
                competing.as_bytes(),
                resolution,
                RevisionScope::All,
                80,
                std::slice::from_ref(&(0..0)),
                None
            )
            .unwrap_err()
            .to_string(),
            "invalid or overlapping publication roots",
            "old publication setup precedes selected property and pair rendering"
        );
        println!(
            "F404 A7 publication {resolution_label} PASS genuine full five-run field roots plus independent move count5"
        );
    }
}

#[cfg(test)]
#[test]
fn paragraph_move_failure_is_atomic_before_publication() {
    let source = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:F404:sentinel"><w:body><w:p><w:r><w:t>amber</w:t></w:r><x:keep x:val="unchanged"/></w:p><w:moveFromRangeStart w:id="10" w:name="F404-pair"/><w:p w:rsidR="00000011"><w:pPr><w:pStyle w:val="Source"/><w:rPr><w:moveFrom w:id="20" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveFrom w:id="21" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>A</w:delText></w:r></w:moveFrom></w:p><w:moveFromRangeEnd w:id="10"/><w:p><w:r><w:t>cobalt</w:t></w:r></w:p><w:moveToRangeStart w:id="11" w:name="F404-pair"/><w:p w:rsidR="00000022"><w:pPr><w:pStyle w:val="Destination"/><w:rPr><w:moveTo w:id="22" w:author="F404" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:moveTo w:id="23" w:author="F404" w:date="2026-01-01T00:00:00Z"><w:r><w:t>A</w:t></w:r></w:moveTo></w:p><w:moveToRangeEnd w:id="11"/><w:p><w:r><w:t>jade</w:t></w:r></w:p></w:body></w:document>"#;

    let malformed = r#"<w:p><w:r><w:rPr><w:rPrChange w:id="88" w:author="F404"/></w:rPr><w:t>held error paragraph</w:t></w:r></w:p>"#;
    for placement in ["before", "removed-payload"] {
        let fixture = if placement == "before" {
            source.replacen("<w:body>", &format!("<w:body>{malformed}"), 1)
        } else {
            source.replacen("<w:r><w:delText>A</w:delText></w:r>",r#"<w:r><w:rPr><w:rPrChange w:id="88" w:author="F404"/></w:rPr><w:delText>A</w:delText></w:r>"#,1)
        };
        for resolution in [Resolution::Accept, Resolution::Reject] {
            let resolution_label = if matches!(resolution, Resolution::Accept) {
                "Accept"
            } else {
                "Reject"
            };
            let mut seed = Document::new();
            seed.package
                .set_part("/word/document.xml", fixture.as_bytes().to_vec());
            let mut zip = std::io::Cursor::new(Vec::new());
            seed.package.write_to(&mut zip).unwrap();
            let mut document = Document::from_bytes(&zip.into_inner())
                .expect("malformed prior remains admitted pending model");
            let pending = document.story_revisions().unwrap();
            assert_eq!(pending.len(), 5);
            let before_parts = document.package.parts.clone();
            let before_rels = document
                .package
                .part_rels
                .iter()
                .map(|(name, rels)| (name.clone(), rels.to_xml().unwrap()))
                .collect::<HashMap<_, _>>();
            let before_types = document.package.content_types.to_xml().unwrap();
            let before_package_rels = document.package.package_rels.to_xml().unwrap();
            let held_model = document.document.clone();
            let held_part = std::sync::Arc::clone(
                document
                    .package
                    .get_part_shared("/word/document.xml")
                    .unwrap(),
            );
            let before_paragraphs = document
                .paragraphs()
                .iter()
                .map(|p| p.text())
                .collect::<Vec<_>>();
            let before_typed = document.document.to_xml().unwrap();
            let result = if matches!(resolution, Resolution::Accept) {
                document.accept_all()
            } else {
                document.reject_all()
            };
            assert_eq!(
                result.unwrap_err().to_string(),
                "selected property revision requires exactly one prior w:rPr value",
                "{placement} first old property error"
            );
            assert!(
                document.package.parts == before_parts,
                "every package part unchanged"
            );
            assert_eq!(
                document
                    .package
                    .part_rels
                    .iter()
                    .map(|(name, rels)| (name.clone(), rels.to_xml().unwrap()))
                    .collect::<HashMap<_, _>>(),
                before_rels
            );
            assert_eq!(
                document.package.content_types.to_xml().unwrap(),
                before_types
            );
            assert_eq!(
                document.package.package_rels.to_xml().unwrap(),
                before_package_rels
            );
            assert!(
                std::sync::Arc::ptr_eq(
                    &held_part,
                    document
                        .package
                        .get_part_shared("/word/document.xml")
                        .unwrap()
                ),
                "held actual package owner still live"
            );
            assert!(
                std::ptr::eq(&*held_model, &*document.document),
                "actual held shared typed model unchanged, no partial publication"
            );
            assert_eq!(held_model.to_xml().unwrap(), before_typed);
            assert_eq!(document.document.to_xml().unwrap(), before_typed);
            assert_eq!(
                document
                    .paragraphs()
                    .iter()
                    .map(|p| p.text())
                    .collect::<Vec<_>>(),
                before_paragraphs
            );
            assert_eq!(
                document
                    .story_revisions()
                    .unwrap()
                    .iter()
                    .map(|r| (r.id, r.kind))
                    .collect::<Vec<_>>(),
                pending.iter().map(|r| (r.id, r.kind)).collect::<Vec<_>>()
            );
            assert_eq!(
                document.accept_revisions_by_author("Nobody").unwrap(),
                0,
                "no failure poison/reset workaround"
            );
            if placement == "before" {
                let selected = HashSet::from([20, 21, 22, 23]);
                assert_eq!(
                    if matches!(resolution, Resolution::Accept) {
                        document.accept_revision_ids(&selected)
                    } else {
                        document.reject_revision_ids(&selected)
                    }
                    .unwrap(),
                    4,
                    "independent valid selection on same live object after refusal"
                );
                assert_eq!(
                    document
                        .story_revisions()
                        .unwrap()
                        .iter()
                        .map(|r| r.id)
                        .collect::<Vec<_>>(),
                    vec![88]
                );
                assert_eq!(
                    if matches!(resolution, Resolution::Accept) {
                        document.accept_revision_ids(&selected)
                    } else {
                        document.reject_revision_ids(&selected)
                    }
                    .unwrap(),
                    0
                );
                let saved = document.to_bytes().unwrap();
                let reopened = Document::from_bytes(&saved).unwrap();
                assert_eq!(reopened.story_revisions().unwrap().len(), 1);
                assert_eq!(
                    held_model.to_xml().unwrap(),
                    before_typed,
                    "held prepublication snapshot remains old after successful new commit"
                );
            }
            println!(
                "F404 A9 {placement} {resolution_label} PASS exact first cause and all-part/relations/types/held/live atomicity"
            );
        }
    }
}

#[cfg(test)]
#[test]
#[ignore = "private frozen Word fixture, mandatory LOCAL --ignored"]
fn word_paragraph_move_whole_donor_accept_frontier() {
    let path = std::env::var_os("F404_WORD_DONOR_DOCX")
        .expect("mandatory private frozen whole donor path");
    let bytes = std::fs::read(path).expect("private donor reads, no metadata dump");
    let hash = Sha256::digest(&bytes)
        .iter()
        .map(|b| format!("{b:02x}"))
        .collect::<String>();
    assert_eq!(
        hash,
        "7c2b7cae40687725d1c933b90843767cd2531bccced2530f523b062d71547642"
    );
    assert_eq!(bytes.len(), 15219);
    let input = oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(&bytes)).unwrap();
    let mut raw_archive = zip::ZipArchive::new(std::io::Cursor::new(&bytes))
        .expect("frozen donor ZIP opens for exactly three allowed raw members");
    for (name, expected) in [
        (
            "/word/document.xml",
            "a44054dc97012374f05b56db9c8fd0b7494ffb7894c5db4013118b8960a067f6",
        ),
        (
            "/word/footnotes.xml",
            "e23f8ce7fd26043bd7ccdf192b37d6c7e183098c88523e699e20d7b1f8baaee2",
        ),
        (
            "/word/_rels/document.xml.rels",
            "f1f89d1e0d4e24431e822b7d1a9626378327df2d90703623830f8cb79fc77e44",
        ),
    ] {
        let mut member = raw_archive
            .by_name(
                name.strip_prefix('/')
                    .expect("fixed raw member path has one OPC slash"),
            )
            .expect("exact allowed raw donor member exists");
        let mut raw = Vec::new();
        std::io::Read::read_to_end(&mut member, &mut raw).expect("exact raw donor member reads");
        assert_eq!(
            Sha256::digest(&raw)
                .iter()
                .map(|b| format!("{b:02x}"))
                .collect::<String>(),
            expected
        );
    }
    let note_tree = XmlTree::parse(input.get_part("/word/footnotes.xml").unwrap()).unwrap();
    let mut definitions = note_tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| e.word && e.local == "footnote")
        .map(|(i, _)| {
            note_tree
                .word_attribute(i, "id")
                .unwrap()
                .unwrap()
                .parse::<i32>()
                .unwrap()
        })
        .collect::<Vec<_>>();
    definitions.sort();
    assert_eq!(definitions, vec![-1, 0, 1, 2]);
    let rels = input.get_part_rels("/word/document.xml").unwrap();
    let footnote_edges = rels
        .items
        .iter()
        .filter(|r| {
            r.rel_type
                == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
        })
        .collect::<Vec<_>>();
    assert_eq!(footnote_edges.len(), 1);
    assert_eq!(footnote_edges[0].id, "rId4");
    assert!(footnote_edges[0].target_mode.is_none());
    assert_eq!(
        oxml_opc::OpcPackage::resolve_rel_target("/word/document.xml", &footnote_edges[0].target),
        "/word/footnotes.xml"
    );

    let pending_tree = XmlTree::parse(input.get_part("/word/document.xml").unwrap()).unwrap();
    let pending_body = pending_tree
        .direct_word_child(pending_tree.root, "body")
        .unwrap();
    let pending_paragraphs = pending_tree.elements[pending_body]
        .children
        .iter()
        .copied()
        .filter(|i| pending_tree.elements[*i].word && pending_tree.elements[*i].local == "p")
        .collect::<Vec<_>>();
    assert_eq!(pending_paragraphs.len(), 5);
    let ranges = pending_tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| {
            e.word
                && matches!(
                    e.local.as_str(),
                    "moveFromRangeStart"
                        | "moveFromRangeEnd"
                        | "moveToRangeStart"
                        | "moveToRangeEnd"
                )
        })
        .map(|(i, e)| {
            (
                e.local.clone(),
                pending_tree.word_attribute(i, "id").unwrap(),
                pending_tree.word_attribute(i, "name").unwrap(),
            )
        })
        .collect::<Vec<_>>();
    assert_eq!(
        ranges,
        vec![
            (
                "moveFromRangeStart".to_owned(),
                Some("1".to_owned()),
                Some("move246802267".to_owned())
            ),
            ("moveFromRangeEnd".to_owned(), Some("1".to_owned()), None),
            (
                "moveToRangeStart".to_owned(),
                Some("6".to_owned()),
                Some("move246802267".to_owned())
            ),
            ("moveToRangeEnd".to_owned(), Some("6".to_owned()), None)
        ]
    );
    let mut pending_positions = Vec::new();
    for (i, e) in pending_tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| e.word && e.local == "footnoteReference")
    {
        let mut at = e.parent;
        let owner = loop {
            let p = at.unwrap();
            if pending_tree.elements[p].word && pending_tree.elements[p].local == "p" {
                break p;
            }
            at = pending_tree.elements[p].parent;
        };
        let mut prefix = String::new();
        for (ti, t) in pending_tree.elements.iter().enumerate().filter(|(_, t)| {
            t.word && matches!(t.local.as_str(), "t" | "delText") && t.end <= e.start
        }) {
            if !pending_tree.semantic_element(ti) {
                continue;
            }
            let mut at = t.parent;
            while let Some(p) = at {
                if pending_tree.elements[p].word && pending_tree.elements[p].local == "p" {
                    if p == owner {
                        prefix.push_str(&t.snapshot_scalar);
                    }
                    break;
                }
                at = pending_tree.elements[p].parent;
            }
        }
        assert_eq!(prefix, "F392 sentence A carries its own note");
        pending_positions.push((
            pending_paragraphs.iter().position(|p| *p == owner).unwrap(),
            pending_tree
                .word_attribute(i, "id")
                .unwrap()
                .unwrap()
                .parse::<i32>()
                .unwrap(),
            prefix.chars().count(),
        ));
    }
    assert_eq!(pending_positions, vec![(1, 1, 36), (3, 2, 36)]);
    let mut document = Document::from_bytes(&bytes).expect("whole genuine donor public read");
    let mut ids = document
        .story_revisions()
        .unwrap()
        .iter()
        .map(|r| r.id)
        .collect::<Vec<_>>();
    ids.sort();
    assert_eq!(ids, vec![0, 2, 3, 4, 5, 7, 8, 9]);
    let before_parts = document.package.parts.clone();
    let held_model = document.document.clone();
    let held_main = std::sync::Arc::clone(
        document
            .package
            .get_part_shared("/word/document.xml")
            .unwrap(),
    );
    println!(
        "F404 A8 accept SETUP whole donor8 revisions, normal1/2, specials-1/0, internal rId4, exact private hashes"
    );
    let result = document.accept_all();
    if let Err(error) = &result {
        assert!(
            document.package.parts == before_parts,
            "whole-donor failure leaves all incoming package parts unchanged"
        );
        assert!(
            std::ptr::eq(&*held_model, &*document.document),
            "held typed model unchanged on actual failure"
        );
        assert!(std::sync::Arc::ptr_eq(
            &held_main,
            document
                .package
                .get_part_shared("/word/document.xml")
                .unwrap()
        ));
        let cause = error.to_string();
        for metadata_tree in [&pending_tree, &note_tree] {
            for (index, _) in metadata_tree.elements.iter().enumerate() {
                for key in ["author", "date"] {
                    if let Some(value) = metadata_tree.word_attribute(index, key).unwrap() {
                        assert!(
                            value.is_empty() || !cause.contains(&value),
                            "private metadata in error cause, stop without dumping it"
                        );
                    }
                }
            }
        }
        assert!(
            !cause.contains("<?"),
            "private processing instruction in cause, stop without dump"
        );
        println!("F404 A8 accept FRONTIER {cause}");
    }
    let count=result.expect("whole donor frontier requires Root classification on Err, not renderer LOCAL or full-donor success credit");
    assert_eq!(count, 8);
    assert!(document.story_revisions().unwrap().is_empty());
    assert_eq!(
        document
            .paragraphs()
            .iter()
            .map(|p| p.text())
            .collect::<Vec<_>>(),
        vec![
            "F392 unchanged leading sentinel, amber.",
            "F392 unchanged middle sentinel, cobalt.",
            "F392 sentence A carries its own note.",
            "F392 unchanged trailing sentinel, jade."
        ]
    );
    assert_eq!(
        document.footnotes(),
        vec![(
            2,
            "F392 note A, persistent identity two, apricot.".to_owned()
        )]
    );
    let saved = document.to_bytes().unwrap();
    let mut reopened = Document::from_bytes(&saved).unwrap();
    assert!(reopened.story_revisions().unwrap().is_empty());
    assert_eq!(
        reopened.footnotes(),
        vec![(
            2,
            "F392 note A, persistent identity two, apricot.".to_owned()
        )]
    );
    let raw = reopened.package.get_part("/word/document.xml").unwrap();
    let tree = XmlTree::parse(raw).unwrap();
    let body = tree.direct_word_child(tree.root, "body").unwrap();
    let paragraphs = tree.elements[body]
        .children
        .iter()
        .copied()
        .filter(|i| tree.elements[*i].word && tree.elements[*i].local == "p")
        .collect::<Vec<_>>();
    assert_eq!(paragraphs.len(), 4);
    let mut positions = Vec::new();
    for (i, e) in tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| e.word && e.local == "footnoteReference")
    {
        let mut at = e.parent;
        let owner = loop {
            let p = at.expect("reference has actual paragraph");
            if tree.elements[p].word && tree.elements[p].local == "p" {
                break p;
            }
            at = tree.elements[p].parent;
        };
        let slot = paragraphs.iter().position(|p| *p == owner).unwrap();
        let mut prefix = String::new();
        for (ti, t) in tree.elements.iter().enumerate().filter(|(_, t)| {
            t.word && matches!(t.local.as_str(), "t" | "delText") && t.end <= e.start
        }) {
            if !tree.semantic_element(ti) {
                continue;
            }
            let mut ancestor = t.parent;
            while let Some(p) = ancestor {
                if tree.elements[p].word && tree.elements[p].local == "p" {
                    if p == owner {
                        prefix.push_str(&t.snapshot_scalar);
                    }
                    break;
                }
                ancestor = tree.elements[p].parent;
            }
        }
        assert_eq!(prefix, "F392 sentence A carries its own note");
        positions.push((
            slot,
            tree.word_attribute(i, "id")
                .unwrap()
                .unwrap()
                .parse::<i32>()
                .unwrap(),
            prefix.chars().count(),
        ));
    }
    assert_eq!(
        positions,
        vec![(2, 2, 36)],
        "exact one current physical reference owner/offset, none outside"
    );
    let notes = XmlTree::parse(reopened.package.get_part("/word/footnotes.xml").unwrap()).unwrap();
    let mut physical = notes
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| e.word && e.local == "footnote")
        .map(|(i, _)| {
            notes
                .word_attribute(i, "id")
                .unwrap()
                .unwrap()
                .parse::<i32>()
                .unwrap()
        })
        .collect::<Vec<_>>();
    physical.sort();
    assert_eq!(physical, vec![-1, 0, 2]);
    assert!(tree.elements.iter().all(|e| e.revision.is_none()));
    assert!(notes.elements.iter().all(|e| e.revision.is_none()));
    assert!(
        !tree
            .elements
            .iter()
            .any(|e| e.word && e.local.contains("Range"))
    );
    assert_eq!(reopened.accept_all().unwrap(), 0);
    println!(
        "F404 A8 accept PASS actual Ok8 literal whole endpoint, physical definitions/reference36, save/reopen/repeat0"
    );
}

#[cfg(test)]
#[test]
#[ignore = "private frozen Word fixture, mandatory LOCAL --ignored"]
fn word_paragraph_move_whole_donor_reject_frontier() {
    let path = std::env::var_os("F404_WORD_DONOR_DOCX")
        .expect("mandatory private frozen whole donor path");
    let bytes = std::fs::read(path).expect("private donor reads, no metadata dump");
    let hash = Sha256::digest(&bytes)
        .iter()
        .map(|b| format!("{b:02x}"))
        .collect::<String>();
    assert_eq!(
        hash,
        "7c2b7cae40687725d1c933b90843767cd2531bccced2530f523b062d71547642"
    );
    assert_eq!(bytes.len(), 15219);
    let input = oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(&bytes)).unwrap();
    let mut raw_archive = zip::ZipArchive::new(std::io::Cursor::new(&bytes))
        .expect("frozen donor ZIP opens for exactly three allowed raw members");
    for (name, expected) in [
        (
            "/word/document.xml",
            "a44054dc97012374f05b56db9c8fd0b7494ffb7894c5db4013118b8960a067f6",
        ),
        (
            "/word/footnotes.xml",
            "e23f8ce7fd26043bd7ccdf192b37d6c7e183098c88523e699e20d7b1f8baaee2",
        ),
        (
            "/word/_rels/document.xml.rels",
            "f1f89d1e0d4e24431e822b7d1a9626378327df2d90703623830f8cb79fc77e44",
        ),
    ] {
        let mut member = raw_archive
            .by_name(
                name.strip_prefix('/')
                    .expect("fixed raw member path has one OPC slash"),
            )
            .expect("exact allowed raw donor member exists");
        let mut raw = Vec::new();
        std::io::Read::read_to_end(&mut member, &mut raw).expect("exact raw donor member reads");
        assert_eq!(
            Sha256::digest(&raw)
                .iter()
                .map(|b| format!("{b:02x}"))
                .collect::<String>(),
            expected
        );
    }
    let note_tree = XmlTree::parse(input.get_part("/word/footnotes.xml").unwrap()).unwrap();
    let mut definitions = note_tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| e.word && e.local == "footnote")
        .map(|(i, _)| {
            note_tree
                .word_attribute(i, "id")
                .unwrap()
                .unwrap()
                .parse::<i32>()
                .unwrap()
        })
        .collect::<Vec<_>>();
    definitions.sort();
    assert_eq!(definitions, vec![-1, 0, 1, 2]);
    let rels = input.get_part_rels("/word/document.xml").unwrap();
    let footnote_edges = rels
        .items
        .iter()
        .filter(|r| {
            r.rel_type
                == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
        })
        .collect::<Vec<_>>();
    assert_eq!(footnote_edges.len(), 1);
    assert_eq!(footnote_edges[0].id, "rId4");
    assert!(footnote_edges[0].target_mode.is_none());
    assert_eq!(
        oxml_opc::OpcPackage::resolve_rel_target("/word/document.xml", &footnote_edges[0].target),
        "/word/footnotes.xml"
    );

    let pending_tree = XmlTree::parse(input.get_part("/word/document.xml").unwrap()).unwrap();
    let pending_body = pending_tree
        .direct_word_child(pending_tree.root, "body")
        .unwrap();
    let pending_paragraphs = pending_tree.elements[pending_body]
        .children
        .iter()
        .copied()
        .filter(|i| pending_tree.elements[*i].word && pending_tree.elements[*i].local == "p")
        .collect::<Vec<_>>();
    assert_eq!(pending_paragraphs.len(), 5);
    let ranges = pending_tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| {
            e.word
                && matches!(
                    e.local.as_str(),
                    "moveFromRangeStart"
                        | "moveFromRangeEnd"
                        | "moveToRangeStart"
                        | "moveToRangeEnd"
                )
        })
        .map(|(i, e)| {
            (
                e.local.clone(),
                pending_tree.word_attribute(i, "id").unwrap(),
                pending_tree.word_attribute(i, "name").unwrap(),
            )
        })
        .collect::<Vec<_>>();
    assert_eq!(
        ranges,
        vec![
            (
                "moveFromRangeStart".to_owned(),
                Some("1".to_owned()),
                Some("move246802267".to_owned())
            ),
            ("moveFromRangeEnd".to_owned(), Some("1".to_owned()), None),
            (
                "moveToRangeStart".to_owned(),
                Some("6".to_owned()),
                Some("move246802267".to_owned())
            ),
            ("moveToRangeEnd".to_owned(), Some("6".to_owned()), None)
        ]
    );
    let mut pending_positions = Vec::new();
    for (i, e) in pending_tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| e.word && e.local == "footnoteReference")
    {
        let mut at = e.parent;
        let owner = loop {
            let p = at.unwrap();
            if pending_tree.elements[p].word && pending_tree.elements[p].local == "p" {
                break p;
            }
            at = pending_tree.elements[p].parent;
        };
        let mut prefix = String::new();
        for (ti, t) in pending_tree.elements.iter().enumerate().filter(|(_, t)| {
            t.word && matches!(t.local.as_str(), "t" | "delText") && t.end <= e.start
        }) {
            if !pending_tree.semantic_element(ti) {
                continue;
            }
            let mut at = t.parent;
            while let Some(p) = at {
                if pending_tree.elements[p].word && pending_tree.elements[p].local == "p" {
                    if p == owner {
                        prefix.push_str(&t.snapshot_scalar);
                    }
                    break;
                }
                at = pending_tree.elements[p].parent;
            }
        }
        assert_eq!(prefix, "F392 sentence A carries its own note");
        pending_positions.push((
            pending_paragraphs.iter().position(|p| *p == owner).unwrap(),
            pending_tree
                .word_attribute(i, "id")
                .unwrap()
                .unwrap()
                .parse::<i32>()
                .unwrap(),
            prefix.chars().count(),
        ));
    }
    assert_eq!(pending_positions, vec![(1, 1, 36), (3, 2, 36)]);
    let mut document = Document::from_bytes(&bytes).expect("whole genuine donor public read");
    let mut ids = document
        .story_revisions()
        .unwrap()
        .iter()
        .map(|r| r.id)
        .collect::<Vec<_>>();
    ids.sort();
    assert_eq!(ids, vec![0, 2, 3, 4, 5, 7, 8, 9]);
    let before_parts = document.package.parts.clone();
    let held_model = document.document.clone();
    let held_main = std::sync::Arc::clone(
        document
            .package
            .get_part_shared("/word/document.xml")
            .unwrap(),
    );
    println!(
        "F404 A8 reject SETUP whole donor8 revisions, normal1/2, specials-1/0, internal rId4, exact private hashes"
    );
    let result = document.reject_all();
    if let Err(error) = &result {
        assert!(
            document.package.parts == before_parts,
            "whole-donor failure leaves all incoming package parts unchanged"
        );
        assert!(
            std::ptr::eq(&*held_model, &*document.document),
            "held typed model unchanged on actual failure"
        );
        assert!(std::sync::Arc::ptr_eq(
            &held_main,
            document
                .package
                .get_part_shared("/word/document.xml")
                .unwrap()
        ));
        let cause = error.to_string();
        for metadata_tree in [&pending_tree, &note_tree] {
            for (index, _) in metadata_tree.elements.iter().enumerate() {
                for key in ["author", "date"] {
                    if let Some(value) = metadata_tree.word_attribute(index, key).unwrap() {
                        assert!(
                            value.is_empty() || !cause.contains(&value),
                            "private metadata in error cause, stop without dumping it"
                        );
                    }
                }
            }
        }
        assert!(
            !cause.contains("<?"),
            "private processing instruction in cause, stop without dump"
        );
        println!("F404 A8 reject FRONTIER {cause}");
    }
    let count=result.expect("whole donor frontier requires Root classification on Err, not renderer LOCAL or full-donor success credit");
    assert_eq!(count, 8);
    assert!(document.story_revisions().unwrap().is_empty());
    assert_eq!(
        document
            .paragraphs()
            .iter()
            .map(|p| p.text())
            .collect::<Vec<_>>(),
        vec![
            "F392 unchanged leading sentinel, amber.",
            "F392 sentence A carries its own note.",
            "F392 unchanged middle sentinel, cobalt.",
            "F392 unchanged trailing sentinel, jade."
        ]
    );
    assert_eq!(
        document.footnotes(),
        vec![(
            1,
            "F392 note A, persistent identity two, apricot.".to_owned()
        )]
    );
    let saved = document.to_bytes().unwrap();
    let mut reopened = Document::from_bytes(&saved).unwrap();
    assert!(reopened.story_revisions().unwrap().is_empty());
    assert_eq!(
        reopened.footnotes(),
        vec![(
            1,
            "F392 note A, persistent identity two, apricot.".to_owned()
        )]
    );
    let raw = reopened.package.get_part("/word/document.xml").unwrap();
    let tree = XmlTree::parse(raw).unwrap();
    let body = tree.direct_word_child(tree.root, "body").unwrap();
    let paragraphs = tree.elements[body]
        .children
        .iter()
        .copied()
        .filter(|i| tree.elements[*i].word && tree.elements[*i].local == "p")
        .collect::<Vec<_>>();
    assert_eq!(paragraphs.len(), 4);
    let mut positions = Vec::new();
    for (i, e) in tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| e.word && e.local == "footnoteReference")
    {
        let mut at = e.parent;
        let owner = loop {
            let p = at.expect("reference has actual paragraph");
            if tree.elements[p].word && tree.elements[p].local == "p" {
                break p;
            }
            at = tree.elements[p].parent;
        };
        let slot = paragraphs.iter().position(|p| *p == owner).unwrap();
        let mut prefix = String::new();
        for (ti, t) in tree.elements.iter().enumerate().filter(|(_, t)| {
            t.word && matches!(t.local.as_str(), "t" | "delText") && t.end <= e.start
        }) {
            if !tree.semantic_element(ti) {
                continue;
            }
            let mut ancestor = t.parent;
            while let Some(p) = ancestor {
                if tree.elements[p].word && tree.elements[p].local == "p" {
                    if p == owner {
                        prefix.push_str(&t.snapshot_scalar);
                    }
                    break;
                }
                ancestor = tree.elements[p].parent;
            }
        }
        assert_eq!(prefix, "F392 sentence A carries its own note");
        positions.push((
            slot,
            tree.word_attribute(i, "id")
                .unwrap()
                .unwrap()
                .parse::<i32>()
                .unwrap(),
            prefix.chars().count(),
        ));
    }
    assert_eq!(
        positions,
        vec![(1, 1, 36)],
        "exact one current physical reference owner/offset, none outside"
    );
    let notes = XmlTree::parse(reopened.package.get_part("/word/footnotes.xml").unwrap()).unwrap();
    let mut physical = notes
        .elements
        .iter()
        .enumerate()
        .filter(|(_, e)| e.word && e.local == "footnote")
        .map(|(i, _)| {
            notes
                .word_attribute(i, "id")
                .unwrap()
                .unwrap()
                .parse::<i32>()
                .unwrap()
        })
        .collect::<Vec<_>>();
    physical.sort();
    assert_eq!(physical, vec![-1, 0, 1]);
    assert!(tree.elements.iter().all(|e| e.revision.is_none()));
    assert!(notes.elements.iter().all(|e| e.revision.is_none()));
    assert!(
        !tree
            .elements
            .iter()
            .any(|e| e.word && e.local.contains("Range"))
    );
    assert_eq!(reopened.reject_all().unwrap(), 0);
    println!(
        "F404 A8 reject PASS actual Ok8 literal whole endpoint, physical definitions/reference36, save/reopen/repeat0"
    );
}

#[cfg(test)]
#[test]
fn q3353_public_prior_opaque_order_and_cardinality_survive_reject() {
    const OPAQUE: &str = r#"<x:opaque x:token="literal"/>"#;
    fn document(properties: &str, count: usize, story: &str) -> (Document, String) {
        let mut seed = Document::new();
        let mut package =
            oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(seed.to_bytes().unwrap()))
                .unwrap();
        let attributes = if count > 0 {
            r#" xmlns:x="urn:q3336:opaque" x:keep="A&amp;B""#
        } else {
            ""
        };
        let paragraph = format!(
            r#"<w:p w:rsidR="00112233"><w:pPr{attributes}>{}{properties}</w:pPr><w:r><w:t>same</w:t></w:r></w:p>"#,
            OPAQUE.repeat(count)
        );
        let (body, owner) = if story == "main" {
            (paragraph, seed.doc_part_name.clone())
        } else {
            let root = if story == "header" { "hdr" } else { "ftr" };
            let owner = format!("/word/{story}1.xml");
            package.set_part(
                &owner,
                format!(r#"<w:{root} xmlns:w="{WORD_NS}">{paragraph}</w:{root}>"#).into_bytes(),
            );
            package.content_types.add_override(
                &owner,
                &format!(
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.{story}+xml"
                ),
            );
            package.get_or_create_part_rels(&seed.doc_part_name).items.push(oxml_opc::relationship::Relationship {
                id: "selectedStory".into(),
                rel_type: format!("http://schemas.openxmlformats.org/officeDocument/2006/relationships/{story}"),
                target: format!("{story}1.xml"), target_mode: None,
            });
            (
                format!(
                    r#"<w:p><w:r><w:t>main</w:t></w:r></w:p><w:sectPr><w:{story}Reference w:type="default" r:id="selectedStory"/></w:sectPr>"#
                ),
                owner,
            )
        };
        let xml = format!(
            r#"<w:document xmlns:w="{WORD_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>{body}</w:body></w:document>"#
        );
        package.set_part(&seed.doc_part_name, xml.into_bytes());
        let mut output = std::io::Cursor::new(Vec::new());
        package.write_to(&mut output).unwrap();
        (Document::from_bytes(output.get_ref()).unwrap(), owner)
    }
    for story in ["main", "header", "footer"] {
        for count in [1usize, 2] {
            let (mut original, owner) = document("<w:keepNext/>", count, story);
            if story == "main" && count == 1 {
                let part = original.package.get_part(&owner).unwrap();
                assert_eq!(part.len(), 348);
                assert_eq!(
                    Sha256::digest(part)
                        .iter()
                        .map(|byte| format!("{byte:02x}"))
                        .collect::<String>(),
                    "0f2116195a2b561f204a0dd26b8d46c96381c894ef7498cb7c9439eb85e934e7",
                    "exact original Run15 input"
                );
            }
            let original_bytes = original.to_bytes().unwrap();
            let (mut edited, _) = document(r#"<w:jc w:val="center"/>"#, 0, story);
            let edited_bytes = edited.to_bytes().unwrap();
            let diagnostics = original
                .compare(&edited, "Ada", "2026-09-25T09:00:00Z")
                .unwrap();
            assert_eq!(
                diagnostics.len(),
                1,
                "source-only opaque difference remains a warning"
            );
            let first = std::str::from_utf8(original.package.get_part(&owner).unwrap()).unwrap();
            assert_eq!(
                first.matches(OPAQUE).count(),
                count * 2,
                "current plus genuine complete prior"
            );
            assert!(first.contains(r#"<w:jc w:val="center"/>"#), "{first}");
            let tracked = original.to_bytes().unwrap();
            for reject in [false, true] {
                let mut resolved = Document::from_bytes(&tracked).unwrap();
                if reject {
                    assert_eq!(resolved.reject_all().unwrap(), 1);
                } else {
                    assert_eq!(resolved.accept_all().unwrap(), 1);
                }
                let saved = resolved.to_bytes().unwrap();
                let mut reopened = Document::from_bytes(&saved).unwrap();
                let xml = reopened.package.get_part(&owner).unwrap();
                let text = std::str::from_utf8(xml).unwrap();
                assert!(
                    text.contains(r#"x:keep="A&amp;B""#),
                    "{story}/{count}/{reject}: {text}"
                );
                let tree = XmlTree::parse(xml).unwrap();
                let paragraph = tree
                    .elements
                    .iter()
                    .position(|element| element.word && element.local == "p")
                    .unwrap();
                let properties = tree.direct_word_child(paragraph, "pPr").unwrap();
                let children = tree.elements[properties]
                    .children
                    .iter()
                    .map(|index| {
                        let child = &tree.elements[*index];
                        std::str::from_utf8(&tree.source[child.start..child.end])
                            .unwrap()
                            .to_owned()
                    })
                    .collect::<Vec<_>>();
                let mut expected_children = vec![OPAQUE.to_owned(); count];
                expected_children.push(if reject {
                    "<w:keepNext/>".to_owned()
                } else {
                    r#"<w:jc w:val="center"/>"#.to_owned()
                });
                assert_eq!(children, expected_children, "{story}/{count}/{reject}");
                assert!(reopened.story_revisions().unwrap().is_empty());
                let expected = if reject {
                    Document::from_bytes(&original_bytes).unwrap()
                } else {
                    document(r#"<w:jc w:val="center"/>"#, count, story).0
                };
                assert!(
                    reopened
                        .compare(&expected, "check", "2026-09-25T09:01:00Z")
                        .unwrap()
                        .is_empty(),
                    "{story}/{count}/{reject}"
                );
            }
            assert_eq!(edited.to_bytes().unwrap(), edited_bytes);
        }
    }
}

#[cfg(test)]
#[test]
fn q3353_complete_opaque_overlay_refuses_partial_scope_gap_and_revision_proofs() {
    const A: &str = r#"<x:opaque x:token="literal"/>"#;
    const B: &str = r#"<x:second x:token="other"/>"#;
    let fixture = |current: &str, prior: &str, prior_scope: &str, extra: &str| {
        format!(
            r#"<w:document xmlns:w="{WORD_NS}" xmlns:x="urn:opaque" xmlns:q="urn:opaque"><w:body><w:p><w:pPr>{current}<w:jc w:val="center"/>{extra}<w:pPrChange w:id="17" w:author="Ada"><w:pPr{prior_scope}>{prior}<w:keepNext/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>same</w:t></w:r></w:p></w:body></w:document>"#
        )
    };
    for (name, current, prior, scope, expected_proof, expected_count) in [
        ("one", A.to_owned(), A.to_owned(), "", true, 1usize),
        ("duplicates", A.repeat(2), A.repeat(2), "", true, 2),
        ("current-only", A.to_owned(), String::new(), "", false, 1),
        ("prior-only", String::new(), A.to_owned(), "", false, 1),
        ("different-count", A.repeat(2), A.to_owned(), "", false, 3),
        (
            "different-order",
            format!("{A}{B}"),
            format!("{B}{A}"),
            "",
            false,
            4,
        ),
        (
            "different-quotes",
            A.replace('"', "'"),
            A.to_owned(),
            "",
            false,
            2,
        ),
        (
            "different-meaning",
            A.to_owned(),
            A.to_owned(),
            r#" xmlns:x="urn:other""#,
            false,
            2,
        ),
        ("alias", A.replace("x:", "q:"), A.to_owned(), "", false, 2),
        (
            "material-gap",
            format!("<!--material-->{A}"),
            format!("<!--material-->{A}"),
            "",
            false,
            2,
        ),
    ] {
        let source = fixture(&current, &prior, scope, "");
        let before = source.clone();
        let tree = XmlTree::parse(source.as_bytes()).unwrap();
        let owner = tree
            .elements
            .iter()
            .position(|element| element.word && element.local == "pPr")
            .unwrap();
        let change = tree.direct_word_child(owner, "pPrChange").unwrap();
        let prior = tree
            .prior_property(change, RevisionKind::ParagraphPropertyChange)
            .unwrap();
        let selected = HashSet::from([change]);
        assert_eq!(
            tree.prior_represents_current_opaque_children(owner, prior, &selected),
            expected_proof,
            "{name}"
        );
        assert!(
            !tree.prior_represents_current_opaque_children(owner, prior, &HashSet::new()),
            "{name}: no selected identity"
        );
        let (output, count) =
            resolve_story_xml(source.as_bytes(), Resolution::Reject, RevisionScope::Id(17))
                .unwrap();
        assert_eq!(count, 1, "{name}");
        let output = XmlTree::parse(&output).unwrap();
        let paragraph = output
            .elements
            .iter()
            .position(|element| element.word && element.local == "p")
            .unwrap();
        let properties = output.direct_word_child(paragraph, "pPr").unwrap();
        assert_eq!(
            output.elements[properties]
                .children
                .iter()
                .filter(|child| !output.elements[**child].word)
                .count(),
            expected_count,
            "{name}"
        );
        assert_eq!(source, before);
    }
    let mark =
        r#"<w:rPr><w:b/><w:rPrChange w:id="18" w:author="Other"><w:rPr/></w:rPrChange></w:rPr>"#;
    let source = fixture(A, A, "", mark);
    let tree = XmlTree::parse(source.as_bytes()).unwrap();
    let owner = tree
        .elements
        .iter()
        .position(|element| element.word && element.local == "pPr")
        .unwrap();
    let change = tree.direct_word_child(owner, "pPrChange").unwrap();
    let prior = tree
        .prior_property(change, RevisionKind::ParagraphPropertyChange)
        .unwrap();
    assert!(tree.prior_represents_current_opaque_children(owner, prior, &HashSet::from([change])));
    let (output, count) =
        resolve_story_xml(source.as_bytes(), Resolution::Reject, RevisionScope::Id(17)).unwrap();
    assert_eq!(count, 1);
    let output = std::str::from_utf8(&output).unwrap();
    assert_eq!(output.matches(A).count(), 1);
    assert!(
        output.contains(r#"w:id="18""#),
        "independent mark revision must remain: {output}"
    );

    // Adverse metadata only: a real source tree supplies the revision
    // metadata. No altered tree is used as a positive or sent to a resolver.
    for descendant in [false, true] {
        let nested = "<x:opaque><x:child/></x:opaque>";
        let source = fixture(nested, nested, "", mark);
        let mut altered = XmlTree::parse(source.as_bytes()).unwrap();
        let owner = altered
            .elements
            .iter()
            .position(|element| element.word && element.local == "pPr")
            .unwrap();
        let change = altered.direct_word_child(owner, "pPrChange").unwrap();
        let prior = altered
            .prior_property(change, RevisionKind::ParagraphPropertyChange)
            .unwrap();
        let selected = HashSet::from([change]);
        assert!(altered.prior_represents_current_opaque_children(owner, prior, &selected));
        let metadata = altered
            .elements
            .iter()
            .find_map(|element| {
                element
                    .revision
                    .as_ref()
                    .filter(|metadata| metadata.id == 18)
            })
            .unwrap()
            .clone();
        let opaque = *altered.elements[owner]
            .children
            .iter()
            .find(|child| !altered.elements[**child].word)
            .unwrap();
        let target = if descendant {
            altered.elements[opaque].children[0]
        } else {
            opaque
        };
        altered.elements[target].revision = Some(metadata);
        assert!(!altered.prior_represents_current_opaque_children(owner, prior, &selected));
    }

    let extra_change = format!(
        r#"<w:pPrChange w:id="19" w:author="Other"><w:pPr>{A}<w:keepLines/></w:pPr></w:pPrChange>"#
    );
    let source = fixture(A, A, "", &extra_change);
    let tree = XmlTree::parse(source.as_bytes()).unwrap();
    let owner = tree
        .elements
        .iter()
        .position(|element| element.word && element.local == "pPr")
        .unwrap();
    let changes = tree.elements[owner]
        .children
        .iter()
        .copied()
        .filter(|child| {
            tree.elements[*child]
                .revision
                .as_ref()
                .is_some_and(|metadata| metadata.kind == RevisionKind::ParagraphPropertyChange)
        })
        .collect::<HashSet<_>>();
    assert_eq!(changes.len(), 2);
    let first = tree.direct_word_child(owner, "pPrChange").unwrap();
    let prior = tree
        .prior_property(first, RevisionKind::ParagraphPropertyChange)
        .unwrap();
    assert!(!tree.prior_represents_current_opaque_children(owner, prior, &changes));
}

#[cfg(test)]
#[test]
fn q3353_real_later_property_state_error_remains_atomic() {
    let source = format!(
        r#"<w:document xmlns:w="{WORD_NS}" xmlns:x="urn:opaque" xmlns:rp="urn:rdocx:comparison:run-property-provenance:1"><w:body><w:p><w:pPr><x:opaque/><w:jc w:val="center"/><w:pPrChange rp:state="prior-absent" w:id="17" w:author="Ada"><w:pPr><x:opaque/><w:keepNext/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>same</w:t></w:r></w:p></w:body></w:document>"#
    );
    let tree = XmlTree::parse(source.as_bytes()).unwrap();
    let owner = tree
        .elements
        .iter()
        .position(|element| element.word && element.local == "pPr")
        .unwrap();
    let change = tree.direct_word_child(owner, "pPrChange").unwrap();
    let prior = tree
        .prior_property(change, RevisionKind::ParagraphPropertyChange)
        .unwrap();
    assert!(tree.prior_represents_current_opaque_children(owner, prior, &HashSet::from([change])));
    let old_error = "selected run-property state has an invalid physical envelope";
    assert_eq!(
        resolve_story_xml(source.as_bytes(), Resolution::Reject, RevisionScope::All)
            .unwrap_err()
            .to_string(),
        old_error
    );
    let mut seed = Document::new();
    let mut package =
        oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(seed.to_bytes().unwrap())).unwrap();
    package.set_part(&seed.doc_part_name, source.into_bytes());
    let mut bytes = std::io::Cursor::new(Vec::new());
    package.write_to(&mut bytes).unwrap();
    let mut document = Document::from_bytes(bytes.get_ref()).unwrap();
    let before = document.to_bytes().unwrap();
    assert_eq!(document.reject_all().unwrap_err().to_string(), old_error);
    assert_eq!(document.to_bytes().unwrap(), before);
}

#[cfg(test)]
#[test]
fn q3321_owned_marker_cleanup_preserves_existing_mc_and_opaque_attribute_bytes() {
    let original = br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:oldmc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:keep="urn:keep" oldmc:Ignorable="keep" oldmc:PreserveAttributes="keep:meta" keep:meta="&#65;"><w:drawing><wp:inline><wp:docPr id="31"/></wp:inline></w:drawing></w:r>"#;
    let marked = br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:oldmc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:keep="urn:keep" oldmc:Ignorable="keep rd" oldmc:PreserveAttributes="keep:meta rd:pending" keep:meta="&#65;" xmlns:rd="urn:rdocx:comparison:drawing-id-debt:1" xmlns:ownmc="http://schemas.openxmlformats.org/markup-compatibility/2006" rd:pending="v1:2:3:1"><w:drawing><wp:inline><wp:docPr id="1"/></wp:inline></w:drawing></w:r>"#;
    // Primitive byte/MC proof only. This is not a persisted-row producer or
    // Native ownership substitute; the public-operation controls decide those.
    let row = serde_json::json!({
        "original_id": 31, "temporary_id": 1, "marker_prefix": "rd", "mc_prefix": "ownmc",
        "locator": "v1:2:3:1", "ignorable_key": "oldmc:Ignorable", "preserve_key": "oldmc:PreserveAttributes",
        "prior_ignorable": "keep", "prior_preserve": "keep:meta",
    });
    let tree = XmlTree::parse(marked).unwrap();
    validate_drawing_debt_mc(&tree, tree.root, &row).unwrap();
    assert_eq!(
        drawing_remove_marker(marked, &row, &Vec::new(), true).unwrap(),
        original
    );
    let mut stale = row.clone();
    stale["prior_preserve"] = serde_json::json!("foreign:meta");
    assert!(validate_drawing_debt_mc(&tree, tree.root, &stale).is_err());
    assert!(drawing_remove_marker(marked, &stale, &Vec::new(), true).is_err());
    assert_eq!(tree.source, marked);
}

#[cfg(test)]
#[test]
fn q3321_real_edit_recipe_rejects_crossed_and_overflowed_pending_ranges() {
    assert_eq!(
        drawing_range_after_edits(20..30, &[(5..15, vec![0; 3])]).unwrap(),
        13..23
    );
    assert!(drawing_range_after_edits(20..30, &[(25..26, vec![0; 3])]).is_err());
    assert!(drawing_range_after_edits(usize::MAX - 1..usize::MAX, &[(0..1, vec![0; 2])]).is_err());
}

#[cfg(test)]
pub(crate) fn q3656_real_survivor_fault_controls(pending: &Document) {
    // The positive fixture is produced by the real public comparison. These
    // negatives use the actual renderer maps, never synthetic Source receipts.
    for resolution in [Resolution::Accept, Resolution::Reject] {
        let mut candidate = Document::from_package(pending.package.clone()).unwrap();
        let mut receiver = DrawingDebtReceiver::read(&candidate);
        assert!(receiver.pending.is_none());
        let part = candidate.doc_part_name.clone();
        let source = candidate.package.get_part(&part).unwrap();
        let actual = XmlTree::parse(source).unwrap();
        let leaf = actual
            .elements
            .iter()
            .find(|node| {
                node.word
                    && node.local == "t"
                    && node.parent.is_some_and(|run| {
                        actual.elements[run].parent.is_some_and(|owner| {
                            actual.elements[owner]
                                .revision
                                .as_ref()
                                .is_some_and(|metadata| {
                                    matches!(
                                        metadata.kind,
                                        RevisionKind::MoveFrom | RevisionKind::MoveTo
                                    )
                                })
                        })
                    })
            })
            .unwrap();
        let leaf_range = leaf.start..leaf.end;
        let ordinary = resolve_story_xml_with_leaf_ranges(
            source,
            resolution,
            RevisionScope::All,
            std::slice::from_ref(&leaf_range),
        );
        assert_eq!(
            ordinary.unwrap_err().to_string(),
            "comparison leaf transport does not admit paragraph merging"
        );
        let (output, count) = resolve_story_xml_with_drawing_debt(
            source,
            resolution,
            RevisionScope::All,
            &mut receiver,
            &part,
        )
        .unwrap();
        assert!(count >= 2);
        let actual_map = &receiver
            .prepared
            .iter()
            .find(|trace| trace.part == part)
            .unwrap()
            .rendered
            .as_ref()
            .unwrap()
            .0;
        assert_eq!(actual_map.iter().filter(|range| range.is_some()).count(), 1);
        assert_eq!(actual_map.iter().filter(|range| range.is_none()).count(), 1);
        candidate.package.set_part(&part, output.clone());
        candidate.document =
            crate::document::DocumentModel::unproved(CT_Document::from_xml(&output).unwrap());
        receiver
            .finish(&mut candidate, resolution, &RevisionScope::All)
            .unwrap();
        assert!(receiver.rows.is_empty());
        assert_eq!(receiver.settled_moves.len(), 1);
        let mut reopened = crate::comparison::reopen_staged(candidate).unwrap();
        receiver.validate_final_binding(&reopened).unwrap();
        assert!(
            reopened
                .package
                .get_part(crate::comparison::DRAWING_DEBT_PART)
                .is_none()
        );
        let witness = &receiver.settled_moves[0];
        let settled = reopened.package.get_part(&part).unwrap().to_vec();
        for fault in ["removed", "unused-id", "relocated", "picture-graph"] {
            let mut damaged = Document::from_package(reopened.package.clone()).unwrap();
            if fault == "picture-graph" {
                let edge = damaged
                    .package
                    .get_part_rels(&part)
                    .unwrap()
                    .items
                    .iter()
                    .find(|edge| edge.id == witness.graph.embed)
                    .unwrap();
                let target = oxml_opc::OpcPackage::resolve_rel_target(&part, &edge.target);
                damaged
                    .package
                    .set_part(&target, b"same MIME but wrong actual image".to_vec());
            } else {
                let mut xml = settled.clone();
                let run = std::str::from_utf8(&settled[witness.range.clone()]).unwrap();
                let (value, _) =
                    crate::comparison::move_picture_publication(run, &witness.context).unwrap();
                match fault {
                    "removed" => {
                        xml.drain(witness.range.clone());
                    }
                    "unused-id" => {
                        let ids = crate::comparison::qualified_drawing_id_counts(&settled).unwrap();
                        let unused = (1..=u32::MAX).find(|id| !ids.contains_key(id)).unwrap();
                        xml.splice(
                            witness.range.start + value.start..witness.range.start + value.end,
                            unused.to_string().bytes(),
                        );
                    }
                    "relocated" => {
                        // A physical byte relocation keeps the ID unique and graph
                        // unchanged. The exact owned range/part witness must fail.
                        xml.splice(
                            witness.range.start..witness.range.start,
                            b"<!--relocated-->".iter().copied(),
                        );
                    }
                    _ => unreachable!(),
                }
                assert!(
                    crate::comparison::qualified_drawing_id_counts(&xml)
                        .unwrap()
                        .values()
                        .all(|count| *count <= 1)
                );
                damaged.package.set_part(&part, xml);
            }
            assert!(
                receiver.validate_final_binding(&damaged).is_err(),
                "accept={} {fault}",
                matches!(resolution, Resolution::Accept)
            );
        }
        let before = reopened.to_bytes().unwrap();
        assert_eq!(reopened.accept_revision_id(i32::MAX).unwrap(), 0);
        assert_eq!(reopened.to_bytes().unwrap(), before);
    }
}

#[cfg(test)]
#[test]
#[ignore = "requires the independently audited Word-saved Q3656 packages"]
fn q3692_word_saved_move_receiver() {
    use std::fmt::Write as _;
    use std::path::PathBuf;
    use std::sync::Arc;

    use base64::Engine;
    use serde_json::{Map, Value};

    use crate::comparison::{
        DRAWING_DEBT_CLOSE, DRAWING_DEBT_OPEN, DRAWING_DEBT_PART, drawing_picture_graph,
        move_picture_publication, qualified_drawing_id_counts,
    };

    fn read_canonical_json(bytes: &[u8]) -> Value {
        let mut value: Value = serde_json::from_slice(bytes).unwrap();
        value.sort_all_objects();
        let mut canonical = serde_json::to_vec(&value).unwrap();
        canonical.push(b'\n');
        assert_eq!(bytes, canonical, "request or audit JSON is not canonical");
        value
    }

    fn fields<'a>(value: &'a Value, keys: &[&str]) -> &'a Map<String, Value> {
        let fields = value.as_object().unwrap();
        assert_eq!(fields.len(), keys.len());
        assert!(keys.iter().all(|&key| fields.contains_key(key)));
        fields
    }

    fn text(value: &Value) -> String {
        value.as_str().unwrap().to_owned()
    }

    fn ordinal(value: &Value) -> usize {
        usize::try_from(value.as_u64().unwrap()).unwrap()
    }

    struct Asset {
        path: PathBuf,
        bytes: usize,
        sha256: String,
    }

    impl Asset {
        fn parse(value: &Value) -> Self {
            let asset = fields(value, &["path", "bytes", "sha256"]);
            Self {
                path: PathBuf::from(asset["path"].as_str().unwrap()),
                bytes: ordinal(&asset["bytes"]),
                sha256: text(&asset["sha256"]),
            }
        }

        fn read(&self) -> Vec<u8> {
            assert!(self.path.is_absolute());
            let bytes = std::fs::read(&self.path).unwrap();
            assert_eq!(bytes.len(), self.bytes, "{}", self.path.display());
            assert_ne!(self.bytes, 0);
            let mut digest = String::with_capacity(64);
            for byte in Sha256::digest(&bytes).iter() {
                write!(&mut digest, "{byte:02x}").unwrap();
            }
            assert_eq!(digest, self.sha256);
            bytes
        }
    }

    struct SavedOwner {
        id: i32,
        docpr_literal: String,
    }

    impl SavedOwner {
        fn parse(value: &Value) -> Self {
            let owner = fields(value, &["id", "docpr_literal"]);
            Self {
                id: i32::try_from(owner["id"].as_u64().unwrap()).unwrap(),
                docpr_literal: text(&owner["docpr_literal"]),
            }
        }
    }

    enum Custody {
        Preserved {
            accepted_paragraph: usize,
            rejected_paragraph: usize,
            accepted_owner_text: String,
            rejected_owner_text: String,
        },
        DetectablyStale {
            error: String,
            deletion: SavedOwner,
            insertion: SavedOwner,
        },
        Lost,
    }

    struct Row {
        native: Asset,
        saved: Asset,
        audit: Asset,
        id: i32,
        author: String,
    }

    struct Audit {
        native_sha256: String,
        saved_sha256: String,
        id: i32,
        author: String,
        custody: Custody,
    }

    impl Row {
        fn parse(value: &Value) -> Self {
            let row = fields(value, &["native", "saved", "audit", "id", "author"]);
            Self {
                native: Asset::parse(&row["native"]),
                saved: Asset::parse(&row["saved"]),
                audit: Asset::parse(&row["audit"]),
                id: i32::try_from(row["id"].as_i64().unwrap()).unwrap(),
                author: text(&row["author"]),
            }
        }
    }

    impl Audit {
        fn parse(value: &Value) -> Self {
            let audit = fields(
                value,
                &["native_sha256", "saved_sha256", "id", "author", "custody"],
            );
            let custody = &audit["custody"];
            let custody = match custody["status"].as_str().unwrap() {
                "preserved" => {
                    let fields = fields(
                        custody,
                        &[
                            "status",
                            "accepted_paragraph",
                            "rejected_paragraph",
                            "accepted_owner_text",
                            "rejected_owner_text",
                        ],
                    );
                    Custody::Preserved {
                        accepted_paragraph: ordinal(&fields["accepted_paragraph"]),
                        rejected_paragraph: ordinal(&fields["rejected_paragraph"]),
                        accepted_owner_text: text(&fields["accepted_owner_text"]),
                        rejected_owner_text: text(&fields["rejected_owner_text"]),
                    }
                }
                "detectably-stale" => {
                    let fields = fields(custody, &["status", "error", "deletion", "insertion"]);
                    Custody::DetectablyStale {
                        error: text(&fields["error"]),
                        deletion: SavedOwner::parse(&fields["deletion"]),
                        insertion: SavedOwner::parse(&fields["insertion"]),
                    }
                }
                "lost" => {
                    fields(custody, &["status"]);
                    Custody::Lost
                }
                other => panic!("unknown custody class {other}"),
            };
            Self {
                native_sha256: text(&audit["native_sha256"]),
                saved_sha256: text(&audit["saved_sha256"]),
                id: i32::try_from(audit["id"].as_i64().unwrap()).unwrap(),
                author: text(&audit["author"]),
                custody,
            }
        }
    }

    fn check_legacy_wire(doc: &Document, version: u8, rows: &[Value]) {
        let payload =
            serde_json::to_vec(&serde_json::json!({"version": version, "rows": rows})).unwrap();
        let base64 = base64::engine::general_purpose::STANDARD.encode(payload);
        let wire = format!("{DRAWING_DEBT_OPEN}{base64}{DRAWING_DEBT_CLOSE}");
        assert_eq!(
            doc.package.get_part(DRAWING_DEBT_PART).unwrap(),
            wire.as_bytes()
        );
    }

    fn stable_legacy_row(value: &Value) -> Value {
        let mut value = value.clone();
        value.as_object_mut().unwrap().remove("source_hash");
        for side in ["old", "new"] {
            value[side].as_object_mut().unwrap().remove("range");
        }
        value
    }

    fn accept_legacy_pair(mut doc: Document, row: &Value, move_id: i32) -> Document {
        let [old, new] = ["old", "new"].map(|side| {
            i32::try_from(drawing_record_u32(&row[side], "revision").unwrap()).unwrap()
        });
        assert_ne!(old, new);
        assert_ne!(old, move_id);
        assert_ne!(new, move_id);
        for id in [old, new] {
            assert_eq!(doc.accept_revision_id(id).unwrap(), 1);
            doc = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
        }
        doc
    }

    let request_path = std::env::var_os("RDOCX_Q3692_WORD_RECEIVER_REQUEST").unwrap();
    let request = read_canonical_json(&std::fs::read(request_path).unwrap());
    let fields = fields(&request, &["simple", "mixed"]);
    let simple = Row::parse(&fields["simple"]);
    let mixed = Row::parse(&fields["mixed"]);
    assert_ne!(simple.saved.sha256, mixed.saved.sha256);
    let mut lost = Vec::new();
    for (role, row, legacy_count) in [("simple", simple, 0), ("mixed", mixed, 2)] {
        let audit = Audit::parse(&read_canonical_json(&row.audit.read()));
        assert_eq!(audit.native_sha256, row.native.sha256);
        assert_eq!(audit.saved_sha256, row.saved.sha256);
        assert_eq!(audit.id, row.id);
        assert_eq!(audit.author, row.author);
        assert_ne!(row.native.path, row.saved.path);
        assert_eq!(
            row.native.path.file_name().unwrap(),
            if legacy_count == 0 {
                "q3656-move-pending.docx"
            } else {
                "q3656-mixed-v3.docx"
            }
        );
        let native = Document::from_bytes(&row.native.read()).unwrap();
        let native_debt = DrawingDebtReceiver::read(&native);
        assert!(native_debt.pending.is_none());
        let native_moves = native_debt
            .rows
            .iter()
            .filter(|debt| crate::comparison::drawing_row_is_move(debt))
            .collect::<Vec<_>>();
        let [native_move] = native_moves.as_slice() else {
            panic!("{role} Native input lacks exactly one original moved row");
        };
        assert_eq!(native_debt.rows.len(), legacy_count + 1);
        let moved = drawing_move_record(native_move).unwrap().unwrap();
        for (side, kind) in [
            ("old", RevisionKind::MoveFrom),
            ("new", RevisionKind::MoveTo),
        ] {
            let metadata = drawing_record_metadata(&native_move[side], kind).unwrap();
            assert_eq!(metadata.id, row.id);
            assert_eq!(metadata.author, row.author);
        }

        let saved = row.saved.read();
        let inspected = Document::from_bytes(&saved).unwrap();
        let inventory = inspected.story_revisions().unwrap();
        let absent_id = i32::MAX;
        let absent_author = "q3692-absent-author";
        assert!(
            inventory
                .iter()
                .all(|item| item.id() != absent_id && item.author() != absent_author)
        );
        let saved_source = inspected
            .package
            .get_part(&inspected.doc_part_name)
            .unwrap();
        let saved_tree = XmlTree::parse(saved_source).unwrap();
        let saved_debt = DrawingDebtReceiver::read(&inspected);
        let has_located_record = inspected.package.get_part(DRAWING_DEBT_PART).is_some();
        let has_relocated_record = has_relocated_drawing_debt(&inspected);
        match &audit.custody {
            Custody::Preserved { .. } => {
                assert!(
                    has_located_record && !has_relocated_record && saved_debt.pending.is_none()
                );
                assert_eq!(saved_debt.rows.len(), legacy_count + 1);
                let actual_moves = saved_debt
                    .rows
                    .iter()
                    .filter(|debt| crate::comparison::drawing_row_is_move(debt))
                    .collect::<Vec<_>>();
                let [actual] = actual_moves.as_slice() else {
                    panic!("{role} preserved saved input lacks exactly one moved row");
                };
                assert_eq!(actual["move"], native_move["move"]);
                let locator = drawing_record_string(actual, "locator").unwrap();
                assert_eq!(
                    saved_tree
                        .drawing_debt
                        .iter()
                        .filter(|(_, value)| value.as_deref() == Ok(locator))
                        .count(),
                    1
                );
            }
            Custody::DetectablyStale { error, .. } => {
                assert_eq!(
                    error,
                    "drawing inverse record moved from its owned package part"
                );
                assert!(!has_located_record && has_relocated_record);
                assert!(saved_tree.drawing_debt.is_empty());
                assert!(!move_pair_remains(saved_source, row.id).unwrap());
                assert_eq!(saved_debt.pending.as_ref().unwrap().to_string(), *error);
            }
            Custody::Lost => {
                assert!(
                    !has_located_record
                        && !has_relocated_record
                        && saved_tree.drawing_debt.is_empty()
                );
                lost.push(role);
            }
        }

        type Operation = fn(&mut Document, i32, &str) -> Result<usize>;
        let unchanged = |name: &str, operation: Operation, id, author, error: Option<&str>| {
            let mut doc = Document::from_bytes(&saved).unwrap();
            let model = doc.document.clone();
            let slots = doc.document.body.content.clone();
            let identifiers = Arc::clone(&doc.identifiers);
            let parts = doc.package.parts.clone();
            let content_types = doc.package.content_types.clone();
            let package_rels = doc.package.package_rels.to_xml().unwrap();
            let part_rels: HashMap<_, _> = doc
                .package
                .part_rels
                .iter()
                .map(|(part, rels)| (part.clone(), rels.to_xml().unwrap()))
                .collect();
            let observed = operation(&mut doc, id, author);
            match error {
                Some(expected) => {
                    assert_eq!(observed.unwrap_err().to_string(), expected, "{role} {name}")
                }
                None => assert_eq!(observed.unwrap(), 0, "{role} {name}"),
            }
            assert!(std::ptr::eq(&*model, &*doc.document));
            assert!(Arc::ptr_eq(&identifiers, &doc.identifiers));
            assert_eq!(slots.len(), doc.document.body.content.len());
            assert!(
                slots
                    .iter()
                    .zip(&doc.document.body.content)
                    .all(|(before, after)| Arc::ptr_eq(before, after))
            );
            assert_eq!(parts.len(), doc.package.parts.len());
            for (part, before) in &parts {
                let after = &doc.package.parts[part];
                assert!(Arc::ptr_eq(before, after), "{role} {name} {part}");
                assert_eq!(before.as_slice(), after.as_slice());
            }
            assert_eq!(content_types, doc.package.content_types);
            assert_eq!(package_rels, doc.package.package_rels.to_xml().unwrap());
            assert_eq!(part_rels.len(), doc.package.part_rels.len());
            for (part, before) in part_rels {
                assert_eq!(before, doc.package.part_rels[&part].to_xml().unwrap());
            }
        };
        let operations: [(&str, bool, bool, Operation); 4] = [
            ("accept-id", true, true, |doc, id, _| {
                doc.accept_revision_id(id)
            }),
            ("reject-id", false, true, |doc, id, _| {
                doc.reject_revision_id(id)
            }),
            ("accept-author", true, false, |doc, _, author| {
                doc.accept_revisions_by_author(author)
            }),
            ("reject-author", false, false, |doc, _, author| {
                doc.reject_revisions_by_author(author)
            }),
        ];
        for (name, _, _, operation) in operations {
            unchanged(name, operation, absent_id, absent_author, None);
        }
        if matches!(&audit.custody, Custody::Lost) {
            println!("q3692 {role} lost custody, unmatched controls passed");
            continue;
        }

        if let Custody::DetectablyStale {
            error,
            deletion,
            insertion,
        } = &audit.custody
        {
            assert_ne!(deletion.id, insertion.id);
            assert_ne!(deletion.id, row.id);
            assert_ne!(insertion.id, row.id);
            assert_ne!(deletion.docpr_literal, insertion.docpr_literal);
            let counts = qualified_drawing_id_counts(saved_source).unwrap();
            let body = saved_tree
                .direct_word_child(saved_tree.root, "body")
                .unwrap();
            for (owner, kind, local) in [
                (deletion, RevisionKind::Deletion, "del"),
                (insertion, RevisionKind::Insertion, "ins"),
            ] {
                assert_eq!(
                    inventory
                        .iter()
                        .filter(|item| item.id() == owner.id
                            && item.author() == row.author
                            && item.kind() == kind)
                        .count(),
                    1
                );
                let owners: Vec<_> = saved_tree
                    .elements
                    .iter()
                    .enumerate()
                    .filter(|(index, element)| {
                        element.word
                            && element.local == local
                            && saved_tree.semantic_element(*index)
                            && element.revision.as_ref().is_some_and(|metadata| {
                                metadata.id == owner.id
                                    && metadata.author == row.author
                                    && metadata.kind == kind
                            })
                            && element.parent.is_some_and(|parent| {
                                let paragraph = &saved_tree.elements[parent];
                                paragraph.word
                                    && paragraph.local == "p"
                                    && paragraph.parent == Some(body)
                            })
                    })
                    .collect();
                let [(_, wrapper)] = owners.as_slice() else {
                    panic!("{role} lacks a unique normalized {local} content owner");
                };
                let pictures: Vec<_> = wrapper
                    .children
                    .iter()
                    .filter_map(|&index| {
                        let run = &saved_tree.elements[index];
                        if !run.word || run.local != "r" || !saved_tree.semantic_element(index) {
                            return None;
                        }
                        let context = saved_tree
                            .source_scope(index)
                            .into_iter()
                            .map(|(prefix, uri)| {
                                (
                                    if prefix.is_empty() {
                                        "xmlns".into()
                                    } else {
                                        format!("xmlns:{prefix}")
                                    },
                                    uri,
                                )
                            })
                            .collect();
                        let raw = std::str::from_utf8(&saved_source[run.start..run.end]).unwrap();
                        let (span, embed) = move_picture_publication(raw, &context)?;
                        Some((raw.get(span).unwrap(), embed))
                    })
                    .collect();
                let [(literal, embed)] = pictures.as_slice() else {
                    panic!("{role} normalized {local} owner lacks one direct inline picture");
                };
                assert_eq!(*literal, owner.docpr_literal);
                assert_eq!(counts.get(&literal.parse::<u32>().unwrap()), Some(&1));
                assert!(
                    drawing_picture_graph(&inspected.package, &inspected.doc_part_name, embed)
                        .is_some()
                );
            }
            for (name, _, by_id, operation) in operations {
                if by_id {
                    for id in [deletion.id, insertion.id] {
                        unchanged(name, operation, id, &row.author, Some(error));
                        println!("q3692 {role} {name} {id} atomic refusal passed");
                    }
                } else if legacy_count == 0 {
                    unchanged(name, operation, row.id, &row.author, Some(error));
                    println!("q3692 {role} {name} atomic refusal passed");
                }
            }
            println!("q3692 {role} unmatched controls passed");
            continue;
        }

        for (kind, local) in [
            (RevisionKind::MoveFrom, "moveFrom"),
            (RevisionKind::MoveTo, "moveTo"),
        ] {
            assert!(inventory.iter().any(|item| item.id() == row.id
                && item.author() == row.author
                && item.kind() == kind));
            assert_eq!(
                saved_tree
                    .elements
                    .iter()
                    .enumerate()
                    .filter(|(index, element)| {
                        element.word
                            && element.local == local
                            && saved_tree.semantic_element(*index)
                            && element.revision.as_ref().is_some_and(|metadata| {
                                metadata.id == row.id && metadata.author == row.author
                            })
                            && element.parent.is_some_and(|parent| {
                                let paragraph = &saved_tree.elements[parent];
                                paragraph.word
                                    && paragraph.local == "p"
                                    && paragraph.parent.is_some_and(|body| {
                                        let body = &saved_tree.elements[body];
                                        body.word && body.local == "body"
                                    })
                            })
                    })
                    .count(),
                1,
                "{role} lacks one direct content {local}"
            );
        }
        if legacy_count == 0 {
            assert!(
                inventory
                    .iter()
                    .all(|item| (item.author() == row.author) == (item.id() == row.id))
            );
        }
        for (name, accept, by_id, operation) in operations {
            if legacy_count != 0 && !by_id {
                continue;
            }
            let (paragraph, expected_text) = match &audit.custody {
                Custody::Preserved {
                    accepted_paragraph,
                    rejected_paragraph,
                    accepted_owner_text,
                    rejected_owner_text,
                } => {
                    if accept {
                        (*accepted_paragraph, accepted_owner_text)
                    } else {
                        (*rejected_paragraph, rejected_owner_text)
                    }
                }
                Custody::DetectablyStale { .. } | Custody::Lost => unreachable!(),
            };
            let mut doc = Document::from_bytes(&saved).unwrap();
            assert!(
                operation(&mut doc, row.id, &row.author).unwrap() >= 2,
                "{role} {name}"
            );
            let reopened = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
            let part = &reopened.doc_part_name;
            let source = reopened.package.get_part(part).unwrap();
            let tree = XmlTree::parse(source).unwrap();
            let body = tree.direct_word_child(tree.root, "body").unwrap();
            let paragraph = tree.elements[body]
                .children
                .iter()
                .copied()
                .filter(|&index| {
                    let element = &tree.elements[index];
                    element.word && element.local == "p" && tree.semantic_element(index)
                })
                .nth(paragraph)
                .unwrap();
            let owner = &tree.elements[paragraph];
            let owner_text: String = tree
                .elements
                .iter()
                .enumerate()
                .filter(|(index, element)| {
                    owner.start < element.start
                        && element.end <= owner.end
                        && element.word
                        && element.local == "t"
                        && tree.semantic_element(*index)
                })
                .map(|(_, element)| element.snapshot_scalar.as_str())
                .collect();
            assert_eq!(
                &owner_text, expected_text,
                "{role} {name} selected owner text"
            );
            let side = usize::from(accept);
            let literal = if accept {
                &moved.to_literal
            } else {
                &moved.from_literal
            };
            let owned: Vec<_> = tree.elements[paragraph]
                .children
                .iter()
                .filter_map(|&index| {
                    let run = &tree.elements[index];
                    if !run.word || run.local != "r" || !tree.semantic_element(index) {
                        return None;
                    }
                    let range = run.start..run.end;
                    let (context, raw) = settled_move_run(source, &range).unwrap();
                    let (span, embed) = move_picture_publication(raw, &context)?;
                    (raw.get(span) == Some(literal.as_str()) && embed == moved.graphs[side].embed)
                        .then_some(range)
                })
                .collect();
            let [range] = owned.as_slice() else {
                panic!("{role} {name} lacks exactly one surviving owner")
            };
            let witnessed = prepare_settled_move(
                &reopened,
                part,
                source,
                range.clone(),
                native_move,
                if accept { "new" } else { "old" },
            )
            .unwrap();
            witnessed.validate(&reopened).unwrap();
            let debt = DrawingDebtReceiver::read(&reopened);
            assert!(debt.pending.is_none());
            assert_eq!(debt.rows.len(), legacy_count);
            assert!(
                debt.rows
                    .iter()
                    .all(|record| !crate::comparison::drawing_row_is_move(record))
            );
            let settled = if legacy_count == 0 {
                reopened
            } else {
                check_legacy_wire(&reopened, 2, &debt.rows);
                for (current, prior) in debt.rows.iter().zip(
                    saved_debt
                        .rows
                        .iter()
                        .filter(|record| !crate::comparison::drawing_row_is_move(record)),
                ) {
                    assert_eq!(stable_legacy_row(current), stable_legacy_row(prior));
                }
                let extended = debt
                    .rows
                    .iter()
                    .filter(|record| record.get("extended").is_some())
                    .collect::<Vec<_>>();
                let [extended] = extended.as_slice() else {
                    panic!("{role} lacks one independently retained extended row");
                };
                let ordinary = debt
                    .rows
                    .iter()
                    .filter(|record| record.get("extended").is_none())
                    .collect::<Vec<_>>();
                let [ordinary] = ordinary.as_slice() else {
                    panic!("{role} lacks one independently retained ordinary row");
                };
                let current = accept_legacy_pair(reopened, extended, row.id);
                let v1 = DrawingDebtReceiver::read(&current);
                assert!(v1.pending.is_none());
                let [last] = v1.rows.as_slice() else {
                    panic!("{role} lacks one reopened v1 row");
                };
                assert_eq!(stable_legacy_row(last), stable_legacy_row(ordinary));
                check_legacy_wire(&current, 1, &v1.rows);
                let final_document = accept_legacy_pair(current, last, row.id);
                println!("q3692 {role} {name} continued through actual v2 and v1 resolution");
                final_document
            };
            assert!(settled.package.get_part(DRAWING_DEBT_PART).is_none());
            assert!(
                !settled
                    .package
                    .content_types
                    .overrides
                    .contains_key(DRAWING_DEBT_PART)
            );
            assert!(!has_relocated_drawing_debt(&settled));
            let main = settled.package.get_part(&settled.doc_part_name).unwrap();
            assert!(XmlTree::parse(main).unwrap().drawing_debt.is_empty());
            let unrelated = |owner: &str, rel: &oxml_opc::Relationship| {
                !crate::document::relationship_is_internal(rel)
                    || oxml_opc::OpcPackage::resolve_rel_target(owner, &rel.target)
                        != DRAWING_DEBT_PART
            };
            assert!(
                settled
                    .package
                    .package_rels
                    .items
                    .iter()
                    .all(|rel| unrelated("/", rel))
            );
            assert!(
                settled
                    .package
                    .part_rels
                    .iter()
                    .all(|(owner, rels)| rels.items.iter().all(|rel| unrelated(owner, rel)))
            );
            println!("q3692 {role} {name} selected inverse passed");
        }
        println!("q3692 {role} unmatched controls passed");
    }
    assert!(
        lost.is_empty(),
        "complete Word custody loss is unqualified: {lost:?}"
    );
}

#[cfg(test)]
#[test]
fn q3734_exterior_control_chain_guards_and_prior_observer_routes() {
    let xml = format!(
        r#"<w:document xmlns:w="{WORD_NS}"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p><w:sdt><w:sdtPr/><w:sdtContent><w:p><w:pPr><w:rPr><w:del w:id="41" w:author="Q3734"/></w:rPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p><w:p><w:pPr><w:rPr><w:del w:id="42" w:author="Q3734"/></w:rPr></w:pPr><w:r><w:t>B</w:t></w:r></w:p><w:p><w:pPr/><w:r><w:t>Tail</w:t></w:r></w:p></w:sdtContent></w:sdt><w:p><w:r><w:t>After</w:t></w:r></w:p></w:body></w:document>"#
    );
    let ids = HashSet::from([41, 42]);
    let inspect = |source: &str, local: &str, resolution, scope| {
        let mut tree = XmlTree::parse(source.as_bytes()).unwrap();
        tree.qualify_note_revisions().unwrap();
        let owner = tree
            .elements
            .iter()
            .find(|element| element.word && element.local == "sdtContent")
            .unwrap();
        let selected = tree
            .elements
            .iter()
            .enumerate()
            .filter(|(_, element)| {
                element.word
                    && element.local == local
                    && (element.end <= owner.start || element.start >= owner.end)
            })
            .map(|(index, _)| index)
            .collect::<Vec<_>>();
        assert_eq!(selected.len(), 2);
        let ranges = selected
            .iter()
            .map(|index| {
                let element = &tree.elements[*index];
                element.start..element.end
            })
            .collect::<Vec<_>>();
        (
            render_with_source_ranges(&tree, resolution, scope, selected, HashSet::new()),
            ranges,
        )
    };
    let ordinary =
        resolve_story_xml(xml.as_bytes(), Resolution::Accept, RevisionScope::Ids(&ids)).unwrap();
    for local in ["r", "t"] {
        let (observed, ranges) = inspect(&xml, local, Resolution::Accept, RevisionScope::Ids(&ids));
        let (output, count, mapped) = observed.unwrap();
        assert_eq!((output.clone(), count), ordinary);
        assert_eq!(mapped.len(), ranges.len());
        for (mapped, source) in mapped.into_iter().zip(ranges) {
            assert_eq!(
                &output[mapped.expect("exterior source retained")],
                &xml.as_bytes()[source]
            );
        }
        for scope in [RevisionScope::All, RevisionScope::Author("Q3734")] {
            assert!(inspect(&xml, local, Resolution::Accept, scope).0.is_err());
        }
        let rejected = xml.replace("<w:del ", "<w:ins ");
        assert!(
            inspect(
                &rejected,
                local,
                Resolution::Reject,
                RevisionScope::Ids(&ids)
            )
            .0
            .is_err()
        );
    }
    for text in ["A", "B", "Tail"] {
        let needle = if text == "Tail" {
            format!("<w:pPr/><w:r><w:t>{text}")
        } else {
            format!("</w:pPr><w:r><w:t>{text}")
        };
        for gap in ["<!--kept-->", "<?kept value?>"] {
            let changed = xml.replace(&needle, &needle.replace("<w:r>", &format!("{gap}<w:r>")));
            assert_ne!(changed, xml);
            assert!(
                inspect(&changed, "r", Resolution::Accept, RevisionScope::Ids(&ids))
                    .0
                    .is_err()
            );
        }
    }
    let unknown = xml.replace("<w:pPr/>", "<w:pPr><w:unknown/></w:pPr>");
    assert!(
        inspect(&unknown, "r", Resolution::Accept, RevisionScope::Ids(&ids))
            .0
            .is_err()
    );
    let shell = xml.replace("<w:p><w:pPr/>", r#"<w:p data-private="kept"><w:pPr/>"#);
    assert!(
        inspect(&shell, "r", Resolution::Accept, RevisionScope::Ids(&ids))
            .0
            .is_err()
    );
    let table = xml.replace(
        "</w:p><w:p><w:pPr/><w:r><w:t>Tail",
        "</w:p><w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p><w:pPr/><w:r><w:t>Tail",
    );
    assert!(
        inspect(&table, "r", Resolution::Accept, RevisionScope::Ids(&ids))
            .0
            .is_err()
    );
    let moved = xml.replace(
        "<w:r><w:t>Before</w:t></w:r>",
        r#"<w:moveFrom w:id="9" w:author="Q3734"><w:r><w:t>Before</w:t></w:r></w:moveFrom>"#,
    );
    assert!(
        inspect(&moved, "r", Resolution::Accept, RevisionScope::Ids(&ids))
            .0
            .is_err()
    );
    // The second paragraph's retained jc is admitted by the original pair
    // route, but deliberately lies outside the conservative final fallback.
    let prior = xml.replace(
        r#"<w:del w:id="42" w:author="Q3734"/></w:rPr>"#,
        r#"<w:ins w:id="42" w:author="Q3734"/></w:rPr><w:jc w:val="center"/>"#,
    );
    let expected = resolve_story_xml(
        prior.as_bytes(),
        Resolution::Accept,
        RevisionScope::Ids(&ids),
    )
    .unwrap();
    let (actual, _) = inspect(&prior, "t", Resolution::Accept, RevisionScope::Ids(&ids));
    let (output, count, _) = actual.expect("prior pair admission stays ahead of the new fallback");
    assert_eq!((output.clone(), count), expected);
    assert!(
        std::str::from_utf8(&output)
            .unwrap()
            .contains(r#"<w:jc w:val="center"/>"#)
    );
}

#[cfg(test)]
#[test]
fn q3734_root_body_full_chain_exterior_maps_and_overlap_refusal() {
    let xml = format!(
        r#"<w:document xmlns:w="{WORD_NS}"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Normal"/><w:rPr><w:del w:id="41" w:author="Q3734"/></w:rPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p><w:p><w:pPr><w:keepNext w:val="0"/><w:pageBreakBefore w:val="0"/><w:rPr><w:del w:id="42" w:author="Q3734"/></w:rPr></w:pPr><w:r><w:t>B</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Normal"/><w:rPr><w:ins w:id="43" w:author="Q3734"/></w:rPr></w:pPr><w:r><w:t>C</w:t></w:r></w:p><w:p><w:r><w:t>After</w:t></w:r></w:p></w:body></w:document>"#
    );
    let ids = HashSet::from([41, 42, 43]);
    let mut tree = XmlTree::parse(xml.as_bytes()).unwrap();
    tree.qualify_note_revisions().unwrap();
    let body = tree
        .elements
        .iter()
        .position(|node| node.word && node.local == "body")
        .unwrap();
    let first = &tree.elements[tree.elements[body].children[1]];
    let last = &tree.elements[tree.elements[body].children[3]];
    let full = first.start..last.end;
    let ordinary =
        resolve_story_xml(xml.as_bytes(), Resolution::Accept, RevisionScope::Ids(&ids)).unwrap();
    for local in ["r", "t"] {
        let exterior = tree
            .elements
            .iter()
            .enumerate()
            .filter(|(_, node)| {
                node.word
                    && node.local == local
                    && (node.end <= full.start || node.start >= full.end)
            })
            .map(|(index, _)| index)
            .collect::<Vec<_>>();
        assert_eq!(exterior.len(), 2);
        let (output, count, maps) = render_with_source_ranges(
            &tree,
            Resolution::Accept,
            RevisionScope::Ids(&ids),
            exterior.clone(),
            HashSet::new(),
        )
        .unwrap();
        assert_eq!((output.clone(), count), ordinary);
        assert_eq!(maps.len(), exterior.len());
        for (index, map) in exterior.iter().zip(maps) {
            let node = &tree.elements[*index];
            assert_eq!(
                &output[map.expect("actual exterior source map")],
                &xml.as_bytes()[node.start..node.end]
            );
        }
        for paragraph_slot in [1, 2, 3] {
            let paragraph = &tree.elements[tree.elements[body].children[paragraph_slot]];
            let inside = tree
                .elements
                .iter()
                .position(|node| {
                    node.word
                        && node.local == local
                        && paragraph.start < node.start
                        && node.end < paragraph.end
                })
                .unwrap();
            assert!(
                render_with_source_ranges(
                    &tree,
                    Resolution::Accept,
                    RevisionScope::Ids(&ids),
                    vec![exterior[0], inside],
                    HashSet::new(),
                )
                .is_err(),
                "every participant belongs to the FULL refused interval"
            );
        }
        for (resolution, scope) in [
            (Resolution::Accept, RevisionScope::All),
            (Resolution::Accept, RevisionScope::Author("Q3734")),
            (Resolution::Reject, RevisionScope::Ids(&ids)),
        ] {
            assert!(
                render_with_source_ranges(
                    &tree,
                    resolution,
                    scope,
                    exterior.clone(),
                    HashSet::new()
                )
                .is_err()
            );
        }
    }
}

#[cfg(test)]
#[test]
fn q3767_control_reject_selected_prior_properties_and_refusals() {
    let removed = |id, text| {
        format!(
            r#"<w:p><w:pPr><w:pStyle w:val="Current"/><w:tabs><w:tab w:val="left" w:pos="100"/></w:tabs><w:rPr><w:ins w:id="{id}" w:author="Q3767"/></w:rPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"#
        )
    };
    let change = r#"<w:pPrChange w:id="44" w:author="Q3767" w:date="2026-12-07T00:00:00Z"><w:pPr><w:pStyle w:val="Prior"/><w:tabs><w:tab w:val="right" w:pos="200"/></w:tabs></w:pPr></w:pPrChange>"#;
    let survivor = format!(
        r#"<w:p><w:pPr><w:pStyle w:val="Current"/><w:rPr><w:del w:id="43" w:author="Q3767"/></w:rPr>{change}</w:pPr><w:r><w:t>Tail</w:t></w:r></w:p>"#
    );
    let inner = format!("{}{}{survivor}", removed(41, "A"), removed(42, "B"));
    let xml = format!(
        r#"<w:document xmlns:w="{WORD_NS}"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p><w:sdt><w:sdtPr/><w:sdtContent>{inner}</w:sdtContent></w:sdt><w:p><w:r><w:t>After</w:t></w:r></w:p></w:body></w:document>"#
    );
    let ids = HashSet::from([41, 42, 43, 44]);
    let inspect = |source: &str, local: &str, scope| {
        let mut tree = XmlTree::parse(source.as_bytes()).unwrap();
        tree.qualify_note_revisions().unwrap();
        let owner = tree
            .elements
            .iter()
            .find(|node| node.word && node.local == "sdtContent")
            .unwrap();
        let selected = tree
            .elements
            .iter()
            .enumerate()
            .filter(|(_, node)| {
                node.word
                    && node.local == local
                    && (node.end <= owner.start || node.start >= owner.end)
            })
            .map(|(index, _)| index)
            .collect::<Vec<_>>();
        assert_eq!(selected.len(), 2);
        render_with_source_ranges(&tree, Resolution::Reject, scope, selected, HashSet::new())
    };
    let ordinary =
        resolve_story_xml(xml.as_bytes(), Resolution::Reject, RevisionScope::Ids(&ids)).unwrap();
    for local in ["r", "t"] {
        let (output, count, maps) = inspect(&xml, local, RevisionScope::Ids(&ids)).unwrap();
        assert_eq!((output.clone(), count), ordinary);
        assert!(maps.iter().all(Option::is_some));
        let text = std::str::from_utf8(&output).unwrap();
        assert!(text.contains(r#"<w:pStyle w:val="Prior"/>"#));
        assert!(text.contains(r#"<w:tab w:val="right" w:pos="200"/>"#));
        assert!(!text.contains("pPrChange"));
        assert!(inspect(&xml, local, RevisionScope::All).is_err());
        assert!(inspect(&xml, local, RevisionScope::Author("Q3767")).is_err());
    }
    let partial = HashSet::from([41, 42, 43]);
    assert!(inspect(&xml, "r", RevisionScope::Ids(&partial)).is_err());
    for changed in [
        xml.replace(change, ""),
        xml.replace(change, &format!("{change}{change}")),
        xml.replace("<w:pPrChange ", "<w:pPrChange data-opaque=\"kept\" "),
        xml.replace("<w:pStyle w:val=\"Prior\"/>", "<w:unknown/>"),
        xml.replace(
            "<w:pStyle w:val=\"Prior\"/>",
            "<!--kept--><w:pStyle w:val=\"Prior\"/>",
        ),
        xml.replace(
            "<w:pStyle w:val=\"Prior\"/>",
            "<w:pStyle w:val=\"Prior\" data-opaque=\"kept\"/>",
        ),
        xml.replace("</w:pPr></w:pPrChange>", "<w:pPr/></w:pPr></w:pPrChange>"),
        xml.replace("</w:pPr></w:pPrChange>", "</w:pPr><w:pPr/></w:pPrChange>"),
        xml.replace("</w:pPr><w:r><w:t>A", "</w:pPr><!--kept--><w:r><w:t>A"),
        xml.replace(
            "</w:p><w:p><w:pPr><w:pStyle w:val=\"Current\"/><w:rPr>",
            "</w:p><w:tbl/><w:p><w:pPr><w:pStyle w:val=\"Current\"/><w:rPr>",
        ),
    ] {
        assert_ne!(changed, xml);
        assert!(inspect(&changed, "r", RevisionScope::Ids(&ids)).is_err());
    }
    // An observation inside the control, or a move observation, still refuses.
    let mut overlap_tree = XmlTree::parse(xml.as_bytes()).unwrap();
    overlap_tree.qualify_note_revisions().unwrap();
    let before_run = overlap_tree
        .elements
        .iter()
        .position(|node| {
            node.word
                && node.local == "r"
                && &xml.as_bytes()[node.start..node.end] == b"<w:r><w:t>Before</w:t></w:r>"
        })
        .unwrap();
    let inner_run = overlap_tree
        .elements
        .iter()
        .position(|node| {
            node.word
                && node.local == "r"
                && &xml.as_bytes()[node.start..node.end] == b"<w:r><w:t>A</w:t></w:r>"
        })
        .unwrap();
    assert!(
        render_with_source_ranges(
            &overlap_tree,
            Resolution::Reject,
            RevisionScope::Ids(&ids),
            vec![before_run, inner_run],
            HashSet::new()
        )
        .is_err()
    );
    let after_run = overlap_tree
        .elements
        .iter()
        .position(|node| {
            node.word
                && node.local == "r"
                && &xml.as_bytes()[node.start..node.end] == b"<w:r><w:t>After</w:t></w:r>"
        })
        .unwrap();
    assert!(
        render_with_source_ranges(
            &overlap_tree,
            Resolution::Reject,
            RevisionScope::Ids(&ids),
            vec![before_run, after_run],
            HashSet::from([before_run])
        )
        .is_err()
    );
    // The same shape does not admit direct-body Reject.
    let body = xml
        .replace("<w:sdt><w:sdtPr/><w:sdtContent>", "")
        .replace("</w:sdtContent></w:sdt>", "");
    let mut tree = XmlTree::parse(body.as_bytes()).unwrap();
    tree.qualify_note_revisions().unwrap();
    let selected = tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, node)| {
            node.word
                && node.local == "r"
                && (&body.as_bytes()[node.start..node.end] == b"<w:r><w:t>Before</w:t></w:r>"
                    || &body.as_bytes()[node.start..node.end] == b"<w:r><w:t>After</w:t></w:r>")
        })
        .map(|(index, _)| index)
        .collect::<Vec<_>>();
    assert_eq!(selected.len(), 2);
    assert!(
        render_with_source_ranges(
            &tree,
            Resolution::Reject,
            RevisionScope::Ids(&ids),
            selected,
            HashSet::new()
        )
        .is_err()
    );
}

#[cfg(test)]
#[test]
fn q3769_root_body_reject_full_chain_and_retained_numbering() {
    let removed = |id, text| {
        format!(
            r#"<w:p><w:pPr><w:keepNext w:val="0"/><w:pageBreakBefore w:val="0"/><w:rPr><w:ins w:id="{id}" w:author="Q3769"/></w:rPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"#
        )
    };
    let numbering = r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr>"#;
    let survivor = format!(
        r#"<w:p><w:pPr><w:pStyle w:val="Retained"/>{numbering}<w:rPr><w:del w:id="64" w:author="Q3769"/></w:rPr></w:pPr><w:r><w:t>Tail</w:t></w:r></w:p>"#
    );
    let chain = format!(
        "{}{}{}{survivor}",
        removed(61, "A"),
        removed(62, "B"),
        removed(63, "C")
    );
    let xml = format!(
        r#"<w:document xmlns:w="{WORD_NS}"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p>{chain}<w:p><w:r><w:t>After</w:t></w:r></w:p></w:body></w:document>"#
    );
    let ids = HashSet::from([61, 62, 63, 64]);
    fn parse(source: &str) -> XmlTree<'_> {
        let mut tree = XmlTree::parse(source.as_bytes()).unwrap();
        tree.qualify_note_revisions().unwrap();
        tree
    }
    let tree = parse(&xml);
    let body = tree
        .elements
        .iter()
        .position(|node| node.word && node.local == "body")
        .unwrap();
    let first = &tree.elements[tree.elements[body].children[1]];
    let last = &tree.elements[tree.elements[body].children[4]];
    let full = first.start..last.end;
    let ordinary =
        resolve_story_xml(xml.as_bytes(), Resolution::Reject, RevisionScope::Ids(&ids)).unwrap();
    for local in ["r", "t"] {
        let exterior = tree
            .elements
            .iter()
            .enumerate()
            .filter(|(_, node)| {
                node.word
                    && node.local == local
                    && (node.end <= full.start || node.start >= full.end)
            })
            .map(|(index, _)| index)
            .collect::<Vec<_>>();
        assert_eq!(exterior.len(), 2);
        let (output, count, maps) = render_with_source_ranges(
            &tree,
            Resolution::Reject,
            RevisionScope::Ids(&ids),
            exterior.clone(),
            HashSet::new(),
        )
        .unwrap();
        assert_eq!((output.clone(), count), ordinary);
        assert!(std::str::from_utf8(&output).unwrap().contains(numbering));
        assert_eq!(maps.len(), exterior.len());
        for (&source, mapped) in exterior.iter().zip(maps) {
            let source = &tree.elements[source];
            assert_eq!(
                &output[mapped.expect("exterior source retained")],
                &xml.as_bytes()[source.start..source.end]
            );
        }
        for slot in [1, 2, 3, 4] {
            let paragraph = &tree.elements[tree.elements[body].children[slot]];
            let inside = tree
                .elements
                .iter()
                .position(|node| {
                    node.word
                        && node.local == local
                        && paragraph.start < node.start
                        && node.end < paragraph.end
                })
                .unwrap();
            assert!(
                render_with_source_ranges(
                    &tree,
                    Resolution::Reject,
                    RevisionScope::Ids(&ids),
                    vec![exterior[0], inside],
                    HashSet::new()
                )
                .is_err()
            );
        }
        for scope in [RevisionScope::All, RevisionScope::Author("Q3769")] {
            assert!(
                render_with_source_ranges(
                    &tree,
                    Resolution::Reject,
                    scope,
                    exterior.clone(),
                    HashSet::new()
                )
                .is_err()
            );
        }
        assert!(
            render_with_source_ranges(
                &tree,
                Resolution::Reject,
                RevisionScope::Ids(&ids),
                exterior.clone(),
                HashSet::from([exterior[0]])
            )
            .is_err()
        );
    }
    let inspect = |source: &str| {
        let tree = parse(source);
        let exterior = tree
            .elements
            .iter()
            .enumerate()
            .filter(|(_, node)| {
                node.word
                    && node.local == "r"
                    && (&source.as_bytes()[node.start..node.end] == b"<w:r><w:t>Before</w:t></w:r>"
                        || &source.as_bytes()[node.start..node.end]
                            == b"<w:r><w:t>After</w:t></w:r>")
            })
            .map(|(index, _)| index)
            .collect::<Vec<_>>();
        assert_eq!(exterior.len(), 2);
        render_with_source_ranges(
            &tree,
            Resolution::Reject,
            RevisionScope::Ids(&ids),
            exterior,
            HashSet::new(),
        )
    };
    for changed in [
        xml.replacen("<w:keepNext", &format!("{numbering}<w:keepNext"), 1),
        xml.replacen("<w:keepNext", "<w:opaque/><w:keepNext", 1),
        xml.replace(
            numbering,
            r#"<w:numPr><w:numId w:val="7"/><w:ilvl w:val="0"/></w:numPr>"#,
        ),
        xml.replace(
            numbering,
            r#"<w:numPr><w:ilvl w:val="0"/><w:ilvl w:val="1"/><w:numId w:val="7"/></w:numPr>"#,
        ),
        xml.replace("<w:numPr>", r#"<w:numPr data-opaque="kept">"#),
        xml.replace(r#"<w:ilvl w:val="0"/>"#, "<w:ilvl/>"),
        xml.replace(
            r#"<w:ilvl w:val="0"/>"#,
            r#"<w:ilvl xmlns:x="urn:foreign" x:val="0"/>"#,
        ),
        xml.replace(
            r#"<w:numId w:val="7"/>"#,
            r#"<w:numId w:val="7" data-opaque="kept"/>"#,
        ),
        xml.replace("</w:ilvl>", "<!--kept--></w:ilvl>").replace(
            r#"<w:ilvl w:val="0"/>"#,
            r#"<w:ilvl w:val="0"><!--kept--></w:ilvl>"#,
        ),
        xml.replacen(
            "</w:pPr><w:r><w:t>A",
            "</w:pPr><?kept value?><w:r><w:t>A",
            1,
        ),
        xml.replace(
            "</w:p><w:p><w:pPr><w:pStyle",
            "</w:p><w:tbl/><w:p><w:pPr><w:pStyle",
        ),
    ] {
        assert_ne!(changed, xml);
        assert!(inspect(&changed).is_err());
    }
}

#[cfg(test)]
#[test]
fn q3770_empty_paragraph_before_retained_table_uses_real_observers() {
    let removed = r#"<w:p><w:pPr><w:pStyle w:val="Normal"/><w:rPr><w:ins w:id="71" w:author="Q3770"/></w:rPr></w:pPr><w:ins w:id="72" w:author="Q3770"><w:r><w:t>Removed</w:t></w:r></w:ins></w:p>"#;
    let table = r#"<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p><w:r><w:t>Kept1</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>Kept2</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let xml = format!(
        r#"<w:document xmlns:w="{WORD_NS}"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p>{removed}{table}<w:p><w:r><w:t>After</w:t></w:r></w:p></w:body></w:document>"#
    );
    let ids = HashSet::from([71, 72, 73]);
    fn parse(source: &str) -> XmlTree<'_> {
        let mut tree = XmlTree::parse(source.as_bytes()).unwrap();
        tree.qualify_note_revisions().unwrap();
        tree
    }
    let tree = parse(&xml);
    let body = tree
        .elements
        .iter()
        .position(|node| node.word && node.local == "body")
        .unwrap();
    let paragraph = &tree.elements[tree.elements[body].children[1]];
    let ordinary =
        resolve_story_xml(xml.as_bytes(), Resolution::Reject, RevisionScope::Ids(&ids)).unwrap();
    for local in ["r", "t"] {
        let selected = tree
            .elements
            .iter()
            .enumerate()
            .filter(|(_, node)| {
                node.word
                    && node.local == local
                    && (node.end <= paragraph.start || node.start >= paragraph.end)
            })
            .map(|(index, _)| index)
            .collect::<Vec<_>>();
        // Includes two actual table observations, which must render normally.
        assert_eq!(selected.len(), 4);
        let (output, count, maps) = render_with_source_ranges(
            &tree,
            Resolution::Reject,
            RevisionScope::Ids(&ids),
            selected.clone(),
            HashSet::new(),
        )
        .unwrap();
        assert_eq!((output.clone(), count), ordinary);
        assert_eq!(maps.len(), selected.len());
        assert!(std::str::from_utf8(&output).unwrap().contains(table));
        for (&index, map) in selected.iter().zip(maps) {
            let source = &tree.elements[index];
            assert_eq!(
                &output[map.expect("real exterior observation retained")],
                &xml.as_bytes()[source.start..source.end]
            );
        }
        let inside = tree
            .elements
            .iter()
            .position(|node| {
                node.word
                    && node.local == local
                    && paragraph.start < node.start
                    && node.end < paragraph.end
            })
            .unwrap();
        assert!(
            render_with_source_ranges(
                &tree,
                Resolution::Reject,
                RevisionScope::Ids(&ids),
                vec![selected[0], inside],
                HashSet::new()
            )
            .is_err()
        );
        for scope in [RevisionScope::All, RevisionScope::Author("Q3770")] {
            assert!(
                render_with_source_ranges(
                    &tree,
                    Resolution::Reject,
                    scope,
                    selected.clone(),
                    HashSet::new()
                )
                .is_err()
            );
        }
        assert!(
            render_with_source_ranges(
                &tree,
                Resolution::Reject,
                RevisionScope::Ids(&ids),
                selected.clone(),
                HashSet::from([selected[0]])
            )
            .is_err()
        );
    }
    let inspect = |source: &str| {
        let tree = parse(source);
        let selected = tree
            .elements
            .iter()
            .enumerate()
            .filter(|(_, node)| {
                node.word
                    && node.local == "r"
                    && (&source.as_bytes()[node.start..node.end] == b"<w:r><w:t>Before</w:t></w:r>"
                        || &source.as_bytes()[node.start..node.end]
                            == b"<w:r><w:t>After</w:t></w:r>")
            })
            .map(|(index, _)| index)
            .collect::<Vec<_>>();
        assert_eq!(selected.len(), 2);
        render_with_source_ranges(
            &tree,
            Resolution::Reject,
            RevisionScope::Ids(&ids),
            selected,
            HashSet::new(),
        )
    };
    for changed in [
        xml.replace(
            "<w:tr>",
            r#"<w:tr><w:trPr><w:ins w:id="73" w:author="Q3770"/></w:trPr>"#,
        ),
        xml.replacen(
            "<w:tr>",
            r#"<w:tr><w:trPr><w:ins w:id="73" w:author="Q3770"/></w:trPr>"#,
            1,
        ),
        xml.replace(table, &format!("<w:p/><w:tbl/>{table}")),
        xml.replace(table, &format!("<x:opaque xmlns:x=\"urn:opaque\"/>{table}")),
        xml.replace("</w:pPr><w:ins", "</w:pPr><!--kept--><w:ins"),
        xml.replace(
            "</w:pPr><w:ins",
            "</w:pPr><w:r><w:t>Retained</w:t></w:r><w:ins",
        ),
        xml.replace(
            "</w:pPr><w:ins",
            "</w:pPr><x:opaque xmlns:x=\"urn:opaque\"/><w:ins",
        ),
        xml.replace("</w:pPr><w:ins", "</w:pPr><?kept value?><w:ins"),
    ] {
        assert_ne!(changed, xml);
        assert!(inspect(&changed).is_err());
    }
    let partial = HashSet::from([71]);
    let selected = tree
        .elements
        .iter()
        .enumerate()
        .filter(|(_, node)| {
            node.word
                && node.local == "r"
                && (node.end <= paragraph.start || node.start >= paragraph.end)
        })
        .map(|(index, _)| index)
        .collect::<Vec<_>>();
    assert!(
        render_with_source_ranges(
            &tree,
            Resolution::Reject,
            RevisionScope::Ids(&partial),
            selected,
            HashSet::new()
        )
        .is_err()
    );
}

#[cfg(test)]
#[test]
fn q3771_complete_author_selection_requires_every_parsed_revision() {
    let source = |content: &str| {
        format!(
            r#"<w:document xmlns:w="{WORD_NS}"><w:body><w:p>{content}</w:p></w:body></w:document>"#
        )
    };
    let run = r#"<w:ins w:id="1" w:author="Reviewer"><w:r><w:t>Added</w:t></w:r></w:ins>"#;
    let property =
        r#"<w:pPr><w:pPrChange w:id="2" w:author="Reviewer"><w:pPr/></w:pPrChange></w:pPr>"#;
    let complete = source(&format!("{property}{run}"));
    let tree = XmlTree::parse(complete.as_bytes()).unwrap();
    let revisions = tree
        .elements
        .iter()
        .filter_map(|node| node.revision.as_ref())
        .collect::<Vec<_>>();
    assert_eq!(revisions.len(), 2);
    assert!(
        revisions
            .iter()
            .any(|revision| revision.kind == RevisionKind::ParagraphPropertyChange)
    );
    assert!(tree.has_complete_author_selection(&RevisionScope::Author("Reviewer")));
    assert!(!tree.has_complete_author_selection(&RevisionScope::Author("Other")));
    assert!(!tree.has_complete_author_selection(&RevisionScope::All));
    let partial_property = property.replace("Reviewer", "Other");
    let partial = source(&format!("{partial_property}{run}"));
    let tree = XmlTree::parse(partial.as_bytes()).unwrap();
    assert!(!tree.has_complete_author_selection(&RevisionScope::Author("Reviewer")));
    assert!(!tree.has_complete_author_selection(&RevisionScope::Author("Other")));
    let no_revisions = source(r#"<w:r><w:t>Plain</w:t></w:r>"#);
    let tree = XmlTree::parse(no_revisions.as_bytes()).unwrap();
    assert!(!tree.has_complete_author_selection(&RevisionScope::Author("Reviewer")));
}

#[cfg(test)]
#[test]
fn s961_batch2_d_s3_author_scope_accept_reject_with_drawing_debt_and_exterior_merge() {
    // Compare two documents with a direct drawing change plus an adjacent
    // paragraph edit under author "Alice", then verify complete author-scope
    // accept and reject both consume drawing debt and settle cleanly, while
    // adding a second author "Bob" causes partial author-scope resolution of
    // an exterior paragraph merge / drawing pair to stay bounded.
    let mut base = Document::new();
    base.add_paragraph("Lead paragraph.");
    let png = [
        0x89u8, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F,
        0x15, 0xC4, 0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0x00,
        0x01, 0x00, 0x00, 0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49,
        0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
    ];
    base.add_picture(
        &png,
        "pic.png",
        crate::Length::inches(1.0),
        crate::Length::inches(1.0),
    );
    let base_bytes = base.to_bytes().unwrap();

    let mut edited = Document::from_bytes(&base_bytes).unwrap();
    edited
        .paragraph_mut(0)
        .unwrap()
        .set_text("Lead revised.")
        .unwrap();
    let edited_part = edited.doc_part_name.clone();
    let edited_xml = std::str::from_utf8(edited.package.get_part(&edited_part).unwrap())
        .unwrap()
        .replacen(r#"cx="914400""#, r#"cx="924400""#, 1);
    edited
        .package
        .set_part(&edited_part, edited_xml.into_bytes());
    let edited = Document::from_bytes(
        &Document::from_package(edited.package)
            .unwrap()
            .to_bytes()
            .unwrap(),
    )
    .unwrap();

    let mut compared = Document::from_bytes(&base_bytes).unwrap();
    compared
        .compare(&edited, "Alice", "2026-12-10T00:00:00Z")
        .unwrap();
    let pending_bytes = compared.to_bytes().unwrap();
    let reopened = Document::from_bytes(&pending_bytes).unwrap();
    assert!(
        reopened
            .package
            .get_part(crate::comparison::DRAWING_DEBT_PART)
            .is_some()
    );

    // Complete author-scope accept and reject for "Alice" resolve every
    // revision and consume the drawing debt cleanly.
    for accept in [true, false] {
        let mut doc = Document::from_bytes(&pending_bytes).unwrap();
        let count = if accept {
            doc.accept_revisions_by_author("Alice").unwrap()
        } else {
            doc.reject_revisions_by_author("Alice").unwrap()
        };
        assert!(count >= 2);
        let settled = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
        assert!(
            settled
                .package
                .get_part(crate::comparison::DRAWING_DEBT_PART)
                .is_none()
        );
        assert!(settled.story_revisions().unwrap().is_empty());
    }

    // Complete author-scope on an exterior paragraph merge followed by a
    // second author's revision verifies complete vs partial selection and
    // RevisionScope::All exclusion on has_complete_author_selection.
    let merge_complete = format!(
        r#"<w:document xmlns:w="{WORD_NS}"><w:body><w:p><w:pPr><w:rPr><w:del w:id="10" w:author="Alice"/></w:rPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p><w:p><w:r><w:t>B</w:t></w:r></w:p></w:body></w:document>"#
    );
    let tree_complete = XmlTree::parse(merge_complete.as_bytes()).unwrap();
    assert!(tree_complete.has_complete_author_selection(&RevisionScope::Author("Alice")));
    assert!(!tree_complete.has_complete_author_selection(&RevisionScope::All));

    let make_doc = |xml: &str| {
        let mut doc = Document::new();
        let part = doc.doc_part_name.clone();
        doc.package.set_part(&part, xml.as_bytes().to_vec());
        Document::from_bytes(
            &Document::from_package(doc.package)
                .unwrap()
                .to_bytes()
                .unwrap(),
        )
        .unwrap()
    };
    let mut accepted_merge = make_doc(&merge_complete);
    assert_eq!(
        accepted_merge.accept_revisions_by_author("Alice").unwrap(),
        1
    );
    assert_eq!(accepted_merge.paragraphs().len(), 1);
    assert_eq!(accepted_merge.paragraphs()[0].text(), "AB");

    let mut rejected_merge = make_doc(&merge_complete);
    assert_eq!(
        rejected_merge.reject_revisions_by_author("Alice").unwrap(),
        1
    );
    assert_eq!(rejected_merge.paragraphs().len(), 2);

    // Partial author-scope: adding Bob's revision makes Alice's selection
    // incomplete for has_complete_author_selection, and resolving Alice leaves
    // Bob's revision untouched.
    let merge_partial = format!(
        r#"<w:document xmlns:w="{WORD_NS}"><w:body><w:p><w:pPr><w:rPr><w:del w:id="10" w:author="Alice"/></w:rPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p><w:p><w:ins w:id="11" w:author="Bob"><w:r><w:t>B</w:t></w:r></w:ins></w:p></w:body></w:document>"#
    );
    let tree_partial = XmlTree::parse(merge_partial.as_bytes()).unwrap();
    assert!(!tree_partial.has_complete_author_selection(&RevisionScope::Author("Alice")));
    let mut partial_accept = make_doc(&merge_partial);
    assert_eq!(
        partial_accept.accept_revisions_by_author("Alice").unwrap(),
        1
    );
    let remaining = partial_accept.story_revisions().unwrap();
    assert_eq!(remaining.len(), 1);
    assert_eq!(remaining[0].author(), "Bob");

    let mut partial_reject = make_doc(&merge_partial);
    assert_eq!(
        partial_reject.reject_revisions_by_author("Alice").unwrap(),
        1
    );
    let remaining = partial_reject.story_revisions().unwrap();
    assert_eq!(remaining.len(), 1);
    assert_eq!(remaining[0].author(), "Bob");
}
