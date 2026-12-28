//! Public comment handles and atomic document comment mutations.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::ops::Range;
use std::sync::Arc;

use oxml_opc::OpcPackage;
use quick_xml::XmlVersion;
use quick_xml::events::{BytesEnd, BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use rdocx_oxml::comments::{CT_Comment, CT_Comments};
use rdocx_oxml::comments_extended::{CT_CommentEx, CT_CommentsEx};
use rdocx_oxml::content_control::{CT_Sdt, SdtContent};
use rdocx_oxml::document::BodyContent;
use rdocx_oxml::table::{CT_Row, CT_Tbl, CT_Tc, CellContent};
use rdocx_oxml::text::{CT_P, CT_R, RangeAnchor, RunContent};
#[cfg(test)]
use rdocx_oxml::text::{CommentRangeMarker, HyperlinkSpan};

use crate::document::{
    CommentParagraphValue, MainCommentRemovalCut, PreparedElementCommentSource,
    SavePartReadReceipts, visit_body_paragraphs_lazy,
};
#[cfg(debug_assertions)]
use crate::document::{
    TemplateCommentWork, note_template_comment_work, template_comment_proof_active,
};
use crate::{ContentLocation, Document, Error, Result};

pub(crate) struct FragmentCommentImport {
    pub(crate) source_owner: Option<String>,
    pub(crate) selected_comment_ids: Vec<i32>,
    pub(crate) comment_ids: BTreeMap<String, String>,
    pub(crate) paragraph_ids: HashMap<String, String>,
}

#[cfg(test)]
thread_local! {
    pub(crate) static FX394_REMOVAL_COMMENT_REUSES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static FX394_ELEMENT_COMMENT_REUSES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    static COMMENT_PARENT_READ_ACTIVE: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
    static COMMENT_PARENT_READ_COUNTS: std::cell::Cell<Option<[usize; 2]>> = const { std::cell::Cell::new(None) };
    // Actual completed accepted_run_paths calls, classified by the input vectors.
    static COMMENT_REPLY_PATH_BUILDERS: std::cell::Cell<Option<[usize; 2]>> = const { std::cell::Cell::new(None) };
    // Set by the differential oracle to reply through the complete read.
    static COMMENT_REPLY_COMPLETE_READ: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

#[cfg(test)]
struct CommentParentReadPhase(bool);

#[cfg(test)]
impl CommentParentReadPhase {
    fn enter() -> Self {
        Self(COMMENT_PARENT_READ_ACTIVE.with(|active| active.replace(true)))
    }
}

#[cfg(test)]
impl Drop for CommentParentReadPhase {
    fn drop(&mut self) {
        COMMENT_PARENT_READ_ACTIVE.with(|active| active.set(self.0));
    }
}

#[cfg(test)]
struct CommentParentReadPass(bool);

#[cfg(test)]
impl CommentParentReadPass {
    fn paragraph(&mut self) {
        if COMMENT_PARENT_READ_ACTIVE.with(std::cell::Cell::get) {
            COMMENT_PARENT_READ_COUNTS.with(|counts| {
                if let Some(mut value) = counts.get() {
                    value[0] += usize::from(!self.0);
                    value[1] += 1;
                    counts.set(Some(value));
                }
            });
            self.0 = true;
        }
    }
}

#[derive(Clone, Copy)]
pub(crate) enum CommentDate<'a> {
    Explicit(Option<&'a str>),
    CanonicalUtc(&'a str),
}

impl<'a> CommentDate<'a> {
    fn primary(self) -> Option<&'a str> {
        match self {
            Self::Explicit(date) => date,
            Self::CanonicalUtc(date) => Some(date),
        }
    }

    fn extension(self) -> Result<Option<std::borrow::Cow<'a, str>>> {
        use std::borrow::Cow;
        match self {
            Self::CanonicalUtc(date) => Ok(Some(Cow::Borrowed(date))),
            Self::Explicit(date) => date
                .and_then(crate::revision::parse_rfc3339)
                .map(|instant| instant.utc_xml_value().map(|(value, _)| Cow::Owned(value)))
                .transpose(),
        }
    }
}

/// Refuses comment fields holding a character XML 1.0 cannot carry, as
/// python-docx refuses such text.
fn reject_non_xml_comment(author: &str, initials: Option<&str>, text: &str) -> Result<()> {
    oxml_core::xml::reject_non_xml_characters("comment author", author)?;
    oxml_core::xml::reject_non_xml_characters("comment initials", initials.unwrap_or_default())?;
    oxml_core::xml::reject_non_xml_characters("comment text", text)?;
    Ok(())
}

pub(crate) const COMMENTS_EXTENDED_REL_TYPE: &str =
    "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";
pub(crate) const COMMENTS_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";
pub(crate) const COMMENTS_EXTENDED_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml";
const DEFAULT_COMMENTS_PART: &str = "/word/comments.xml";
const DEFAULT_COMMENTS_EXTENDED_PART: &str = "/word/commentsExtended.xml";

#[derive(Clone, Copy)]
struct CommentCompanion {
    relationship: &'static str,
    content_type: &'static str,
    namespace: &'static str,
    root: &'static str,
    item: &'static str,
}

const COMMENT_IDS: CommentCompanion = CommentCompanion {
    relationship: "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
    content_type: "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml",
    namespace: "http://schemas.microsoft.com/office/word/2016/wordml/cid",
    root: "commentsIds",
    item: "commentId",
};
const COMMENT_EXTENSIBLE: CommentCompanion = CommentCompanion {
    relationship: "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible",
    content_type: "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml",
    namespace: "http://schemas.microsoft.com/office/word/2018/wordml/cex",
    root: "commentsExtensible",
    item: "commentExtensible",
};
const COMMENT_PEOPLE: CommentCompanion = CommentCompanion {
    relationship: "http://schemas.microsoft.com/office/2011/relationships/people",
    content_type: "application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml",
    namespace: rdocx_oxml::comments_extended::W15_NS,
    root: "people",
    item: "person",
};

pub(crate) fn is_modern_comment_relationship(relationship_type: &str) -> bool {
    [COMMENT_IDS, COMMENT_EXTENSIBLE, COMMENT_PEOPLE]
        .iter()
        .any(|companion| companion.relationship == relationship_type)
}

struct CommentCompanionFile {
    name: String,
    rows: Vec<CommentPartEntry>,
}

impl CommentCompanion {
    fn read(self, document: &Document) -> Result<Option<CommentCompanionFile>> {
        let Some(name) =
            document.comment_relationship_part_at(&document.doc_part_name, self.relationship)?
        else {
            return Ok(None);
        };
        let xml = document
            .package
            .get_part(&name)
            .expect("checked relationship");
        let rows = comment_part_entries(
            xml,
            self.namespace,
            self.root.as_bytes(),
            self.item.as_bytes(),
        )?;
        Ok(Some(CommentCompanionFile { name, rows }))
    }

    fn append(
        self,
        document: &mut Document,
        name: Option<&str>,
        row: &[u8],
        authored: bool,
    ) -> Result<()> {
        let without_declaration = || {
            let element = format!("<m:{}", self.item);
            let opening = format!("{element} xmlns:m=\"{}\"", self.namespace);
            let Some(rest) = row.strip_prefix(opening.as_bytes()) else {
                return row.to_vec();
            };
            [element.as_bytes(), rest].concat()
        };
        if let Some(name) = name {
            let xml = document.package.get_part(name).expect("checked companion");
            let trailing =
                comment_part_entries(xml, self.namespace, self.root.as_bytes(), b"extLst")?;
            let mut inherits_prefix = false;
            if authored {
                let mut reader = NsReader::from_reader(xml);
                loop {
                    match reader
                        .read_event()
                        .map_err(|error| Error::Other(error.to_string()))?
                    {
                        Event::Start(_) | Event::Empty(_) => {
                            inherits_prefix = matches!(
                                reader.resolver().resolve_attribute(quick_xml::name::QName(b"m:row")).0,
                                ResolveResult::Bound(Namespace(uri)) if uri == self.namespace.as_bytes()
                            );
                            break;
                        }
                        Event::Eof => {
                            return Err(Error::Other("comment companion has no root".into()));
                        }
                        _ => {}
                    }
                }
            }
            let normalized = inherits_prefix.then(without_declaration);
            let row = normalized.as_deref().unwrap_or(row);
            let updated = if let Some(extension) = trailing.first() {
                let mut updated = xml.to_vec();
                updated.splice(
                    extension.span.start..extension.span.start,
                    row.iter().copied(),
                );
                updated
            } else {
                crate::revision::append_children_to_element(xml, row)?
            };
            return self.replace(document, name, updated);
        }
        let mut xml = format!("<m:{0} xmlns:m=\"{1}\">", self.root, self.namespace).into_bytes();
        let normalized = authored.then(without_declaration);
        xml.extend_from_slice(normalized.as_deref().unwrap_or(row));
        xml.extend_from_slice(format!("</m:{}>", self.root).as_bytes());
        validate_comment_companion(&xml)?;
        let identifiers = Arc::make_mut(&mut document.identifiers);
        identifiers.observe_package_graph(&document.package)?;
        let name = identifiers.reserve_preferred_part_name(&format!("/word/{}.xml", self.root))?;
        document.ensure_part_relationship_checked(&name, self.relationship, self.content_type)?;
        document.package.set_part(&name, xml);
        Ok(())
    }

    fn replace(self, document: &mut Document, name: &str, xml: Vec<u8>) -> Result<()> {
        require_exclusive_comment_companion(document, name)?;
        validate_comment_companion(&xml)?;
        document.package.set_part(name, xml);
        Ok(())
    }
}

fn require_exclusive_comment_companion(document: &Document, name: &str) -> Result<()> {
    let owner = crate::document::part_name_identity(&document.doc_part_name);
    let identity = crate::document::part_name_identity(name);
    let claims = |owner, relationships: &oxml_opc::Relationships| {
        relationships.items.iter().any(|relationship| {
            crate::document::relationship_is_internal(relationship)
                && crate::document::part_name_identity(&OpcPackage::resolve_rel_target(
                    owner,
                    &relationship.target,
                )) == identity
        })
    };
    if claims("/", &document.package.package_rels)
        || document
            .package
            .part_rels
            .iter()
            .any(|(other, relationships)| {
                crate::document::part_name_identity(other) != owner && claims(other, relationships)
            })
    {
        return Err(Error::Other(
            "comment companion has another physical owner".into(),
        ));
    }
    Ok(())
}

fn validate_comment_companion(xml: &[u8]) -> Result<()> {
    oxml_core::xml::validate_strict_xml_1_0(xml)
        .map_err(|error| Error::Other(format!("invalid comment companion XML: {error:?}")))
}

fn comment_identity_row<'a>(
    file: &'a Option<CommentCompanionFile>,
    attribute: &str,
    value: &str,
    numeric: bool,
) -> Result<Option<&'a CommentPartEntry>> {
    let mut rows = file.iter().flat_map(|file| &file.rows).filter(|row| {
        row.attributes.get(attribute).is_some_and(|candidate| {
            if numeric {
                candidate.eq_ignore_ascii_case(value)
            } else {
                candidate == value
            }
        })
    });
    let row = rows.next();
    if rows.next().is_some() {
        return Err(Error::Other(format!(
            "comment companion {attribute} is ambiguous"
        )));
    }
    Ok(row)
}

fn comment_attribute(value: &str) -> String {
    quick_xml::escape::escape(value)
        .replace('\t', "&#9;")
        .replace('\n', "&#10;")
        .replace('\r', "&#13;")
}

fn person_presence_xml(provider: &str, user: &str, inherits_prefix: bool) -> Vec<u8> {
    let declaration = if inherits_prefix {
        String::new()
    } else {
        format!(" xmlns:m=\"{}\"", COMMENT_PEOPLE.namespace)
    };
    format!(
        "<m:presenceInfo{declaration} m:providerId=\"{}\" m:userId=\"{}\"/>",
        comment_attribute(provider),
        comment_attribute(user),
    )
    .into_bytes()
}

fn comment_person_presence(
    xml: &[u8],
    person: &CommentPartEntry,
) -> Result<Option<(String, String)>> {
    let scope = crate::document::story_namespace_scope_at(xml, person.span.start)?;
    let closed =
        crate::document::close_content_fragment_namespaces(&xml[person.span.clone()], &scope)?;
    let rows = comment_part_entries(
        &closed,
        COMMENT_PEOPLE.namespace,
        b"person",
        b"presenceInfo",
    )?;
    match rows.as_slice() {
        [] => Ok(None),
        [row] => {
            let get = |key: &str| {
                row.attributes
                    .get(key)
                    .filter(|value| !value.is_empty())
                    .cloned()
                    .ok_or_else(|| Error::Other(format!("comment presence has no {key}")))
            };
            Ok(Some((get("providerId")?, get("userId")?)))
        }
        _ => Err(Error::Other("comment presence is ambiguous".into())),
    }
}

fn plain_people_record(xml: &[u8]) -> Result<bool> {
    let mut reader = NsReader::from_reader(xml);
    let mut depth = 0;
    loop {
        let event = reader
            .read_event()
            .map_err(|error| Error::Other(error.to_string()))?;
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                let (resolved, name) = reader.resolver().resolve_element(element.name());
                let fields: &[&[u8]] = match (depth, name.as_ref()) {
                    (0, b"person") => &[b"author"],
                    (1, b"presenceInfo") => &[b"providerId", b"userId"],
                    _ => return Ok(false),
                };
                if !matches!(resolved, ResolveResult::Bound(Namespace(uri)) if uri == COMMENT_PEOPLE.namespace.as_bytes())
                {
                    return Ok(false);
                }
                for attribute in element.attributes() {
                    let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
                    if attribute.key.as_namespace_binding().is_some() {
                        continue;
                    }
                    let (resolved, name) = reader.resolver().resolve_attribute(attribute.key);
                    if !matches!(resolved, ResolveResult::Bound(Namespace(uri)) if uri == COMMENT_PEOPLE.namespace.as_bytes())
                        || !fields.contains(&name.as_ref())
                    {
                        return Ok(false);
                    }
                }
                if matches!(event, Event::Start(_)) {
                    depth += 1;
                }
            }
            Event::End(_) => depth -= 1,
            Event::Text(text) if text.iter().all(u8::is_ascii_whitespace) => {}
            Event::Eof => return Ok(true),
            _ => return Ok(false),
        }
    }
}

/// A copied opaque person row must be self-contained apart from inherited
/// namespace bindings. The destination has no claim to source-part context.
fn portable_opaque_people_record(part: &[u8], row: &[u8]) -> Result<bool> {
    let mut reader = NsReader::from_reader(part);
    loop {
        match reader
            .read_event()
            .map_err(|error| Error::Other(error.to_string()))?
        {
            Event::Start(root) | Event::Empty(root) => {
                for attribute in root.attributes() {
                    let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
                    if attribute.key.as_namespace_binding().is_none() {
                        return Ok(false);
                    }
                }
                break;
            }
            Event::Eof => return Ok(false),
            _ => {}
        }
    }
    Ok(crate::field::relationship_ids_in_xml(row)?.is_empty())
}

/// A stable insertion point between runs in a body paragraph.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub struct RunPosition {
    /// Direct body child index, where a table or a block content control
    /// counts as one child. `Document::find_content_index` returns it.
    pub body_index: usize,
    /// Run boundary in the selected paragraph, counted over the runs that
    /// `Paragraph::runs` lists, including the runs inside inline content
    /// controls and tracked insertions.
    pub run_index: usize,
}

/// A half-open document run range, inclusive at `start` and exclusive at `end`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct RunRange {
    pub start: RunPosition,
    pub end: RunPosition,
}

/// A stable insertion point between runs in a checked story paragraph.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct StoryRunPosition {
    pub location: ContentLocation,
    pub run_index: usize,
}

/// A half-open run range within one checked story owner.
///
/// A comment anchor that [`Document::comment_anchor`] reads may instead run
/// from one table cell into a later cell of the same story, or between a cell
/// and the story around its table. Placing a range still takes one owner.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct StoryRunRange {
    pub start: StoryRunPosition,
    pub end: StoryRunPosition,
}

/// The four paired marker families supported by checked story ranges.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum StoryRangeKind {
    Bookmark {
        id: i32,
        name: String,
    },
    Comment {
        id: i32,
    },
    Permission {
        id: i32,
        editor: Option<String>,
        group: Option<String>,
    },
    Proofing {
        kind: String,
    },
}

/// One immutable pair of accepted-view story positions.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct StoryRangeRef {
    kind: StoryRangeKind,
    range: StoryRunRange,
    pub(crate) start_ordinal: usize,
    pub(crate) end_ordinal: usize,
}

impl StoryRangeRef {
    pub fn kind(&self) -> &StoryRangeKind {
        &self.kind
    }

    pub fn range(&self) -> &StoryRunRange {
        &self.range
    }

    pub fn bookmark_id(&self) -> Option<i32> {
        match self.kind {
            StoryRangeKind::Bookmark { id, .. } => Some(id),
            _ => None,
        }
    }
}

#[derive(Debug, Clone)]
struct StoryMarker {
    kind: StoryRangeKind,
    start: bool,
    run_index: usize,
    span: Range<usize>,
}

#[derive(Debug, Clone)]
struct LocatedStoryMarker {
    marker: StoryMarker,
    location: ContentLocation,
    ordinal: usize,
}

fn word_marker_attribute(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    name: &[u8],
) -> Result<Option<String>> {
    for attribute in element.attributes() {
        let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        if local.as_ref() == name
            && matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == rdocx_oxml::namespace::W_NS.as_bytes())
        {
            return Ok(Some(
                attribute
                    .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                    .map_err(|error| Error::Other(error.to_string()))?
                    .into_owned(),
            ));
        }
    }
    Ok(None)
}

// Permission endpoints are owned by a qualified story paragraph and its
// admitted inline containers. Opaque descendants never inherit that authority.
pub(crate) fn permission_inline_child(parent: &[u8], local: &[u8], word: bool) -> bool {
    word && matches!(
        (parent, local),
        (b"sdt", b"sdtContent")
            | (b"p" | b"sdtContent", b"sdt")
            | (b"p" | b"ins" | b"moveTo", b"hyperlink")
            | (
                b"p" | b"hyperlink" | b"sdtContent" | b"ins" | b"moveTo",
                b"permStart" | b"permEnd" | b"r" | b"ins" | b"moveTo"
            )
    )
}

pub(crate) fn permission_inline_header(
    element: &BytesStart<'_>,
    mut word_attribute: impl FnMut(quick_xml::name::QName<'_>) -> bool,
) -> Result<bool> {
    if !matches!(element.local_name().as_ref(), b"ins" | b"moveTo") {
        return Ok(true);
    }
    let mut id = false;
    let mut author = false;
    for attribute in element.attributes() {
        let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
        if !word_attribute(attribute.key) {
            continue;
        }
        match attribute.key.local_name().as_ref() {
            b"id" => {
                id = attribute
                    .decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder())
                    .map_err(|error| Error::Other(error.to_string()))?
                    .parse::<i32>()
                    .is_ok();
            }
            b"author" => author = true,
            _ => {}
        }
    }
    Ok(id && author)
}

pub(crate) fn permission_inline_word(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    word: bool,
) -> Result<bool> {
    if !word {
        return Ok(false);
    }
    permission_inline_header(element, |attribute| {
        matches!(reader.resolver().resolve_attribute(attribute).0,
                 ResolveResult::Bound(uri) if uri.as_ref() == rdocx_oxml::namespace::W_NS.as_bytes())
    })
}

pub(crate) fn permission_marker_in_modeled_paragraph(
    tree: &crate::revision::XmlTree<'_>,
    mut index: usize,
) -> bool {
    while let Some(parent) = tree.elements[index].parent {
        let child = &tree.elements[index];
        let owner = &tree.elements[parent];
        if !owner.word
            || (matches!(owner.local.as_str(), "ins" | "moveTo") && owner.revision.is_none())
            || !permission_inline_child(owner.local.as_bytes(), child.local.as_bytes(), child.word)
        {
            return false;
        }
        if owner.local == "p" {
            return owner.modeled;
        }
        index = parent;
    }
    false
}

fn scan_story_markers(reader: &mut NsReader<&[u8]>) -> Result<Vec<StoryMarker>> {
    reader.config_mut().trim_text(false);
    let mut stack: Vec<(Vec<u8>, bool, Option<usize>, bool)> = Vec::new();
    let mut markers = Vec::<StoryMarker>::new();
    let mut run_index = 0usize;
    let mut permission_run_index = 0usize;
    let mut buffer = Vec::new();
    loop {
        let before = reader.buffer_position() as usize;
        let (namespace, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|error| Error::Other(format!("story marker scan failed: {error}")))?;
        let is_word = matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == rdocx_oxml::namespace::W_NS.as_bytes());
        drop(namespace);
        let after = reader.buffer_position() as usize;
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                let local = element.local_name().as_ref().to_vec();
                let word_for_permission = permission_inline_word(reader, element, is_word)?;
                let permission_owned = stack.last().map_or(
                    word_for_permission && local == b"p",
                    |(parent, _, _, owned)| {
                        *owned && permission_inline_child(parent, &local, word_for_permission)
                    },
                );
                if permission_owned && local == b"r" {
                    permission_run_index += 1;
                }
                let hidden = stack.iter().any(|(name, word, _, _)| {
                    *word
                        && matches!(
                            name.as_slice(),
                            b"del"
                                | b"moveFrom"
                                | b"txbxContent"
                                | b"smartTag"
                                | b"customXml"
                                | b"fldSimple"
                        )
                });
                if is_word && local == b"r" && !hidden {
                    run_index += 1;
                }
                let marker = if is_word && !hidden {
                    let id = word_marker_attribute(reader, element, b"id")?;
                    match local.as_slice() {
                        b"bookmarkStart" | b"bookmarkEnd" => {
                            let id = id.and_then(|id| id.parse().ok()).ok_or_else(|| {
                                Error::Other("bookmark marker has no valid id".to_owned())
                            })?;
                            let name = word_marker_attribute(reader, element, b"name")?
                                .unwrap_or_default();
                            Some((
                                StoryRangeKind::Bookmark { id, name },
                                local == b"bookmarkStart",
                            ))
                        }
                        b"commentRangeStart" | b"commentRangeEnd" => {
                            let id = id.and_then(|id| id.parse().ok()).ok_or_else(|| {
                                Error::Other("comment marker has no valid id".to_owned())
                            })?;
                            Some((
                                StoryRangeKind::Comment { id },
                                local == b"commentRangeStart",
                            ))
                        }
                        b"permStart" | b"permEnd" if permission_owned => {
                            let id = id.and_then(|id| id.parse().ok()).ok_or_else(|| {
                                Error::Other("permission marker has no valid id".to_owned())
                            })?;
                            let editor = word_marker_attribute(reader, element, b"ed")?;
                            let group = word_marker_attribute(reader, element, b"edGrp")?;
                            Some((
                                StoryRangeKind::Permission { id, editor, group },
                                local == b"permStart",
                            ))
                        }
                        b"proofErr" => {
                            let kind = word_marker_attribute(reader, element, b"type")?;
                            match kind.as_deref() {
                                Some("spellStart") => Some((
                                    StoryRangeKind::Proofing {
                                        kind: "spell".to_owned(),
                                    },
                                    true,
                                )),
                                Some("spellEnd") => Some((
                                    StoryRangeKind::Proofing {
                                        kind: "spell".to_owned(),
                                    },
                                    false,
                                )),
                                Some("gramStart") => Some((
                                    StoryRangeKind::Proofing {
                                        kind: "gram".to_owned(),
                                    },
                                    true,
                                )),
                                Some("gramEnd") => Some((
                                    StoryRangeKind::Proofing {
                                        kind: "gram".to_owned(),
                                    },
                                    false,
                                )),
                                _ => None,
                            }
                        }
                        _ => None,
                    }
                } else {
                    None
                };
                let marker_index = marker.map(|(kind, start)| {
                    let index = if matches!(kind, StoryRangeKind::Permission { .. }) {
                        permission_run_index
                    } else {
                        run_index
                    };
                    markers.push(StoryMarker {
                        kind,
                        start,
                        run_index: index,
                        span: before..after,
                    });
                    markers.len() - 1
                });
                if matches!(event, Event::Start(_)) {
                    stack.push((local, is_word, marker_index, permission_owned));
                }
            }
            Event::End(_) => {
                if let Some((_, _, Some(index), _)) = stack.pop() {
                    markers[index].span.end = after;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buffer.clear();
    }
    Ok(markers)
}

fn same_marker_identity(start: &StoryRangeKind, end: &StoryRangeKind) -> bool {
    match (start, end) {
        (StoryRangeKind::Bookmark { id: left, .. }, StoryRangeKind::Bookmark { id: right, .. })
        | (StoryRangeKind::Comment { id: left }, StoryRangeKind::Comment { id: right })
        | (
            StoryRangeKind::Permission { id: left, .. },
            StoryRangeKind::Permission { id: right, .. },
        ) => left == right,
        (StoryRangeKind::Proofing { kind: left }, StoryRangeKind::Proofing { kind: right }) => {
            left == right
        }
        _ => false,
    }
}

fn require_permission_placement(placed: &StoryRunRange, requested: &StoryRunRange) -> Result<()> {
    let matches = |actual: &StoryRunPosition, expected: &StoryRunPosition| {
        let actual_story = actual.location.story();
        let expected_story = expected.location.story();
        actual.run_index == expected.run_index
            && actual.location.item_kind() == expected.location.item_kind()
            && actual.location.index_path() == expected.location.index_path()
            && actual_story.kind() == expected_story.kind()
            && actual_story.part_name() == expected_story.part_name()
            && actual_story.owner_index() == expected_story.owner_index()
    };
    if matches(&placed.start, &requested.start) && matches(&placed.end, &requested.end) {
        Ok(())
    } else {
        Err(Error::Other(
            "permission placement differs from the checked story run bounds".into(),
        ))
    }
}

fn marker_identity_key(kind: &StoryRangeKind) -> Option<(u8, i32)> {
    match kind {
        StoryRangeKind::Bookmark { id, .. } => Some((0, *id)),
        StoryRangeKind::Comment { id } => Some((1, *id)),
        StoryRangeKind::Permission { id, .. } => Some((2, *id)),
        StoryRangeKind::Proofing { .. } => None,
    }
}

/// Preserve the checked endpoint sequence in a paragraph with permission markers.
pub(crate) fn require_same_checked_endpoint_order(source: &[u8], replacement: &[u8]) -> Result<()> {
    let scan = |xml: &[u8]| {
        let mut reader = NsReader::from_reader(xml);
        let mut paragraph_scope = BytesStart::new("paragraph-writer");
        paragraph_scope.push_attribute(("xmlns:w", rdocx_oxml::namespace::W_NS));
        reader
            .resolver_mut()
            .push(&paragraph_scope)
            .map_err(|error| {
                Error::Other(format!("invalid paragraph marker namespace frame: {error}"))
            })?;
        scan_story_markers(&mut reader)
    };
    let source = scan(source)?;
    let replacement = scan(replacement)?;
    if source.len() != replacement.len()
        || !source.iter().zip(&replacement).all(|(before, after)| {
            before.start == after.start && same_marker_identity(&before.kind, &after.kind)
        })
    {
        return Err(Error::Other(
            "paragraph text replacement would reorder permission endpoints or change their checked peers"
                .to_owned(),
        ));
    }
    Ok(())
}

/// Namespace closure inserts only into the root opening tag. A marker offset in
/// that closed paragraph, minus the inserted bytes, is its offset in the raw span.
fn story_marker_source_position(
    raw_span: &Range<usize>,
    closed_len: usize,
    marker_start: usize,
) -> Result<usize> {
    let raw_len = raw_span.len();
    if closed_len < raw_len {
        return Err(Error::Other(
            "story marker closure is shorter than its source span".to_owned(),
        ));
    }
    let delta = closed_len - raw_len;
    let offset = marker_start.checked_sub(delta).ok_or_else(|| {
        Error::Other("story marker position is outside its source span".to_owned())
    })?;
    if offset >= raw_len {
        return Err(Error::Other(
            "story marker position is outside its source span".to_owned(),
        ));
    }
    raw_span
        .start
        .checked_add(offset)
        .ok_or_else(|| Error::Other("story marker position is outside its source span".to_owned()))
}

/// Bookmark-start names from the projected paragraphs.
///
/// This is the legacy `CT_P` count. It includes starts the marker scan hides,
/// and it does not depend on scanning or pairing those paragraphs.
#[allow(clippy::type_complexity)]
fn bookmark_start_name_counts(
    paragraphs: &[(usize, usize, Range<usize>, ContentLocation, Vec<u8>)],
) -> HashMap<String, usize> {
    let mut name_counts = HashMap::<String, usize>::new();
    for (_, _, _, _, xml) in paragraphs {
        if let Ok(paragraph) = CT_P::from_xml_fragment(xml) {
            for marker in paragraph
                .bookmark_markers
                .iter()
                .filter(|marker| marker.is_start())
            {
                if let Some(name) = marker.name() {
                    *name_counts.entry(name.to_owned()).or_default() += 1;
                }
            }
        }
    }
    name_counts
}

#[allow(clippy::type_complexity)]
fn located_story_markers(
    paragraphs: &[(usize, usize, Range<usize>, ContentLocation, Vec<u8>)],
) -> Result<(
    Vec<(usize, usize, usize, LocatedStoryMarker)>,
    HashMap<(u8, i32), (usize, usize)>,
)> {
    let mut located = Vec::new();
    let mut identity_counts = HashMap::<(u8, i32), (usize, usize)>::new();
    let mut story = None;
    let mut marker_ordinal = 0usize;
    let mut enumeration = 0usize;
    for (source_index, _, raw_span, location, xml) in paragraphs {
        let markers = scan_story_markers(&mut NsReader::from_reader(xml.as_slice()))?;
        if story.as_ref() != Some(location.story()) {
            story = Some(location.story().clone());
            marker_ordinal = 0;
        }
        for marker in markers {
            let physical = story_marker_source_position(raw_span, xml.len(), marker.span.start)?;
            if let Some(key) = marker_identity_key(&marker.kind) {
                let counts = identity_counts.entry(key).or_default();
                if marker.start {
                    counts.0 += 1;
                } else {
                    counts.1 += 1;
                }
            }
            located.push((
                *source_index,
                physical,
                enumeration,
                LocatedStoryMarker {
                    marker,
                    location: location.clone(),
                    ordinal: marker_ordinal,
                },
            ));
            marker_ordinal += 1;
            enumeration += 1;
        }
    }
    Ok((located, identity_counts))
}

fn pair_located_story_markers(
    located: &[(usize, usize, usize, LocatedStoryMarker)],
    identity_counts: &HashMap<(u8, i32), (usize, usize)>,
) -> Result<(Vec<StoryRangeRef>, Vec<StoryRangeKind>)> {
    let mut order: Vec<usize> = (0..located.len()).collect();
    order.sort_by_key(|&index| {
        let (source_index, physical, enumeration, _) = &located[index];
        (*source_index, *physical, *enumeration)
    });
    let mut bookmark_names = HashSet::new();
    let mut bookmark_ids = HashSet::new();
    let mut comment_ids = HashSet::new();
    let mut permission_ids = HashSet::new();
    let mut reserve = |kind: &StoryRangeKind| -> Result<()> {
        if let StoryRangeKind::Bookmark { name, .. } = kind
            && (name.is_empty() || !bookmark_names.insert(name.clone()))
        {
            return Err(Error::Other(
                "bookmark name is missing or duplicated".to_owned(),
            ));
        }
        let unique = match kind {
            StoryRangeKind::Bookmark { id, .. } => bookmark_ids.insert(*id),
            StoryRangeKind::Comment { id } => comment_ids.insert(*id),
            StoryRangeKind::Permission { id, editor, group } => {
                if editor.is_none() && group.is_none() {
                    return Err(Error::Other(
                        "permission start needs an editor or group".to_owned(),
                    ));
                }
                permission_ids.insert(*id)
            }
            StoryRangeKind::Proofing { .. } => true,
        };
        if !unique {
            return Err(Error::Other(
                "paired marker identity is duplicated".to_owned(),
            ));
        }
        Ok(())
    };
    let mut open = Vec::<usize>::new();
    let mut current_source: Option<(usize, String)> = None;
    let mut ranges = Vec::<(usize, StoryRangeRef)>::new();
    let mut across = Vec::<(u8, i32, StoryRangeKind)>::new();
    for index in order {
        let source_index = located[index].0;
        let part_name = located[index].3.location.story().part_name().to_owned();
        let is_start = located[index].3.marker.start;
        let next_source = (source_index, part_name);
        if current_source.as_ref() != Some(&next_source) {
            if !open.is_empty() {
                return Err(Error::Other(
                    "paired marker crosses a story owner".to_owned(),
                ));
            }
            current_source = Some(next_source);
        }
        if is_start {
            open.push(index);
            continue;
        }
        let start_index = open
            .pop()
            .ok_or_else(|| Error::Other("paired marker has an unmatched end".to_owned()))?;
        let start = &located[start_index].3;
        let end = &located[index].3;
        if !same_marker_identity(&start.marker.kind, &end.marker.kind) {
            return Err(Error::Other(
                "paired markers cross or use different identities".to_owned(),
            ));
        }
        let same_owner = start.location.story() == end.location.story();
        let same_part = start.location.story().part_name() == end.location.story().part_name();
        let start_kind = start.marker.kind.clone();
        let start_location = start.location.clone();
        let start_run_index = start.marker.run_index;
        let start_ordinal = start.ordinal;
        let end_location = end.location.clone();
        let end_run_index = end.marker.run_index;
        let end_ordinal = end.ordinal;
        let end_enumeration = located[index].2;
        if same_owner {
            reserve(&start_kind)?;
            ranges.push((
                end_enumeration,
                StoryRangeRef {
                    kind: start_kind,
                    range: StoryRunRange {
                        start: StoryRunPosition {
                            location: start_location,
                            run_index: start_run_index,
                        },
                        end: StoryRunPosition {
                            location: end_location,
                            run_index: end_run_index,
                        },
                    },
                    start_ordinal,
                    end_ordinal,
                },
            ));
            continue;
        }
        if matches!(start_kind, StoryRangeKind::Proofing { .. }) || !same_part {
            return Err(Error::Other(
                "paired marker crosses a story owner".to_owned(),
            ));
        }
        let Some(identity) = marker_identity_key(&start_kind) else {
            return Err(Error::Other(
                "paired marker crosses a story owner".to_owned(),
            ));
        };
        if identity_counts.get(&identity).copied() != Some((1, 1)) {
            return Err(Error::Other(
                "paired marker identity is duplicated".to_owned(),
            ));
        }
        reserve(&start_kind)?;
        across.push((identity.0, identity.1, start_kind));
    }
    if !open.is_empty() {
        return Err(Error::Other(
            "paired marker has an unmatched start".to_owned(),
        ));
    }
    ranges.sort_by_key(|(enumeration, _)| *enumeration);
    across.sort_by_key(|(family, id, _)| (*family, *id));
    Ok((
        ranges.into_iter().map(|(_, range)| range).collect(),
        across.into_iter().map(|(_, _, kind)| kind).collect(),
    ))
}

/// Qualify a comment publication without relaxing the generic nested-range API.
/// Noncomment pairing and exact physical frames retain mixed-boundary refusals.
fn qualify_crossing_comment_ranges(document: &Document, id: i32) -> Result<()> {
    document.validate_comment_ownership()?;
    if document.comment_anchor(id)?.is_none() {
        return Err(Error::Other(
            "new comment has no accepted source range".into(),
        ));
    }
    let paragraphs = document.story_range_located_paragraphs()?;
    let (located, identity_counts) = located_story_markers(&paragraphs)?;
    let noncomments = located
        .iter()
        .filter(|(_, _, _, marker)| !matches!(marker.marker.kind, StoryRangeKind::Comment { .. }))
        .cloned()
        .collect::<Vec<_>>();
    pair_located_story_markers(&noncomments, &identity_counts)?;
    let mut order = (0..located.len()).collect::<Vec<_>>();
    order.sort_by_key(|&index| (located[index].0, located[index].1, located[index].2));
    let mut frames = Vec::new();
    let mut comments = HashMap::new();
    let mut current_source = None;
    for index in order {
        let (source_index, _, _, marker) = &located[index];
        let source = (*source_index, marker.location.story().part_name());
        if current_source != Some(source) {
            frames.clear();
            current_source = Some(source);
        }
        let frame = frames.last().copied().unwrap_or(0);
        if let StoryRangeKind::Comment { id } = marker.marker.kind {
            if identity_counts.get(&(1, id)).copied() != Some((1, 1)) {
                return Err(Error::Other("paired marker identity is duplicated".into()));
            }
            if marker.marker.start {
                if comments.insert(id, (source, frame)).is_some() {
                    return Err(Error::Other("paired marker identity is duplicated".into()));
                }
            } else if comments.remove(&id) != Some((source, frame)) {
                return Err(Error::Other(
                    "comment crosses an unrelated paired marker".into(),
                ));
            }
        } else if marker.marker.start {
            // The token names this physical frame, not merely its
            // depth. Popping restores the exact enclosing token.
            frames.push(index + 1);
        } else {
            frames
                .pop()
                .ok_or_else(|| Error::Other("paired marker has an unmatched end".into()))?;
        }
    }
    if !comments.is_empty() {
        return Err(Error::Other("paired marker has an unmatched start".into()));
    }
    Ok(())
}

/// Immutable summary of one correlated bookmark or one reported marker issue.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct BookmarkRef {
    id: Option<i32>,
    name: Option<String>,
    range: Option<RunRange>,
    direct_range: Option<RunRange>,
    text: String,
    issue: Option<String>,
}

impl BookmarkRef {
    pub fn id(&self) -> Option<i32> {
        self.id
    }

    pub fn name(&self) -> Option<&str> {
        self.name.as_deref()
    }

    /// Return the accepted-view half-open range reported by `Document::bookmarks`.
    ///
    /// Its body index is the paragraph ordinal counted recursively through
    /// tables and block content controls, which field numbering reads.
    /// [`Self::direct_range`] reports the direct body child index instead.
    pub fn range(&self) -> Option<RunRange> {
        self.range
    }

    /// Return the same range with the direct body child index that
    /// `RunPosition`, `Document::add_bookmark` and
    /// `Document::find_content_index` use.
    ///
    /// It is `None` when either marker sits in a table cell or a block content
    /// control, which have no direct body index. Run indexes are the same
    /// accepted-view boundaries as [`Self::range`], which are the
    /// `RunPosition` run indexes that `Document::add_bookmark` and
    /// `Document::add_comment` take.
    pub fn direct_range(&self) -> Option<RunRange> {
        self.direct_range
    }

    pub fn text(&self) -> &str {
        &self.text
    }

    pub fn issue(&self) -> Option<&str> {
        self.issue.as_deref()
    }
}

/// Read-only view of a comment and its thread metadata.
#[derive(Clone, Copy)]
pub struct CommentRef<'a> {
    document: &'a Document,
    inner: &'a CT_Comment,
    extension: Option<&'a CT_CommentEx>,
    parent_id: Option<i32>,
}

impl std::fmt::Debug for CommentRef<'_> {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("CommentRef")
            .field("inner", self.inner)
            .field("extension", &self.extension)
            .field("parent_id", &self.parent_id)
            .finish()
    }
}

impl CommentRef<'_> {
    /// Checked accepted-view range, without an invented parent range for replies.
    pub fn anchor(&self) -> Result<Option<StoryRunRange>> {
        self.document.comment_anchor(self.id())
    }

    /// Checked accepted span text. A point is empty and a known orphan is absent.
    pub fn anchor_text(&self) -> Result<Option<String>> {
        self.document.comment_anchor_text(self.id())
    }

    pub fn id(&self) -> i32 {
        self.inner.id
    }

    pub fn author(&self) -> Option<&str> {
        self.inner.author.as_deref()
    }

    pub fn initials(&self) -> Option<&str> {
        self.inner.initials.as_deref()
    }

    pub fn date(&self) -> Option<&str> {
        self.inner.date.as_deref()
    }

    pub fn text(&self) -> String {
        self.inner
            .paragraphs
            .iter()
            .map(CT_P::text)
            .collect::<Vec<_>>()
            .join("\n")
    }

    pub fn parent_id(&self) -> Option<i32> {
        self.parent_id
    }

    /// `None` when this comment has no `commentsExtended` entry.
    /// A present entry with no `w15:done` is `Some(false)`.
    pub fn resolved(&self) -> Option<bool> {
        self.extension.map(|entry| entry.done.unwrap_or(false))
    }
}

impl Document {
    /// Add a bookmark across one checked story owner.
    pub fn add_story_bookmark(&mut self, name: &str, range: StoryRunRange) -> Result<i32> {
        validate_bookmark_name(name)?;
        let (ranges, across) = self.story_range_inventory()?;
        if ranges.iter().map(StoryRangeRef::kind).chain(&across).any(|kind| {
            matches!(kind, StoryRangeKind::Bookmark { name: existing, .. } if existing == name)
        }) {
            return Err(Error::Other(format!("bookmark name {name} already exists")));
        }
        let mut candidate = self.clone_for_staging();
        let mut identifiers = candidate.identifiers.clone();
        let id = Arc::make_mut(&mut identifiers).reserve_bookmark_id()?;
        candidate.anchor_story_range(
            &range,
            RangeAnchor::Bookmark { id, name },
            "bookmark",
            false,
            None,
        )?;
        candidate.identifiers = identifiers;
        candidate.story_ranges()?;
        let reopened = candidate.prepare_and_reopen_staged()?;
        self.commit_staged_mutation(reopened);
        Ok(id)
    }

    /// Add one checked Word permission range for an editor or a schema editing group.
    /// These markers describe an editing exception in Word's protection settings.
    pub fn add_permission_range(
        &mut self,
        range: StoryRunRange,
        editor: Option<&str>,
        group: Option<&str>,
    ) -> Result<i32> {
        if group.is_some_and(|group| {
            !matches!(
                group,
                "none"
                    | "everyone"
                    | "administrators"
                    | "contributors"
                    | "editors"
                    | "owners"
                    | "current"
            )
        }) {
            return Err(Error::Other("unknown Word permission editing group".into()));
        }
        self.publish_permission_range(editor, group, range, true)
    }

    /// Add a permission range with exactly one editor or editor group.
    pub fn add_story_permission_range(
        &mut self,
        editor: Option<&str>,
        group: Option<&str>,
        range: StoryRunRange,
    ) -> Result<i32> {
        self.publish_permission_range(editor, group, range, false)
    }

    fn publish_permission_range(
        &mut self,
        editor: Option<&str>,
        group: Option<&str>,
        range: StoryRunRange,
        check_placement: bool,
    ) -> Result<i32> {
        if editor.is_some() == group.is_some()
            || editor.is_some_and(str::is_empty)
            || group.is_some_and(str::is_empty)
        {
            return Err(Error::Other(
                "permission range needs one editor or group".to_owned(),
            ));
        }
        oxml_core::xml::reject_non_xml_characters("permission editor", editor.unwrap_or_default())?;
        oxml_core::xml::reject_non_xml_characters("permission group", group.unwrap_or_default())?;
        let (ranges, across) = self.story_range_inventory()?;
        let occupied = ranges
            .iter()
            .map(StoryRangeRef::kind)
            .chain(&across)
            .filter_map(|kind| match kind {
                StoryRangeKind::Permission { id, .. } => Some(*id),
                _ => None,
            })
            .collect::<HashSet<_>>();
        let id = (0..=i32::MAX)
            .find(|candidate| !occupied.contains(candidate))
            .ok_or_else(|| Error::Other("permission range identifiers are exhausted".to_owned()))?;
        let mut candidate = self.clone_for_staging();
        candidate.anchor_story_range(
            &range,
            RangeAnchor::Permission { id, editor, group },
            "permission",
            false,
            None,
        )?;
        let staged = candidate.story_ranges()?;
        if check_placement {
            let placed = staged.iter().find(|entry| matches!(entry.kind(), StoryRangeKind::Permission { id: found, .. } if *found == id))
                .ok_or_else(|| Error::Other("authored permission has no checked pair".into()))?;
            require_permission_placement(placed.range(), &range)?;
        }
        let reopened = candidate.prepare_and_reopen_staged()?;
        self.commit_staged_mutation(reopened);
        Ok(id)
    }

    /// Add a spelling (`spell`) or grammar (`gram`) proofing range.
    pub fn add_story_proofing_range(&mut self, kind: &str, range: StoryRunRange) -> Result<()> {
        if !matches!(kind, "spell" | "gram") {
            return Err(Error::Other(
                "proofing kind must be spell or gram".to_owned(),
            ));
        }
        self.story_ranges()?;
        let mut candidate = self.clone_for_staging();
        candidate.anchor_story_range(
            &range,
            RangeAnchor::Proofing { kind },
            "proofing",
            false,
            None,
        )?;
        candidate.story_ranges()?;
        let reopened = candidate.prepare_and_reopen_staged()?;
        self.commit_staged_mutation(reopened);
        Ok(())
    }

    /// Remove one checked bookmark pair by its identifier.
    pub fn remove_story_bookmark(&mut self, id: i32) -> Result<bool> {
        let (ranges, across) = self.story_range_inventory()?;
        if across.iter().any(
            |kind| matches!(kind, StoryRangeKind::Bookmark { id: existing, .. } if *existing == id),
        ) {
            return Err(Error::Other(format!(
                "bookmark {id} runs across story owners and is not one story range"
            )));
        }
        let entry = ranges.into_iter().find(|entry| {
            matches!(entry.kind, StoryRangeKind::Bookmark { id: existing, .. } if existing == id)
        });
        let Some(entry) = entry else {
            return Ok(false);
        };
        let mut candidate = self.clone_for_staging();
        candidate.remove_story_range_markers(&entry, false)?;
        let reopened = candidate.prepare_and_reopen_staged()?;
        self.commit_staged_mutation(reopened);
        Ok(true)
    }

    /// Move a complete existing root thread to one checked story range.
    /// Unknown IDs, replies and unsupported sources or destinations refuse
    /// without publishing a partial move.
    pub fn move_comment(&mut self, id: i32, range: StoryRunRange) -> Result<()> {
        let selected = self.checked_movable_comment(id)?;
        self.move_comment_thread_to_range(id, &selected, &range, true)
    }

    fn move_comment_thread_to_range(
        &mut self,
        id: i32,
        selected: &StoryRangeRef,
        range: &StoryRunRange,
        allow_noop: bool,
    ) -> Result<()> {
        let mut candidate = self.clone_for_staging();
        candidate.flush_to_package(None)?;
        let thread = candidate.prepare_comment_thread_move(id, selected)?;
        if allow_noop && thread.coherent(id, range)? {
            self.story_range_paragraph_snapshot(&range.start.location)?;
            if range.end.location != range.start.location {
                self.story_range_paragraph_snapshot(&range.end.location)?;
            }
            return Ok(());
        }
        let expected = candidate.move_comment_story_range(&thread.source, range, id)?;
        thread.validate(&mut candidate, id, &expected)?;
        let reopened = candidate.prepare_and_reopen_staged()?;
        self.commit_staged_mutation(reopened);
        Ok(())
    }

    fn prepare_comment_thread_move(
        &self,
        id: i32,
        selected: &StoryRangeRef,
    ) -> Result<CommentThreadMove> {
        let read = CommentAnchorRead::from_prepared(self, AnchorReadScope::Complete(Some(id)))?;
        let ids = read.ownership.descendants(id);
        // Root first preserves its existing projection errors. Every selected
        // descendant is then checked against this same immutable prepared read.
        read.project(id)?;
        for &member in read
            .ownership
            .parents
            .keys()
            .filter(|member| **member != id && ids.contains(member))
        {
            if let (Some(range), _) = read.project(member)?
                && range.start.location.story() != range.end.location.story()
            {
                return Err(Error::Other(format!(
                    "comment {member} range runs across story owners and cannot be moved"
                )));
            }
        }
        let definitions = read
            .ownership
            .entries
            .keys()
            .map(|part| {
                self.package
                    .get_part(part)
                    .map(|bytes| (part.clone(), bytes.to_vec()))
                    .ok_or_else(|| Error::Other("comment definitions part disappeared".into()))
            })
            .collect::<Result<BTreeMap<_, _>>>()?;
        let mut source_order = read
            .paragraphs
            .iter()
            .map(|paragraph| (paragraph.4.0, paragraph.0.story().part_name().to_owned()))
            .collect::<BTreeMap<_, _>>()
            .into_values()
            .collect::<Vec<_>>();
        let mut seen = HashSet::new();
        source_order.retain(|part| seen.insert(part.clone()));
        let mut axes = Vec::new();
        // Scan every actual accepted run, including marker-negative paragraphs.
        // This also retains typed namespace/reference mismatch refusals.
        for (location, paragraph, _, _, _, offset) in &read.paragraphs {
            // A complete read fills every paragraph value, so this error is an
            // internal invariant that a thread move cannot reach.
            let paragraph = paragraph.as_ref().ok_or_else(|| {
                Error::Other("a complete comment read has no paragraph value".into())
            })?;
            #[cfg(test)]
            crate::document::a9_lookup_candidate("move_comment_story_range.candidate.2");
            for (index, path) in paragraph.accepted_run_paths().iter().enumerate() {
                #[cfg(test)]
                crate::document::a9_lookup_candidate("move_comment_story_range.reference_run");
                let run = paragraph.accepted_run(path).ok_or_else(|| {
                    Error::Other("comment reference accepted run path is invalid".into())
                })?;
                for content in &run.content {
                    #[cfg(test)]
                    crate::document::a9_lookup_candidate("move_comment_story_range.candidate.3");
                    let RunContent::CommentReference { id, .. } = content else {
                        continue;
                    };
                    if !ids.contains(id) {
                        continue;
                    }
                    axes.push(crate::document::CommentMoveAxis {
                        id: *id,
                        part: location.story().part_name().to_owned(),
                        paragraph: *offset,
                        index,
                    });
                }
            }
        }
        let source = self.prepare_comment_move_source(
            selected,
            &ids,
            &read.ownership.markers,
            &source_order,
            &axes,
        )?;
        Ok(CommentThreadMove {
            read,
            ids,
            source,
            definitions,
        })
    }

    /// Move an existing root thread onto a literal main-story occurrence.
    /// Search and run splitting follow [`Self::add_comment_on_text`].
    pub fn move_comment_to_text(&mut self, id: i32, anchor: &str, occurrence: usize) -> Result<()> {
        let selected = self.checked_movable_comment(id)?;
        let mut candidate = self.clone_for_staging();
        candidate.flush_to_package(None)?;
        let thread = candidate.prepare_comment_thread_move(id, &selected)?;
        candidate.remove_comment_source_for_move(&thread.source, id)?;
        candidate.anchor_existing_comment_on_text(id, anchor, occurrence)?;
        // The literal guard proved `anchor` on its own axis, where tabs and
        // breaks have zero width. Placement compares the projected anchor
        // text, as the range route does.
        let expected = candidate
            .comment_anchor_text(id)?
            .ok_or_else(|| Error::Other("comment move lost the destination skeleton".into()))?;
        candidate.restore_comment_reference_run(id, &thread.source)?;
        thread.validate(&mut candidate, id, &expected)?;
        let reopened = candidate.prepare_and_reopen_staged()?;
        self.commit_staged_mutation(reopened);
        Ok(())
    }

    pub(crate) fn checked_movable_comment(&self, id: i32) -> Result<StoryRangeRef> {
        let mut proof = self.clone_for_staging();
        proof.flush_to_package(None)?;
        let ownership = proof.comment_ownership_at(&proof.doc_part_name)?;
        match ownership.parents.get(&id) {
            None => return Err(Error::Other(format!("unknown comment {id}"))),
            Some(Some(_)) => {
                return Err(Error::Other(format!(
                    "comment {id} is a reply, not a movable root"
                )));
            }
            Some(None) => {}
        }
        let counts = CommentOwnership::marker_counts(&ownership.markers);
        if counts.get(&id) != Some(&[1, 1, 1]) {
            return Err(Error::Other(format!(
                "comment {id} requires one complete paired range and reference"
            )));
        }
        // This exact accepted projection also rejects hidden, reversed,
        // cross-story or unrepresentable endpoints rather than inventing one.
        // A range across table cells is read but placing it takes one owner.
        let anchor = self
            .comment_anchor(id)?
            .ok_or_else(|| Error::Other(format!("comment {id} has no movable paired range")))?;
        if anchor.start.location.story() != anchor.end.location.story() {
            return Err(Error::Other(format!(
                "comment {id} range runs across story owners and cannot be moved"
            )));
        }
        let paragraphs = proof.story_range_located_paragraphs()?;
        let (mut located, identity_counts) = located_story_markers(&paragraphs)?;
        located.retain(|(_, _, _, marker)| {
            matches!(marker.marker.kind, StoryRangeKind::Comment { id: found } if found == id)
        });
        let (ranges, across) = pair_located_story_markers(&located, &identity_counts)?;
        if !across.is_empty() {
            return Err(Error::Other(format!(
                "comment {id} range runs across story owners and cannot be moved"
            )));
        }
        let mut selected = ranges.into_iter();
        let entry = selected
            .next()
            .ok_or_else(|| Error::Other(format!("comment {id} has no selected source range")))?;
        if selected.next().is_some() {
            return Err(Error::Other(format!(
                "comment {id} has ambiguous source ranges"
            )));
        }
        Ok(entry)
    }

    pub fn move_story_range(
        &mut self,
        selected: &StoryRangeRef,
        range: StoryRunRange,
    ) -> Result<()> {
        if let StoryRangeKind::Comment { id } = selected.kind() {
            let checked = self.checked_movable_comment(*id)?;
            if &checked != selected {
                return Err(Error::Other("selected comment range is stale".into()));
            }
            return self.move_comment_thread_to_range(*id, selected, &range, false);
        }
        if !self.story_ranges()?.contains(selected) {
            return Err(Error::Other("selected story range is stale".to_owned()));
        }
        let mut candidate = self.clone_for_staging();
        let permission_markup = if matches!(selected.kind(), StoryRangeKind::Permission { .. }) {
            Some(candidate.take_permission_range_markers(selected, &range)?)
        } else {
            candidate.remove_story_range_markers(selected, true)?;
            None
        };
        let anchor = match selected.kind() {
            StoryRangeKind::Bookmark { id, name } => RangeAnchor::Bookmark { id: *id, name },
            StoryRangeKind::Comment { id } => RangeAnchor::Comment(*id),
            StoryRangeKind::Permission { id, editor, group } => RangeAnchor::Permission {
                id: *id,
                editor: editor.as_deref(),
                group: group.as_deref(),
            },
            StoryRangeKind::Proofing { kind } => RangeAnchor::Proofing { kind },
        };
        let mut placement_check = self.clone_for_staging();
        placement_check.anchor_story_range(&range, anchor, "story", false, None)?;
        let refreshed = candidate.stories()?;
        let rebase = |position: &StoryRunPosition| -> Result<StoryRunPosition> {
            let source = position.location.story();
            let story = refreshed
                .iter()
                .find(|story| {
                    story.kind() == source.kind()
                        && story.part_name() == source.part_name()
                        && story.owner_index() == source.owner_index()
                })
                .ok_or_else(|| {
                    Error::Other("target story disappeared during range move".to_owned())
                })?;
            Ok(StoryRunPosition {
                location: ContentLocation::new(
                    story.clone(),
                    position.location.item_kind(),
                    position.location.index_path().to_vec(),
                ),
                run_index: position.run_index,
            })
        };
        let range = StoryRunRange {
            start: rebase(&range.start)?,
            end: rebase(&range.end)?,
        };
        candidate.anchor_story_range(&range, anchor, "story", false, None)?;
        let ranges = candidate.story_ranges()?;
        if let Some(markup) = permission_markup {
            let moved = ranges
                .iter()
                .find(|entry| entry.kind() == selected.kind())
                .ok_or_else(|| Error::Other("moved permission has no checked pair".into()))?;
            require_permission_placement(moved.range(), &range)?;
            candidate.restore_permission_range_markers(moved, markup)?;
            let restored = candidate.story_ranges()?;
            let restored = restored
                .iter()
                .find(|entry| entry.kind() == selected.kind())
                .ok_or_else(|| {
                    Error::Other("moved permission source has no checked pair".into())
                })?;
            require_permission_placement(restored.range(), &range)?;
        }
        let reopened = candidate.prepare_and_reopen_staged()?;
        self.commit_staged_mutation(reopened);
        Ok(())
    }

    /// Remove one checked pair. Its attached comment definition, if any,
    /// remains a separate comment operation.
    pub fn remove_story_range(&mut self, selected: &StoryRangeRef) -> Result<bool> {
        if !self.story_ranges()?.contains(selected) {
            return Ok(false);
        }
        let mut candidate = self.clone_for_staging();
        candidate.remove_story_range_markers(selected, false)?;
        let reopened = candidate.prepare_and_reopen_staged()?;
        self.commit_staged_mutation(reopened);
        Ok(true)
    }

    /// Return checked paired-marker ranges in legacy story order.
    ///
    /// Unmatched, reversed, crossing, duplicate and cross-part markers are
    /// rejected, including an omitted pair that crosses a local pair. A unique
    /// bookmark, comment or permission pair with one start and one end in two
    /// owners of one part is omitted when its physical order and nesting are
    /// valid. Its name and identifier still count as taken. Proofing is never
    /// omitted across owners. [`Self::comment_anchor`] reads a comment on its own.
    pub fn story_ranges(&self) -> Result<Vec<StoryRangeRef>> {
        Ok(self.story_range_inventory()?.0)
    }

    /// [`Self::story_ranges`] with the kinds of the pairs it leaves out
    /// across owners, whose names and identifiers stay taken.
    pub(crate) fn story_range_inventory(
        &self,
    ) -> Result<(Vec<StoryRangeRef>, Vec<StoryRangeKind>)> {
        let (paired, _) = self.story_range_metadata()?;
        paired
    }

    /// Pairing result beside bookmark-start name counts from one inventory.
    ///
    /// The outer result fails only when the paragraph projection fails. Name
    /// counts still return when marker scanning or pairing fails. They are the
    /// legacy `CT_P` bookmark-start counts. Owner-grouped paragraph order still
    /// assigns ordinals and the returned range order. Validation order is the
    /// source index and the translated raw byte position.
    #[allow(clippy::type_complexity)]
    pub(crate) fn story_range_metadata(
        &self,
    ) -> Result<(
        Result<(Vec<StoryRangeRef>, Vec<StoryRangeKind>)>,
        HashMap<String, usize>,
    )> {
        let paragraphs = self.story_range_located_paragraphs()?;
        let name_counts = bookmark_start_name_counts(&paragraphs);
        let paired = located_story_markers(&paragraphs).and_then(|(located, identity_counts)| {
            pair_located_story_markers(&located, &identity_counts)
        });
        Ok((paired, name_counts))
    }

    pub(crate) fn ensure_fragment_comment_models_staged(&mut self) -> Result<String> {
        self.ensure_comment_models()?;
        self.ensure_comment_relationships()?;
        self.comments_part_name
            .clone()
            .ok_or_else(|| Error::Other("comments part name is missing".to_owned()))
    }

    pub(crate) fn fragment_comment_dependency_xml(
        source: Option<&CT_Comments>,
        source_extended: Option<&CT_CommentsEx>,
        ids: &[String],
        capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>,
    ) -> Result<Option<Vec<u8>>> {
        if ids.is_empty() {
            return Ok(None);
        }
        let source = source.ok_or_else(|| {
            Error::Other("document fragment references a missing comments part".to_owned())
        })?;
        let included_ids = selected_fragment_comment_ids(source, source_extended, ids)?;
        let mut selected = source.clone();
        selected
            .comments
            .retain(|comment| included_ids.contains(&comment.id));
        selected.extra_xml.clear();
        Ok(Some(
            (match capture {
                Some(capture) => selected.to_xml_with_body_work(capture),
                None => selected.to_xml(),
            })?,
        ))
    }

    pub(crate) fn import_fragment_comments_staged(
        &mut self,
        source: Option<&CT_Comments>,
        source_extended: Option<&CT_CommentsEx>,
        ids: &[String],
        source_owner: Option<&str>,
    ) -> Result<FragmentCommentImport> {
        if ids.is_empty() {
            return Ok(FragmentCommentImport {
                source_owner: None,
                selected_comment_ids: Vec::new(),
                comment_ids: BTreeMap::new(),
                paragraph_ids: HashMap::new(),
            });
        }
        let source = source.ok_or_else(|| {
            Error::Other("document fragment references a missing comments part".to_owned())
        })?;
        self.ensure_comment_models()?;
        self.ensure_comment_relationships()?;
        let included_ids = selected_fragment_comment_ids(source, source_extended, ids)?;

        let mut completed = FragmentCommentImport {
            source_owner: source_owner.map(str::to_owned),
            selected_comment_ids: Vec::new(),
            comment_ids: BTreeMap::new(),
            paragraph_ids: HashMap::new(),
        };
        self.publish_fragment_comment_delta(
            source,
            source_extended,
            &included_ids,
            &mut completed,
        )?;
        Ok(completed)
    }

    pub(crate) fn extend_fragment_comment_import_staged(
        &mut self,
        source: &CT_Comments,
        source_extended: Option<&CT_CommentsEx>,
        ids: &[String],
        source_owner: &str,
        completed: &mut FragmentCommentImport,
    ) -> Result<()> {
        if ids.is_empty() {
            return Ok(());
        }
        if let Some(owner) = completed.source_owner.as_deref() {
            if crate::document::part_name_identity(owner)
                != crate::document::part_name_identity(source_owner)
            {
                return Err(Error::Other(
                    "appended fragment comments have a different original definition owner".into(),
                ));
            }
        } else {
            self.ensure_comment_models()?;
            self.ensure_comment_relationships()?;
            completed.source_owner = Some(source_owner.to_owned());
        }
        let mut selection = completed.comment_ids.keys().cloned().collect::<Vec<_>>();
        selection.extend(ids.iter().cloned());
        let included_ids = selected_fragment_comment_ids(source, source_extended, &selection)?;
        self.publish_fragment_comment_delta(source, source_extended, &included_ids, completed)
    }

    /// Carry selected people joins only for the checked Native copy routes.
    pub(crate) fn import_native_comment_people(
        &mut self,
        source: &Document,
        imported: &FragmentCommentImport,
    ) -> Result<()> {
        if imported.selected_comment_ids.is_empty() {
            return Ok(());
        }
        let source_file = COMMENT_PEOPLE.read(source)?;
        let Some(file) = &source_file else {
            return Ok(());
        };
        let mut authors = std::collections::BTreeSet::new();
        for id in &imported.selected_comment_ids {
            let (_, definition) = source.comment_definition(*id)?;
            authors.extend(definition.author.as_deref());
        }
        if !file.rows.iter().any(|row| {
            row.attributes
                .get("author")
                .is_some_and(|author| authors.contains(author.as_str()))
        }) {
            return Ok(());
        }
        require_exclusive_comment_companion(source, &file.name)?;
        let source_xml = source
            .package
            .get_part(&file.name)
            .expect("checked people source");
        for author in authors {
            let Some(person) = comment_identity_row(&source_file, "author", author, false)? else {
                continue;
            };
            let source_identity = comment_person_presence(source_xml, person)?;
            let scope = crate::document::story_namespace_scope_at(source_xml, person.span.start)?;
            let mut record = crate::document::close_content_fragment_namespaces(
                &source_xml[person.span.clone()],
                &scope,
            )?;
            if plain_people_record(&record)? {
                self.ensure_comment_person(
                    author,
                    source_identity
                        .as_ref()
                        .map(|(provider, user)| (provider.as_str(), user.as_str())),
                )?;
                continue;
            }
            if !portable_opaque_people_record(source_xml, &record)? {
                return Err(Error::Other(
                    "selected comment people payload has unproved context".into(),
                ));
            }
            let people = COMMENT_PEOPLE.read(self)?;
            let part = people.as_ref().map(|file| file.name.as_str());
            if let Some(existing) = comment_identity_row(&people, "author", author, false)? {
                let name = part.expect("selected person has a part");
                let xml = self
                    .package
                    .get_part(name)
                    .expect("checked destination people");
                let existing_identity = comment_person_presence(xml, existing)?;
                if source_identity.is_some()
                    && existing_identity.is_some()
                    && source_identity != existing_identity
                {
                    return Err(Error::Other(
                        "comment author already has a different people identity".into(),
                    ));
                }
                let scope = crate::document::story_namespace_scope_at(xml, existing.span.start)?;
                let closed = crate::document::close_content_fragment_namespaces(
                    &xml[existing.span.clone()],
                    &scope,
                )?;
                if closed == record {
                    continue;
                }
                if !plain_people_record(&closed)? {
                    return Err(Error::Other(
                        "comment people opaque records cannot be merged".into(),
                    ));
                }
                if source_identity.is_none()
                    && let Some((provider, user)) = existing_identity
                {
                    record = crate::revision::append_children_to_element(
                        &record,
                        &person_presence_xml(&provider, &user, false),
                    )?;
                }
                let mut updated = xml.to_vec();
                updated.splice(existing.span.clone(), record);
                COMMENT_PEOPLE.replace(self, name, updated)?;
            } else {
                COMMENT_PEOPLE.append(self, part, &record, false)?;
            }
        }
        Ok(())
    }

    /// Qualify modern ownership only after the original ordinary import prefix.
    /// All paragraph identities come from its completed single allocation pass.
    pub(crate) fn fragment_modern_comment_parts(
        &self,
        source: &Document,
        imported: &FragmentCommentImport,
        capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>,
    ) -> Result<Vec<FragmentModernCommentPart>> {
        if imported.selected_comment_ids.is_empty() {
            return Ok(Vec::new());
        }
        const IDS_REL: &str =
            "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds";
        const CEX_REL: &str =
            "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible";
        const IDS_NS: &str = "http://schemas.microsoft.com/office/word/2016/wordml/cid";
        const CEX_NS: &str = "http://schemas.microsoft.com/office/word/2018/wordml/cex";
        let descriptors = [
            (
                IDS_REL,
                IDS_NS,
                b"commentsIds".as_slice(),
                b"commentId".as_slice(),
            ),
            (
                CEX_REL,
                CEX_NS,
                b"commentsExtensible".as_slice(),
                b"commentExtensible".as_slice(),
            ),
        ];
        let source_parts = descriptors
            .iter()
            .map(|(kind, _, _, _)| source.comment_relationship_part_at(&source.doc_part_name, kind))
            .collect::<Result<Vec<_>>>()?;
        if source_parts.iter().all(Option::is_none) {
            return Ok(Vec::new());
        }
        let actual_owner = source.comment_relationship_part_at(
            &source.doc_part_name,
            oxml_opc::relationship::rel_types::COMMENTS,
        )?;
        if actual_owner.as_deref() != imported.source_owner.as_deref() {
            return Err(Error::Other(
                "document fragment modern comment definition owner changed".into(),
            ));
        }
        let selected = imported
            .selected_comment_ids
            .iter()
            .copied()
            .collect::<HashSet<_>>();
        let graph = source.comment_owned_graph_at(
            &source.doc_part_name,
            None,
            None,
            Some(&selected),
            true,
            capture,
        )?;
        if !source_parts
            .iter()
            .flatten()
            .any(|part| graph.entries.get(part).is_some_and(|rows| !rows.is_empty()))
        {
            return Ok(Vec::new());
        }
        for (package, owner) in [
            (&source.package, &source.doc_part_name),
            (&self.package, &self.doc_part_name),
        ] {
            for (kind, _, _, _) in descriptors {
                let target = package
                    .get_part_rels(owner)
                    .into_iter()
                    .flat_map(|relations| &relations.items)
                    .find(|relationship| {
                        oxml_opc::relationship::rel_types::is_same_relationship_type(
                            &relationship.rel_type,
                            kind,
                        ) && crate::document::relationship_is_internal(relationship)
                    })
                    .map(|relationship| {
                        OpcPackage::resolve_rel_target(owner, &relationship.target)
                    });
                if let Some(target) = target {
                    for (other_owner, relationships) in &package.part_rels {
                        if crate::document::part_name_identity(other_owner)
                            == crate::document::part_name_identity(owner)
                        {
                            continue;
                        }
                        if relationships.items.iter().any(|relationship| {
                            oxml_opc::relationship::rel_types::is_same_relationship_type(
                                &relationship.rel_type,
                                kind,
                            ) && crate::document::relationship_is_internal(relationship)
                                && crate::document::part_name_identity(
                                    &OpcPackage::resolve_rel_target(
                                        other_owner,
                                        &relationship.target,
                                    ),
                                ) == crate::document::part_name_identity(&target)
                        }) {
                            return Err(Error::Other(
                                "comment part ownership is external or ambiguous".into(),
                            ));
                        }
                    }
                }
            }
        }
        let mut occupied = HashSet::new();
        for (kind, namespace, root, item) in descriptors {
            if let Some(part) = self.comment_relationship_part_at(&self.doc_part_name, kind)? {
                let xml = self
                    .package
                    .get_part(&part)
                    .expect("checked modern destination");
                for row in comment_part_entries(xml, namespace, root, item)? {
                    let value = row
                        .attributes
                        .get("durableId")
                        .ok_or_else(|| Error::Other("comment companion has no durableId".into()))?;
                    if value.len() != 8 {
                        return Err(Error::Other(
                            "comment companion has invalid durable identity".into(),
                        ));
                    }
                    occupied.insert(u32::from_str_radix(value, 16).map_err(|_| {
                        Error::Other("comment companion has invalid durable identity".into())
                    })?);
                }
            }
        }
        let mut paragraph_map = HashMap::new();
        for (old, new) in &imported.paragraph_ids {
            if paragraph_map
                .insert(old.to_ascii_uppercase(), new.clone())
                .is_some()
            {
                return Err(Error::Other(
                    "comment paragraph identity is ambiguous".into(),
                ));
            }
        }
        let mut durable_map = HashMap::new();
        let mut parts = Vec::new();
        for ((kind, namespace, root, item), source_part) in
            descriptors.into_iter().zip(source_parts)
        {
            let Some(source_part) = source_part else {
                continue;
            };
            let xml = source
                .package
                .get_part(&source_part)
                .expect("checked modern source");
            let owned = graph
                .entries
                .get(&source_part)
                .expect("qualified modern source");
            // Legacy absence stays absent, including a container whose
            // complete rows belong only to unselected comments. Never invent
            // a row to fill a selected ordinary definition.
            let entries = comment_part_entries(xml, namespace, root, item)?;
            let mut rows = Vec::new();
            for row in entries {
                if !owned
                    .iter()
                    .any(|(id, span)| selected.contains(id) && *span == row.span)
                {
                    continue;
                }
                let mut replacements = BTreeMap::new();
                if kind == IDS_REL {
                    let old_para = row.attributes.get("paraId").expect("qualified paragraph");
                    let new_para = paragraph_map
                        .get(&old_para.to_ascii_uppercase())
                        .ok_or_else(|| {
                            Error::Other("document fragment paragraph remap is incomplete".into())
                        })?;
                    replacements.insert("paraId".to_owned(), new_para.clone());
                    let old = row.attributes.get("durableId").expect("qualified durable");
                    let identity = u32::from_str_radix(old, 16).map_err(|_| {
                        Error::Other("comment companion has invalid durable identity".into())
                    })?;
                    let new = if occupied.insert(identity) {
                        old.clone()
                    } else {
                        allocate_para_id_from_occupied(&mut occupied)?
                    };
                    durable_map.insert(old.to_ascii_uppercase(), new.clone());
                    replacements.insert("durableId".to_owned(), new);
                } else {
                    let old = row.attributes.get("durableId").expect("qualified durable");
                    let new = durable_map.get(&old.to_ascii_uppercase()).ok_or_else(|| {
                        Error::Other(format!(
                            "comment companion durableId {old} has unprovable linkage"
                        ))
                    })?;
                    replacements.insert("durableId".to_owned(), new.clone());
                }
                rows.push((row.span, replacements));
            }
            if !rows.is_empty() {
                parts.push(FragmentModernCommentPart {
                    source_part,
                    destination_part: self
                        .comment_relationship_part_at(&self.doc_part_name, kind)?,
                    relationship_type: kind,
                    namespace,
                    root,
                    item,
                    rows,
                });
            }
        }
        Ok(parts)
    }

    fn publish_fragment_comment_delta(
        &mut self,
        source: &CT_Comments,
        source_extended: Option<&CT_CommentsEx>,
        included_ids: &HashSet<i32>,
        completed: &mut FragmentCommentImport,
    ) -> Result<()> {
        let remap = &mut completed.comment_ids;
        let paragraph_remap = &mut completed.paragraph_ids;
        let already_imported = remap.keys().cloned().collect::<HashSet<_>>();
        let mut reserved_para_ids =
            occupied_para_ids(self.comments.as_deref(), self.comments_extended.as_deref());
        for comment in source.comments.iter().filter(|comment| {
            included_ids.contains(&comment.id)
                && !already_imported.contains(&comment.id.to_string())
        }) {
            let new_id = self.reserve_authored_comment_id()?;
            remap.insert(comment.id.to_string(), new_id.to_string());
            for old_para_id in comment.paragraph_ids.iter().flatten() {
                let new_para_id = allocate_para_id_from_occupied(&mut reserved_para_ids)?;
                paragraph_remap.insert(old_para_id.clone(), new_para_id);
            }
        }

        let mut imported_comments = Vec::new();
        for source_comment in source.comments.iter().filter(|comment| {
            included_ids.contains(&comment.id)
                && !already_imported.contains(&comment.id.to_string())
        }) {
            let new_id = remap
                .get(&source_comment.id.to_string())
                .and_then(|id| id.parse::<i32>().ok())
                .ok_or_else(|| {
                    Error::Other("document fragment comment remap is incomplete".to_owned())
                })?;
            let mut imported = source_comment.clone();
            imported.id = new_id;
            for para_id in imported.paragraph_ids.iter_mut().flatten() {
                *para_id = paragraph_remap.get(para_id).cloned().ok_or_else(|| {
                    Error::Other("document fragment paragraph remap is incomplete".to_owned())
                })?;
            }
            imported_comments.push(imported);
        }
        let mut imported_extended = Vec::new();
        if let Some(source_extended) = source_extended {
            let new_paragraph_ids = source
                .comments
                .iter()
                .filter(|comment| {
                    included_ids.contains(&comment.id)
                        && !already_imported.contains(&comment.id.to_string())
                })
                .flat_map(|comment| comment.paragraph_ids.iter().flatten())
                .collect::<HashSet<_>>();
            for extension in &source_extended.comments {
                if !new_paragraph_ids.contains(&extension.para_id) {
                    continue;
                }
                let Some(para_id) = paragraph_remap.get(&extension.para_id).cloned() else {
                    continue;
                };
                let para_id_parent = extension
                    .para_id_parent
                    .as_ref()
                    .map(|parent| {
                        paragraph_remap.get(parent).cloned().ok_or_else(|| {
                            Error::Other(
                                "document fragment comment parent is outside the selected closure"
                                    .to_owned(),
                            )
                        })
                    })
                    .transpose()?;
                let mut imported = extension.clone();
                imported.para_id = para_id;
                imported.para_id_parent = para_id_parent;
                imported_extended.push(imported);
            }
        }
        // Keep all fallible mapping and parent checks ahead of context closure.
        for imported in &mut imported_comments {
            inherit_fragment_comment_entry_context(
                &mut imported.extra_attributes,
                &source.root_attributes,
                "w",
            );
        }
        if let Some(source_extended) = source_extended {
            for imported in &mut imported_extended {
                inherit_fragment_comment_entry_context(
                    &mut imported.extra_attributes,
                    &source_extended.root_attributes,
                    "w15",
                );
            }
        }
        self.comments
            .as_mut()
            .map(Arc::make_mut)
            .expect("fragment comment models were initialized")
            .comments
            .extend(imported_comments);

        if !imported_extended.is_empty() {
            self.comments_extended
                .as_mut()
                .map(Arc::make_mut)
                .expect("fragment comment extension model was initialized")
                .comments
                .extend(imported_extended);
        }
        completed.selected_comment_ids = source
            .comments
            .iter()
            .filter(|comment| {
                included_ids.contains(&comment.id)
                    || already_imported.contains(&comment.id.to_string())
            })
            .map(|comment| comment.id)
            .collect();
        self.comments_dirty = true;
        Ok(())
    }

    /// Return bookmarks and malformed marker reports in main-story paragraph order.
    ///
    /// Reported body indexes count typed paragraphs recursively through tables and
    /// block content controls. Reported run indexes use accepted-view run boundaries.
    /// `BookmarkRef::direct_range` also reports the direct body child index when
    /// both markers sit in direct body paragraphs.
    pub fn bookmarks(&self) -> Vec<BookmarkRef> {
        #[derive(Clone)]
        struct Marker {
            position: RunPosition,
            direct_position: Option<RunPosition>,
            start: bool,
            id: Option<i32>,
            name: Option<String>,
        }

        let mut markers = Vec::new();
        let mut paragraphs = Vec::new();
        for (direct_index, item) in self.document.body.content.iter().enumerate() {
            let mut item_paragraphs = Vec::new();
            collect_main_story_paragraphs(std::slice::from_ref(item), &mut item_paragraphs);
            let direct_index =
                matches!(item.as_ref(), BodyContent::Paragraph(_)).then_some(direct_index);
            paragraphs.extend(
                item_paragraphs
                    .into_iter()
                    .map(|paragraph| (paragraph, direct_index)),
            );
        }
        for (body_index, (paragraph, direct_index)) in paragraphs.into_iter().enumerate() {
            for marker in paragraph.current_bookmark_projection() {
                let run_index = marker.projected_run_index();
                markers.push(Marker {
                    position: RunPosition {
                        body_index,
                        run_index,
                    },
                    direct_position: direct_index.map(|body_index| RunPosition {
                        body_index,
                        run_index,
                    }),
                    start: marker.is_start(),
                    id: marker.id(),
                    name: marker.name().map(str::to_owned),
                });
            }
        }

        let mut by_id: HashMap<i32, Vec<usize>> = HashMap::new();
        let mut results = Vec::new();
        for (index, marker) in markers.iter().enumerate() {
            if let Some(id) = marker.id {
                by_id.entry(id).or_default().push(index);
            } else {
                results.push((
                    index,
                    BookmarkRef {
                        id: None,
                        name: marker.name.clone(),
                        range: None,
                        direct_range: None,
                        text: String::new(),
                        issue: Some("bookmark marker has a malformed or missing id".to_owned()),
                    },
                ));
            }
        }

        for (id, indices) in by_id {
            let starts = indices
                .iter()
                .copied()
                .filter(|index| markers[*index].start)
                .collect::<Vec<_>>();
            let ends = indices
                .iter()
                .copied()
                .filter(|index| !markers[*index].start)
                .collect::<Vec<_>>();
            let first = indices.iter().copied().min().unwrap_or(0);
            let name = starts
                .first()
                .and_then(|index| markers[*index].name.clone());
            let (range, issue) = if starts.len() != 1 || ends.len() != 1 {
                (
                    None,
                    Some(format!(
                        "bookmark id {id} has {} start markers and {} end markers",
                        starts.len(),
                        ends.len()
                    )),
                )
            } else if name.is_none() {
                (None, Some(format!("bookmark id {id} has a missing name")))
            } else {
                let candidate = RunRange {
                    start: markers[starts[0]].position,
                    end: markers[ends[0]].position,
                };
                if candidate.start > candidate.end
                    || (candidate.start == candidate.end && starts[0] > ends[0])
                {
                    (
                        None,
                        Some(format!("bookmark id {id} ends before it starts")),
                    )
                } else {
                    (Some(candidate), None)
                }
            };
            let direct_range = range.and_then(|_| {
                Some(RunRange {
                    start: markers[starts[0]].direct_position?,
                    end: markers[ends[0]].direct_position?,
                })
            });
            let text = range
                .map(|_| {
                    bookmark_range_text(
                        &self.document.body.content,
                        markers[starts[0]].position.body_index,
                        markers[starts[0]].position.run_index,
                        markers[ends[0]].position.body_index,
                        markers[ends[0]].position.run_index,
                    )
                })
                .unwrap_or_default();
            results.push((
                first,
                BookmarkRef {
                    id: Some(id),
                    name,
                    range,
                    direct_range,
                    text,
                    issue,
                },
            ));
        }

        let mut name_counts = HashMap::new();
        for (_, bookmark) in &results {
            if bookmark.range.is_some()
                && let Some(name) = bookmark.name.as_deref()
            {
                *name_counts.entry(name.to_owned()).or_insert(0usize) += 1;
            }
        }
        for (_, bookmark) in &mut results {
            if bookmark
                .name
                .as_ref()
                .is_some_and(|name| name_counts.get(name).copied().unwrap_or(0) > 1)
            {
                bookmark.issue = Some(format!(
                    "bookmark name {} is duplicated",
                    bookmark.name.as_deref().unwrap_or("")
                ));
                bookmark.range = None;
                bookmark.direct_range = None;
                bookmark.text.clear();
            }
        }
        results.sort_by_key(|(index, _)| *index);
        results.into_iter().map(|(_, bookmark)| bookmark).collect()
    }

    /// Insert a bookmark over a half-open range of body paragraph runs.
    ///
    /// Run indexes count the runs that `Paragraph::runs` lists. The markers
    /// go inside an inline content control when the range starts or ends
    /// between two of its runs, and around the control when the range covers
    /// it. A range that cannot be anchored exactly, such as one that crosses
    /// the edge of a control or ends between two runs of a tracked insertion,
    /// is an error and leaves the document unchanged.
    pub fn add_bookmark(&mut self, name: &str, range: RunRange) -> Result<i32> {
        self.insert_bookmark(name, range)
    }

    fn insert_bookmark(&mut self, name: &str, range: RunRange) -> Result<i32> {
        validate_bookmark_name(name)?;
        validate_bookmark_range(&self.document.body.content, range)?;
        if self
            .bookmarks()
            .iter()
            .any(|bookmark| bookmark.name() == Some(name))
        {
            return Err(Error::Other(format!("bookmark name {name} already exists")));
        }
        let mut identifiers = self.identifiers.clone();
        let id = Arc::make_mut(&mut identifiers).reserve_bookmark_id()?;
        anchor_body_range(
            &mut self.document.body.content,
            range,
            RangeAnchor::Bookmark { id, name },
            "bookmark",
        )?;
        self.identifiers = identifiers;
        self.invalidate_layout();
        Ok(id)
    }

    /// Return comments in their package part order.
    pub fn comments(&self) -> Vec<CommentRef<'_>> {
        let Some(comments) = self.comments.as_deref() else {
            return Vec::new();
        };
        let by_para_id = comments
            .comments
            .iter()
            .flat_map(|comment| para_ids(comment).map(|para_id| (para_id, comment.id)))
            .collect::<HashMap<_, _>>();
        comments
            .comments
            .iter()
            .map(|comment| {
                let extension = last_para_id(comment).and_then(|para_id| {
                    self.comments_extended
                        .as_deref()?
                        .comments
                        .iter()
                        .find(|entry| entry.para_id == para_id)
                });
                let parent_id = extension
                    .and_then(|entry| entry.para_id_parent.as_deref())
                    .and_then(|para_id| by_para_id.get(para_id).copied());
                CommentRef {
                    document: self,
                    inner: comment,
                    extension,
                    parent_id,
                }
            })
            .collect()
    }

    /// Add a comment over a half-open range of body paragraph runs.
    ///
    /// Run indexes count the runs that `Paragraph::runs` lists, and the
    /// range markers are placed as [`Self::add_bookmark`] places its markers.
    /// The reference run follows the end marker. A range that cannot be
    /// anchored exactly is an error and leaves the document unchanged. Each
    /// line of `text` becomes one paragraph of the comment.
    pub fn add_comment(
        &mut self,
        range: RunRange,
        author: &str,
        initials: Option<&str>,
        text: &str,
    ) -> Result<i32> {
        self.add_comment_with_date(range, author, initials, text, None)
    }

    /// Author a body comment with the supplied collaboration identity and UTC date.
    pub fn add_comment_with_context(
        &mut self,
        range: RunRange,
        text: &str,
        context: &crate::CollaborationContext,
    ) -> Result<i32> {
        self.add_comment_authoring(
            range,
            context.author(),
            context.initials(),
            text,
            CommentDate::CanonicalUtc(context.timestamp()),
        )
    }

    /// Author a checked story comment with the supplied collaboration context.
    pub fn add_story_comment_with_context(
        &mut self,
        range: StoryRunRange,
        text: &str,
        context: &crate::CollaborationContext,
    ) -> Result<i32> {
        self.add_story_comment_authoring(
            range,
            context.author(),
            context.initials(),
            text,
            CommentDate::CanonicalUtc(context.timestamp()),
        )
    }

    /// Reply to a comment with the supplied collaboration context.
    pub fn reply_to_with_context(
        &mut self,
        parent_id: i32,
        text: &str,
        context: &crate::CollaborationContext,
    ) -> Result<i32> {
        self.reply_to_authoring(
            parent_id,
            context.author(),
            context.initials(),
            text,
            CommentDate::CanonicalUtc(context.timestamp()),
        )
    }

    /// Add a dated comment over a half-open range of body paragraph runs.
    ///
    /// `date`, when present, must be an RFC 3339 timestamp. No date is the
    /// deterministic default used by [`Document::add_comment`]. Each line of
    /// `text` becomes one paragraph of the comment.
    pub fn add_comment_with_date(
        &mut self,
        range: RunRange,
        author: &str,
        initials: Option<&str>,
        text: &str,
        date: Option<&str>,
    ) -> Result<i32> {
        self.add_comment_authoring(range, author, initials, text, CommentDate::Explicit(date))
    }

    fn add_comment_authoring(
        &mut self,
        range: RunRange,
        author: &str,
        initials: Option<&str>,
        text: &str,
        date: CommentDate<'_>,
    ) -> Result<i32> {
        reject_non_xml_comment(author, initials, text)?;
        let mut candidate = self.clone_for_staging();
        let id = candidate.add_comment_staged(range, author, initials, text, date)?;
        candidate.flush_dirty_related_story_models()?;
        self.commit_staged_mutation(candidate);
        Ok(id)
    }

    /// Add a dated comment over a checked body, table-cell, or endnote run range.
    ///
    /// Word does not retain new direct anchors in text boxes, headers, footers,
    /// or footnotes. Those physical destinations refuse without publication.
    ///
    /// A body location can also name a paragraph inside a block content
    /// control with the two-segment path that
    /// [`Document::paragraph_story_location`] returns. Run indexes count the
    /// runs that `Paragraph::runs` lists, as in [`Document::add_comment`].
    /// Each line of `text` becomes one paragraph of the comment.
    pub fn add_story_comment_with_date(
        &mut self,
        range: StoryRunRange,
        author: &str,
        initials: Option<&str>,
        text: &str,
        date: Option<&str>,
    ) -> Result<i32> {
        self.add_story_comment_authoring(range, author, initials, text, CommentDate::Explicit(date))
    }

    fn add_story_comment_authoring(
        &mut self,
        range: StoryRunRange,
        author: &str,
        initials: Option<&str>,
        text: &str,
        date: CommentDate<'_>,
    ) -> Result<i32> {
        reject_non_xml_comment(author, initials, text)?;
        let mut candidate = self.clone_for_staging();
        let id = candidate.add_story_comment_staged(range, author, initials, text, date)?;
        let reopened = candidate.prepare_and_reopen_staged()?;
        if let Err(original_error) = reopened.story_ranges() {
            // The generic range API deliberately requires nested pairs. A
            // valid reply has crossing comment pairs, so qualify those on
            // their own while retaining every noncomment and mixed boundary.
            let qualified = qualify_crossing_comment_ranges(&reopened, id);
            if qualified.is_err() {
                return Err(original_error);
            }
        }
        self.commit_staged_mutation(reopened);
        Ok(id)
    }

    /// Add a comment over a checked body, table-cell, or endnote run range, as
    /// [`Self::add_story_comment_with_date`] does without a date.
    pub fn add_story_comment(
        &mut self,
        range: StoryRunRange,
        author: &str,
        initials: Option<&str>,
        text: &str,
    ) -> Result<i32> {
        self.add_story_comment_with_date(range, author, initials, text, None)
    }

    fn add_story_comment_staged(
        &mut self,
        range: StoryRunRange,
        author: &str,
        initials: Option<&str>,
        text: &str,
        date: CommentDate<'_>,
    ) -> Result<i32> {
        validate_comment_date(date.primary())?;
        if range.start.location.story() != range.end.location.story() {
            return Err(Error::Other(
                "comment story range must stay in one story owner".to_owned(),
            ));
        }
        if range.start.location != range.end.location
            || range.start.location.index_path().len() == 2
            || range.end.location.index_path().len() == 2
            || matches!(
                range.start.location.story().kind(),
                crate::StoryKind::TableCell
                    | crate::StoryKind::Header
                    | crate::StoryKind::Footer
                    | crate::StoryKind::Footnote
                    | crate::StoryKind::Endnote
                    | crate::StoryKind::Comment
                    | crate::StoryKind::TextBox
            )
        {
            let id = self.reserve_authored_comment_id()?;
            self.anchor_story_range(&range, RangeAnchor::Comment(id), "comment", false, None)?;
            self.ensure_comment_models()?;
            self.ensure_comment_relationships()?;
            self.push_comment_definition(id, author, initials, text, date)?;
            self.comments_dirty = true;
            self.invalidate_layout();
            return Ok(id);
        }
        let mut start = self.story_paragraph_mut(&range.start.location)?.clone();
        let mut end = self.story_paragraph_mut(&range.end.location)?.clone();
        for (label, position, paragraph) in
            [("start", &range.start, &start), ("end", &range.end, &end)]
        {
            let run_count = paragraph.accepted_run_paths().len();
            if position.run_index > run_count {
                return Err(Error::Other(format!(
                    "comment range {label} run index {} exceeds paragraph run count {run_count}",
                    position.run_index,
                )));
            }
        }
        if range.start.location == range.end.location && range.start.run_index > range.end.run_index
        {
            return Err(Error::Other(
                "comment story range start must not follow its end".to_owned(),
            ));
        }

        let id = self.reserve_authored_comment_id()?;
        if range.start.location == range.end.location {
            anchor_paragraph_range(
                &mut start,
                Some(range.start.run_index),
                Some(range.end.run_index),
                RangeAnchor::Comment(id),
                "comment",
            )?;
            *self.story_paragraph_mut(&range.start.location)? = start;
        } else {
            anchor_paragraph_range(
                &mut start,
                Some(range.start.run_index),
                None,
                RangeAnchor::Comment(id),
                "comment",
            )?;
            anchor_paragraph_range(
                &mut end,
                None,
                Some(range.end.run_index),
                RangeAnchor::Comment(id),
                "comment",
            )?;
            *self.story_paragraph_mut(&range.start.location)? = start;
            *self.story_paragraph_mut(&range.end.location)? = end;
        }

        self.ensure_comment_models()?;
        self.ensure_comment_relationships()?;
        self.push_comment_definition(id, author, initials, text, date)?;
        self.comments_dirty = true;
        self.invalidate_layout();
        Ok(id)
    }

    fn add_comment_staged(
        &mut self,
        range: RunRange,
        author: &str,
        initials: Option<&str>,
        text: &str,
        date: CommentDate<'_>,
    ) -> Result<i32> {
        validate_comment_date(date.primary())?;
        self.validate_run_range(range)?;
        self.ensure_comment_models()?;
        self.ensure_comment_relationships()?;
        let id = self.reserve_authored_comment_id()?;
        self.push_comment_definition(id, author, initials, text, date)?;
        anchor_body_range(
            &mut self.document.body.content,
            range,
            RangeAnchor::Comment(id),
            "comment",
        )?;
        self.comments_dirty = true;
        self.invalidate_layout();
        Ok(id)
    }

    /// Add a comment on the `occurrence`-th match of `anchor`, counted from
    /// zero, in the main story.
    ///
    /// Matches are case-sensitive and non-overlapping, in document order
    /// through body paragraphs, tables and block content controls, and one
    /// match never spans two paragraphs. They are found in the literal run
    /// text that [`Document::split_run`] offsets count, so tabs and breaks
    /// have no width. The runs at both ends of the match are split and the
    /// comment is anchored on the runs between the splits as
    /// [`Self::add_comment`] anchors a run range. `date`, when present, must
    /// be an RFC 3339 timestamp. A missing occurrence or a match that cannot
    /// be anchored exactly is an error and leaves the document unchanged. A
    /// match is not exact when its range would also show text that the
    /// literal text leaves out, such as the result of a field between two of
    /// its runs. Each line of `text` becomes one paragraph of the comment.
    pub fn add_comment_on_text(
        &mut self,
        anchor: &str,
        occurrence: usize,
        author: &str,
        initials: Option<&str>,
        text: &str,
        date: Option<&str>,
    ) -> Result<i32> {
        reject_non_xml_comment(author, initials, text)?;
        let mut candidate = self.clone_for_staging();
        let id = candidate
            .add_comment_on_text_staged(anchor, occurrence, author, initials, text, date)?;
        candidate.flush_dirty_related_story_models()?;
        self.commit_staged_mutation(candidate);
        Ok(id)
    }

    fn add_comment_on_text_staged(
        &mut self,
        anchor: &str,
        occurrence: usize,
        author: &str,
        initials: Option<&str>,
        text: &str,
        date: Option<&str>,
    ) -> Result<i32> {
        validate_comment_date(date)?;
        if anchor.is_empty() {
            return Err(Error::Other(
                "comment anchor text must not be empty".to_owned(),
            ));
        }
        self.ensure_comment_models()?;
        self.ensure_comment_relationships()?;
        let id = self.reserve_authored_comment_id()?;
        self.anchor_existing_comment_on_text(id, anchor, occurrence)?;
        self.push_comment_definition(id, author, initials, text, CommentDate::Explicit(date))?;
        self.comments_dirty = true;
        self.invalidate_layout();
        Ok(id)
    }

    // Shared existing literal finder and checked splitter. Moving a comment
    // supplies its identity directly and never allocates a temporary thread.
    fn anchor_existing_comment_on_text(
        &mut self,
        id: i32,
        anchor: &str,
        occurrence: usize,
    ) -> Result<()> {
        let fast_source = self.anchor_comment_in_body(id, anchor, occurrence)?;
        // Read actual namespace scopes after the mutable walk releases its borrow.
        // Preserved field results count, while tabs and breaks have zero width.
        // For a clean plain paragraph with no custom namespaces, check the
        // anchored paragraph fragment directly instead of round-tripping the
        // entire main story.
        let shown = match fast_source {
            Some(paragraph_source) => {
                CT_P::comment_range_text_from_source(&paragraph_source, id)?.unwrap_or_default()
            }
            None => self.comment_literal_range_text(id)?.unwrap_or_default(),
        };
        if shown != anchor {
            return Err(Error::Other(format!(
                "comment anchor text {anchor:?} occurrence {occurrence} cannot be anchored exactly: its range would show {shown:?}"
            )));
        }
        self.invalidate_layout();
        Ok(())
    }

    /// Split and anchor comment `id` on the selected literal occurrence. Each
    /// paragraph is searched borrowed, so only the anchored slot detaches.
    ///
    /// Returns a standalone single-paragraph document XML envelope when the
    /// anchored paragraph is clean and the document carries no custom root or
    /// body namespace declarations, letting the literal guard avoid a full
    /// main-story serialization and re-parse.
    fn anchor_comment_in_body(
        &mut self,
        id: i32,
        anchor: &str,
        occurrence: usize,
    ) -> Result<Option<Vec<u8>>> {
        if anchor.is_empty() {
            return Err(Error::Other("comment anchor text must not be empty".into()));
        }
        let allow_fast_guard = self.has_clean_main_namespaces();
        let mut remaining = occurrence;
        let mut anchored = None;
        let mut fast_source = None;
        // Search each paragraph borrowed, so only the anchored slot detaches.
        visit_body_paragraphs_lazy(&mut self.document.body.content, &mut |paragraph| {
            if anchored.is_some() {
                return;
            }
            let literal = paragraph.get().accepted_literal_text();
            let matches = literal
                .match_indices(anchor)
                .map(|(byte, _)| byte)
                .collect::<Vec<_>>();
            let Some(byte) = matches.get(remaining) else {
                remaining -= matches.len();
                return;
            };
            let start = literal[..*byte].chars().count();
            let end = start + anchor.chars().count();
            let paragraph = paragraph.get_mut();
            let result = paragraph
                .split_accepted_literal_span(start, end)
                .map_err(|error| {
                    Error::Other(format!("comment anchor text cannot be split: {error}"))
                })
                .and_then(|(start, end)| {
                    anchor_paragraph_range(
                        paragraph,
                        Some(start),
                        Some(end),
                        RangeAnchor::Comment(id),
                        "comment",
                    )
                });
            if result.is_ok()
                && allow_fast_guard
                && paragraph.content_controls.is_empty()
                && paragraph.hyperlinks.is_empty()
                && paragraph.revisions.is_empty()
                && paragraph.equations.is_empty()
                && paragraph.extra_xml.is_empty()
                && paragraph.properties.as_ref().is_none_or(|props| {
                    props.num_pr_extra_attributes.is_empty()
                        && props.num_pr_extra_xml.is_empty()
                        && props.numbering_revision.is_none()
                        && props.numbering_revision_xml.is_empty()
                        && props.change.is_none()
                        && props.revision_xml.is_empty()
                })
                && paragraph.runs.iter().all(|run| {
                    run.extra_xml.is_empty()
                        && run.alt_drawings.is_empty()
                        && run.properties.as_ref().is_none_or(|props| {
                            props.font_extra_attributes.is_empty()
                                && props.color_extra_attributes.is_empty()
                                && props.language_extra_attributes.is_empty()
                                && props.revision_markers.is_empty()
                                && props.change.is_none()
                                && props.revision_xml.is_empty()
                        })
                        && run.content.iter().all(|content| {
                            matches!(
                                content,
                                RunContent::Text(_)
                                    | RunContent::Tab
                                    | RunContent::Break(_)
                                    | RunContent::Symbol { .. }
                                    | RunContent::SpecialCharacter(_)
                                    | RunContent::CommentReference { .. }
                            )
                        })
                })
            {
                let mut xml = Vec::with_capacity(256);
                xml.extend_from_slice(
                    b"<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>",
                );
                let mut writer = quick_xml::Writer::new(&mut xml);
                if paragraph.to_xml(&mut writer).is_ok() {
                    xml.extend_from_slice(b"</w:body></w:document>");
                    fast_source = Some(xml);
                }
            }
            anchored = Some(result);
        });
        anchored.ok_or_else(|| {
            // Every paragraph was searched, so `remaining` counts past them all.
            let found = occurrence - remaining;
            let times = if found == 1 { "time" } else { "times" };
            Error::Other(format!(
                "comment anchor text {anchor:?} has no occurrence {occurrence}: it occurs {found} {times} in the main story"
            ))
        })??;
        Ok(fast_source)
    }

    /// Append comment `id`, holding one paragraph per line of `text`, and its
    /// thread entry to the comment models, which must already exist.
    fn push_comment_definition(
        &mut self,
        id: i32,
        author: &str,
        initials: Option<&str>,
        text: &str,
        date: CommentDate<'_>,
    ) -> Result<()> {
        self.prepare_comment_authoring()?;
        let mut occupied = self.comment_authoring_para_ids()?;
        let (paragraphs, paragraph_ids, para_id) = comment_text_paragraphs(text, &mut occupied)?;
        self.comments
            .as_mut()
            .map(Arc::make_mut)
            .expect("comment model was initialized")
            .comments
            .push(CT_Comment {
                id,
                author: Some(author.to_owned()),
                date: date.primary().map(str::to_owned),
                initials: initials.map(str::to_owned),
                paragraphs,
                paragraph_ids,
                extra_attributes: Vec::new(),
                extra_xml: Vec::new(),
            });
        self.ensure_modern_comment(&para_id, Some(author), date)?;
        self.comments_extended
            .as_mut()
            .map(Arc::make_mut)
            .expect("comments-extended model was initialized")
            .comments
            .push(CT_CommentEx {
                para_id,
                para_id_parent: None,
                done: None,
                extra_attributes: Vec::new(),
            });
        Ok(())
    }

    /// Prepare only the part being authored. Imported parts remain unchanged
    /// until an add or reply actually needs these Word conventions.
    fn prepare_comment_authoring(&mut self) -> Result<()> {
        use rdocx_oxml::styles::StyleType;
        let definitions = [
            ("CommentText", StyleType::Paragraph, "Normal"),
            (
                "CommentReference",
                StyleType::Character,
                "DefaultParagraphFont",
            ),
        ];
        for (id, kind, _) in &definitions {
            if let Some(existing) = self.styles.get_by_id(id)
                && existing.style_type != *kind
            {
                return Err(Error::Other(format!(
                    "comment style {id} has the wrong type"
                )));
            }
        }
        for (id, kind, base) in definitions {
            if self.styles.get_by_id(id).is_some() {
                continue;
            }
            let mut builder = if kind == StyleType::Paragraph {
                crate::StyleBuilder::paragraph(id, id)
            } else {
                crate::StyleBuilder::character(id, id)
            };
            if self.styles.get_by_id(base).is_some() {
                builder = builder.based_on(base);
            }
            self.add_style(builder)?;
        }
        let attributes = &mut self
            .comments
            .as_mut()
            .map(Arc::make_mut)
            .expect("comment model exists")
            .root_attributes;
        const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        let namespace = |prefix: &str| {
            attributes
                .iter()
                .find(|(name, _)| name == &format!("xmlns:{prefix}"))
                .map(|(_, value)| value.as_str())
        };
        let existing = attributes.iter().position(|(name, _)| {
            name.split_once(':').is_some_and(|(prefix, local)| {
                local == "Ignorable" && namespace(prefix) == Some(MC)
            })
        });
        if let Some(index) = existing {
            let tokens = &mut attributes[index].1;
            if !tokens.split_whitespace().any(|token| token == "w14") {
                if !tokens.is_empty() {
                    tokens.push(' ');
                }
                tokens.push_str("w14");
            }
        } else {
            let prefix = attributes
                .iter()
                .find_map(|(name, uri)| {
                    name.strip_prefix("xmlns:")
                        .filter(|_| uri == MC)
                        .map(str::to_owned)
                })
                .unwrap_or_else(|| {
                    (0usize..)
                        .map(|index| {
                            if index == 0 {
                                "mc".to_owned()
                            } else {
                                format!("mc{index}")
                            }
                        })
                        .find(|prefix| namespace(prefix).is_none())
                        .expect("finite attribute list")
                });
            if namespace(&prefix).is_none() {
                attributes.push((format!("xmlns:{prefix}"), MC.to_owned()));
            }
            attributes.push((format!("{prefix}:Ignorable"), "w14".to_owned()));
        }
        if !attributes.iter().any(|(name, _)| name == "xmlns:w14") {
            attributes.push((
                "xmlns:w14".to_owned(),
                "http://schemas.microsoft.com/office/word/2010/wordml".to_owned(),
            ));
        }
        Ok(())
    }

    /// Add a reply linked to the selected comment's last paragraph. Each line
    /// of `text` becomes one paragraph of the reply.
    pub fn reply_to(&mut self, parent_id: i32, author: &str, text: &str) -> Result<i32> {
        self.reply_to_with_initials(parent_id, author, None, text, None)
    }

    /// Add a dated reply linked to the selected comment's last paragraph.
    ///
    /// `date`, when present, must be an RFC 3339 timestamp. Each line of
    /// `text` becomes one paragraph of the reply.
    pub fn reply_to_with_date(
        &mut self,
        parent_id: i32,
        author: &str,
        text: &str,
        date: Option<&str>,
    ) -> Result<i32> {
        self.reply_to_with_initials(parent_id, author, None, text, date)
    }

    /// Add a reply with optional author initials and timestamp.
    ///
    /// The reply has its own crossing range around the selected parent's text
    /// and reference. A parent without a projectable range/reference refuses.
    pub fn reply_to_with_initials(
        &mut self,
        parent_id: i32,
        author: &str,
        initials: Option<&str>,
        text: &str,
        date: Option<&str>,
    ) -> Result<i32> {
        self.reply_to_authoring(
            parent_id,
            author,
            initials,
            text,
            CommentDate::Explicit(date),
        )
    }

    fn reply_to_authoring(
        &mut self,
        parent_id: i32,
        author: &str,
        initials: Option<&str>,
        text: &str,
        date: CommentDate<'_>,
    ) -> Result<i32> {
        let (candidate, id) =
            self.prepare_reply_candidate(parent_id, author, initials, text, date)?;
        self.commit_staged_mutation(candidate);
        Ok(id)
    }

    pub(crate) fn prepare_reply_candidate(
        &self,
        parent_id: i32,
        author: &str,
        initials: Option<&str>,
        text: &str,
        date: CommentDate<'_>,
    ) -> Result<(Self, i32)> {
        reject_non_xml_comment(author, initials, text)?;
        let mut candidate = self.clone_for_staging();
        let id = candidate.reply_to_staged(parent_id, author, initials, text, date)?;
        candidate.flush_dirty_related_story_models()?;
        Ok((candidate, id))
    }

    fn reply_to_staged(
        &mut self,
        parent_id: i32,
        author: &str,
        initials: Option<&str>,
        text: &str,
        date: CommentDate<'_>,
    ) -> Result<i32> {
        validate_comment_date(date.primary())?;
        let (parent_index, parent) = self.comment_definition(parent_id)?;
        let parent_author = parent.author.clone();
        let parent_date = parent.date.clone();
        let id = self.anchor_reply_to_parent(parent_id)?;
        self.prepare_comment_authoring()?;
        let existing_parent_para_id = last_para_id(
            &self
                .comments
                .as_deref()
                .expect("parent lookup proved the model exists")
                .comments[parent_index],
        )
        .map(str::to_owned);
        let mut occupied = self.comment_authoring_para_ids()?;
        let parent_para_id = match existing_parent_para_id {
            Some(para_id) => {
                let owners = self
                    .comments
                    .iter()
                    .flat_map(|part| &part.comments)
                    .flat_map(|comment| comment.paragraph_ids.iter().flatten())
                    .filter(|id| id.eq_ignore_ascii_case(&para_id))
                    .count();
                if owners != 1 {
                    return Err(Error::Other(
                        "comment parent paragraph identity is ambiguous".into(),
                    ));
                }
                para_id
            }
            None => allocate_para_id_from_occupied(&mut occupied)?,
        };
        let (paragraphs, paragraph_ids, para_id) = comment_text_paragraphs(text, &mut occupied)?;
        self.ensure_comment_models()?;
        self.ensure_comment_relationships()?;

        self.ensure_modern_comment(
            &parent_para_id,
            parent_author.as_deref(),
            CommentDate::Explicit(parent_date.as_deref()),
        )?;
        self.ensure_modern_comment(&para_id, Some(author), date)?;

        let comments = self
            .comments
            .as_mut()
            .map(Arc::make_mut)
            .expect("model was initialized");
        let parent = &mut comments.comments[parent_index];
        if parent.paragraphs.is_empty() {
            parent.paragraphs.push(CT_P::new());
        }
        if parent.paragraph_ids.len() < parent.paragraphs.len() {
            parent.paragraph_ids.resize(parent.paragraphs.len(), None);
        }
        parent.paragraph_ids[parent.paragraphs.len() - 1] = Some(parent_para_id.clone());
        comments.comments.push(CT_Comment {
            id,
            author: Some(author.to_owned()),
            date: date.primary().map(str::to_owned),
            initials: initials.map(str::to_owned),
            paragraphs,
            paragraph_ids,
            extra_attributes: Vec::new(),
            extra_xml: Vec::new(),
        });

        let extended = self
            .comments_extended
            .as_mut()
            .map(Arc::make_mut)
            .expect("model was initialized");
        if extended
            .comments
            .iter()
            .all(|entry| entry.para_id != parent_para_id)
        {
            extended.comments.push(CT_CommentEx {
                para_id: parent_para_id.clone(),
                para_id_parent: None,
                done: None,
                extra_attributes: Vec::new(),
            });
        }
        extended.comments.push(CT_CommentEx {
            para_id,
            para_id_parent: Some(parent_para_id),
            done: None,
            extra_attributes: Vec::new(),
        });
        self.comments_dirty = true;
        self.invalidate_layout();
        Ok(id)
    }

    /// Reuse checked story endpoints, extending the reply through the parent's
    /// reference run. Physical start adjacency is then enforced in that same
    /// owner without moving or rewriting any intervening producer payload.
    fn anchor_reply_to_parent(&mut self, parent_id: i32) -> Result<i32> {
        let no_range = || Error::Other(format!("comment id {parent_id} has no range to reply to"));
        self.flush_to_package(None)?;
        #[cfg(test)]
        let parent_read_phase = CommentParentReadPhase::enter();
        let scope = AnchorReadScope::Parent(parent_id);
        #[cfg(test)]
        let scope = if COMMENT_REPLY_COMPLETE_READ.with(std::cell::Cell::get) {
            AnchorReadScope::Complete(Some(parent_id))
        } else {
            scope
        };
        let mut read = CommentAnchorRead::from_prepared(self, scope)?;
        let parent = read.project(parent_id)?.0.ok_or_else(no_range)?;
        let (story, end, direct_runs) = read.reply_boundary(parent_id, &parent)?;
        // Only the main part's namespace facts outlive the read. The rest of
        // it drops here, before reservation.
        let namespace = read.namespace.take();
        drop(read);
        #[cfg(test)]
        drop(parent_read_phase);
        let id = self.reserve_authored_comment_id()?;
        let projected = StoryRunRange {
            start: parent.start,
            end,
        };
        self.anchor_story_range(
            &projected,
            RangeAnchor::Comment(id),
            "comment reply",
            false,
            namespace.as_ref(),
        )?;
        drop(namespace);
        #[cfg(test)]
        let reply_refresh_before = crate::document::STORY_SOURCE_BUILDS.get();
        #[cfg(test)]
        let refresh_layout_before = crate::document::MAIN_STORY_LAYOUT_EVALUATIONS.get();
        #[cfg(test)]
        let refresh_strict_before = crate::document::STRICT_STORY_OWNER_CHECKS.get();
        let refreshed = self.refreshed_story_owner_span(&story, direct_runs.then_some(&projected));
        #[cfg(test)]
        crate::document::REPLY_REFRESH_LAYOUT_WORK.with(|work| {
            if work.get().is_some() {
                work.set(Some([
                    crate::document::MAIN_STORY_LAYOUT_EVALUATIONS.get() - refresh_layout_before,
                    crate::document::STORY_SOURCE_BUILDS.get() - reply_refresh_before,
                    crate::document::STRICT_STORY_OWNER_CHECKS.get() - refresh_strict_before,
                ]));
            }
        });
        let (mut xml, owner) = refreshed?.ok_or_else(no_range)?;
        #[cfg(test)]
        crate::document::REPLY_SOURCE_READS.with(|counts| {
            if let Some(mut value) = counts.get() {
                value[1] += crate::document::STORY_SOURCE_BUILDS.get() - reply_refresh_before;
                counts.set(Some(value));
            }
        });
        let markers = comment_source_markers(&xml)?;
        let selected = |selected_id| {
            markers.iter().find(|marker| {
                marker.id == selected_id && marker.family == 0 && owner.contains(&marker.span.start)
            })
        };
        let parent_start = selected(parent_id).ok_or_else(no_range)?.span.clone();
        let reply_start = selected(id).ok_or_else(no_range)?.span.clone();
        if parent_start.end != reply_start.start {
            let marker = xml[reply_start.clone()].to_vec();
            let destination = parent_start.end
                - if reply_start.end <= parent_start.start {
                    reply_start.len()
                } else {
                    0
                };
            xml.drain(reply_start);
            xml.splice(destination..destination, marker);
            self.write_story_part(story.part_name(), xml)?;
        }
        Ok(id)
    }

    fn find_comment_definition(&self, id: i32) -> Result<Option<(usize, &CT_Comment)>> {
        let mut matches = self
            .comments
            .iter()
            .flat_map(|part| part.comments.iter().enumerate())
            .filter(|(_, item)| item.id == id);
        let definition = matches.next();
        if matches.next().is_some() {
            return Err(Error::Other(format!("comment id {id} is ambiguous")));
        }
        Ok(definition)
    }

    fn comment_definition(&self, id: i32) -> Result<(usize, &CT_Comment)> {
        self.find_comment_definition(id)?
            .ok_or_else(|| Error::Other(format!("comment id {id} does not exist")))
    }

    /// Look up the supplied Word people identity shared by this comment's author.
    pub fn comment_person(&self, id: i32) -> Result<Option<(String, String)>> {
        let (_, comment) = self.comment_definition(id)?;
        let Some(author) = comment.author.as_deref() else {
            return Ok(None);
        };
        self.comment_person_for_author(author)
    }

    fn comment_person_for_author(&self, author: &str) -> Result<Option<(String, String)>> {
        let people = COMMENT_PEOPLE.read(self)?;
        let Some(person) = comment_identity_row(&people, "author", author, false)? else {
            return Ok(None);
        };
        let part = &people.as_ref().expect("person has a part").name;
        comment_person_presence(self.package.get_part(part).expect("checked people"), person)
    }

    /// Set a nonempty provider and user identity shared by this comment's author.
    /// Repeating the same assignment leaves the document untouched.
    pub fn set_comment_person(&mut self, id: i32, provider_id: &str, user_id: &str) -> Result<()> {
        if provider_id.is_empty() || user_id.is_empty() {
            return Err(Error::Other(
                "comment provider and user identities must be nonempty".into(),
            ));
        }
        oxml_core::xml::reject_non_xml_characters("comment provider identity", provider_id)?;
        oxml_core::xml::reject_non_xml_characters("comment user identity", user_id)?;
        let (_, comment) = self.comment_definition(id)?;
        let author = comment
            .author
            .as_deref()
            .ok_or_else(|| Error::Other("comment has no annotation author".into()))?;
        let mut candidate = self.clone_for_staging();
        if candidate.ensure_comment_person(author, Some((provider_id, user_id)))? {
            self.commit_staged_mutation(candidate);
        }
        Ok(())
    }

    fn ensure_comment_person(
        &mut self,
        author: &str,
        supplied: Option<(&str, &str)>,
    ) -> Result<bool> {
        let people = COMMENT_PEOPLE.read(self)?;
        let part = people.as_ref().map(|file| file.name.as_str());
        if let Some(person) = comment_identity_row(&people, "author", author, false)? {
            let Some((provider, user)) = supplied else {
                return Ok(false);
            };
            let name = part.expect("person has a part");
            let xml = self.package.get_part(name).expect("checked people");
            if let Some(assigned) = comment_person_presence(xml, person)? {
                if assigned.0 == provider && assigned.1 == user {
                    return Ok(false);
                }
                return Err(Error::Other(
                    "comment author already has a different people identity".into(),
                ));
            }
            let scope = crate::document::story_namespace_scope_at(xml, person.span.start)?;
            let inherits_prefix = scope
                .get("m")
                .is_some_and(|uri| uri == COMMENT_PEOPLE.namespace);
            let updated_person = crate::revision::append_children_to_element(
                &xml[person.span.clone()],
                &person_presence_xml(provider, user, inherits_prefix),
            )?;
            let mut updated = xml.to_vec();
            updated.splice(person.span.clone(), updated_person);
            COMMENT_PEOPLE.replace(self, name, updated)?;
            return Ok(true);
        }
        let mut row = format!(
            "<m:person xmlns:m=\"{}\" m:author=\"{}\"",
            COMMENT_PEOPLE.namespace,
            comment_attribute(author),
        )
        .into_bytes();
        if let Some((provider, user)) = supplied {
            row.push(b'>');
            row.extend(person_presence_xml(provider, user, true));
            row.extend_from_slice(b"</m:person>");
        } else {
            row.extend_from_slice(b"/>");
        }
        COMMENT_PEOPLE.append(self, part, &row, true)?;
        Ok(true)
    }

    fn comment_authoring_para_ids(&self) -> Result<HashSet<u32>> {
        let mut occupied =
            occupied_para_ids(self.comments.as_deref(), self.comments_extended.as_deref());
        if let Some(part) = COMMENT_IDS.read(self)? {
            occupied.extend(
                part.rows
                    .iter()
                    .filter_map(|row| parse_para_id(row.attributes.get("paraId")?)),
            );
        }
        Ok(occupied)
    }

    fn ensure_modern_comment(
        &mut self,
        para_id: &str,
        author: Option<&str>,
        date: CommentDate<'_>,
    ) -> Result<()> {
        if parse_para_id(para_id).is_none() {
            return Err(Error::Other(
                "comment has an invalid last paragraph identity".into(),
            ));
        }
        let ids = COMMENT_IDS.read(self)?;
        let extensions = COMMENT_EXTENSIBLE.read(self)?;
        let selected = comment_identity_row(&ids, "paraId", para_id, true)?;
        let durable = match selected {
            Some(row) => {
                let value = row.attributes.get("durableId").ok_or_else(|| {
                    Error::Other("comment companion has no durable identity".into())
                })?;
                if parse_para_id(value).is_none() {
                    return Err(Error::Other(
                        "comment companion has invalid durable identity".into(),
                    ));
                }
                comment_identity_row(&ids, "durableId", value, true)?;
                value.clone()
            }
            None => {
                let mut occupied = ids
                    .iter()
                    .chain(&extensions)
                    .flat_map(|file| &file.rows)
                    .filter_map(|row| parse_para_id(row.attributes.get("durableId")?))
                    .collect();
                let durable = allocate_para_id_from_occupied(&mut occupied)?;
                let row = format!(
                    "<m:commentId xmlns:m=\"{}\" m:paraId=\"{para_id}\" m:durableId=\"{durable}\"/>",
                    COMMENT_IDS.namespace
                );
                COMMENT_IDS.append(
                    self,
                    ids.as_ref().map(|file| file.name.as_str()),
                    row.as_bytes(),
                    true,
                )?;
                durable
            }
        };
        if comment_identity_row(&extensions, "durableId", &durable, true)?.is_none() {
            let date_attribute = date
                .extension()?
                .map(|value| format!(" m:dateUtc=\"{value}\""))
                .unwrap_or_default();
            let row = format!(
                "<m:commentExtensible xmlns:m=\"{}\" m:durableId=\"{durable}\"{date_attribute}/>",
                COMMENT_EXTENSIBLE.namespace
            );
            COMMENT_EXTENSIBLE.append(
                self,
                extensions.as_ref().map(|file| file.name.as_str()),
                row.as_bytes(),
                true,
            )?;
        }
        if let Some(author) = author {
            self.ensure_comment_person(author, None)?;
        }
        Ok(())
    }

    /// Set or clear the resolved state for a comment.
    pub fn resolve_comment(&mut self, id: i32, resolved: bool) -> Result<bool> {
        let mut candidate = self.clone_for_staging();
        let updated = candidate.resolve_comment_staged(id, resolved)?;
        if updated {
            candidate.flush_dirty_related_story_models()?;
            self.commit_staged_mutation(candidate);
        }
        Ok(updated)
    }

    fn resolve_comment_staged(&mut self, id: i32, resolved: bool) -> Result<bool> {
        let Some((comment_index, comment)) = self.find_comment_definition(id)? else {
            return Ok(false);
        };
        if let Some(part) = self.comment_relationship_part_at(
            &self.doc_part_name,
            oxml_opc::relationship::rel_types::COMMENTS,
        )? {
            require_exclusive_comment_companion(self, &part)?;
        }
        // Only a locally reserved extension can have a relationship before
        // its modeled bytes are flushed. A legacy graph with no edge can
        // still allocate an extension through the normal publication path.
        let pending_extension = if self.comments_extended_owned && self.comments_extended.is_some()
        {
            self.comments_extended_part_name.as_deref()
        } else {
            None
        };
        if let Some(part) = self.comment_relationship_target_at(
            &self.doc_part_name,
            COMMENTS_EXTENDED_REL_TYPE,
            pending_extension,
        )? {
            require_exclusive_comment_companion(self, &part)?;
        }
        let definitions = self
            .comments
            .as_deref()
            .expect("selected comment has a definition part");
        let extended = self.comments_extended.as_deref();
        let (para_id, root_para_id, root_index) = if let Some(para_id) = last_para_id(comment) {
            let (root, index) = thread_root_para_id(definitions, extended, para_id)?;
            (para_id.to_owned(), root, index)
        } else {
            let para_id = allocate_para_id(Some(definitions), extended)?;
            (para_id.clone(), para_id, None)
        };
        self.ensure_comment_models()?;
        self.ensure_comment_relationships()?;
        let comment = &mut self
            .comments
            .as_mut()
            .map(Arc::make_mut)
            .expect("model was initialized")
            .comments[comment_index];
        if comment.paragraphs.is_empty() {
            comment.paragraphs.push(CT_P::new());
        }
        if comment.paragraph_ids.len() < comment.paragraphs.len() {
            comment.paragraph_ids.resize(comment.paragraphs.len(), None);
        }
        let last = comment.paragraphs.len() - 1;
        comment.paragraph_ids[last] = Some(para_id);
        let extended = self
            .comments_extended
            .as_mut()
            .map(Arc::make_mut)
            .expect("model was initialized");
        if let Some(index) = root_index {
            extended.comments[index].done = Some(resolved);
        } else {
            extended.comments.push(CT_CommentEx {
                para_id: root_para_id,
                para_id_parent: None,
                done: Some(resolved),
                extra_attributes: Vec::new(),
            });
        }
        self.comments_dirty = true;
        self.invalidate_layout();
        Ok(true)
    }

    /// Remove a qualified comment thread and its source anchors atomically.
    /// Unsupported or ambiguous companion ownership leaves the document unchanged.
    pub fn remove_comment(&mut self, id: i32) -> Result<bool> {
        if !self.comments().iter().any(|comment| comment.id() == id) {
            return Ok(false);
        }
        let mut candidate = self.clone_for_staging();
        candidate.flush_to_package(None)?;
        let ownership = candidate.comment_ownership_at(&candidate.doc_part_name)?;
        let removed = ownership.descendants(id);
        candidate.remove_comment_ids_staged_at(&candidate.doc_part_name.clone(), &removed)?;
        // An inverse add/remove can recover the complete retained producer source.
        // Compare every modeled value and raw child, ignoring only declarations
        // introduced by the intermediate canonical serialization.
        if let Some(retained) = self.package.get_part(&self.doc_part_name)
            && let Ok(original) = rdocx_oxml::document::CT_Document::from_xml(retained)
        {
            let declarations_preserved = original
                .extra_namespaces
                .iter()
                .all(|binding| candidate.document.extra_namespaces.contains(binding));
            let only_added_canonical_wp = candidate.document.extra_namespaces.iter().all(|binding|
                original.extra_namespaces.contains(binding)
                    || (binding.0 == "xmlns:wp"
                        && binding.1 == "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                        && !original.extra_namespaces.iter().any(|original| original.0 == binding.0)));
            let mut restored = candidate.document.clone();
            restored.extra_namespaces = original.extra_namespaces.clone();
            // Full canonical XML equality includes all modeled values and opaque
            // bytes while ignoring unused inherited-prefix projection caches.
            if declarations_preserved
                && only_added_canonical_wp
                && restored.to_xml()? == original.to_xml()?
            {
                let part = candidate.doc_part_name.clone();
                crate::document::set_story_source_xml(&mut candidate, &part, retained.to_vec())?;
            }
        }
        let reopened = candidate.prepare_and_reopen_staged()?;
        self.commit_staged_mutation(reopened);
        Ok(true)
    }

    fn validate_run_range(&self, range: RunRange) -> Result<()> {
        if range.start > range.end {
            return Err(Error::Other(
                "comment range start must not follow its end".to_owned(),
            ));
        }
        for (label, position) in [("start", range.start), ("end", range.end)] {
            let paragraph = body_paragraph(&self.document.body.content, position.body_index)
                .ok_or_else(|| {
                    Error::Other(format!(
                        "comment range {label} body index {} is not a paragraph",
                        position.body_index
                    ))
                })?;
            let run_count = paragraph.accepted_run_paths().len();
            if position.run_index > run_count {
                return Err(Error::Other(format!(
                    "comment range {label} run index {} exceeds paragraph run count {run_count}",
                    position.run_index,
                )));
            }
        }
        Ok(())
    }

    fn reserve_authored_comment_id(&mut self) -> Result<i32> {
        let retained = crate::revision::pending_retained_comment_ids(self)?;
        Arc::make_mut(&mut self.identifiers).reserve_comment_id_around(&retained)
    }

    fn ensure_comment_models(&mut self) -> Result<()> {
        Arc::make_mut(&mut self.identifiers).observe_package_graph(&self.package)?;
        if self.comments.is_none() {
            self.comments = Some(Arc::new(CT_Comments::new()));
        }
        if self.comments_part_name.is_none() {
            self.comments_part_name = Some(
                Arc::make_mut(&mut self.identifiers)
                    .reserve_preferred_part_name(DEFAULT_COMMENTS_PART)?,
            );
            self.comments_owned = true;
        }
        if self.comments_extended.is_none() {
            self.comments_extended = Some(Arc::new(CT_CommentsEx::new()));
        }
        if self.comments_extended_part_name.is_none() {
            self.comments_extended_part_name = Some(
                Arc::make_mut(&mut self.identifiers)
                    .reserve_preferred_part_name(DEFAULT_COMMENTS_EXTENDED_PART)?,
            );
            self.comments_extended_owned = true;
        }
        Ok(())
    }

    fn ensure_comment_relationships(&mut self) -> Result<()> {
        let comments_part = self
            .comments_part_name
            .clone()
            .ok_or_else(|| Error::Other("comments part name is missing".to_owned()))?;
        let comments_extended_part = self
            .comments_extended_part_name
            .clone()
            .ok_or_else(|| Error::Other("comments-extended part name is missing".to_owned()))?;
        self.ensure_part_relationship_checked(
            &comments_part,
            oxml_opc::relationship::rel_types::COMMENTS,
            COMMENTS_CONTENT_TYPE,
        )
        .map_err(|error| {
            Error::Other(format!("comments relationship allocation failed: {error}"))
        })?;
        self.ensure_part_relationship_checked(
            &comments_extended_part,
            COMMENTS_EXTENDED_REL_TYPE,
            COMMENTS_EXTENDED_CONTENT_TYPE,
        )
        .map_err(|error| {
            Error::Other(format!(
                "comments-extended relationship allocation failed: {error}"
            ))
        })?;
        Ok(())
    }

    fn remove_owned_empty_comment_parts(&mut self) {
        if self.comments.as_deref().is_some_and(|comments| {
            comments.comments.is_empty()
                && comments.extra_xml.is_empty()
                && only_authored_comment_root_attributes(&comments.root_attributes)
        }) && self.comments_owned
        {
            if let Some(part) = self.comments_part_name.take() {
                remove_owned_part(self, &part, oxml_opc::relationship::rel_types::COMMENTS);
            }
            self.comments = None;
            self.comments_owned = false;
        }
        if self.comments_extended.as_deref().is_some_and(|extended| {
            extended.comments.is_empty()
                && extended.extra_xml.is_empty()
                && extended
                    .root_attributes
                    .iter()
                    .all(|(key, _)| key == "xmlns" || key.starts_with("xmlns:"))
        }) && self.comments_extended_owned
        {
            if let Some(part) = self.comments_extended_part_name.take() {
                remove_owned_part(self, &part, COMMENTS_EXTENDED_REL_TYPE);
            }
            self.comments_extended = None;
            self.comments_extended_owned = false;
        }
    }
}

fn only_authored_comment_root_attributes(attributes: &[(String, String)]) -> bool {
    let binding = |prefix: &str| {
        attributes
            .iter()
            .find(|(name, _)| name == &format!("xmlns:{prefix}"))
            .map(|(_, uri)| uri.as_str())
    };
    let mut ignorable = false;
    attributes.iter().all(|(name, value)| {
        if name == "xmlns" || name.starts_with("xmlns:") {
            return true;
        }
        let Some((prefix, local)) = name.split_once(':') else {
            return false;
        };
        if local != "Ignorable"
            || binding(prefix)
                != Some("http://schemas.openxmlformats.org/markup-compatibility/2006")
            || binding("w14") != Some("http://schemas.microsoft.com/office/word/2010/wordml")
            || !value.split_whitespace().eq(["w14"])
            || ignorable
        {
            return false;
        }
        ignorable = true;
        true
    })
}

fn validate_comment_date(date: Option<&str>) -> Result<()> {
    if let Some(value) = date
        && crate::revision::parse_rfc3339(value).is_none()
    {
        return Err(Error::Other(format!(
            "invalid RFC 3339 comment timestamp: {value}"
        )));
    }
    Ok(())
}

fn inherit_fragment_comment_entry_context(
    entry_attributes: &mut Vec<(String, String)>,
    root_attributes: &[(String, String)],
    modeled_prefix: &str,
) {
    const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    let scope = |attributes: &[(String, String)], mut bindings: BTreeMap<String, String>| {
        for (name, value) in attributes {
            if let Some(prefix) = name.strip_prefix("xmlns:") {
                bindings.insert(prefix.to_owned(), value.clone());
            } else if name == "xmlns" {
                bindings.insert(String::new(), value.clone());
            }
        }
        bindings
    };
    let modeled_uri = if modeled_prefix == "w" {
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    } else {
        "http://schemas.microsoft.com/office/word/2012/wordml"
    };
    let modeled_scope = BTreeMap::from([(modeled_prefix.to_owned(), modeled_uri.to_owned())]);
    let root_scope = scope(root_attributes, modeled_scope.clone());
    // Resolve ancestor grants before own declarations can rebind their tokens.
    let mut inherited_uris = Vec::new();
    for (name, tokens) in root_attributes {
        if name.split_once(':').is_some_and(|(prefix, local)| {
            local == "Ignorable" && root_scope.get(prefix).is_some_and(|uri| uri == MC)
        }) {
            for token in tokens.split_whitespace() {
                if let Some(uri) = root_scope.get(token).filter(|uri| !uri.is_empty())
                    && !inherited_uris.contains(uri)
                {
                    inherited_uris.push(uri.clone());
                }
            }
        }
    }
    for (name, value) in root_attributes {
        if (name == "xmlns" || name.starts_with("xmlns:"))
            && name != "xmlns:xml"
            && !(name == &format!("xmlns:{modeled_prefix}") && value != modeled_uri)
            && !entry_attributes.iter().any(|(own, _)| own == name)
        {
            entry_attributes.push((name.clone(), value.clone()));
        }
    }
    if !entry_attributes.iter().any(|(name, _)| name == "xmlns") {
        entry_attributes.push(("xmlns".into(), String::new()));
    }
    let mut bindings = scope(entry_attributes, modeled_scope);
    let existing = entry_attributes.iter().position(|(name, _)| {
        name.split_once(':').is_some_and(|(prefix, local)| {
            local == "Ignorable" && bindings.get(prefix).is_some_and(|uri| uri == MC)
        })
    });
    let mut represented = Vec::new();
    if let Some(index) = existing {
        for token in entry_attributes[index].1.split_whitespace() {
            if let Some(uri) = bindings.get(token) {
                represented.push(uri.clone());
            }
        }
    }
    let mut additions = Vec::new();
    for uri in inherited_uris {
        if represented.contains(&uri) {
            continue;
        }
        let alias = bindings
            .iter()
            .find_map(|(prefix, actual)| {
                (!prefix.is_empty() && actual == &uri).then(|| prefix.clone())
            })
            .unwrap_or_else(|| {
                let prefix = (0usize..)
                    .map(|index| format!("ns{index}"))
                    .find(|prefix| !bindings.contains_key(prefix))
                    .expect("finite namespace scope");
                entry_attributes.push((format!("xmlns:{prefix}"), uri.clone()));
                bindings.insert(prefix.clone(), uri.clone());
                prefix
            });
        additions.push(alias);
        represented.push(uri);
    }
    if additions.is_empty() {
        return;
    }
    let index = if let Some(index) = existing {
        index
    } else {
        let alias = bindings
            .iter()
            .find_map(|(prefix, uri)| (!prefix.is_empty() && uri == MC).then(|| prefix.clone()))
            .unwrap_or_else(|| {
                let prefix = (0usize..)
                    .map(|index| {
                        if index == 0 {
                            "mc".to_owned()
                        } else {
                            format!("mc{index}")
                        }
                    })
                    .find(|prefix| !bindings.contains_key(prefix))
                    .expect("finite namespace scope");
                entry_attributes.push((format!("xmlns:{prefix}"), MC.to_owned()));
                prefix
            });
        entry_attributes.push((format!("{alias}:Ignorable"), String::new()));
        entry_attributes.len() - 1
    };
    for token in additions {
        let tokens = &mut entry_attributes[index].1;
        if !tokens.is_empty() {
            tokens.push(' ');
        }
        tokens.push_str(&token);
    }
}

pub(crate) fn selected_fragment_comment_ids(
    source: &CT_Comments,
    source_extended: Option<&CT_CommentsEx>,
    ids: &[String],
) -> Result<HashSet<i32>> {
    let mut included_ids = ids
        .iter()
        .map(|id| {
            id.parse::<i32>()
                .map_err(|_| Error::Other(format!("document fragment comment id {id} is invalid")))
        })
        .collect::<Result<HashSet<_>>>()?;
    for id in &included_ids {
        if !source.comments.iter().any(|comment| comment.id == *id) {
            return Err(Error::Other(format!(
                "document fragment comment id {id} has no definition"
            )));
        }
    }
    if let Some(extended) = source_extended {
        loop {
            let included_para_ids = source
                .comments
                .iter()
                .filter(|comment| included_ids.contains(&comment.id))
                .flat_map(para_ids)
                .collect::<HashSet<_>>();
            let before = included_ids.len();
            for extension in &extended.comments {
                if extension
                    .para_id_parent
                    .as_deref()
                    .is_some_and(|parent| included_para_ids.contains(parent))
                    && let Some(comment) = source
                        .comments
                        .iter()
                        .find(|comment| para_ids(comment).any(|para| para == extension.para_id))
                {
                    included_ids.insert(comment.id);
                }
            }
            if included_ids.len() == before {
                break;
            }
        }
    }
    Ok(included_ids)
}

pub(crate) fn template_comment_reply_edges(
    source: &CT_Comments,
    extended: Option<&CT_CommentsEx>,
) -> Vec<(i32, i32, usize)> {
    let mut edges = Vec::new();
    if let Some(extended) = extended {
        for (ordinal, extension) in extended.comments.iter().enumerate() {
            let Some(parent) = extension.para_id_parent.as_deref() else {
                continue;
            };
            let Some(parent) = source
                .comments
                .iter()
                .find(|comment| para_ids(comment).any(|id| id == parent))
            else {
                continue;
            };
            let Some(reply) = source
                .comments
                .iter()
                .find(|comment| para_ids(comment).any(|id| id == extension.para_id))
            else {
                continue;
            };
            edges.push((parent.id, reply.id, ordinal));
        }
    }
    edges
}

/// The `w14:paraId` of the comment's last paragraph, which keys its
/// `w15:commentEx` entry and names it as a reply's `w15:paraIdParent`.
fn last_para_id(comment: &CT_Comment) -> Option<&str> {
    let last = comment.paragraphs.len().checked_sub(1)?;
    comment.paragraph_ids.get(last)?.as_deref()
}

/// Every `w14:paraId` of the comment. Identifiers are unique, so a parent
/// link naming any of them, as older producers wrote, still finds it.
fn para_ids(comment: &CT_Comment) -> impl Iterator<Item = &str> {
    comment.paragraph_ids.iter().filter_map(Option::as_deref)
}

/// Prove the whole selected reference run adds no unrelated payload. The
/// existing writer supplies retained namespace context for raw empty Word Text,
/// which the preservation parser keeps as raw XML rather than typed content.
fn reply_reference_has_only_metadata(run: &CT_R, parent_id: i32) -> rdocx_oxml::Result<bool> {
    let mut remainder = run.clone();
    remainder.remove_comment_references(&[parent_id]);
    if !remainder.content.iter().all(|content| match content {
        RunContent::Text(text) => text.text.is_empty(),
        _ => false,
    }) || !remainder.alt_drawings.is_empty()
    {
        return Ok(false);
    }
    if remainder.extra_xml.iter().enumerate().all(|(index, raw)| {
        remainder
            .extra_xml_positions
            .get(index)
            .is_some_and(|encoded| CT_R::raw_child_is_root_attributes(*encoded))
            && rdocx_oxml::text::is_root_attribute_record(raw)
    }) {
        return Ok(true);
    }
    let mut writer = quick_xml::Writer::new(Vec::new());
    let mut wrapper = BytesStart::new("rdocxReplyMetadata");
    wrapper.push_attribute(("xmlns:w", rdocx_oxml::namespace::W_NS));
    writer.write_event(Event::Start(wrapper))?;
    remainder.to_xml(&mut writer)?;
    writer.write_event(Event::End(BytesEnd::new("rdocxReplyMetadata")))?;
    let xml = writer.into_inner();
    let mut reader = NsReader::from_reader(xml.as_slice());
    let mut buffer = Vec::new();
    let mut depth = 0;
    loop {
        match reader.read_event_into(&mut buffer)? {
            Event::Start(element) | Event::Empty(element) => {
                let end = reader.buffer_position() as usize;
                let empty = xml.get(end.saturating_sub(2)..end) == Some(b"/>");
                let (namespace, local) = reader.resolver().resolve_element(element.name());
                let word = matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == rdocx_oxml::namespace::W_NS.as_bytes());
                if depth == 1 && (!word || local.as_ref() != b"r") {
                    return Ok(false);
                }
                if depth == 2 {
                    if !word || !matches!(local.as_ref(), b"rPr" | b"t") {
                        return Ok(false);
                    }
                    if !empty && local.as_ref() == b"rPr" {
                        reader.read_to_end_into(element.name(), &mut Vec::new())?;
                    } else if !empty {
                        // Empty typed Text serializes as paired tags. Raw opaque
                        // children inside Text are never treated as metadata.
                        loop {
                            match reader.read_event_into(&mut Vec::new())? {
                                Event::End(end) if end.name() == element.name() => break,
                                Event::Text(text) if text.is_empty() => {}
                                Event::CData(text) if text.is_empty() => {}
                                _ => return Ok(false),
                            }
                        }
                    }
                } else if !empty {
                    depth += 1;
                }
            }
            Event::End(_) => depth -= 1,
            Event::Text(text) if text.iter().all(u8::is_ascii_whitespace) => {}
            Event::Eof => return Ok(depth == 0),
            _ => return Ok(false),
        }
        buffer.clear();
    }
}

/// Build one comment paragraph per line of `text`, each with a fresh
/// `w14:paraId`, and return the last one's identifier with them.
fn comment_text_paragraphs(
    text: &str,
    occupied: &mut HashSet<u32>,
) -> Result<(Vec<CT_P>, Vec<Option<String>>, String)> {
    let mut paragraphs = Vec::new();
    let mut paragraph_ids = Vec::new();
    for (index, line) in text.split('\n').enumerate() {
        let mut paragraph = CT_P::new();
        paragraph
            .properties
            .get_or_insert_with(Default::default)
            .style_id = Some("CommentText".to_owned());
        if index == 0 {
            let mut reference = rdocx_oxml::text::CT_R::new("");
            reference.content.clear();
            reference
                .properties
                .get_or_insert_with(Default::default)
                .style_id = Some("CommentReference".to_owned());
            reference.extra_xml.push(b"<w:annotationRef/>".to_vec());
            paragraph.runs.push(reference);
        }
        paragraph.add_run(line.strip_suffix('\r').unwrap_or(line));
        paragraphs.push(paragraph);
        paragraph_ids.push(Some(allocate_para_id_from_occupied(occupied)?));
    }
    let para_id = paragraph_ids
        .last()
        .cloned()
        .flatten()
        .expect("splitting text yields at least one line");
    Ok((paragraphs, paragraph_ids, para_id))
}

pub(crate) fn validate_bookmark_name(name: &str) -> Result<()> {
    if name.is_empty() {
        return Err(Error::Other("bookmark name must not be empty".to_owned()));
    }
    if name.starts_with('_') {
        return Err(Error::Other(format!(
            "bookmark name {name} is reserved for producer use"
        )));
    }
    if name.len() > 40
        || !name
            .chars()
            .next()
            .is_some_and(|character| character == '_' || character.is_ascii_alphabetic())
        || name
            .chars()
            .any(|character| !(character == '_' || character.is_ascii_alphanumeric()))
    {
        return Err(Error::Other(format!(
            "bookmark name {name} is not a valid Word bookmark name"
        )));
    }
    Ok(())
}

fn validate_bookmark_range(content: &[Arc<BodyContent>], range: RunRange) -> Result<()> {
    if range.start > range.end {
        return Err(Error::Other(
            "bookmark range start must not follow its end".to_owned(),
        ));
    }
    for (label, position) in [("start", range.start), ("end", range.end)] {
        let paragraph = body_paragraph(content, position.body_index).ok_or_else(|| {
            Error::Other(format!(
                "bookmark range {label} body index {} is not a paragraph",
                position.body_index
            ))
        })?;
        let run_count = paragraph.accepted_run_paths().len();
        if position.run_index > run_count {
            return Err(Error::Other(format!(
                "bookmark range {label} run index {} exceeds paragraph run count {run_count}",
                position.run_index,
            )));
        }
    }
    Ok(())
}

fn bookmark_range_text(
    content: &[Arc<BodyContent>],
    start_body_index: usize,
    start_run_index: usize,
    end_body_index: usize,
    end_run_index: usize,
) -> String {
    let mut paragraphs = Vec::<String>::new();
    for body_index in start_body_index..=end_body_index {
        let Some(paragraph) = story_paragraph(content, body_index) else {
            continue;
        };
        let runs = paragraph.accepted_bookmark_runs();
        let start = if body_index == start_body_index {
            start_run_index
        } else {
            0
        };
        let end = if body_index == end_body_index {
            end_run_index
        } else {
            runs.len()
        };
        let start = start.min(runs.len());
        let end = end.min(runs.len());
        paragraphs.push(runs[start..end].iter().map(|run| run.text()).collect());
    }
    paragraphs.join("\n")
}

fn story_paragraph(content: &[Arc<BodyContent>], index: usize) -> Option<&CT_P> {
    let mut remaining = index;
    for item in content {
        if let Some(paragraph) = paragraph_in_body_content(item, &mut remaining) {
            return Some(paragraph);
        }
    }
    None
}

fn body_paragraph_mut(content: &mut [Arc<BodyContent>], index: usize) -> Option<&mut CT_P> {
    match std::sync::Arc::make_mut(content.get_mut(index)?) {
        BodyContent::Paragraph(paragraph) => Some(paragraph),
        BodyContent::Table(_) | BodyContent::ContentControl(_) | BodyContent::RawXml(_) => None,
    }
}

fn body_paragraph(content: &[Arc<BodyContent>], index: usize) -> Option<&CT_P> {
    match content.get(index)?.as_ref() {
        BodyContent::Paragraph(paragraph) => Some(paragraph),
        BodyContent::Table(_) | BodyContent::ContentControl(_) | BodyContent::RawXml(_) => None,
    }
}

/// Write range markers over a validated body range. The paragraphs change
/// only when every marker can be placed exactly.
fn anchor_body_range(
    content: &mut [Arc<BodyContent>],
    range: RunRange,
    anchor: RangeAnchor<'_>,
    label: &str,
) -> Result<()> {
    let (start, end) = (range.start, range.end);
    let paragraph = |content: &[Arc<BodyContent>], index| {
        body_paragraph(content, index)
            .cloned()
            .expect("range was validated")
    };
    let mut first = paragraph(content, start.body_index);
    if start.body_index == end.body_index {
        anchor_paragraph_range(
            &mut first,
            Some(start.run_index),
            Some(end.run_index),
            anchor,
            label,
        )?;
    } else {
        let mut last = paragraph(content, end.body_index);
        anchor_paragraph_range(&mut first, Some(start.run_index), None, anchor, label)?;
        anchor_paragraph_range(&mut last, None, Some(end.run_index), anchor, label)?;
        *body_paragraph_mut(content, end.body_index).expect("range was validated") = last;
    }
    *body_paragraph_mut(content, start.body_index).expect("range was validated") = first;
    Ok(())
}

/// Write range markers at accepted-view run boundaries, the run index space
/// that `Paragraph::runs` lists. A missing side continues in another
/// paragraph.
fn anchor_paragraph_range(
    paragraph: &mut CT_P,
    start: Option<usize>,
    end: Option<usize>,
    anchor: RangeAnchor<'_>,
    label: &str,
) -> Result<()> {
    paragraph
        .anchor_accepted_range(start, end, anchor)
        .map_err(|error| Error::Other(format!("{label} range cannot be anchored: {error}")))
}

fn collect_main_story_paragraphs<'a>(content: &'a [Arc<BodyContent>], output: &mut Vec<&'a CT_P>) {
    for item in content {
        match item.as_ref() {
            BodyContent::Paragraph(paragraph) => output.push(paragraph),
            BodyContent::Table(table) => collect_table_paragraphs(table, output),
            BodyContent::ContentControl(control) => {
                collect_control_paragraphs(control, BlockControlOwner::Body, output)
            }
            BodyContent::RawXml(_) => {}
        }
    }
}

fn collect_table_paragraphs<'a>(table: &'a CT_Tbl, output: &mut Vec<&'a CT_P>) {
    for boundary in 0..=table.rows.len() {
        for (_, _, control) in table
            .content_controls
            .iter()
            .filter(|(at, _, _)| *at == boundary)
        {
            collect_control_paragraphs(control, BlockControlOwner::Table, output);
        }
        if let Some(row) = table.rows.get(boundary) {
            collect_row_paragraphs(row, output);
        }
    }
}

fn collect_row_paragraphs<'a>(row: &'a CT_Row, output: &mut Vec<&'a CT_P>) {
    for boundary in 0..=row.cells.len() {
        for (_, _, control) in row
            .content_controls
            .iter()
            .filter(|(at, _, _)| *at == boundary)
        {
            collect_control_paragraphs(control, BlockControlOwner::Row, output);
        }
        if let Some(cell) = row.cells.get(boundary) {
            collect_cell_paragraphs(cell, output);
        }
    }
}

fn collect_cell_paragraphs<'a>(cell: &'a CT_Tc, output: &mut Vec<&'a CT_P>) {
    for item in &cell.content {
        match item {
            CellContent::Paragraph(paragraph) => output.push(paragraph),
            CellContent::Table(table) => collect_table_paragraphs(table, output),
            CellContent::ContentControl(control) => {
                collect_control_paragraphs(control, BlockControlOwner::Cell, output)
            }
        }
    }
}

#[derive(Clone, Copy)]
enum BlockControlOwner {
    Body,
    Table,
    Row,
    Cell,
}

fn collect_control_paragraphs<'a>(
    control: &'a CT_Sdt,
    owner: BlockControlOwner,
    output: &mut Vec<&'a CT_P>,
) {
    for item in &control.content {
        match (owner, item) {
            (
                BlockControlOwner::Body | BlockControlOwner::Cell,
                SdtContent::Paragraph(paragraph),
            ) => output.push(paragraph),
            (BlockControlOwner::Body | BlockControlOwner::Cell, SdtContent::Table(table)) => {
                collect_table_paragraphs(table, output)
            }
            (BlockControlOwner::Table, SdtContent::Row(row)) => collect_row_paragraphs(row, output),
            (BlockControlOwner::Row, SdtContent::Cell(cell)) => {
                collect_cell_paragraphs(cell, output)
            }
            (_, SdtContent::ContentControl(control)) => {
                collect_control_paragraphs(control, owner, output)
            }
            _ => {}
        }
    }
}

fn paragraph_in_body_content<'a>(
    content: &'a BodyContent,
    remaining: &mut usize,
) -> Option<&'a CT_P> {
    match content {
        BodyContent::Paragraph(paragraph) => take_paragraph(paragraph, remaining),
        BodyContent::Table(table) => paragraph_in_table(table, remaining),
        BodyContent::ContentControl(control) => {
            paragraph_in_control(control, BlockControlOwner::Body, remaining)
        }
        BodyContent::RawXml(_) => None,
    }
}

fn paragraph_in_table<'a>(table: &'a CT_Tbl, remaining: &mut usize) -> Option<&'a CT_P> {
    for boundary in 0..=table.rows.len() {
        for (_, _, control) in table
            .content_controls
            .iter()
            .filter(|(at, _, _)| *at == boundary)
        {
            if let Some(paragraph) =
                paragraph_in_control(control, BlockControlOwner::Table, remaining)
            {
                return Some(paragraph);
            }
        }
        if let Some(row) = table.rows.get(boundary)
            && let Some(paragraph) = paragraph_in_row(row, remaining)
        {
            return Some(paragraph);
        }
    }
    None
}

fn paragraph_in_row<'a>(row: &'a CT_Row, remaining: &mut usize) -> Option<&'a CT_P> {
    for boundary in 0..=row.cells.len() {
        for (_, _, control) in row
            .content_controls
            .iter()
            .filter(|(at, _, _)| *at == boundary)
        {
            if let Some(paragraph) =
                paragraph_in_control(control, BlockControlOwner::Row, remaining)
            {
                return Some(paragraph);
            }
        }
        if let Some(cell) = row.cells.get(boundary)
            && let Some(paragraph) = paragraph_in_cell(cell, remaining)
        {
            return Some(paragraph);
        }
    }
    None
}

fn paragraph_in_cell<'a>(cell: &'a CT_Tc, remaining: &mut usize) -> Option<&'a CT_P> {
    for content in &cell.content {
        let paragraph = match content {
            CellContent::Paragraph(paragraph) => take_paragraph(paragraph, remaining),
            CellContent::Table(table) => paragraph_in_table(table, remaining),
            CellContent::ContentControl(control) => {
                paragraph_in_control(control, BlockControlOwner::Cell, remaining)
            }
        };
        if paragraph.is_some() {
            return paragraph;
        }
    }
    None
}

fn paragraph_in_control<'a>(
    control: &'a CT_Sdt,
    owner: BlockControlOwner,
    remaining: &mut usize,
) -> Option<&'a CT_P> {
    for content in &control.content {
        let paragraph = match (owner, content) {
            (
                BlockControlOwner::Body | BlockControlOwner::Cell,
                SdtContent::Paragraph(paragraph),
            ) => take_paragraph(paragraph, remaining),
            (BlockControlOwner::Body | BlockControlOwner::Cell, SdtContent::Table(table)) => {
                paragraph_in_table(table, remaining)
            }
            (BlockControlOwner::Table, SdtContent::Row(row)) => paragraph_in_row(row, remaining),
            (BlockControlOwner::Row, SdtContent::Cell(cell)) => paragraph_in_cell(cell, remaining),
            (_, SdtContent::ContentControl(control)) => {
                paragraph_in_control(control, owner, remaining)
            }
            _ => None,
        };
        if paragraph.is_some() {
            return paragraph;
        }
    }
    None
}

fn take_paragraph<'a>(paragraph: &'a CT_P, remaining: &mut usize) -> Option<&'a CT_P> {
    if *remaining == 0 {
        Some(paragraph)
    } else {
        *remaining -= 1;
        None
    }
}

/// Locate the single physical root row that resolution may change.
/// A legacy parent link may name an earlier paragraph of a unique definition.
fn thread_root_para_id(
    definitions: &CT_Comments,
    extended: Option<&CT_CommentsEx>,
    para_id: &str,
) -> Result<(String, Option<usize>)> {
    let paragraph_owner = |paragraph: &str| {
        let mut owners = definitions.comments.iter().flat_map(|comment| {
            para_ids(comment)
                .filter(|id| id.eq_ignore_ascii_case(paragraph))
                .map(move |_| comment)
        });
        let owner = owners.next().ok_or_else(|| {
            Error::Other(format!("comment paragraph {paragraph} has no definition"))
        })?;
        if owners.next().is_some()
            || definitions
                .comments
                .iter()
                .filter(|item| item.id == owner.id)
                .count()
                != 1
        {
            return Err(Error::Other(format!(
                "comment paragraph {paragraph} has ambiguous ownership"
            )));
        }
        Ok(owner)
    };

    let mut current = para_id;
    let mut seen = HashSet::new();
    loop {
        let identity = parse_para_id(current).ok_or_else(|| {
            Error::Other(format!(
                "comment paragraph {current} has an invalid identity"
            ))
        })?;
        if !seen.insert(identity) {
            return Err(Error::Other(
                "comment thread has a cyclic parent path".into(),
            ));
        }
        paragraph_owner(current)?;
        let mut rows = extended
            .into_iter()
            .flat_map(|part| part.comments.iter().enumerate())
            .filter(|(_, entry)| entry.para_id.eq_ignore_ascii_case(current));
        let row = rows.next();
        if rows.next().is_some() {
            return Err(Error::Other(format!(
                "comment paragraph {current} has ambiguous extension rows"
            )));
        }
        let Some(parent) = row.and_then(|(_, entry)| entry.para_id_parent.as_deref()) else {
            return Ok((current.to_owned(), row.map(|(index, _)| index)));
        };
        let owner = paragraph_owner(parent)?;
        current = last_para_id(owner).ok_or_else(|| {
            Error::Other(format!(
                "comment parent paragraph {parent} has no terminal identity"
            ))
        })?;
    }
}

fn allocate_para_id(
    comments: Option<&CT_Comments>,
    extended: Option<&CT_CommentsEx>,
) -> Result<String> {
    allocate_para_id_from_occupied(&mut occupied_para_ids(comments, extended))
}

fn occupied_para_ids(
    comments: Option<&CT_Comments>,
    extended: Option<&CT_CommentsEx>,
) -> HashSet<u32> {
    let mut occupied = comments
        .into_iter()
        .flat_map(|comments| comments.comments.iter())
        .flat_map(|comment| comment.paragraph_ids.iter())
        .filter_map(Option::as_deref)
        .filter_map(parse_para_id)
        .collect::<HashSet<_>>();
    occupied.extend(
        extended
            .into_iter()
            .flat_map(|extended| extended.comments.iter())
            .filter_map(|entry| parse_para_id(&entry.para_id)),
    );
    occupied
}

pub(crate) fn allocate_para_id_from_occupied(occupied: &mut HashSet<u32>) -> Result<String> {
    if let Some(max) = occupied.iter().copied().max()
        && max < u32::MAX
    {
        let allocated = max + 1;
        occupied.insert(allocated);
        return Ok(format!("{allocated:08X}"));
    }
    let allocated = (1..=u32::MAX)
        .find(|candidate| !occupied.contains(candidate))
        .ok_or_else(|| Error::Other("no available comment paragraph id remains".to_owned()))?;
    occupied.insert(allocated);
    Ok(format!("{allocated:08X}"))
}

fn parse_para_id(value: &str) -> Option<u32> {
    (value.len() == 8)
        .then(|| u32::from_str_radix(value, 16).ok())
        .flatten()
}

fn remove_owned_part(document: &mut Document, part: &str, relationship_type: &str) {
    document.package.remove_part(part);
    document.package.remove_part_rels(part);
    document.package.content_types.remove_override(part);
    Arc::make_mut(&mut document.identifiers).retire_authored_part(part);
    let owner = document.doc_part_name.clone();
    let mut removed_relationship_ids = Vec::new();
    if let Some(relationships) = document.package.get_part_rels_mut(&owner) {
        relationships.items.retain(|relationship| {
            let targets_part = oxml_opc::relationship::rel_types::is_same_relationship_type(
                &relationship.rel_type,
                relationship_type,
            ) && crate::document::relationship_is_internal(relationship)
                && OpcPackage::resolve_rel_target(&owner, &relationship.target) == part;
            let remove = targets_part
                && !document
                    .identifiers
                    .relationship_is_preserved(&owner, &relationship.id);
            if remove {
                removed_relationship_ids.push(relationship.id.clone());
            }
            !remove
        });
        if relationships.items.is_empty() {
            document.package.remove_part_rels(&owner);
        }
    }
    Arc::make_mut(&mut document.identifiers)
        .retire_authored_story_relationships(&owner, removed_relationship_ids);
}

#[cfg(test)]
fn remove_anchors_from_table(table: &mut CT_Tbl, ids: &HashSet<i32>) {
    for (_, _, control) in &mut table.content_controls {
        remove_anchors_from_control(control, ids);
    }
    for row in &mut table.rows {
        remove_anchors_from_row(row, ids);
    }
}

#[cfg(test)]
fn remove_anchors_from_row(row: &mut CT_Row, ids: &HashSet<i32>) {
    for (_, _, control) in &mut row.content_controls {
        remove_anchors_from_control(control, ids);
    }
    for cell in &mut row.cells {
        remove_anchors_from_cell(cell, ids);
    }
}

#[cfg(test)]
fn remove_anchors_from_cell(cell: &mut CT_Tc, ids: &HashSet<i32>) {
    for content in &mut cell.content {
        match content {
            CellContent::Paragraph(paragraph) => remove_anchors_from_paragraph(paragraph, ids),
            CellContent::Table(table) => remove_anchors_from_table(table, ids),
            CellContent::ContentControl(control) => remove_anchors_from_control(control, ids),
        }
    }
}

#[cfg(test)]
fn remove_anchors_from_control(control: &mut CT_Sdt, ids: &HashSet<i32>) {
    // Markers written inside `w:sdtContent` are preserved children there.
    control.remove_comment_anchors(&ids.iter().copied().collect::<Vec<_>>());
    for content in &mut control.content {
        match content {
            SdtContent::Paragraph(paragraph) => remove_anchors_from_paragraph(paragraph, ids),
            SdtContent::Table(table) => remove_anchors_from_table(table, ids),
            SdtContent::Row(row) => remove_anchors_from_row(row, ids),
            SdtContent::Cell(cell) => remove_anchors_from_cell(cell, ids),
            SdtContent::ContentControl(control) => remove_anchors_from_control(control, ids),
            SdtContent::Run(_) | SdtContent::RawXml(_) => {}
        }
    }
}

#[cfg(test)]
fn remove_anchors_from_paragraph(paragraph: &mut CT_P, ids: &HashSet<i32>) {
    for (_, _, _, control) in &mut paragraph.content_controls {
        remove_anchors_from_control(control, ids);
    }
    let ids = ids.iter().copied().collect::<Vec<_>>();
    paragraph.remove_comment_anchors(&ids);
}

// Source marker presence deliberately ignores accepted-view range pairing.
// A raw reference inside an opaque wrapper still owns its definition.
#[derive(Debug)]
pub(crate) struct CommentSourceMarker {
    pub(crate) id: i32,
    pub(crate) family: usize,
    pub(crate) span: Range<usize>,
    empty_run: Option<Range<usize>>,
}

/// Selected modern rows and their original container, before owner-local copying.
pub(crate) struct FragmentModernCommentPart {
    pub(crate) source_part: String,
    pub(crate) destination_part: Option<String>,
    pub(crate) relationship_type: &'static str,
    pub(crate) namespace: &'static str,
    pub(crate) root: &'static [u8],
    pub(crate) item: &'static [u8],
    pub(crate) rows: Vec<(Range<usize>, BTreeMap<String, String>)>,
}

struct CommentPartEntry {
    attributes: BTreeMap<String, String>,
    span: Range<usize>,
}

#[derive(Default)]
struct CommentIdentityIndex {
    ids: Vec<i32>,
    paragraphs: BTreeMap<String, Vec<i32>>,
    terminals: BTreeMap<String, Vec<i32>>,
}

type TemplateCommentMarkerCounts = (BTreeMap<i32, [usize; 3]>, HashSet<String>);

struct TemplateCommentInventory {
    owner: String,
    original: BTreeMap<i32, [usize; 3]>,
    candidate: BTreeMap<i32, [usize; 3]>,
}

struct CommentOwnership {
    markers: BTreeMap<String, Vec<CommentSourceMarker>>,
    parents: BTreeMap<i32, Option<i32>>,
    entries: BTreeMap<String, Vec<(i32, Range<usize>)>>,
}

impl CommentOwnership {
    fn marker_counts(
        markers: &BTreeMap<String, Vec<CommentSourceMarker>>,
    ) -> BTreeMap<i32, [usize; 3]> {
        let mut counts = BTreeMap::new();
        for marker in markers.values().flatten() {
            counts.entry(marker.id).or_insert([0; 3])[marker.family] += 1;
        }
        counts
    }

    fn descendants(&self, id: i32) -> HashSet<i32> {
        let mut ids = HashSet::from([id]);
        loop {
            let before = ids.len();
            for (&child, parent) in &self.parents {
                if parent.is_some_and(|parent| ids.contains(&parent)) {
                    ids.insert(child);
                }
            }
            if ids.len() == before {
                return ids;
            }
        }
    }
}

struct CommentThreadMove {
    read: CommentAnchorRead,
    ids: HashSet<i32>,
    source: crate::document::CommentMoveSource,
    definitions: BTreeMap<String, Vec<u8>>,
}

impl CommentThreadMove {
    fn normalized_position(&self, position: &StoryRunPosition) -> Result<(ContentLocation, usize)> {
        let paragraph = self
            .read
            .paragraphs
            .iter()
            .find(|paragraph| paragraph.0 == position.location)
            .ok_or_else(|| {
                Error::Other("comment move position has no prepared paragraph".into())
            })?;
        let removed = self
            .source
            .runs
            .iter()
            .filter(|run| {
                run.removed
                    && run.part == position.location.story().part_name()
                    && run.paragraph == paragraph.5
                    && run.index < position.run_index
            })
            .map(|run| run.index)
            .collect::<HashSet<_>>()
            .len();
        Ok((
            position.location.clone(),
            position
                .run_index
                .checked_sub(removed)
                .ok_or_else(|| Error::Other("comment move run boundary underflow".into()))?,
        ))
    }

    fn coherent(&self, id: i32, target: &StoryRunRange) -> Result<bool> {
        let (root, text) = self.read.project(id)?;
        if root.as_ref() != Some(target) {
            return Ok(false);
        }
        let first = self.normalized_position(&target.start)?;
        let last = self.normalized_position(&target.end)?;
        for &member in self
            .read
            .ownership
            .parents
            .keys()
            .filter(|member| self.ids.contains(member))
        {
            let (range, shown) = self.read.project(member)?;
            if let Some(range) = range
                && (shown != text
                    || self.normalized_position(&range.start)? != first
                    || self.normalized_position(&range.end)? != last)
            {
                return Ok(false);
            }
            for run in self.source.runs.iter().filter(|run| run.id == member) {
                if !run.boundary {
                    return Ok(false);
                }
                let paragraph = self
                    .read
                    .paragraphs
                    .iter()
                    .find(|paragraph| {
                        paragraph.0.story().part_name() == run.part && paragraph.5 == run.paragraph
                    })
                    .ok_or_else(|| {
                        Error::Other("comment reference has no prepared paragraph".into())
                    })?;
                let position = StoryRunPosition {
                    location: paragraph.0.clone(),
                    run_index: run.index,
                };
                if self.normalized_position(&position)? != last {
                    return Ok(false);
                }
            }
        }
        Ok(true)
    }

    fn validate(self, candidate: &mut Document, id: i32, expected: &str) -> Result<()> {
        candidate.flush_to_package(None)?;
        for (part, bytes) in &self.definitions {
            if candidate.package.get_part(part) != Some(bytes.as_slice()) {
                return Err(Error::Other(
                    "comment move changed thread definitions or companions".into(),
                ));
            }
        }
        let selected = candidate.checked_movable_comment(id)?;
        let actual = candidate.prepare_comment_thread_move(id, &selected)?;
        if actual.read.ownership.parents != self.read.ownership.parents
            || actual.read.counts != self.read.counts
        {
            return Err(Error::Other(
                "comment move changed thread ownership or marker cardinality".into(),
            ));
        }
        let (range, text) = actual.read.project(id)?;
        let range =
            range.ok_or_else(|| Error::Other("comment move lost the selected range".into()))?;
        if text.as_deref() != Some(expected) || !actual.coherent(id, &range)? {
            return Err(Error::Other(
                "comment move did not place the complete thread at its destination".into(),
            ));
        }
        Ok(())
    }
}

/// Which comment a prepared read selects. A complete read reads every
/// paragraph value. A parent read, for a reply, reads only the values inside
/// that comment's bounds.
#[derive(Clone, Copy)]
enum AnchorReadScope {
    Complete(Option<i32>),
    Parent(i32),
}

// One actual prepared-source read shared by anchor projection and reply checks.
#[allow(clippy::type_complexity)] // Preserve the existing physical paragraph read tuple.
struct CommentAnchorRead {
    ownership: CommentOwnership,
    counts: BTreeMap<i32, [usize; 3]>,
    // A parent-only read holds a value only for the paragraphs the listing
    // closed: the parent's marker paragraphs, the paragraphs of each flow
    // between them, the paragraphs of other flows that start between its
    // first and last marker, every flow nested in those paragraphs, read
    // whole, and every footnote, endnote and comments part paragraph. Every
    // other paragraph holds no value.
    paragraphs: Vec<(
        ContentLocation,
        Option<CommentParagraphValue>,
        HashSet<i32>,
        Vec<u8>,
        (usize, usize),
        usize,
    )>,
    marker_paragraphs: HashMap<i32, Vec<usize>>,
    flow_paragraphs: HashMap<(usize, usize), Vec<usize>>,
    // A reply read's main part namespace owners and spans.
    namespace: Option<crate::document::MainNamespaceAuthority>,
}

impl CommentAnchorRead {
    /// A parent read, for a reply, reads the typed paragraph values of
    /// header, footer and main body sources only for the parent's range and
    /// reference, outside the full-read fallbacks below. Footnote, endnote
    /// and comments parts are always listed, closed and read whole. Every
    /// story owner is still located and every story part marker scanned. In
    /// the other parts paragraphs are listed for the owners overlapping the
    /// parent's marker range and closed inside its bounds, with every nested
    /// flow whose holder starts in a closed paragraph, such as a text box,
    /// closed whole. A part whose marker scan fails lists and closes every
    /// paragraph of that part. Every closed paragraph is read.
    /// The read is the complete read instead when any story part fails the
    /// shared admission check `rdocx_oxml::text::admit_story_xml` or holds a
    /// namespace declaration, prefixed or default, whose raw value holds an
    /// entity or character reference or a literal TAB, LF or CR, as
    /// `story_source_needs_complete_read` decides, and when the
    /// namespace-restored main bytes differ from the canonical bytes. The
    /// listing closes every paragraph inside its bounds. A paragraph inside
    /// them without a source is an internal error, asserted in debug builds
    /// and refused in release builds. When the marker scan of a closed
    /// paragraph fails, the closed paragraphs before it are read in physical
    /// order and its marker error is raised, unless one of them refuses
    /// first. Listed paragraphs that were not closed are passed without a
    /// value either way.
    fn from_prepared(source: &Document, scope: AnchorReadScope) -> Result<Self> {
        let (selected, parent) = match scope {
            AnchorReadScope::Complete(selected) => (selected, None),
            AnchorReadScope::Parent(id) => (Some(id), Some(id)),
        };
        let ownership =
            source.comment_owned_graph_at(&source.doc_part_name, None, None, None, false, None)?;
        if let Some(id) = selected
            && !ownership.parents.contains_key(&id)
        {
            return Err(Error::Other(format!("unknown comment {id}")));
        }
        let counts = CommentOwnership::marker_counts(&ownership.markers);
        #[cfg(test)]
        let mut parent_read_pass = CommentParentReadPass(false);
        let (located, namespace, parent_bounds) = source.comment_story_range_paragraphs(parent)?;
        let mut values = source.comment_paragraph_read();
        // Each failure is raised in physical order below, before that
        // paragraph's value read, as one pass would raise it.
        let marker_ids = located
            .iter()
            .map(|(_, _, _, xml)| {
                Ok(comment_source_markers(xml)?
                    .into_iter()
                    .map(|marker| marker.id)
                    .collect::<HashSet<_>>())
            })
            .collect::<Vec<Result<_>>>();
        // The listing closes every paragraph for which in_parent_bounds
        // holds on the bounds it returns, so this restates the listing's own
        // condition. It does not check which parent markers the raw scan
        // finds. A paragraph inside the bounds without a source is a listing
        // defect, never an input the read could fall back on.
        let unclosed = parent_bounds.as_ref().is_some_and(|bounds| {
            located.iter().any(|(flow, offset, _, xml)| {
                xml.is_empty() && crate::document::in_parent_bounds(bounds, *flow, *offset)
            })
        });
        const UNCLOSED: &str = "comment parent read left a paragraph inside its bounds unclosed";
        debug_assert!(!unclosed, "{UNCLOSED}");
        if unclosed {
            return Err(Error::Other(UNCLOSED.into()));
        }
        let paragraphs = located
            .into_iter()
            .zip(marker_ids)
            .map(|((flow, offset, location, xml), ids)| {
                let ids = ids?;
                // A paragraph the parent read did not close has no source.
                // The listing decides which are closed, including the nested
                // flows it closes whole.
                let read = !xml.is_empty();
                let paragraph = if read {
                    #[cfg(test)]
                    parent_read_pass.paragraph();
                    Some(values.read(&location, &xml)?)
                } else {
                    values.select(&location);
                    None
                };
                Ok((location, paragraph, ids, xml, flow, offset))
            })
            .collect::<Result<Vec<_>>>()?;
        // Physical order: the source, then the offset in it.
        let order = |index: &usize| (paragraphs[*index].4.0, paragraphs[*index].5);
        let mut marker_paragraphs = HashMap::<i32, Vec<usize>>::new();
        // A range runs through one flow, the paragraphs of one story owner and
        // of the table cells it holds, in physical order.
        let mut flow_paragraphs = HashMap::<(usize, usize), Vec<usize>>::new();
        for (index, (_, _, ids, _, flow, _)) in paragraphs.iter().enumerate() {
            flow_paragraphs.entry(*flow).or_default().push(index);
            for &id in ids {
                marker_paragraphs.entry(id).or_default().push(index);
            }
        }
        for indexes in flow_paragraphs
            .values_mut()
            .chain(marker_paragraphs.values_mut())
        {
            indexes.sort_by_key(order);
        }
        Ok(Self {
            ownership,
            counts,
            paragraphs,
            marker_paragraphs,
            flow_paragraphs,
            namespace,
        })
    }

    fn project(&self, id: i32) -> Result<(Option<StoryRunRange>, Option<String>)> {
        let order = |index: &usize| (self.paragraphs[*index].4.0, self.paragraphs[*index].5);
        let count = self.counts.get(&id).copied().unwrap_or_default();
        if count == [0; 3] {
            return Ok((None, None));
        }
        if count == [0, 0, 1] {
            return Ok((None, Some(String::new())));
        }
        if count[0] != 1 || count[1] != 1 || count[2] > 1 {
            return Err(Error::Other(format!(
                "comment {id} has duplicate or unmatched source markers"
            )));
        }
        let mut start = None::<StoryRunPosition>;
        let mut end = None::<StoryRunPosition>;
        let mut open = false;
        let mut text = String::new();
        let mut first_paragraph = None;
        for &index in self.marker_paragraphs.get(&id).into_iter().flatten() {
            let (_, _, _, xml, _, _) = &self.paragraphs[index];
            let (_, _, first, last) = CT_P::accepted_comment_source_projection(xml, id, false)?;
            if first.is_some() || last.is_some() {
                first_paragraph = Some(index);
                break;
            }
        }
        let first_paragraph = first_paragraph.ok_or_else(|| Error::Other(format!(
            "comment {id} source cannot be projected faithfully on the existing accepted run axis"
        )))?;
        let flow = &self.flow_paragraphs[&self.paragraphs[first_paragraph].4];
        let offset = flow
            .binary_search_by_key(&order(&first_paragraph), order)
            .expect("registered flow paragraph");
        for &index in &flow[offset..] {
            let (location, paragraph, ids, xml, _, _) = &self.paragraphs[index];
            let was_open = open;
            let (contribution, next_open, first, last) = if ids.contains(&id) {
                CT_P::accepted_comment_source_projection(xml, id, open)?
            } else if let Some(paragraph) = paragraph {
                (paragraph.accepted_text(), open, None, None)
            } else {
                // Past the parent's last marker paragraph. No start or end
                // follows, and the refusal below discards the text.
                break;
            };
            if let Some(index) = first {
                if start.is_some() {
                    return Err(Error::Other(format!(
                        "comment {id} has duplicate projected starts"
                    )));
                }
                start = Some(StoryRunPosition {
                    location: location.clone(),
                    run_index: index,
                });
            }
            if was_open || first.is_some() {
                if was_open {
                    text.push('\n');
                }
                text.push_str(&contribution);
            }
            if let Some(index) = last {
                if end.is_some() {
                    return Err(Error::Other(format!(
                        "comment {id} has duplicate projected ends"
                    )));
                }
                end = Some(StoryRunPosition {
                    location: location.clone(),
                    run_index: index,
                });
            }
            open = next_open;
            if end.is_some() {
                break;
            }
        }
        match (start, end) {
            (Some(start), Some(end)) if !open => {
                Ok((Some(StoryRunRange { start, end }), Some(text)))
            }
            (None, _) => Err(Error::Other(format!(
                "comment {id} source cannot be projected faithfully on the existing accepted run axis"
            ))),
            _ => Err(Error::Other(format!(
                "comment {id} range has no ordered end in the same story or its table cells"
            ))),
        }
    }

    fn reply_boundary(
        &self,
        parent_id: i32,
        parent: &StoryRunRange,
    ) -> Result<(crate::StoryId, StoryRunPosition, bool)> {
        let no_range = || Error::Other(format!("comment id {parent_id} has no range to reply to"));
        let story = parent.start.location.story().clone();
        let inventory = &self.ownership.markers;
        let mut counts = [0usize; 3];
        for (part, markers) in inventory {
            for marker in markers.iter().filter(|marker| marker.id == parent_id) {
                if part != story.part_name() {
                    return Err(no_range());
                }
                counts[marker.family] += 1;
            }
        }
        if counts != [1, 1, 1] || parent.end.location.story() != &story {
            return Err(no_range());
        }
        let markers = inventory.get(story.part_name()).ok_or_else(no_range)?;
        let parent_end = markers
            .iter()
            .find(|marker| marker.id == parent_id && marker.family == 1)
            .ok_or_else(no_range)?;
        let parent_reference = markers
            .iter()
            .find(|marker| marker.id == parent_id && marker.family == 2)
            .ok_or_else(no_range)?;
        if parent_end.span.end > parent_reference.span.start {
            return Err(no_range());
        }
        let mut reference = None;
        for (location, paragraph, _, _, _, _) in &self.paragraphs {
            // A parent-only read holds every paragraph with a parent marker.
            let Some(paragraph) = paragraph else {
                continue;
            };
            if location.story() != &story {
                continue;
            }
            let direct_runs =
                paragraph.content_controls.is_empty() && paragraph.revisions.is_empty();
            let mut inspect_reference = |index: usize, run: &CT_R| -> Result<()> {
                if !run.content.iter().any(|content| match content {
                    RunContent::CommentReference { id, .. } => *id == parent_id,
                    _ => false,
                }) {
                    return Ok(());
                }
                if reference.is_some()
                    || location != &parent.end.location
                    || index != parent.end.run_index
                {
                    return Err(no_range());
                }
                if !reply_reference_has_only_metadata(run, parent_id)? {
                    return Err(no_range());
                }
                reference = Some((
                    StoryRunPosition {
                        location: location.clone(),
                        run_index: index + 1,
                    },
                    direct_runs,
                ));
                Ok(())
            };
            if direct_runs {
                for (index, run) in paragraph.runs.iter().enumerate() {
                    inspect_reference(index, run)?;
                }
            } else {
                let paths = paragraph.accepted_run_paths();
                #[cfg(test)]
                COMMENT_REPLY_PATH_BUILDERS.with(|counts| {
                    if let Some(mut value) = counts.get() {
                        let recursive = !paragraph.content_controls.is_empty()
                            || !paragraph.revisions.is_empty();
                        value[usize::from(recursive)] += 1;
                        counts.set(Some(value));
                    }
                });
                for (index, path) in paths.iter().enumerate() {
                    let run = paragraph.accepted_run(path).ok_or_else(no_range)?;
                    inspect_reference(index, run)?;
                }
            }
        }
        let (end, direct_runs) = reference.ok_or_else(no_range)?;
        Ok((story, end, direct_runs))
    }
}

fn template_copy_edges<'a>(
    doc: &'a Document,
    part: &str,
    id: &'a str,
) -> impl Iterator<Item = &'a oxml_opc::relationship::Relationship> {
    doc.package
        .get_part_rels(part)
        .into_iter()
        .flat_map(|rels| &rels.items)
        .filter(move |edge| {
            #[cfg(debug_assertions)]
            note_template_comment_work(TemplateCommentWork {
                lookups: 1,
                ..Default::default()
            });
            edge.id == id
        })
}

pub(crate) fn comment_source_markers(xml: &[u8]) -> Result<Vec<CommentSourceMarker>> {
    comment_source_markers_in_scope(xml, None)
}

pub(crate) fn comment_source_markers_in_scope(
    xml: &[u8],
    scope: Option<&BTreeMap<String, String>>,
) -> Result<Vec<CommentSourceMarker>> {
    let source_displacement = crate::document::story_xml_source_displacement(xml);
    let mut reader = NsReader::from_reader(xml);
    if let Some(scope) = scope {
        crate::document::seed_template_comment_namespaces(reader.resolver_mut(), scope)?;
    }
    reader.config_mut().trim_text(false);
    let mut markers = Vec::new();
    let mut preceding_run: Option<(usize, usize, BytesStart<'_>)> = None;
    let result = (|| {
        loop {
            let start = source_displacement + reader.buffer_position() as usize;
            match reader
                .read_event()
                .map_err(|error| Error::Other(error.to_string()))?
            {
                Event::Start(element) | Event::Empty(element) => {
                    let preceding = preceding_run.take();
                    let local = element.local_name();
                    let family = match local.as_ref() {
                        b"commentRangeStart" => Some(0),
                        b"commentRangeEnd" => Some(1),
                        b"commentReference" => Some(2),
                        b"r" => None,
                        _ => continue,
                    };
                    let end = source_displacement + reader.buffer_position() as usize;
                    let namespace = reader.resolver().resolve_element(element.name()).0;
                    if matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == rdocx_oxml::namespace::W_NS.as_bytes())
                    {
                        if let Some(family) = family {
                            let mut ids = 0;
                            for attribute in element.attributes() {
                                let attribute =
                                    attribute.map_err(|error| Error::Other(error.to_string()))?;
                                let (namespace, local) =
                                    reader.resolver().resolve_attribute(attribute.key);
                                if local.as_ref() == b"id"
                                    && matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == rdocx_oxml::namespace::W_NS.as_bytes())
                                {
                                    ids += 1;
                                }
                            }
                            if ids != 1 {
                                return Err(Error::Other(
                                    "comment marker has missing or ambiguous qualified id".into(),
                                ));
                            }
                            let id = word_marker_attribute(&reader, &element, b"id")?
                                .and_then(|id| id.parse::<i32>().ok())
                                .ok_or_else(|| {
                                    Error::Other(
                                        "comment marker has an invalid qualified id".into(),
                                    )
                                })?;
                            if xml.get(end.saturating_sub(2)..end) != Some(b"/>") {
                                reader
                                    .read_to_end(element.name())
                                    .map_err(|error| Error::Other(error.to_string()))?;
                            }
                            let marker_end =
                                source_displacement + reader.buffer_position() as usize;
                            let empty_run = preceding.and_then(|(run_start, run_end, run)| {
                                if family != 2
                                    || run_end != start
                                    || !run.attributes().all(|attribute| {
                                        attribute.is_ok_and(|attribute| {
                                            attribute.key.as_ref() == b"xmlns"
                                                || attribute.key.as_ref().starts_with(b"xmlns:")
                                        })
                                    })
                                {
                                    return None;
                                }
                                let name_start = run_start + 1;
                                let name_end = name_start + run.name().as_ref().len();
                                let name = xml.get(name_start..name_end)?;
                                let close_end =
                                    marker_end.checked_add(name.len())?.checked_add(3)?;
                                let close = xml.get(marker_end..close_end)?;
                                (crate::document::template_comment_equal_bytes(&close[..2], b"</")
                                    && crate::document::template_comment_equal_bytes(
                                        &close[2..close.len() - 1],
                                        name,
                                    )
                                    && crate::document::template_comment_equal_bytes(
                                        &close[close.len() - 1..],
                                        b">",
                                    ))
                                .then_some(run_start..close_end)
                            });
                            markers.push(CommentSourceMarker {
                                id,
                                family,
                                span: start..marker_end,
                                empty_run,
                            });
                        } else if xml.get(end.saturating_sub(2)..end) != Some(b"/>") {
                            // Only an immediately following reference needs the
                            // run's lexical attributes and qualified closing name.
                            preceding_run = Some((start, end, element));
                        }
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
        Ok(())
    })();
    #[cfg(debug_assertions)]
    {
        let capacity = markers
            .capacity()
            .checked_mul(std::mem::size_of::<CommentSourceMarker>());
        note_template_comment_work(TemplateCommentWork {
            marker_bytes: source_displacement + reader.buffer_position() as usize,
            marker_records: markers.len(),
            vec_capacity_bytes: capacity.unwrap_or(0),
            invalid: capacity.is_none(),
            ..Default::default()
        });
    }
    result?;
    Ok(markers)
}

#[allow(clippy::type_complexity)] // Existing source-edit operands are exact start/end/replacement triples.
pub(crate) fn fragment_modern_comment_row_edits(
    xml: &[u8],
    namespace: &str,
    replacements: &BTreeMap<String, String>,
) -> Result<Vec<(usize, usize, Vec<u8>)>> {
    let mut reader = NsReader::from_reader(xml);
    let element = reader
        .read_event()
        .map_err(|error| Error::Other(error.to_string()))?;
    let element = match element {
        Event::Start(element) | Event::Empty(element) => element,
        _ => return Err(Error::Other("comment selected row has no opening".into())),
    };
    let end = reader.buffer_position() as usize;
    let mut edits = Vec::new();
    for attribute in element.attributes() {
        let attribute = attribute.map_err(|error| Error::Other(error.to_string()))?;
        let (resolved, local) = reader.resolver().resolve_attribute(attribute.key);
        if !matches!(resolved, ResolveResult::Bound(Namespace(uri)) if uri == namespace.as_bytes())
        {
            continue;
        }
        let Some(value) = replacements.get(
            std::str::from_utf8(local.as_ref()).map_err(|error| Error::Other(error.to_string()))?,
        ) else {
            continue;
        };
        let (start, end) = crate::field::attribute_value_span(&xml[..end], attribute.key.as_ref())
            .ok_or_else(|| Error::Other("comment selected row attribute range is absent".into()))?;
        edits.push((start, end, value.as_bytes().to_vec()));
    }
    edits.sort_by_key(|(start, _, _)| *start);
    Ok(edits)
}

/// Scan only qualified direct entries, retaining exact source spans for removal.
fn comment_part_entries(
    xml: &[u8],
    namespace: &str,
    root: &[u8],
    item: &[u8],
) -> Result<Vec<CommentPartEntry>> {
    let source_displacement = crate::document::story_xml_source_displacement(xml);
    let mut reader = NsReader::from_reader(xml);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut saw_root = false;
    let mut entries = Vec::new();
    let result = (|| {
        loop {
            let start = source_displacement + reader.buffer_position() as usize;
            match reader
                .read_event_into(&mut buffer)
                .map_err(|error| Error::Other(error.to_string()))?
            {
                Event::Start(element) | Event::Empty(element) => {
                    let end = source_displacement + reader.buffer_position() as usize;
                    let empty = xml.get(end.saturating_sub(2)..end) == Some(b"/>");
                    let (resolved, local) = reader.resolver().resolve_element(element.name());
                    let qualified = matches!(resolved, ResolveResult::Bound(Namespace(uri)) if uri == namespace.as_bytes());
                    if depth == 0 {
                        if saw_root || !qualified || local.as_ref() != root {
                            return Err(Error::Other(
                                "comment part has no unique qualified root".into(),
                            ));
                        }
                        saw_root = true;
                    } else if depth == 1 && qualified && local.as_ref() == item {
                        let mut attributes = BTreeMap::new();
                        for attribute in element.attributes() {
                            let attribute =
                                attribute.map_err(|error| Error::Other(error.to_string()))?;
                            let (resolved, local) =
                                reader.resolver().resolve_attribute(attribute.key);
                            if matches!(resolved, ResolveResult::Bound(Namespace(uri)) if uri == namespace.as_bytes())
                            {
                                let key = String::from_utf8_lossy(local.as_ref()).into_owned();
                                #[cfg(debug_assertions)]
                                note_template_comment_work(TemplateCommentWork {
                                    copied_string_bytes: key.len(),
                                    vec_capacity_bytes: key.capacity(),
                                    ..Default::default()
                                });
                                let value = attribute
                                    .decoded_and_normalized_value(
                                        XmlVersion::Implicit1_0,
                                        reader.decoder(),
                                    )
                                    .map_err(|error| Error::Other(error.to_string()))?
                                    .into_owned();
                                #[cfg(debug_assertions)]
                                note_template_comment_work(TemplateCommentWork {
                                    copied_string_bytes: value.len(),
                                    vec_capacity_bytes: value.capacity(),
                                    ..Default::default()
                                });
                                let duplicate = attributes.insert(key, value).is_some();
                                #[cfg(debug_assertions)]
                                note_template_comment_work(TemplateCommentWork {
                                    map_entries: usize::from(!duplicate),
                                    ..Default::default()
                                });
                                if duplicate {
                                    return Err(Error::Other(
                                        "comment part has duplicate qualified attributes".into(),
                                    ));
                                }
                            }
                        }
                        if !empty {
                            {
                                let mut skipped = Vec::new();
                                let outcome = reader
                                    .read_to_end_into(element.name(), &mut skipped)
                                    .map_err(|error| Error::Other(error.to_string()));
                                #[cfg(debug_assertions)]
                                note_template_comment_work(TemplateCommentWork {
                                    vec_capacity_bytes: skipped.capacity(),
                                    ..Default::default()
                                });
                                outcome?;
                            }
                        }
                        entries.push(CommentPartEntry {
                            attributes,
                            span: start..source_displacement + reader.buffer_position() as usize,
                        });
                        buffer.clear();
                        continue;
                    }
                    if !empty {
                        depth += 1;
                    }
                }
                Event::End(_) => {
                    depth = depth
                        .checked_sub(1)
                        .ok_or_else(|| Error::Other("comment XML is unbalanced".into()))?;
                }
                Event::Eof => break,
                _ => {}
            }
            buffer.clear();
        }
        if !saw_root || depth != 0 {
            return Err(Error::Other("comment XML has no complete root".into()));
        }
        Ok(())
    })();
    #[cfg(debug_assertions)]
    {
        let capacity = entries
            .capacity()
            .checked_mul(std::mem::size_of::<CommentPartEntry>())
            .and_then(|bytes| bytes.checked_add(buffer.capacity()));
        note_template_comment_work(TemplateCommentWork {
            entry_bytes: source_displacement + reader.buffer_position() as usize,
            entry_records: entries.len(),
            definition_records: if namespace == rdocx_oxml::namespace::W_NS {
                entries.len()
            } else {
                0
            },
            companion_records: if namespace != rdocx_oxml::namespace::W_NS {
                entries.len()
            } else {
                0
            },
            vec_capacity_bytes: capacity.unwrap_or(0),
            invalid: capacity.is_none(),
            ..Default::default()
        });
    }
    result?;
    Ok(entries)
}

fn template_comment_unproved(category: &str) -> Error {
    Error::Other(format!(
        "invalid template: template retained comment ownership cannot be proved ({category})"
    ))
}

fn template_comment_graph_error(error: Error) -> Error {
    // Preserve physical parser/reader failures. Only the existing graph's
    // logical ownership refusals acquire this transaction's template category.
    match error {
        Error::Other(message)
            if message.starts_with("comment ")
                && !message.starts_with("comment XML")
                && !message.starts_with("comment part")
                && !message.starts_with("comment relationship")
                && !message.starts_with("comment projection") =>
        {
            template_comment_unproved("affected logical graph")
        }
        other => other,
    }
}

/// The graph has already validated the qualified row and its attributes.
/// Dirty comments publication can reorder the four conventional modeled
/// attributes. Admit that order change only, keeping all other XML exact.
fn template_comment_definition_matches_writer_order(original: &[u8], decoded: &[u8]) -> bool {
    use crate::document::template_comment_equal_bytes;

    struct Opening<'a> {
        modeled: [Option<&'a [u8]>; 4],
        preserved: &'a [u8],
        tail: &'a [u8],
    }

    fn strip_measured_prefix<'a>(bytes: &'a [u8], prefix: &[u8]) -> Option<&'a [u8]> {
        let (head, rest) = bytes.split_at_checked(prefix.len())?;
        template_comment_equal_bytes(head, prefix).then_some(rest)
    }

    fn read_opening(row: &[u8], require_writer_order: bool) -> Option<Opening<'_>> {
        let mut reader = quick_xml::Reader::from_reader(row);
        let event = reader.read_event();
        let opening_end = reader.buffer_position() as usize;
        #[cfg(debug_assertions)]
        note_template_comment_work(TemplateCommentWork {
            proof_scan_bytes: opening_end,
            ..Default::default()
        });
        let Ok(Event::Start(start)) = event else {
            return None;
        };
        if !template_comment_equal_bytes(start.name().as_ref(), b"w:comment") {
            return None;
        }
        let opening = strip_measured_prefix(row.get(..opening_end)?, b"<w:comment")?;
        let (mut preserved, closing) = opening.split_at_checked(opening.len().checked_sub(1)?)?;
        if !template_comment_equal_bytes(closing, b">") {
            return None;
        }
        let mut modeled = [None; 4];
        let mut next_rank = 0;
        let mut reached_preserved = false;
        #[cfg(debug_assertions)]
        let tag: &[u8] = start.as_ref();
        #[cfg(debug_assertions)]
        let mut scan_end = start.name().as_ref().len();
        #[cfg(debug_assertions)]
        let mut note_attribute_scan = |end: Option<usize>| {
            let reached = end.filter(|end| (scan_end..=tag.len()).contains(end));
            note_template_comment_work(TemplateCommentWork {
                proof_scan_bytes: reached.map_or(0, |end| end - scan_end),
                invalid: reached.is_none(),
                ..Default::default()
            });
            if let Some(end) = reached {
                scan_end = end;
            }
        };
        // CT_Comments::write_xml_in emits these modeled fields before
        // preserved attributes, in the order used by write_comment.
        let modeled_order: [&[u8]; 4] = [b"w:author", b"w:date", b"w:initials", b"w:id"];
        // Both direct rows already passed lexical and qualified duplicate
        // checks in comment_part_entries. This borrowed pass keeps no keys.
        for attribute in start.attributes().with_checks(false) {
            #[cfg(debug_assertions)]
            {
                use quick_xml::events::attributes::AttrError;
                let reached = match &attribute {
                    Ok(attribute) => {
                        // Attributes borrows the value from this opener. The
                        // iterator has also consumed its closing quote.
                        attribute
                            .value
                            .as_ptr()
                            .addr()
                            .checked_sub(tag.as_ptr().addr())
                            .and_then(|offset| offset.checked_add(attribute.value.len()))
                            .and_then(|closing| closing.checked_add(1))
                    }
                    Err(
                        AttrError::ExpectedEq(offset)
                        | AttrError::ExpectedValue(offset)
                        | AttrError::UnquotedValue(offset)
                        | AttrError::ExpectedQuote(offset, _),
                    ) => Some(offset.saturating_add(1).min(tag.len())),
                    Err(AttrError::Duplicated(..)) => None,
                };
                note_attribute_scan(reached);
            }
            let attribute = attribute.ok()?;
            let key = attribute.key.as_ref();
            let Some(rank) = modeled_order
                .iter()
                .position(|name| template_comment_equal_bytes(key, name))
            else {
                reached_preserved = true;
                continue;
            };
            if reached_preserved
                || modeled[rank].is_some()
                || (require_writer_order && rank < next_rank)
            {
                return None;
            }
            next_rank = rank + 1;
            let next = strip_measured_prefix(preserved, b" ")?;
            let next = strip_measured_prefix(next, key)?;
            let next = strip_measured_prefix(next, b"=\"")?;
            let next = strip_measured_prefix(next.get(attribute.value.len()..)?, b"\"")?;
            modeled[rank] = Some(&preserved[..preserved.len() - next.len()]);
            preserved = next;
        }
        #[cfg(debug_assertions)]
        // The iterator's terminal step consumes remaining attribute spacing.
        note_attribute_scan(Some(tag.len()));
        modeled[3]?;
        Some(Opening {
            modeled,
            preserved,
            tail: row.get(opening_end..)?,
        })
    }

    if original.len() != decoded.len() {
        return false;
    }
    let Some(original) = read_opening(original, false) else {
        return false;
    };
    let Some(decoded) = read_opening(decoded, true) else {
        return false;
    };
    original
        .modeled
        .into_iter()
        .zip(decoded.modeled)
        .all(|(original, decoded)| match (original, decoded) {
            (Some(original), Some(decoded)) => template_comment_equal_bytes(original, decoded),
            (None, None) => true,
            _ => false,
        })
        && template_comment_equal_bytes(original.preserved, decoded.preserved)
        && template_comment_equal_bytes(original.tail, decoded.tail)
}

impl Document {
    /// Return a selected comment's exact accepted-view run range.
    /// Unknown or malformed ownership and unrepresentable endpoints are errors.
    /// Known orphans and reference-only points have no paired range. A range
    /// may run from one table cell into a later cell of the same story, or
    /// between a table cell and the story around its table, so its two ends
    /// are then in different story owners.
    pub fn comment_anchor(&self, id: i32) -> Result<Option<StoryRunRange>> {
        Ok(self
            .comment_anchor_snapshots_selected(Some(id))?
            .remove(&id)
            .ok_or_else(|| Error::Other(format!("unknown comment {id}")))??
            .0)
    }

    /// Return accepted span text, empty for a reference-only point and absent
    /// for a known orphan or a reply without its own source markers. One
    /// newline separates two paragraphs, table cells included.
    pub fn comment_anchor_text(&self, id: i32) -> Result<Option<String>> {
        Ok(self
            .comment_anchor_snapshots_selected(Some(id))?
            .remove(&id)
            .ok_or_else(|| Error::Other(format!("unknown comment {id}")))??
            .1)
    }

    /// Build checked owned anchor snapshots with one source inventory for listings.
    ///
    /// A failure of the document, such as its comment ownership, fails the
    /// whole listing. One comment that cannot be read fails this strict
    /// listing too. [`Self::comment_anchor_snapshot_results`] keeps that
    /// comment's error and still returns the others.
    #[doc(hidden)]
    #[allow(clippy::type_complexity)] // Concrete shared range and text listing contract.
    pub fn comment_anchor_snapshots(
        &self,
    ) -> Result<BTreeMap<i32, (Option<StoryRunRange>, Option<String>)>> {
        self.comment_anchor_snapshot_results()?
            .into_iter()
            .map(|(id, snapshot)| Ok((id, snapshot?)))
            .collect()
    }

    /// Same inventory as [`Self::comment_anchor_snapshots`], with each
    /// comment's own projection result. An ownership or inventory failure
    /// still fails the whole map.
    #[doc(hidden)]
    #[allow(clippy::type_complexity)] // Per-comment projection beside the strict listing.
    pub fn comment_anchor_snapshot_results(
        &self,
    ) -> Result<BTreeMap<i32, Result<(Option<StoryRunRange>, Option<String>)>>> {
        self.comment_anchor_snapshots_selected(None)
    }

    #[allow(clippy::type_complexity)] // Same concrete payload as the public batch accessor.
    fn comment_anchor_snapshots_selected(
        &self,
        selected: Option<i32>,
    ) -> Result<BTreeMap<i32, Result<(Option<StoryRunRange>, Option<String>)>>> {
        let mut source = self.clone_for_staging();
        source.flush_to_package(None)?;
        let read = CommentAnchorRead::from_prepared(&source, AnchorReadScope::Complete(selected))?;
        Ok(read
            .ownership
            .parents
            .keys()
            .filter(|id| selected.is_none_or(|selected| selected == **id))
            .map(|&id| (id, read.project(id)))
            .collect())
    }

    /// Classify glossary review ownership from one actual internal relationship.
    pub(crate) fn glossary_comment_owner(&self) -> Result<Option<String>> {
        self.glossary_comment_owner_in(None)
    }

    pub(crate) fn glossary_comment_owner_in(
        &self,
        capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>,
    ) -> Result<Option<String>> {
        let Some(owner) = self.glossary_part_name.as_deref() else {
            return Ok(None);
        };
        let Some(_part) =
            self.comment_relationship_part_at(owner, oxml_opc::relationship::rel_types::COMMENTS)?
        else {
            if self.package.get_part_rels(owner).iter().flat_map(|rels| &rels.items).any(|relationship| {
                matches!(relationship.rel_type.as_str(), COMMENTS_EXTENDED_REL_TYPE
                    | "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds"
                    | "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible")
            }) {
                return Err(Error::Other("glossary comment companions have no owned definitions relationship".into()));
            }
            return Ok(None);
        };
        self.comment_definition_entries_at(owner, None)?;
        self.comment_owned_graph_at(owner, None, None, None, false, capture)?;
        // Two review graphs cannot claim the same physical part.
        for local in self
            .package
            .get_part_rels(owner)
            .iter()
            .flat_map(|rels| &rels.items)
        {
            if !matches!(
                local.rel_type.as_str(),
                oxml_opc::relationship::rel_types::COMMENTS
                    | COMMENTS_EXTENDED_REL_TYPE
                    | "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds"
                    | "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible"
            ) {
                continue;
            }
            if !crate::document::relationship_is_internal(local) {
                return Err(Error::Other(
                    "glossary comment companion is external".into(),
                ));
            }
            let target = OpcPackage::resolve_rel_target(owner, &local.target);
            if self
                .package
                .get_part_rels(&self.doc_part_name)
                .iter()
                .flat_map(|rels| &rels.items)
                .any(|main| {
                    crate::document::relationship_is_internal(main)
                        && crate::document::part_name_identity(&OpcPackage::resolve_rel_target(
                            &self.doc_part_name,
                            &main.target,
                        )) == crate::document::part_name_identity(&target)
                })
            {
                return Err(Error::Other(
                    "glossary and main comment owners share a dependency target".into(),
                ));
            }
        }
        // Shared unannotated notes are harmless. A marked physical source,
        // however, cannot belong to both independent review graphs.
        let main_sources = self.word_story_part_names();
        for local in self
            .package
            .get_part_rels(owner)
            .iter()
            .flat_map(|rels| &rels.items)
        {
            if !crate::document::relationship_is_internal(local)
                || !matches!(
                    local.rel_type.as_str(),
                    oxml_opc::relationship::rel_types::FOOTNOTES
                        | oxml_opc::relationship::rel_types::ENDNOTES
                )
            {
                continue;
            }
            let target = OpcPackage::resolve_rel_target(owner, &local.target);
            let identity = crate::document::part_name_identity(&target);
            if main_sources.iter().any(|part| {
                crate::document::part_name_identity(part) == identity
                    && crate::document::part_name_identity(part)
                        != crate::document::part_name_identity(owner)
            }) && let Some(xml) = self.package.get_part(&target)
                && !comment_source_markers(xml)?.is_empty()
            {
                return Err(Error::Other(
                    "glossary and main review owners share a marked physical source".into(),
                ));
            }
        }
        Ok(Some(owner.to_owned()))
    }

    /// Omit only qualified marker spans, retaining mixed runs and opaque siblings.
    pub(crate) fn omit_comment_markers(xml: &[u8]) -> Result<Vec<u8>> {
        let edits = Self::omit_comment_marker_edits(xml)?;
        let mut result = xml.to_vec();
        for (start, end, _) in edits {
            result.drain(start..end);
        }
        Ok(result)
    }

    pub(crate) fn omit_comment_marker_edits(xml: &[u8]) -> Result<Vec<(usize, usize, Vec<u8>)>> {
        let markers = comment_source_markers(xml)?;
        let mut edits = Vec::new();
        for marker in markers.into_iter().rev() {
            let mut reader = quick_xml::Reader::from_reader(&xml[marker.span.clone()]);
            if matches!(
                reader
                    .read_event()
                    .map_err(|error| Error::Other(error.to_string()))?,
                Event::Start(_)
            ) && !matches!(
                reader
                    .read_event()
                    .map_err(|error| Error::Other(error.to_string()))?,
                Event::End(_)
            ) {
                return Err(Error::Other(format!(
                    "cannot omit comment {} with opaque marker content",
                    marker.id
                )));
            }
            edits.push((marker.span.start, marker.span.end, Vec::new()));
        }
        Ok(edits)
    }

    fn comment_relationship_part_at(
        &self,
        owner: &str,
        relationship_type: &str,
    ) -> Result<Option<String>> {
        self.comment_relationship_target_at(owner, relationship_type, None)
    }

    fn comment_relationship_target_at(
        &self,
        owner: &str,
        relationship_type: &str,
        pending_part: Option<&str>,
    ) -> Result<Option<String>> {
        let mut target = None;
        for relationship in self
            .package
            .get_part_rels(owner)
            .iter()
            .flat_map(|rels| &rels.items)
            .filter(|relationship| {
                #[cfg(debug_assertions)]
                note_template_comment_work(TemplateCommentWork {
                    comment_owner_edges: 1,
                    ..Default::default()
                });
                oxml_opc::relationship::rel_types::is_same_relationship_type(
                    &relationship.rel_type,
                    relationship_type,
                )
            })
        {
            if !crate::document::relationship_is_internal(relationship) || target.is_some() {
                return Err(Error::Other(
                    "comment part ownership is external or ambiguous".into(),
                ));
            }
            let part = OpcPackage::resolve_rel_target(owner, &relationship.target);
            #[cfg(debug_assertions)]
            crate::document::note_template_comment_strings(&[&part]);
            if self.package.get_part(&part).is_none()
                && (pending_part != Some(part.as_str())
                    || self
                        .identifiers
                        .relationship_is_preserved(owner, &relationship.id))
            {
                return Err(Error::Other(format!(
                    "comment relationship targets missing part {part}"
                )));
            }
            target = Some(part);
        }
        Ok(target)
    }

    pub(crate) fn comment_source_inventory_at(
        &self,
        owner: &str,
    ) -> Result<BTreeMap<String, Vec<CommentSourceMarker>>> {
        self.comment_source_inventory_at_in(owner, None)
    }

    fn comment_source_inventory_at_in(
        &self,
        owner: &str,
        capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>,
    ) -> Result<BTreeMap<String, Vec<CommentSourceMarker>>> {
        self.read_comment_source_parts(self.comment_source_parts_at_in(owner, capture)?)
    }

    fn comment_source_parts_at_in(
        &self,
        owner: &str,
        capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>,
    ) -> Result<Vec<String>> {
        if self.package.get_part(&self.doc_part_name).is_none() {
            return Err(Error::Other("main comment source part is missing".into()));
        }
        let local = if owner == self.doc_part_name {
            self.glossary_comment_owner_in(capture)?
        } else {
            None
        };
        let parts = if owner == self.doc_part_name {
            self.word_story_part_names()
                .into_iter()
                .filter(|part| local.as_deref() != Some(part.as_str()))
                .collect::<Vec<_>>()
        } else {
            let mut parts = vec![owner.to_owned()];
            for relationship in self
                .package
                .get_part_rels(owner)
                .iter()
                .flat_map(|rels| &rels.items)
            {
                if crate::document::relationship_is_internal(relationship)
                    && matches!(
                        relationship.rel_type.as_str(),
                        oxml_opc::relationship::rel_types::COMMENTS
                            | oxml_opc::relationship::rel_types::FOOTNOTES
                            | oxml_opc::relationship::rel_types::ENDNOTES
                    )
                {
                    parts.push(OpcPackage::resolve_rel_target(owner, &relationship.target));
                }
            }
            parts
        };
        Ok(parts)
    }

    fn read_comment_source_parts(
        &self,
        parts: Vec<String>,
    ) -> Result<BTreeMap<String, Vec<CommentSourceMarker>>> {
        let mut markers = BTreeMap::new();
        for part in parts {
            // Dangling story relationships contain no source to inventory.
            // Package validation diagnoses them independently of comment ownership.
            if let Some(xml) = self.package.get_part(&part) {
                markers.insert(part, comment_source_markers(xml)?);
            }
        }
        Ok(markers)
    }

    /// Inventory physical qualified identity claims without validating unrelated
    /// companion linkage, duplicates or thread topology.
    fn comment_identity_index_at(&self, owner: &str) -> Result<CommentIdentityIndex> {
        let Some(part) =
            self.comment_relationship_part_at(owner, oxml_opc::relationship::rel_types::COMMENTS)?
        else {
            return Ok(CommentIdentityIndex::default());
        };
        let xml = self.package.get_part(&part).expect("checked part");
        comment_part_entries(xml, rdocx_oxml::namespace::W_NS, b"comments", b"comment")?;
        let mut index = CommentIdentityIndex::default();
        let mut reader = NsReader::from_reader(xml);
        let mut buffer = Vec::new();
        let mut depth = 0usize;
        let mut current = None;
        let mut last_paragraph = None;
        let result = (|| {
            loop {
                let event = reader
                    .read_event_into(&mut buffer)
                    .map_err(|error| Error::Other(error.to_string()))?;
                match event {
                    Event::Start(ref element) | Event::Empty(ref element) => {
                        let (namespace, local) = reader.resolver().resolve_element(element.name());
                        let word = matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == rdocx_oxml::namespace::W_NS.as_bytes());
                        let empty = matches!(event, Event::Empty(_));
                        if depth == 1 && word && local.as_ref() == b"comment" {
                            let id = word_marker_attribute(&reader, element, b"id")?
                                .and_then(|value| value.parse::<i32>().ok())
                                .ok_or_else(|| {
                                    Error::Other("comment definition has invalid id".into())
                                })?;
                            index.ids.push(id);
                            current = Some(id);
                            last_paragraph = None;
                            if empty {
                                current = None;
                            }
                        }
                        if let Some(id) = current
                            && word
                            && local.as_ref() == b"p"
                        {
                            let mut key = None;
                            for attribute in element.attributes() {
                                let attribute =
                                    attribute.map_err(|error| Error::Other(error.to_string()))?;
                                let (namespace, local) =
                                    reader.resolver().resolve_attribute(attribute.key);
                                if matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == b"http://schemas.microsoft.com/office/word/2010/wordml")
                                    && local.as_ref() == b"paraId"
                                {
                                    if key.is_some() {
                                        return Err(Error::Other(
                                            "comment paragraph identity is ambiguous".into(),
                                        ));
                                    }
                                    key = Some(
                                        attribute
                                            .decoded_and_normalized_value(
                                                XmlVersion::Implicit1_0,
                                                reader.decoder(),
                                            )
                                            .map_err(|error| Error::Other(error.to_string()))?
                                            .to_ascii_uppercase(),
                                    );
                                }
                            }
                            if let Some(key) = &key {
                                #[cfg(debug_assertions)]
                                note_template_comment_work(TemplateCommentWork {
                                    copied_string_bytes: key.len().checked_mul(2).unwrap_or(0),
                                    invalid: key.len().checked_mul(2).is_none(),
                                    ..Default::default()
                                });
                                index.paragraphs.entry(key.clone()).or_default().push(id);
                            }
                            if depth == 2 {
                                last_paragraph = key;
                            }
                        }
                        if !empty {
                            depth = depth
                                .checked_add(1)
                                .ok_or_else(|| Error::Other("comment XML depth overflow".into()))?;
                        }
                    }
                    Event::End(_) => {
                        depth = depth
                            .checked_sub(1)
                            .ok_or_else(|| Error::Other("comment XML is unbalanced".into()))?;
                        if depth == 1
                            && let Some(id) = current.take()
                            && let Some(key) = last_paragraph.take()
                        {
                            index.terminals.entry(key).or_default().push(id);
                        }
                    }
                    Event::Eof => break,
                    _ => {}
                }
                buffer.clear();
            }
            Ok(())
        })();
        #[cfg(debug_assertions)]
        {
            let capacity = index
                .paragraphs
                .values()
                .chain(index.terminals.values())
                .try_fold(index.ids.capacity(), |count, rows| {
                    count.checked_add(rows.capacity())
                })
                .and_then(|count| count.checked_mul(std::mem::size_of::<i32>()))
                .and_then(|bytes| bytes.checked_add(buffer.capacity()));
            note_template_comment_work(TemplateCommentWork {
                identity_bytes: crate::document::story_xml_source_displacement(xml)
                    + reader.buffer_position() as usize,
                identity_records: index.ids.len(),
                map_entries: index
                    .paragraphs
                    .len()
                    .checked_add(index.terminals.len())
                    .unwrap_or(0),
                vec_capacity_bytes: capacity.unwrap_or(0),
                invalid: capacity.is_none(),
                ..Default::default()
            });
        }
        result?;
        Ok(index)
    }

    /// Keep the actual declaring root and exact selected raw definitions for
    /// the existing typed parser. This is a read projection, never publication
    /// or an origin capability.
    fn comment_definition_projection(xml: &[u8], selected: &HashSet<i32>) -> Result<Vec<u8>> {
        let entries =
            comment_part_entries(xml, rdocx_oxml::namespace::W_NS, b"comments", b"comment")?;
        let displacement = crate::document::story_xml_source_displacement(xml);
        let mut reader = NsReader::from_reader(xml);
        let mut buffer = Vec::new();
        let mut depth = 0usize;
        let mut opening = None;
        let mut closing = None;
        loop {
            let start = displacement + reader.buffer_position() as usize;
            match reader
                .read_event_into(&mut buffer)
                .map_err(|error| Error::Other(error.to_string()))?
            {
                Event::Start(_) => {
                    if depth == 0 {
                        opening = Some(displacement + reader.buffer_position() as usize);
                    }
                    depth += 1;
                }
                Event::Empty(_) if depth == 0 => return Ok(xml.to_vec()),
                Event::End(_) => {
                    depth = depth
                        .checked_sub(1)
                        .ok_or_else(|| Error::Other("comment XML is unbalanced".into()))?;
                    if depth == 0 {
                        closing = Some(start);
                    }
                }
                Event::Eof => break,
                _ => {}
            }
            buffer.clear();
        }
        let opening =
            opening.ok_or_else(|| Error::Other("comment XML has no complete root".into()))?;
        let closing =
            closing.ok_or_else(|| Error::Other("comment XML has no complete root".into()))?;
        let mut length = opening
            .checked_add(xml.len() - closing)
            .ok_or_else(|| Error::Other("comment projection size overflow".into()))?;
        let selected_entries = entries
            .iter()
            .filter(|entry| {
                entry
                    .attributes
                    .get("id")
                    .and_then(|id| id.parse::<i32>().ok())
                    .is_some_and(|id| selected.contains(&id))
            })
            .collect::<Vec<_>>();
        for entry in &selected_entries {
            length = length
                .checked_add(entry.span.len())
                .ok_or_else(|| Error::Other("comment projection size overflow".into()))?;
        }
        let mut projected = Vec::new();
        projected
            .try_reserve_exact(length)
            .map_err(|_| Error::Other("comment projection allocation failed".into()))?;
        projected.extend_from_slice(&xml[..opening]);
        for entry in selected_entries {
            projected.extend_from_slice(&xml[entry.span.clone()]);
        }
        projected.extend_from_slice(&xml[closing..]);
        #[cfg(debug_assertions)]
        note_template_comment_work(TemplateCommentWork {
            copied_xml_bytes: projected.len(),
            vec_capacity_bytes: projected
                .capacity()
                .checked_add(buffer.capacity())
                .unwrap_or(0),
            invalid: projected
                .capacity()
                .checked_add(buffer.capacity())
                .is_none(),
            ..Default::default()
        });
        Ok(projected)
    }

    /// One physical edge census for closure discovery. Unrelated logical
    /// errors are left to their owning selected graph rather than validated here.
    fn comment_thread_edges_at(
        &self,
        owner: &str,
        identities: &CommentIdentityIndex,
    ) -> Result<Vec<(i32, i32)>> {
        let Some(part) = self.comment_relationship_part_at(owner, COMMENTS_EXTENDED_REL_TYPE)?
        else {
            return Ok(Vec::new());
        };
        let xml = self.package.get_part(&part).expect("checked part");
        let mut edges = Vec::new();
        for entry in comment_part_entries(
            xml,
            rdocx_oxml::comments_extended::W15_NS,
            b"commentsEx",
            b"commentEx",
        )? {
            let children = entry
                .attributes
                .get("paraId")
                .and_then(|key| identities.terminals.get(&key.to_ascii_uppercase()));
            let parents = entry
                .attributes
                .get("paraIdParent")
                .and_then(|key| identities.paragraphs.get(&key.to_ascii_uppercase()));
            if let (Some(children), Some(parents)) = (children, parents) {
                for &child in children {
                    for &parent in parents {
                        #[cfg(debug_assertions)]
                        let old_capacity = edges.capacity();
                        edges.push((child, parent));
                        #[cfg(debug_assertions)]
                        {
                            let bytes =
                                edges
                                    .capacity()
                                    .checked_sub(old_capacity)
                                    .and_then(|count| {
                                        count.checked_mul(std::mem::size_of::<(i32, i32)>())
                                    });
                            note_template_comment_work(TemplateCommentWork {
                                parent_edges: 1,
                                vec_capacity_bytes: bytes.unwrap_or(0),
                                invalid: bytes.is_none(),
                                ..Default::default()
                            });
                        }
                    }
                }
            }
        }
        Ok(edges)
    }

    fn comment_definition_entries_at(
        &self,
        owner: &str,
        selected: Option<&HashSet<i32>>,
    ) -> Result<Option<(String, Vec<CommentPartEntry>)>> {
        let Some(part) =
            self.comment_relationship_part_at(owner, oxml_opc::relationship::rel_types::COMMENTS)?
        else {
            if owner == self.doc_part_name && self.comments_part_name.is_some() {
                return Err(Error::Other(
                    "owned comment definition relationship is missing".into(),
                ));
            }
            return Ok(None);
        };
        let mut entries = comment_part_entries(
            self.package.get_part(&part).expect("checked part"),
            rdocx_oxml::namespace::W_NS,
            b"comments",
            b"comment",
        )?;
        let mut ids = HashSet::new();
        if let Some(selected) = selected {
            if selected.is_empty() {
                entries.clear();
                return Ok(Some((part, entries)));
            }
            // Invalid physical IDs cannot be asserted unrelated. Logical duplicate
            // checks apply only after selecting the actual requested definitions.
            for entry in &entries {
                if entry
                    .attributes
                    .get("id")
                    .and_then(|id| id.parse::<i32>().ok())
                    .is_none()
                {
                    return Err(Error::Other("comment definition has invalid id".into()));
                }
            }
            entries.retain(|entry| {
                selected.contains(&entry.attributes["id"].parse::<i32>().expect("checked id"))
            });
        }
        for entry in &entries {
            let id = entry
                .attributes
                .get("id")
                .and_then(|id| id.parse::<i32>().ok())
                .ok_or_else(|| Error::Other("comment definition has invalid id".into()))?;
            if !ids.insert(id) {
                return Err(Error::Other(format!(
                    "comment {id} has duplicate definitions"
                )));
            }
        }
        Ok(Some((part, entries)))
    }

    /// Maintain the actual final paragraph identity of a changed comment.
    /// Unchanged legacy absence and imported durable-ID bytes are preserved.
    pub(crate) fn reconcile_comment_paragraph_publication(
        &mut self,
        next: &mut CT_Comments,
        capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>,
    ) -> Result<bool> {
        let Some(old) = self.comments.as_deref() else {
            return Ok(false);
        };
        let old_by_id = old
            .comments
            .iter()
            .map(|comment| (comment.id, comment))
            .collect::<BTreeMap<_, _>>();
        let needs_publication = next.comments.iter().any(|comment| {
            old_by_id.get(&comment.id).is_some_and(|old| {
                (comment.paragraphs.len() > old.paragraphs.len() && last_para_id(comment).is_none())
                    || (last_para_id(old).is_some() && last_para_id(old) != last_para_id(comment))
            })
        });
        if !needs_publication {
            return Ok(false);
        }
        self.comment_owned_graph_at(&self.doc_part_name, Some(old), None, None, false, capture)?;
        let next_ids = next
            .comments
            .iter()
            .map(|comment| comment.id)
            .collect::<HashSet<_>>();
        if next_ids.len() != next.comments.len() || next_ids != old_by_id.keys().copied().collect()
        {
            return Err(Error::Other(
                "comment paragraph publication changes definition ownership".into(),
            ));
        }
        let mut occupied = occupied_para_ids(Some(old), self.comments_extended.as_deref());
        occupied.extend(
            next.comments
                .iter()
                .flat_map(para_ids)
                .filter_map(parse_para_id),
        );
        let mut rebind = BTreeMap::new();
        for comment in &mut next.comments {
            let previous = old_by_id[&comment.id];
            let appended = comment.paragraphs.len() > previous.paragraphs.len();
            let changed_terminal =
                last_para_id(previous).is_some() && last_para_id(previous) != last_para_id(comment);
            if !(appended && last_para_id(comment).is_none()) && !changed_terminal {
                continue;
            }
            if let Some(author) = previous.author.as_deref() {
                self.comment_person_for_author(author)?;
            }
            if comment.paragraphs.is_empty() {
                return Err(Error::Other(
                    "comment companion needs an actual final paragraph".into(),
                ));
            }
            if last_para_id(comment).is_none() && appended {
                comment.paragraph_ids.resize(comment.paragraphs.len(), None);
                let last = comment.paragraphs.len() - 1;
                comment.paragraph_ids[last] = Some(allocate_para_id_from_occupied(&mut occupied)?);
            }
            if let Some(old_id) = last_para_id(previous) {
                let new_id = last_para_id(comment).ok_or_else(|| {
                    Error::Other(
                        "comment publication lost its existing final paragraph identity".into(),
                    )
                })?;
                if !old_id.eq_ignore_ascii_case(new_id) {
                    rebind.insert(old_id.to_ascii_uppercase(), new_id.to_owned());
                }
            }
        }
        let mut updates = BTreeMap::new();
        let mut next_extended = None;
        for (relationship, namespace, root, item, keys) in [
            (
                COMMENTS_EXTENDED_REL_TYPE,
                rdocx_oxml::comments_extended::W15_NS,
                b"commentsEx".as_slice(),
                b"commentEx".as_slice(),
                &["paraId", "paraIdParent"][..],
            ),
            (
                COMMENT_IDS.relationship,
                COMMENT_IDS.namespace,
                COMMENT_IDS.root.as_bytes(),
                COMMENT_IDS.item.as_bytes(),
                &["paraId"][..],
            ),
        ] {
            let Some(part) =
                self.comment_relationship_part_at(&self.doc_part_name, relationship)?
            else {
                continue;
            };
            let source = self
                .package
                .get_part(&part)
                .expect("checked companion source");
            let mut updated = source.to_vec();
            for entry in comment_part_entries(source, namespace, root, item)?
                .into_iter()
                .rev()
            {
                let replacements = keys
                    .iter()
                    .filter_map(|key| {
                        let old = entry.attributes.get(*key)?;
                        let new = rebind.get(&old.to_ascii_uppercase())?;
                        Some(((*key).to_owned(), new.clone()))
                    })
                    .collect::<BTreeMap<_, _>>();
                if replacements.is_empty() {
                    continue;
                }
                let scope = crate::document::story_namespace_scope_at(source, entry.span.start)?;
                let row = &source[entry.span.clone()];
                let closed =
                    crate::document::close_content_fragment_namespaces_in(row, &scope, capture)?;
                // Namespace closure inserts bindings after the original opening
                // attributes. Transfer only the proven value edits back to the
                // original part, leaving the row envelope and nested XML intact.
                let edits = fragment_modern_comment_row_edits(&closed, namespace, &replacements)?;
                if edits.len() != replacements.len() {
                    return Err(Error::Other(
                        "comment paragraph rebind has unproved attributes".into(),
                    ));
                }
                for (start, end, value) in edits.into_iter().rev() {
                    if row.get(..end) != closed.get(..end) {
                        return Err(Error::Other(
                            "comment paragraph rebind has unproved source offsets".into(),
                        ));
                    }
                    updated.splice(entry.span.start + start..entry.span.start + end, value);
                }
            }
            if updated != source {
                require_exclusive_comment_companion(self, &part)?;
                if relationship == COMMENTS_EXTENDED_REL_TYPE {
                    next_extended = Some(CT_CommentsEx::from_xml(&updated)?);
                }
                updates.insert(part, updated);
            }
        }
        self.comment_owned_graph_at(
            &self.doc_part_name,
            Some(next),
            Some(&updates),
            None,
            false,
            capture,
        )?;
        for (part, xml) in updates {
            self.package.set_part(&part, xml);
        }
        if let Some(extended) = next_extended {
            self.comments_extended = Some(Arc::new(extended));
        }
        Ok(true)
    }

    fn comment_owned_graph_at(
        &self,
        owner: &str,
        parsed: Option<&CT_Comments>,
        companion_overrides: Option<&BTreeMap<String, Vec<u8>>>,
        selected: Option<&HashSet<i32>>,
        require_proven_unselected: bool,
        capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>,
    ) -> Result<CommentOwnership> {
        if selected.is_some_and(HashSet::is_empty) {
            return Ok(CommentOwnership {
                markers: BTreeMap::new(),
                parents: BTreeMap::new(),
                entries: BTreeMap::new(),
            });
        }
        #[cfg(debug_assertions)]
        note_template_comment_work(TemplateCommentWork {
            graph_reads: 1,
            ..Default::default()
        });
        let mut ownership = CommentOwnership {
            markers: if selected.is_some() {
                BTreeMap::new()
            } else {
                self.comment_source_inventory_at_in(owner, capture)?
            },
            parents: BTreeMap::new(),
            entries: BTreeMap::new(),
        };
        let result = (|| {
            let source_definitions = self.comment_definition_entries_at(owner, selected)?;
            let identities = selected
                .map(|_| self.comment_identity_index_at(owner))
                .transpose()?;
            let owned;
            let comments = if let Some(parsed) = parsed {
                parsed
            } else {
                owned = if let Some((part, _)) = &source_definitions {
                    let xml = self.package.get_part(part).expect("checked part");
                    if let Some(selected) = selected {
                        let projected = Self::comment_definition_projection(xml, selected)?;
                        match capture {
                            Some(capture) => {
                                CT_Comments::from_xml_with_body_work(&projected, capture)?
                            }
                            None => CT_Comments::from_xml(&projected)?,
                        }
                    } else {
                        match capture {
                            Some(capture) => CT_Comments::from_xml_with_body_work(xml, capture)?,
                            None => CT_Comments::from_xml(xml)?,
                        }
                    }
                } else {
                    CT_Comments::new()
                };
                &owned
            };
            let mut by_para = BTreeMap::new();
            let mut by_parent_para = BTreeMap::new();
            let mut definitions = Vec::new();
            for entry in source_definitions
                .as_ref()
                .into_iter()
                .flat_map(|(_, entries)| entries)
            {
                let id = entry
                    .attributes
                    .get("id")
                    .and_then(|id| id.parse::<i32>().ok())
                    .ok_or_else(|| Error::Other("comment definition has invalid id".into()))?;
                if ownership.parents.insert(id, None).is_some() {
                    return Err(Error::Other(format!(
                        "comment {id} has duplicate definitions"
                    )));
                }
                #[cfg(debug_assertions)]
                let old_capacity = definitions.capacity();
                definitions.push((id, entry.span.clone()));
                #[cfg(debug_assertions)]
                {
                    let bytes =
                        definitions
                            .capacity()
                            .checked_sub(old_capacity)
                            .and_then(|count| {
                                count.checked_mul(std::mem::size_of::<(i32, Range<usize>)>())
                            });
                    note_template_comment_work(TemplateCommentWork {
                        copied_range_records: 1,
                        vec_capacity_bytes: bytes.unwrap_or(0),
                        invalid: bytes.is_none(),
                        ..Default::default()
                    });
                }
            }
            if comments
                .comments
                .iter()
                .filter(|comment| selected.is_none_or(|ids| ids.contains(&comment.id)))
                .count()
                != definitions.len()
            {
                return Err(Error::Other(
                    "comment definitions cannot be qualified without losing opaque ownership"
                        .into(),
                ));
            }
            for comment in comments
                .comments
                .iter()
                .filter(|comment| selected.is_none_or(|ids| ids.contains(&comment.id)))
            {
                if let Some(identities) = &identities {
                    for para in para_ids(comment) {
                        if parse_para_id(para).is_none() {
                            return Err(Error::Other(format!(
                                "comment {} has invalid paragraph identity",
                                comment.id
                            )));
                        }
                        if identities
                            .paragraphs
                            .get(&para.to_ascii_uppercase())
                            .is_none_or(|owners| owners.as_slice() != [comment.id])
                        {
                            return Err(Error::Other(
                                "comment paragraph identity is ambiguous".into(),
                            ));
                        }
                    }
                }
                for para in para_ids(comment) {
                    if by_parent_para
                        .insert(para.to_ascii_uppercase(), comment.id)
                        .is_some()
                    {
                        return Err(Error::Other(
                            "comment paragraph identity is ambiguous".into(),
                        ));
                    }
                }
                if !ownership.parents.contains_key(&comment.id) {
                    return Err(Error::Other(
                        "comment model differs from qualified source definitions".into(),
                    ));
                }
                if let Some(para) = last_para_id(comment)
                    && by_para
                        .insert(para.to_ascii_uppercase(), comment.id)
                        .is_some()
                {
                    return Err(Error::Other(
                        "comment last-paragraph identity is ambiguous".into(),
                    ));
                }
            }
            if let Some((part, _)) = source_definitions {
                ownership.entries.insert(part, definitions);
            }
            const IDS_REL: &str =
                "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds";
            const EXTENSIBLE_REL: &str =
                "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible";
            const IDS_NS: &str = "http://schemas.microsoft.com/office/word/2016/wordml/cid";
            const CEX_NS: &str = "http://schemas.microsoft.com/office/word/2018/wordml/cex";
            let mut by_durable = BTreeMap::new();
            let mut unselected_durable =
                (require_proven_unselected && selected.is_some()).then(HashSet::<String>::new);
            for (relationship, namespace, root, item, key) in [
                (
                    COMMENTS_EXTENDED_REL_TYPE,
                    rdocx_oxml::comments_extended::W15_NS,
                    b"commentsEx".as_slice(),
                    b"commentEx".as_slice(),
                    "paraId",
                ),
                (
                    IDS_REL,
                    IDS_NS,
                    b"commentsIds".as_slice(),
                    b"commentId".as_slice(),
                    "paraId",
                ),
                (
                    EXTENSIBLE_REL,
                    CEX_NS,
                    b"commentsExtensible".as_slice(),
                    b"commentExtensible".as_slice(),
                    "durableId",
                ),
            ] {
                let Some(part) = self.comment_relationship_part_at(owner, relationship)? else {
                    continue;
                };
                let xml = companion_overrides
                    .and_then(|parts| parts.get(&part))
                    .map(Vec::as_slice)
                    .unwrap_or_else(|| self.package.get_part(&part).expect("checked part"));
                let mut mapped = Vec::new();
                let mut seen = HashSet::new();
                let entries = comment_part_entries(xml, namespace, root, item)?;
                if selected.is_some() {
                    let selected_keys = if key == "paraId" {
                        &by_para
                    } else {
                        &by_durable
                    };
                    let mut physical_keys = HashMap::<String, usize>::new();
                    for entry in &entries {
                        let value = entry
                            .attributes
                            .get(key)
                            .ok_or_else(|| Error::Other(format!("comment companion has no {key}")))?
                            .to_ascii_uppercase();
                        *physical_keys.entry(value).or_default() += 1;
                    }
                    if selected_keys
                        .keys()
                        .any(|value| physical_keys.get(value).is_some_and(|count| *count != 1))
                    {
                        return Err(Error::Other(format!(
                            "comment companion {key} is ambiguous"
                        )));
                    }
                    if relationship == IDS_REL {
                        // Count and classify each physical claim once. No duplicate
                        // group is rescanned for every selected row.
                        let mut claims = HashMap::<String, (usize, bool)>::new();
                        for entry in &entries {
                            if let Some(durable) = entry.attributes.get("durableId") {
                                let para = entry
                                    .attributes
                                    .get("paraId")
                                    .map(|value| value.to_ascii_uppercase());
                                #[cfg(debug_assertions)]
                                if let Some(para) = &para {
                                    note_template_comment_work(TemplateCommentWork {
                                        copied_string_bytes: para.len(),
                                        vec_capacity_bytes: para.capacity(),
                                        lookups: 1,
                                        ..Default::default()
                                    });
                                }
                                let id = para
                                    .as_ref()
                                    .and_then(|para| identities.as_ref()?.terminals.get(para))
                                    .and_then(|ids| (ids.len() == 1).then_some(ids[0]));
                                let selected_owner = id.is_some_and(|id| {
                                    #[cfg(debug_assertions)]
                                    note_template_comment_work(TemplateCommentWork {
                                        lookups: 1,
                                        ..Default::default()
                                    });
                                    selected.is_some_and(|ids| ids.contains(&id))
                                });
                                let durable = durable.to_ascii_uppercase();
                                #[cfg(debug_assertions)]
                                note_template_comment_work(TemplateCommentWork {
                                    copied_string_bytes: durable.len(),
                                    vec_capacity_bytes: durable.capacity(),
                                    identity_records: 1,
                                    lookups: 1,
                                    ..Default::default()
                                });
                                match claims.entry(durable) {
                                    std::collections::hash_map::Entry::Occupied(mut entry) => {
                                        let group = entry.get_mut();
                                        // This count cannot exceed the parsed entries Vec length.
                                        group.0 += 1;
                                        group.1 &= selected_owner;
                                    }
                                    std::collections::hash_map::Entry::Vacant(entry) => {
                                        entry.insert((1, selected_owner));
                                        #[cfg(debug_assertions)]
                                        note_template_comment_work(TemplateCommentWork {
                                            map_entries: 1,
                                            ..Default::default()
                                        });
                                    }
                                }
                            }
                        }
                        for entry in &entries {
                            let para = entry
                                .attributes
                                .get("paraId")
                                .map(|value| value.to_ascii_uppercase());
                            if para.as_ref().is_some_and(|para| by_para.contains_key(para))
                                && let Some(durable) = entry.attributes.get("durableId")
                            {
                                let normalized = durable.to_ascii_uppercase();
                                #[cfg(debug_assertions)]
                                note_template_comment_work(TemplateCommentWork {
                                    copied_string_bytes: normalized.len(),
                                    vec_capacity_bytes: normalized.capacity(),
                                    lookups: 1,
                                    ..Default::default()
                                });
                                let &(count, all_selected) = &claims[&normalized];
                                if count != 1 && !(count > 1 && all_selected) {
                                    return Err(Error::Other(
                                        "comment has invalid or duplicate durable identity".into(),
                                    ));
                                }
                                // Fully owned selected groups retain the original
                                // source-ordered lexical/duplicate validation below.
                            }
                        }
                    }
                }
                for entry in entries {
                    let value = entry
                        .attributes
                        .get(key)
                        .ok_or_else(|| Error::Other(format!("comment companion has no {key}")))?
                        .to_ascii_uppercase();
                    if selected.is_some()
                        && if key == "paraId" {
                            !by_para.contains_key(&value)
                        } else {
                            !by_durable.contains_key(&value)
                        }
                    {
                        let paragraph_owners = if key == "paraId" {
                            #[cfg(debug_assertions)]
                            note_template_comment_work(TemplateCommentWork {
                                lookups: 1,
                                ..Default::default()
                            });
                            identities
                                .as_ref()
                                .and_then(|index| index.paragraphs.get(&value))
                        } else {
                            None
                        };
                        if paragraph_owners.is_some_and(|owners| {
                            owners.iter().any(|id| {
                                #[cfg(debug_assertions)]
                                note_template_comment_work(TemplateCommentWork {
                                    identity_records: 1,
                                    lookups: 1,
                                    ..Default::default()
                                });
                                selected.is_some_and(|ids| ids.contains(id))
                            })
                        }) {
                            return Err(Error::Other(format!(
                                "comment companion paraId {value} has unprovable linkage"
                            )));
                        }
                        if require_proven_unselected {
                            let unrelated = if key == "paraId" {
                                // The preceding actual scan already excluded every
                                // selected owner. Reuse its same physical evidence.
                                let known =
                                    paragraph_owners.is_some_and(|owners| !owners.is_empty());
                                if known
                                    && relationship == IDS_REL
                                    && let (Some(keys), Some(durable)) = (
                                        unselected_durable.as_mut(),
                                        entry.attributes.get("durableId"),
                                    )
                                {
                                    let durable = durable.to_ascii_uppercase();
                                    #[cfg(debug_assertions)]
                                    let (capacity, bytes, string_capacity) =
                                        (keys.capacity(), durable.len(), durable.capacity());
                                    keys.insert(durable);
                                    #[cfg(debug_assertions)]
                                    {
                                        let growth = keys.capacity().checked_sub(capacity);
                                        note_template_comment_work(TemplateCommentWork {
                                            copied_string_bytes: bytes,
                                            vec_capacity_bytes: string_capacity,
                                            set_capacity_entries: growth.unwrap_or(0),
                                            lookups: 1,
                                            invalid: growth.is_none(),
                                            ..Default::default()
                                        });
                                    }
                                }
                                known
                            } else {
                                #[cfg(debug_assertions)]
                                note_template_comment_work(TemplateCommentWork {
                                    lookups: 1,
                                    ..Default::default()
                                });
                                unselected_durable
                                    .as_ref()
                                    .is_some_and(|keys| keys.contains(&value))
                            };
                            if !unrelated {
                                return Err(Error::Other(format!(
                                    "comment companion {key} {value} has unprovable linkage"
                                )));
                            }
                        }
                        continue;
                    }
                    if !seen.insert(value.clone()) {
                        return Err(Error::Other(format!(
                            "comment companion {key} {value} is ambiguous"
                        )));
                    }
                    let id = if key == "paraId" {
                        by_para.get(&value)
                    } else {
                        by_durable.get(&value)
                    }
                    .copied()
                    .ok_or_else(|| {
                        Error::Other(format!(
                            "comment companion {key} {value} has unprovable linkage"
                        ))
                    })?;
                    if relationship == COMMENTS_EXTENDED_REL_TYPE
                        && let Some(parent) = entry.attributes.get("paraIdParent")
                    {
                        if let Some(identities) = &identities
                            && identities
                                .paragraphs
                                .get(&parent.to_ascii_uppercase())
                                .is_none_or(|owners| owners.len() != 1)
                        {
                            return Err(Error::Other(
                                "comment paragraph identity is ambiguous".into(),
                            ));
                        }
                        let parent = by_parent_para
                            .get(&parent.to_ascii_uppercase())
                            .copied()
                            .ok_or_else(|| {
                                Error::Other(format!("comment {id} has unknown parent {parent}"))
                            })?;
                        ownership.parents.insert(id, Some(parent));
                    }
                    if relationship == IDS_REL {
                        let durable = entry
                            .attributes
                            .get("durableId")
                            .ok_or_else(|| {
                                Error::Other(format!("comment {id} has no durable identity"))
                            })?
                            .to_ascii_uppercase();
                        if durable.len() != 8
                            || u32::from_str_radix(&durable, 16).is_err()
                            || by_durable.insert(durable, id).is_some()
                        {
                            return Err(Error::Other(format!(
                                "comment {id} has invalid or duplicate durable identity"
                            )));
                        }
                    }
                    #[cfg(debug_assertions)]
                    let old_capacity = mapped.capacity();
                    mapped.push((id, entry.span));
                    #[cfg(debug_assertions)]
                    {
                        let bytes = mapped
                            .capacity()
                            .checked_sub(old_capacity)
                            .and_then(|count| {
                                count.checked_mul(std::mem::size_of::<(i32, Range<usize>)>())
                            });
                        note_template_comment_work(TemplateCommentWork {
                            vec_capacity_bytes: bytes.unwrap_or(0),
                            invalid: bytes.is_none(),
                            ..Default::default()
                        });
                    }
                }
                ownership.entries.insert(part, mapped);
            }
            for &id in ownership.parents.keys() {
                let mut seen = HashSet::new();
                let mut ancestor = Some(id);
                while let Some(current) = ancestor {
                    if !seen.insert(current) {
                        return Err(Error::Other(format!(
                            "comment {id} has cyclic thread ownership"
                        )));
                    }
                    ancestor = ownership.parents[&current];
                }
            }
            Ok(())
        })();
        #[cfg(debug_assertions)]
        note_template_comment_work(TemplateCommentWork {
            map_entries: ownership
                .parents
                .len()
                .checked_add(ownership.entries.len())
                .unwrap_or(0),
            invalid: ownership
                .parents
                .len()
                .checked_add(ownership.entries.len())
                .is_none(),
            ..Default::default()
        });
        result?;
        Ok(ownership)
    }

    fn comment_ownership_at(&self, owner: &str) -> Result<CommentOwnership> {
        let ownership = self.comment_owned_graph_at(owner, None, None, None, false, None)?;
        let counts = CommentOwnership::marker_counts(&ownership.markers);
        if !counts.is_empty()
            && self
                .comment_relationship_part_at(owner, oxml_opc::relationship::rel_types::COMMENTS)?
                .is_none()
        {
            return Err(Error::Other(
                "comment markers have no owned definitions part".into(),
            ));
        }
        for id in counts.keys() {
            if !ownership.parents.contains_key(id) {
                return Err(Error::Other(format!(
                    "comment {id} has markers but no definition"
                )));
            }
        }
        Ok(ownership)
    }

    /// Prove Native transport against the actual selected physical source union.
    pub(crate) fn validate_native_document_fragment_comments(
        &self,
        selected_sources: &[(crate::StoryId, Vec<u8>)],
    ) -> Result<()> {
        let selected_markers = selected_sources
            .iter()
            .map(|(_, xml)| comment_source_markers(xml))
            .collect::<Result<Vec<_>>>()?;
        let seeds = selected_markers
            .iter()
            .flatten()
            .map(|marker| marker.id)
            .collect::<HashSet<_>>();
        if seeds.is_empty() {
            return Ok(());
        }
        let ownership = self.comment_ownership_at(&self.doc_part_name)?;
        let mut selected_ids = HashSet::new();
        for id in seeds {
            if !ownership.parents.contains_key(&id) {
                return Err(Error::Other(format!(
                    "comment {id} has markers but no definition"
                )));
            }
            selected_ids.extend(ownership.descendants(id));
        }
        let counts = CommentOwnership::marker_counts(&ownership.markers);
        for id in &selected_ids {
            let parent = ownership.parents[id];
            if parent.is_some_and(|parent| !selected_ids.contains(&parent)) {
                return Err(Error::Other(
                    "document fragment comment parent is outside the selected closure".into(),
                ));
            }
            let count = counts.get(id).copied().unwrap_or_default();
            if !matches!(count, [0, 0, 0] | [0, 0, 1] | [1, 1, 0] | [1, 1, 1])
                || (parent.is_none() && count == [0, 0, 0])
            {
                return Err(Error::Other(format!(
                    "comment {id} has duplicate, unmatched or orphan source markers"
                )));
            }
            let start = ownership.markers.iter().find_map(|(part, markers)| {
                markers
                    .iter()
                    .find(|marker| marker.id == *id && marker.family == 0)
                    .map(|marker| (part, marker.span.start))
            });
            let end = ownership.markers.iter().find_map(|(part, markers)| {
                markers
                    .iter()
                    .find(|marker| marker.id == *id && marker.family == 1)
                    .map(|marker| (part, marker.span.start))
            });
            if let (Some((start_part, start)), Some((end_part, end))) = (start, end)
                && (start_part != end_part || start >= end)
            {
                return Err(Error::Other(format!(
                    "comment {id} has reversed or cross-part source markers"
                )));
            }
        }
        let definition_part = self
            .comment_relationship_part_at(
                &self.doc_part_name,
                oxml_opc::relationship::rel_types::COMMENTS,
            )?
            .ok_or_else(|| Error::Other("comment markers have no owned definitions part".into()))?;
        let definitions = ownership
            .entries
            .get(&definition_part)
            .into_iter()
            .flatten()
            .map(|(id, range)| ((range.start, range.end), *id))
            .collect::<HashMap<_, _>>();
        let mut inventories = HashMap::new();
        let mut seen_owners = HashSet::new();
        let mut projected_markers = HashSet::new();
        let mut projected_definitions = HashSet::new();
        for ((story, xml), observed) in selected_sources.iter().zip(&selected_markers) {
            if !seen_owners.insert(story.clone()) {
                return Err(Error::Other(
                    "Native comment source owner is repeated".into(),
                ));
            }
            let storage = self
                .package
                .get_part_shared(story.part_name())
                .ok_or_else(|| Error::Other("Native comment source part is missing".into()))?;
            let inventory = match inventories.entry((story.part_name().to_owned(), story.kind())) {
                std::collections::hash_map::Entry::Occupied(entry) => entry.into_mut(),
                std::collections::hash_map::Entry::Vacant(entry) => entry.insert(
                    Self::fragment_original_part_owners(story.part_name(), storage, story.kind())?,
                ),
            };
            let (_, range, scope) = inventory
                .iter()
                .find(|(actual, _, _)| actual == story)
                .ok_or_else(|| {
                    Error::Other(
                        "Native comment source owner does not match its original physical story"
                            .into(),
                    )
                })?;
            let original =
                crate::document::close_content_fragment_namespaces(&storage[range.clone()], scope)?;
            if &original != xml {
                return Err(Error::Other(
                    "Native comment source projection differs from its original physical owner"
                        .into(),
                ));
            }
            let markers = ownership
                .markers
                .get(story.part_name())
                .map(Vec::as_slice)
                .unwrap_or_default();
            let first = markers.partition_point(|marker| marker.span.start < range.start);
            let last = markers.partition_point(|marker| marker.span.start < range.end);
            let physical = &markers[first..last];
            if physical.iter().any(|marker| marker.span.end > range.end)
                || !physical
                    .iter()
                    .map(|marker| (marker.id, marker.family))
                    .eq(observed.iter().map(|marker| (marker.id, marker.family)))
            {
                return Err(Error::Other(
                    "Native comment projection changed its physical marker sequence".into(),
                ));
            }
            for marker in physical {
                if !projected_markers.insert((
                    story.part_name().to_owned(),
                    marker.span.start,
                    marker.span.end,
                )) {
                    return Err(Error::Other(
                        "Native comment physical marker is projected twice".into(),
                    ));
                }
            }
            if story.kind() == crate::StoryKind::Comment {
                if story.part_name() != definition_part {
                    return Err(Error::Other(
                        "Native selected comment has a different physical definition owner".into(),
                    ));
                }
                let id = definitions.get(&(range.start, range.end)).ok_or_else(|| {
                    Error::Other(
                        "Native selected comment has no matching qualified definition".into(),
                    )
                })?;
                if !projected_definitions.insert(*id) {
                    return Err(Error::Other(
                        "Native selected comment definition is repeated".into(),
                    ));
                }
            }
        }
        if projected_definitions != selected_ids {
            return Err(Error::Other(
                "Native comment definitions do not equal the complete selected thread closure"
                    .into(),
            ));
        }
        for (part, markers) in &ownership.markers {
            for marker in markers
                .iter()
                .filter(|marker| selected_ids.contains(&marker.id))
            {
                if !projected_markers.contains(&(part.clone(), marker.span.start, marker.span.end))
                {
                    return Err(Error::Other(
                        "Native selected comment has physical markers outside the transported owner union"
                            .into(),
                    ));
                }
            }
        }
        // Root opaque payload cannot be assigned to one selected definition.
        // Declarations and the disclosed MC directive domain remain context,
        // while other wrapper attributes are not transported onto entries.
        let opaque_root_attributes = |attributes: &[(String, String)]| {
            attributes.iter().any(|(name, _)| {
                if name == "xmlns" || name.starts_with("xmlns:") {
                    return false;
                }
                let Some((prefix, local)) = name.split_once(':') else {
                    return true;
                };
                !matches!(
                    local,
                    "Ignorable"
                        | "MustUnderstand"
                        | "ProcessContent"
                        | "PreserveAttributes"
                        | "PreserveElements"
                ) || !attributes.iter().any(|(binding, uri)| {
                    binding.strip_prefix("xmlns:") == Some(prefix)
                        && uri == "http://schemas.openxmlformats.org/markup-compatibility/2006"
                })
            })
        };
        let selected_uses_extended = self
            .comment_relationship_part_at(&self.doc_part_name, COMMENTS_EXTENDED_REL_TYPE)?
            .is_some_and(|part| {
                ownership
                    .entries
                    .get(&part)
                    .into_iter()
                    .flatten()
                    .any(|(id, _)| selected_ids.contains(id))
            });
        for (relationship, has_root_payload) in [
            (
                oxml_opc::relationship::rel_types::COMMENTS,
                self.comments.as_ref().is_some_and(|comments| {
                    !comments.extra_xml.is_empty()
                        || opaque_root_attributes(&comments.root_attributes)
                }),
            ),
            (
                COMMENTS_EXTENDED_REL_TYPE,
                selected_uses_extended
                    && self.comments_extended.as_ref().is_some_and(|extended| {
                        !extended.extra_xml.is_empty()
                            || opaque_root_attributes(&extended.root_attributes)
                    }),
            ),
        ] {
            if has_root_payload {
                return Err(Error::Other(format!(
                    "native document fragment selected comment companion is unsupported: {relationship}"
                )));
            }
        }
        Ok(())
    }

    /// Check raw comment presence and thread ownership across relationship-resolved stories.
    #[doc(hidden)]
    pub fn validate_comment_ownership(&self) -> Result<()> {
        let mut candidate = self.clone_for_staging();
        candidate.flush_to_package(None)?;
        let mut owners = vec![candidate.doc_part_name.clone()];
        owners.extend(candidate.glossary_comment_owner()?);
        for owner in owners {
            let ownership = candidate.comment_ownership_at(&owner)?;
            let counts = CommentOwnership::marker_counts(&ownership.markers);
            for (&id, parent) in &ownership.parents {
                let count = counts.get(&id).copied().unwrap_or_default();
                if count.iter().any(|count| *count > 1) || count[0] != count[1] {
                    return Err(Error::Other(format!(
                        "comment {id} has duplicate or unmatched source markers"
                    )));
                }
                if parent.is_none() && count == [0; 3] {
                    return Err(Error::Other(format!(
                        "comment {id} is an orphan root with no source range or reference"
                    )));
                }
            }
        }
        Ok(())
    }

    /// Prune orphaned or unbalanced root comments from the main story after
    /// best-effort body-level fallback comparison rebuilds changed paragraphs.
    pub(crate) fn prune_orphaned_comments_for_fallback(&mut self) {
        if self.validate_comment_ownership().is_ok() {
            return;
        }
        let owner = self.doc_part_name.clone();
        if let Ok(ownership) = self.comment_ownership_at(&owner) {
            let counts = CommentOwnership::marker_counts(&ownership.markers);
            let mut to_remove = HashSet::new();
            for (&id, parent) in &ownership.parents {
                let count = counts.get(&id).copied().unwrap_or_default();
                if (parent.is_none() && count == [0; 3])
                    || count.iter().any(|c| *c > 1)
                    || count[0] != count[1]
                    || (count[0] > 0 && count[2] == 0)
                {
                    to_remove.extend(ownership.descendants(id));
                }
            }
            if !to_remove.is_empty()
                && self
                    .remove_comment_ids_staged_at(&owner, &to_remove)
                    .is_ok()
                && self.validate_comment_ownership().is_ok()
            {
                return;
            }
        }
        const FALLBACK_COMMENT_REL_TYPES: [&str; 4] = [
            oxml_opc::relationship::rel_types::COMMENTS,
            COMMENTS_EXTENDED_REL_TYPE,
            "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
            "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible",
        ];
        let mut removed_parts = Vec::new();
        let mut removed_rel_ids = Vec::new();
        if let Some(rels) = self.package.get_part_rels_mut(&owner) {
            rels.items.retain(|r| {
                if FALLBACK_COMMENT_REL_TYPES.contains(&r.rel_type.as_str()) {
                    removed_parts.push(OpcPackage::resolve_rel_target(&owner, &r.target));
                    removed_rel_ids.push(r.id.clone());
                    false
                } else {
                    true
                }
            });
            if rels.items.is_empty() {
                self.package.remove_part_rels(&owner);
            }
        }
        Arc::make_mut(&mut self.identifiers)
            .retire_authored_story_relationships(&owner, removed_rel_ids);
        for part in removed_parts {
            self.package.remove_part(&part);
            self.package.remove_part_rels(&part);
            self.package.content_types.remove_override(&part);
            Arc::make_mut(&mut self.identifiers).retire_authored_part(&part);
        }
        self.comments = None;
        self.comments_part_name = None;
        self.comments_extended = None;
        self.comments_extended_part_name = None;
        self.comments_dirty = false;
        self.comments_owned = false;
        self.comments_extended_owned = false;
        if let Some(xml) = self.package.get_part(&owner).map(|bytes| bytes.to_vec())
            && let Ok(stripped) = Self::omit_comment_markers(&xml)
        {
            let _ = crate::document::set_story_source_xml(self, &owner, stripped);
        }
        self.invalidate_layout();
    }

    /// Prove the same actual non-reply definition and its selected companion
    /// and relationship ownership on both sides of this fragment factory.
    pub(crate) fn template_same_comment_copy_definition(
        &self,
        fragment: &Document,
        id: i32,
    ) -> Result<bool> {
        let owner = &self.doc_part_name;
        if owner != &fragment.doc_part_name {
            return Ok(false);
        }
        for document in [self, fragment] {
            let Some(glossary) = document.glossary_part_name.as_ref() else {
                continue;
            };
            let local = crate::document::part_name_identity(glossary);
            let main = crate::document::part_name_identity(owner);
            #[cfg(debug_assertions)]
            crate::document::note_template_comment_strings(&[&local, &main]);
            if local == main
                || document
                    .template_comment_dependencies_shared(owner, std::slice::from_ref(glossary))?
            {
                return Ok(false);
            }
        }
        let glossary = self.glossary_comment_owner()?;
        let (counts, _) = self.template_comment_marker_counts_at(owner, glossary.as_deref())?;
        if counts.get(&id) != Some(&[1, 1, 1]) {
            return Ok(false);
        }

        let mut selected = HashSet::new();
        selected
            .try_reserve(1)
            .map_err(|_| Error::Other("comment selection allocation failed".into()))?;
        selected.insert(id);
        #[cfg(debug_assertions)]
        note_template_comment_work(TemplateCommentWork {
            set_capacity_entries: selected.capacity(),
            ..Default::default()
        });
        let mut before =
            self.comment_owned_graph_at(owner, None, None, Some(&selected), false, None)?;
        let mut after =
            fragment.comment_owned_graph_at(owner, None, None, Some(&selected), false, None)?;
        if before.parents.get(&id) != Some(&None) || after.parents.get(&id) != Some(&None) {
            return Ok(false);
        }
        // Earlier copies can add companion parts for other roots. An empty
        // projection in one of those parts contributes no selected ownership.
        for entries in [&mut before.entries, &mut after.entries] {
            entries.retain(|_, selected| {
                #[cfg(debug_assertions)]
                note_template_comment_work(TemplateCommentWork {
                    lookups: 1,
                    ..Default::default()
                });
                !selected.is_empty()
            });
        }
        if before.entries.len() != after.entries.len() {
            return Ok(false);
        }
        let Some(definition_part) =
            self.comment_relationship_part_at(owner, oxml_opc::relationship::rel_types::COMMENTS)?
        else {
            return Ok(false);
        };
        if fragment
            .comment_relationship_part_at(owner, oxml_opc::relationship::rel_types::COMMENTS)?
            .as_ref()
            != Some(&definition_part)
        {
            return Ok(false);
        }

        for (part, expected) in &before.entries {
            #[cfg(debug_assertions)]
            note_template_comment_work(TemplateCommentWork {
                lookups: 1,
                ..Default::default()
            });
            let Some(actual) = after.entries.get(part) else {
                return Ok(false);
            };
            let (Some(old_xml), Some(new_xml)) =
                (self.package.get_part(part), fragment.package.get_part(part))
            else {
                return Ok(false);
            };
            if expected.len() != actual.len() {
                return Ok(false);
            }
            for ((old_id, old_range), (new_id, new_range)) in expected.iter().zip(actual) {
                #[cfg(debug_assertions)]
                note_template_comment_work(TemplateCommentWork {
                    lookups: 1,
                    ..Default::default()
                });
                let (Some(old), Some(new)) = (
                    old_xml.get(old_range.clone()),
                    new_xml.get(new_range.clone()),
                ) else {
                    return Ok(false);
                };
                if old_id != new_id {
                    return Ok(false);
                }
                if !crate::document::template_comment_equal_bytes(old, new)
                    && (part != &definition_part
                        || !template_comment_definition_matches_writer_order(old, new))
                {
                    return Ok(false);
                }
                let old_scope =
                    crate::document::story_namespace_scope_at(old_xml, old_range.start)?;
                let new_scope =
                    crate::document::story_namespace_scope_at(new_xml, new_range.start)?;
                if old_scope.len() != new_scope.len()
                    || !old_scope.iter().zip(&new_scope).all(
                        |((old_prefix, old_uri), (new_prefix, new_uri))| {
                            crate::document::template_comment_equal_bytes(
                                old_prefix.as_bytes(),
                                new_prefix.as_bytes(),
                            ) && crate::document::template_comment_equal_bytes(
                                old_uri.as_bytes(),
                                new_uri.as_bytes(),
                            )
                        },
                    )
                {
                    return Ok(false);
                }
                if part != &definition_part {
                    continue;
                }
                let ids = crate::field::relationship_ids_in_xml_with_scope(old, Some(&old_scope))?;
                for id in ids {
                    let mut old_edges = template_copy_edges(self, part, &id);
                    let mut new_edges = template_copy_edges(fragment, part, &id);
                    let (Some(old_edge), Some(new_edge)) = (old_edges.next(), new_edges.next())
                    else {
                        return Ok(false);
                    };
                    if old_edge != new_edge
                        || old_edges.next().is_some()
                        || new_edges.next().is_some()
                    {
                        return Ok(false);
                    }
                    if crate::document::relationship_is_internal(old_edge) {
                        let target = OpcPackage::resolve_rel_target(part, &old_edge.target);
                        #[cfg(debug_assertions)]
                        crate::document::note_template_comment_strings(&[&target]);
                        let (Some(before_target), Some(after_target)) = (
                            self.package.get_part(&target),
                            fragment.package.get_part(&target),
                        ) else {
                            return Ok(false);
                        };
                        if !crate::document::template_comment_equal_bytes(
                            before_target,
                            after_target,
                        ) {
                            return Ok(false);
                        }
                    }
                }
            }
        }
        Ok(true)
    }

    /// Prove only original defined marker decreases after the old whole
    /// candidate preparation. This does not mutate or globally validate either
    /// package, and graph projection is separate from physical marker counts.
    pub(crate) fn validate_template_comment_publication(
        &self,
        before: &Document,
        capture: Option<&rdocx_oxml::document::ParseCaptureWork<'_>>,
    ) -> Result<()> {
        #[cfg(debug_assertions)]
        template_comment_proof_active(true);
        #[cfg(debug_assertions)]
        note_template_comment_work(TemplateCommentWork {
            invocations: 1,
            staging_views: 1,
            ..Default::default()
        });
        let result = (|| {
            let mut source = before.clone_for_staging();
            source.flush_to_package_in(None, None, false, capture, None)?;
            #[cfg(debug_assertions)]
            {
                let original = source
                    .package
                    .parts
                    .values()
                    .try_fold(0usize, |bytes, part| bytes.checked_add(part.len()));
                let candidate = self
                    .package
                    .parts
                    .values()
                    .try_fold(0usize, |bytes, part| bytes.checked_add(part.len()));
                note_template_comment_work(TemplateCommentWork {
                    retained_original_bytes: original.unwrap_or(0),
                    retained_candidate_bytes: candidate.unwrap_or(0),
                    invalid: original.is_none() || candidate.is_none(),
                    ..Default::default()
                });
            }
            let old_glossary = source.comment_relationship_part_at(
                &source.doc_part_name,
                oxml_opc::relationship::rel_types::GLOSSARY_DOCUMENT,
            )?;
            let new_glossary = self.comment_relationship_part_at(
                &self.doc_part_name,
                oxml_opc::relationship::rel_types::GLOSSARY_DOCUMENT,
            )?;
            if source.doc_part_name != self.doc_part_name {
                return Err(template_comment_unproved("main owner changed"));
            }
            let mut owners = vec![source.doc_part_name.clone()];
            for owner in old_glossary.iter().chain(new_glossary.iter()) {
                if !owners.iter().any(|existing| {
                    crate::document::part_name_identity(existing)
                        == crate::document::part_name_identity(owner)
                }) {
                    owners.push(owner.clone());
                }
            }
            let owner_names = owners.clone();
            let mut old_physical = HashMap::<String, HashSet<String>>::new();
            let mut new_physical = HashMap::<String, HashSet<String>>::new();
            let mut inventories = Vec::new();
            for owner in owners {
                let (old_counts, old_marked) =
                    source.template_comment_marker_counts_at(&owner, old_glossary.as_deref())?;
                let (new_counts, new_marked) =
                    self.template_comment_marker_counts_at(&owner, new_glossary.as_deref())?;
                for part in old_marked {
                    old_physical.entry(part).or_default().insert(owner.clone());
                }
                for part in new_marked {
                    new_physical.entry(part).or_default().insert(owner.clone());
                }
                inventories.push(TemplateCommentInventory {
                    owner,
                    original: old_counts,
                    candidate: new_counts,
                });
            }
            for TemplateCommentInventory {
                owner,
                original: old_counts,
                candidate: new_counts,
            } in inventories
            {
                let ambiguous = old_physical
                    .values()
                    .chain(new_physical.values())
                    .any(|owners| owners.len() > 1 && owners.contains(&owner));
                let decreased = old_counts
                    .iter()
                    .filter_map(|(&id, old)| {
                        let next = new_counts.get(&id).copied().unwrap_or_default();
                        old.iter()
                            .zip(next)
                            .any(|(old, next)| next < *old)
                            .then_some(id)
                    })
                    .collect::<HashSet<_>>();
                if decreased.is_empty() {
                    continue;
                }
                let old_ids = source.comment_identity_index_at(&owner)?;
                let new_ids = self.comment_identity_index_at(&owner)?;
                let seeds = old_ids
                    .ids
                    .iter()
                    .copied()
                    .filter(|id| decreased.contains(id))
                    .collect::<Vec<_>>();
                // Undefined original markers retain their established old lifecycle.
                if seeds.is_empty() {
                    continue;
                }
                let owner_alias = old_glossary.as_deref().is_some_and(|local| {
                    crate::document::part_name_identity(local)
                        == crate::document::part_name_identity(&source.doc_part_name)
                }) || new_glossary.as_deref().is_some_and(|local| {
                    crate::document::part_name_identity(local)
                        == crate::document::part_name_identity(&self.doc_part_name)
                });
                if ambiguous
                    || owner_alias
                    || source.template_comment_dependencies_shared(&owner, &owner_names)?
                    || self.template_comment_dependencies_shared(&owner, &owner_names)?
                {
                    return Err(template_comment_unproved("shared marked physical source"));
                }
                let mut adjacent = HashMap::<i32, Vec<i32>>::new();
                for (child, parent) in source
                    .comment_thread_edges_at(&owner, &old_ids)?
                    .into_iter()
                    .chain(self.comment_thread_edges_at(&owner, &new_ids)?)
                {
                    adjacent.entry(child).or_default().push(parent);
                    adjacent.entry(parent).or_default().push(child);
                }
                let mut proved = HashSet::new();
                // Components are first considered in original physical definition
                // order. A later unrelated logical failure cannot hide an earlier
                // proved orphan. Reverse adjacency was built once for both sides.
                for seed in seeds {
                    if proved.contains(&seed) {
                        continue;
                    }
                    let mut selected = HashSet::from([seed]);
                    let mut pending = vec![seed];
                    while let Some(id) = pending.pop() {
                        #[cfg(debug_assertions)]
                        note_template_comment_work(TemplateCommentWork {
                            lookups: 1,
                            ..Default::default()
                        });
                        for &related in adjacent.get(&id).into_iter().flatten() {
                            if selected.insert(related) {
                                pending.push(related);
                            }
                        }
                    }
                    proved.extend(selected.iter().copied());
                    #[cfg(debug_assertions)]
                    note_template_comment_work(TemplateCommentWork {
                        affected_nodes: selected.len(),
                        set_capacity_entries: selected
                            .capacity()
                            .checked_add(proved.capacity())
                            .unwrap_or(0),
                        map_entries: adjacent.len(),
                        vec_capacity_bytes: pending
                            .capacity()
                            .checked_mul(std::mem::size_of::<i32>())
                            .unwrap_or(0),
                        invalid: pending
                            .capacity()
                            .checked_mul(std::mem::size_of::<i32>())
                            .is_none(),
                        ..Default::default()
                    });
                    #[cfg(debug_assertions)]
                    {
                        let capacity = adjacent
                            .values()
                            .try_fold(0usize, |count, rows| count.checked_add(rows.capacity()))
                            .and_then(|count| count.checked_mul(std::mem::size_of::<i32>()));
                        note_template_comment_work(TemplateCommentWork {
                            vec_capacity_bytes: capacity.unwrap_or(0),
                            invalid: capacity.is_none(),
                            ..Default::default()
                        });
                    }
                    let original = source
                        .comment_owned_graph_at(&owner, None, None, Some(&selected), false, capture)
                        .map_err(template_comment_graph_error)?;
                    let remaining = self
                        .comment_owned_graph_at(&owner, None, None, Some(&selected), false, capture)
                        .map_err(template_comment_graph_error)?;
                    for id in old_ids
                        .ids
                        .iter()
                        .chain(
                            new_ids
                                .ids
                                .iter()
                                .filter(|id| !original.parents.contains_key(id)),
                        )
                        .filter(|id| selected.contains(id))
                    {
                        let count = new_counts.get(id).copied().unwrap_or_default();
                        let Some(parent) = remaining.parents.get(id) else {
                            if count != [0; 3] {
                                return Err(template_comment_unproved(
                                    "retained marker has no definition",
                                ));
                            }
                            continue;
                        };
                        if original
                            .parents
                            .get(id)
                            .is_some_and(|old_parent| old_parent != parent)
                        {
                            return Err(template_comment_unproved("retained parent changed"));
                        }
                        if count.iter().any(|value| *value > 1) || count[0] != count[1] {
                            return Err(template_comment_unproved(
                                "duplicate or unmatched markers",
                            ));
                        }
                        if parent.is_none() && count == [0; 3] {
                            return Err(Error::Other(format!(
                                "invalid template: template publication would orphan retained comment root {id}"
                            )));
                        }
                    }
                }
            }
            Ok(())
        })();
        #[cfg(debug_assertions)]
        template_comment_proof_active(false);
        result
    }

    /// Physical definition/companion ownership cannot be shared between
    /// review owners, even when those parts contain no markers. Resolve the
    /// affected owner normally, then compare other owners' raw relationship
    /// claims without validating their unrelated logical companion payload.
    fn template_comment_dependencies_shared(&self, owner: &str, owners: &[String]) -> Result<bool> {
        const RELATIONS: [&str; 4] = [
            oxml_opc::relationship::rel_types::COMMENTS,
            COMMENTS_EXTENDED_REL_TYPE,
            "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
            "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible",
        ];
        let mut targets = HashSet::new();
        let result = (|| {
            for relationship in RELATIONS {
                if let Some(part) = self.comment_relationship_part_at(owner, relationship)? {
                    let identity = crate::document::part_name_identity(&part);
                    #[cfg(debug_assertions)]
                    crate::document::note_template_comment_strings(&[&identity]);
                    targets.insert(identity);
                }
            }
            for other in owners.iter().filter(|other| other.as_str() != owner) {
                for relationship in self
                    .package
                    .get_part_rels(other)
                    .iter()
                    .flat_map(|rels| &rels.items)
                {
                    #[cfg(debug_assertions)]
                    note_template_comment_work(TemplateCommentWork {
                        comment_owner_edges: 1,
                        ..Default::default()
                    });
                    if !RELATIONS.contains(&relationship.rel_type.as_str())
                        || !crate::document::relationship_is_internal(relationship)
                    {
                        continue;
                    }
                    let part = OpcPackage::resolve_rel_target(other, &relationship.target);
                    let identity = crate::document::part_name_identity(&part);
                    #[cfg(debug_assertions)]
                    crate::document::note_template_comment_strings(&[&part, &identity]);
                    if targets.contains(&identity) {
                        return Ok(true);
                    }
                }
            }
            Ok(false)
        })();
        #[cfg(debug_assertions)]
        note_template_comment_work(TemplateCommentWork {
            set_capacity_entries: targets.capacity(),
            ..Default::default()
        });
        result
    }

    /// The same qualified marker parser as strict inventory, without invoking
    /// its whole-glossary logical validator before selecting an affected graph.
    fn template_comment_marker_counts_at(
        &self,
        owner: &str,
        glossary: Option<&str>,
    ) -> Result<TemplateCommentMarkerCounts> {
        let main = owner == self.doc_part_name;
        let mut parts = if main {
            self.word_story_part_names()
        } else {
            vec![owner.to_owned()]
        };
        if !main {
            for relationship in self
                .package
                .get_part_rels(owner)
                .iter()
                .flat_map(|rels| &rels.items)
            {
                if crate::document::relationship_is_internal(relationship)
                    && matches!(
                        relationship.rel_type.as_str(),
                        oxml_opc::relationship::rel_types::HEADER
                            | oxml_opc::relationship::rel_types::FOOTER
                            | oxml_opc::relationship::rel_types::COMMENTS
                            | oxml_opc::relationship::rel_types::FOOTNOTES
                            | oxml_opc::relationship::rel_types::ENDNOTES
                    )
                {
                    parts.push(OpcPackage::resolve_rel_target(owner, &relationship.target));
                }
            }
        }
        let mut visited = HashSet::new();
        let mut marked = HashSet::new();
        let mut counts = BTreeMap::<i32, [usize; 3]>::new();
        #[cfg(debug_assertions)]
        let part_capacity = parts.capacity().checked_mul(std::mem::size_of::<String>());
        let result: Result<()> = (|| {
            for part in parts {
                let identity = crate::document::part_name_identity(&part);
                if main
                    && glossary.is_some_and(|local| {
                        crate::document::part_name_identity(local) == identity
                            && crate::document::part_name_identity(local)
                                != crate::document::part_name_identity(owner)
                    })
                {
                    continue;
                }
                if !visited.insert(identity.clone()) {
                    continue;
                }
                if let Some(xml) = self.package.get_part(&part) {
                    #[cfg(debug_assertions)]
                    note_template_comment_work(TemplateCommentWork {
                        physical_parts: 1,
                        ..Default::default()
                    });
                    let markers = comment_source_markers(xml)?;
                    if !markers.is_empty() {
                        marked.insert(identity);
                    }
                    for marker in markers {
                        let count = &mut counts.entry(marker.id).or_default()[marker.family];
                        *count = count
                            .checked_add(1)
                            .ok_or_else(|| template_comment_unproved("marker count overflow"))?;
                    }
                }
            }
            Ok(())
        })();
        #[cfg(debug_assertions)]
        note_template_comment_work(TemplateCommentWork {
            vec_capacity_bytes: part_capacity.unwrap_or(0),
            map_entries: counts.len(),
            set_capacity_entries: visited
                .capacity()
                .checked_add(marked.capacity())
                .unwrap_or(0),
            invalid: part_capacity.is_none()
                || visited.capacity().checked_add(marked.capacity()).is_none(),
            ..Default::default()
        });
        result?;
        Ok((counts, marked))
    }

    /// Compare one unpublished destructive edit with its frozen source inventory.
    pub(crate) fn reconcile_comment_removal(&mut self, before: &Document) -> Result<()> {
        self.reconcile_comment_removal_in(before, None, None)
    }

    pub(crate) fn reconcile_comment_removal_in(
        &mut self,
        before: &Document,
        body_calculations: Option<&mut rdocx_oxml::document::BodyItemCalculationFacts>,
        cut: Option<&MainCommentRemovalCut>,
    ) -> Result<()> {
        self.reconcile_comment_removal_with_source(before, body_calculations, cut, None)
    }

    pub(crate) fn reconcile_element_comment_removal(
        &mut self,
        proof: &PreparedElementCommentSource<'_>,
        read_receipts: Option<&mut SavePartReadReceipts>,
    ) -> Result<()> {
        let (before, flushed) = proof.documents();
        self.reconcile_comment_removal_with_source(
            before,
            None,
            None,
            Some((flushed, read_receipts)),
        )
    }

    fn reconcile_comment_removal_with_source(
        &mut self,
        before: &Document,
        mut body_calculations: Option<&mut rdocx_oxml::document::BodyItemCalculationFacts>,
        cut: Option<&MainCommentRemovalCut>,
        mut prepared_main: Option<(&Document, Option<&mut SavePartReadReceipts>)>,
    ) -> Result<()> {
        let mut owners = vec![before.doc_part_name.clone()];
        let local = before.glossary_comment_owner()?;
        if local != self.glossary_comment_owner()? {
            return Err(Error::Other(
                "glossary comment relationship owner changed during edit".into(),
            ));
        }
        owners.extend(local);
        for owner in owners {
            #[cfg(debug_assertions)]
            crate::document::note_body_kernel_work(3);
            self.reconcile_comment_removal_at(
                before,
                &owner,
                body_calculations.as_deref_mut(),
                cut.filter(|_| owner == before.doc_part_name && owner == self.doc_part_name),
                prepared_main
                    .take_if(|_| owner == before.doc_part_name && owner == self.doc_part_name),
            )?;
        }
        Ok(())
    }

    fn reconcile_comment_removal_at(
        &mut self,
        before: &Document,
        owner: &str,
        mut body_calculations: Option<&mut rdocx_oxml::document::BodyItemCalculationFacts>,
        cut: Option<&MainCommentRemovalCut>,
        prepared_main: Option<(&Document, Option<&mut SavePartReadReceipts>)>,
    ) -> Result<()> {
        let eager;
        let (source, read_receipts) = if let Some((source, read_receipts)) = prepared_main {
            #[cfg(test)]
            FX394_ELEMENT_COMMENT_REUSES.set(FX394_ELEMENT_COMMENT_REUSES.get() + 1);
            (source, read_receipts)
        } else {
            let mut source = before.clone_for_staging();
            source.flush_to_package_in(
                None,
                None,
                false,
                None,
                body_calculations.as_deref_mut(),
            )?;
            eager = source;
            (&eager, None)
        };
        self.flush_to_package_in(None, read_receipts, false, None, body_calculations)?;
        let before_parts = source.comment_source_parts_at_in(owner, None)?;
        let checked_main_parts = cut.map(|_| before_parts.clone());
        let before_markers = source.read_comment_source_parts(before_parts)?;
        let before_counts = CommentOwnership::marker_counts(&before_markers);
        let after_parts = self.comment_source_parts_at_in(owner, None)?;
        if let Some((cut, expected_parts)) = cut.zip(checked_main_parts)
            && expected_parts == after_parts
            && let Some(range) = source
                .package
                .get_part(owner)
                .zip(self.package.get_part(owner))
                .and_then(|(before, after)| cut.flushed_cut(before, after))
            && before_markers.get(owner).is_some_and(|markers| {
                markers
                    .iter()
                    .all(|marker| marker.span.end <= range.start || marker.span.start >= range.end)
            })
            && after_parts
                .iter()
                .filter(|part| part.as_str() != owner)
                .all(|part| {
                    match (
                        source.package.get_part_shared(part),
                        self.package.get_part_shared(part),
                    ) {
                        (None, None) => true,
                        (Some(before), Some(after)) => Arc::ptr_eq(before, after),
                        _ => false,
                    }
                })
        {
            #[cfg(test)]
            FX394_REMOVAL_COMMENT_REUSES.set(FX394_REMOVAL_COMMENT_REUSES.get() + 1);
            return Ok(());
        }
        let after_counts =
            CommentOwnership::marker_counts(&self.read_comment_source_parts(after_parts)?);
        // Only source ownership decreases need deletion proof. Unchanged
        // or cloned anchors must not validate or repair unrelated producer
        // definitions. Explicit deletion and CLI validation remain strict.
        if before_counts.iter().all(|(id, count)| {
            let after = after_counts.get(id).copied().unwrap_or_default();
            count
                .iter()
                .zip(after)
                .all(|(before, after)| after >= *before)
        }) {
            return Ok(());
        }
        // A demonstrably undefined source marker cannot orphan an absent
        // definition. Retain its established editing/comparison lifecycle.
        // Raw qualified entries prove absence even if typed projection omits one.
        let definitions = source.comment_definition_entries_at(owner, None)?;
        let defined_decrease = definitions.as_ref().is_some_and(|(_, entries)| {
            entries.iter().any(|entry| {
                let id = entry.attributes["id"]
                    .parse::<i32>()
                    .expect("validated definition id");
                let before = before_counts.get(&id).copied().unwrap_or_default();
                let after = after_counts.get(&id).copied().unwrap_or_default();
                before
                    .iter()
                    .zip(after)
                    .any(|(before, after)| after < *before)
            })
        });
        if !defined_decrease {
            return Ok(());
        }
        let original = source.comment_ownership_at(owner)?;
        let remaining = self.comment_ownership_at(owner)?;
        let before_counts = CommentOwnership::marker_counts(&original.markers);
        let after_counts = CommentOwnership::marker_counts(&remaining.markers);
        let mut removed = HashSet::new();
        for (&id, count) in &before_counts {
            let after = after_counts.get(&id).copied().unwrap_or_default();
            if count
                .iter()
                .zip(after)
                .all(|(before, after)| after >= *before)
            {
                continue;
            }
            if after != [0; 3] || count.iter().any(|count| *count > 1) || count[0] != count[1] {
                return Err(Error::Other(format!(
                    "cannot remove part of comment {id}; its source graph survives or is ambiguous"
                )));
            }
            removed.extend(original.descendants(id));
        }
        for id in &removed {
            if after_counts.get(id).is_some_and(|counts| *counts != [0; 3]) {
                return Err(Error::Other(format!(
                    "cannot remove comment {id}; a descendant source anchor survives"
                )));
            }
        }
        if !removed.is_empty() {
            self.remove_comment_ids_staged_at(owner, &removed)?;
        }
        Ok(())
    }

    pub(crate) fn refuse_commented_fragment(xml: &[u8]) -> Result<()> {
        if let Some(marker) = comment_source_markers(xml)?.first() {
            return Err(Error::Other(format!(
                "cannot detach content bearing comment {}; fragments do not own comment threads",
                marker.id
            )));
        }
        Ok(())
    }

    pub(crate) fn comparison_comment_markers_use_main_story(&self) -> bool {
        self.glossary_part_name.is_none()
            && self
                .comment_ownership_at(&self.doc_part_name)
                .is_ok_and(|ownership| {
                    ownership
                        .markers
                        .iter()
                        .all(|(part, markers)| part == &self.doc_part_name || markers.is_empty())
                })
            && self.validate_comment_ownership().is_ok()
    }

    /// Settle the retained threads against the live physical graph. Other
    /// authored threads keep their definitions and companion parts.
    pub(crate) fn resolve_retained_comparison_comments(
        &mut self,
        original: &CT_Comments,
        accept: bool,
    ) -> Result<bool> {
        let owner = self.doc_part_name.clone();
        let live = self
            .comment_relationship_part_at(&owner, oxml_opc::relationship::rel_types::COMMENTS)?
            .map(|part| CT_Comments::from_xml(self.package.get_part(&part).expect("checked part")))
            .transpose()?
            .unwrap_or_default();
        let archived: BTreeMap<_, _> = original
            .comments
            .iter()
            .map(|definition| (definition.id, definition))
            .collect();
        if archived.is_empty() || archived.len() != original.comments.len() {
            return Err(Error::Other(
                "invalid retained comparison comment identities".into(),
            ));
        }
        let mut retained_ids = HashSet::new();
        for live_definition in &live.comments {
            if let Some(source) = archived.get(&live_definition.id)
                && (*source != live_definition || !retained_ids.insert(live_definition.id))
            {
                return Err(Error::Other(format!(
                    "retained comparison comment {} was changed",
                    live_definition.id
                )));
            }
        }
        if !accept {
            if retained_ids.len() != archived.len() {
                return Err(Error::Other(
                    "cannot reject retained comparison comments after their source anchors were removed".into(),
                ));
            }
            self.validate_comment_ownership()?;
            return Ok(false);
        }
        if !retained_ids.is_empty() {
            let ownership = self.comment_ownership_at(&owner)?;
            if ownership.parents.iter().any(|(id, parent)| {
                !retained_ids.contains(id)
                    && parent.is_some_and(|parent_id| retained_ids.contains(&parent_id))
            }) {
                return Err(Error::Other(
                    "cannot remove retained comparison comments with a new reply".into(),
                ));
            }
            self.remove_comment_ids_staged_at(&owner, &retained_ids)?;
        }
        Ok(retained_ids.len() == live.comments.len())
    }

    fn remove_comment_ids_staged_at(&mut self, owner: &str, ids: &HashSet<i32>) -> Result<()> {
        let ownership = self.comment_ownership_at(owner)?;
        for (part, entries) in &ownership.entries {
            for (_, span) in entries.iter().filter(|(id, _)| ids.contains(id)) {
                if let Some(marker) =
                    ownership
                        .markers
                        .get(part)
                        .into_iter()
                        .flatten()
                        .find(|marker| {
                            !ids.contains(&marker.id)
                                && span.start <= marker.span.start
                                && marker.span.end <= span.end
                        })
                {
                    return Err(Error::Other(format!(
                        "cannot remove a comment definition carrying unrelated comment {}",
                        marker.id
                    )));
                }
            }
        }
        let mut spans = BTreeMap::<String, Vec<Range<usize>>>::new();
        for (part, markers) in ownership.markers {
            for marker in markers
                .into_iter()
                .filter(|marker| ids.contains(&marker.id))
            {
                spans
                    .entry(part.clone())
                    .or_default()
                    .push(marker.empty_run.unwrap_or(marker.span));
            }
        }
        for (part, entries) in ownership.entries {
            for (id, span) in entries.into_iter().filter(|(id, _)| ids.contains(id)) {
                let _ = id;
                spans.entry(part.clone()).or_default().push(span);
            }
        }
        for (part, mut ranges) in spans {
            ranges.sort_by_key(|range| range.start);
            ranges.dedup();
            // A removed definition can contain a source marker of another removed comment.
            let mut outer = Vec::<Range<usize>>::new();
            for range in ranges {
                if let Some(previous) = outer.last() {
                    if range.end <= previous.end {
                        continue;
                    }
                    if range.start < previous.end {
                        return Err(Error::Other(
                            "comment removal spans overlap ambiguously".into(),
                        ));
                    }
                }
                outer.push(range);
            }
            let mut xml = self
                .package
                .get_part(&part)
                .ok_or_else(|| Error::Other("comment removal part disappeared".into()))?
                .to_vec();
            for range in outer.into_iter().rev() {
                xml.drain(range);
            }
            if self.comments_extended_part_name.as_deref() == Some(part.as_str()) {
                self.comments_extended = Some(Arc::new(CT_CommentsEx::from_xml(&xml)?));
            }
            crate::document::set_story_source_xml(self, &part, xml)?;
        }
        if owner == self.doc_part_name {
            Arc::make_mut(&mut self.identifiers).retire_authored_comment_ids(ids.iter().copied());
            self.remove_owned_empty_comment_parts();
            self.comments_dirty = false;
        }
        self.invalidate_layout();
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use std::fs;
    use std::path::{Path, PathBuf};
    use std::process::Command;

    use super::*;

    const F293_EXCLUDED_ANCHOR: &str = "new comments are unavailable in this physical story";

    fn f293_use_legacy_companions(package: &mut OpcPackage, owner: &str) {
        let companion_types = [
            COMMENT_IDS.relationship,
            COMMENT_EXTENSIBLE.relationship,
            COMMENT_PEOPLE.relationship,
        ];
        let relationships = package.get_or_create_part_rels(owner);
        let targets = relationships
            .items
            .iter()
            .filter(|edge| companion_types.contains(&edge.rel_type.as_str()))
            .map(|edge| OpcPackage::resolve_rel_target(owner, &edge.target))
            .collect::<Vec<_>>();
        relationships
            .items
            .retain(|edge| !companion_types.contains(&edge.rel_type.as_str()));
        for target in targets {
            package.remove_part(&target);
            package.content_types.remove_override(&target);
        }
    }

    // Old Word files can carry anchors in headers. Construct that input as
    // retained OOXML so parser tests never bypass the public destination policy.
    fn f293_imported_header_root(document: &mut Document, comment: &str) -> i32 {
        let header = document
            .stories()
            .unwrap()
            .into_iter()
            .find(|story| story.kind() == crate::StoryKind::Header)
            .unwrap()
            .part_name()
            .to_owned();
        const SOURCE: &str = "F293 header fixture donor";
        document.add_paragraph(SOURCE);
        let id = document
            .add_comment_on_text(SOURCE, 0, "Ada", None, comment, None)
            .unwrap();
        document.flush_to_package(None).unwrap();
        let main = document.doc_part_name.clone();
        let mut xml =
            String::from_utf8(document.package.get_part(&main).unwrap().to_vec()).unwrap();
        let at = xml.find(SOURCE).unwrap();
        let start = xml[..at].rfind("<w:p>").unwrap();
        let end = at + xml[at..].find("</w:p>").unwrap() + "</w:p>".len();
        xml.replace_range(start..end, "");
        document.package.set_part(&main, xml.into_bytes());
        let mut xml =
            String::from_utf8(document.package.get_part(&header).unwrap().to_vec()).unwrap();
        let start = xml.find("<w:p>").unwrap() + "<w:p>".len();
        let end = xml.find("</w:p>").unwrap();
        xml.insert_str(
            end,
            &format!(
                r#"<w:commentRangeEnd w:id="{id}"/><w:r><w:commentReference w:id="{id}"/></w:r>"#
            ),
        );
        xml.insert_str(start, &format!(r#"<w:commentRangeStart w:id="{id}"/>"#));
        document.package.set_part(&header, xml.into_bytes());
        let mut bytes = std::io::Cursor::new(Vec::new());
        document.package.write_to(&mut bytes).unwrap();
        *document = Document::from_bytes(bytes.get_ref()).unwrap();
        id
    }

    #[test]
    fn q3458_comment_definition_writer_order_keeps_the_raw_row() {
        let original = br#"<w:comment w:id="17" w:initials="XY" w:author="A&amp;B" w:date="opaque" ext:a="one" ext:b="two"><w:p/></w:comment>"#;
        let emitted = br#"<w:comment w:author="A&amp;B" w:date="opaque" w:initials="XY" w:id="17" ext:a="one" ext:b="two"><w:p/></w:comment>"#;
        assert!(template_comment_definition_matches_writer_order(
            original, emitted
        ));
        assert!(!template_comment_definition_matches_writer_order(
            emitted, original
        ));

        let altered: &[(&str, &[u8])] = &[
            ("raw value", br#"<w:comment w:author="A&#38;B" w:date="opaque" w:initials="XY" w:id="17" ext:a="one" ext:b="two"><w:p/></w:comment>"#),
            ("opaque order", br#"<w:comment w:author="A&amp;B" w:date="opaque" w:initials="XY" w:id="17" ext:b="two" ext:a="one"><w:p/></w:comment>"#),
            ("opaque movement", br#"<w:comment w:author="A&amp;B" w:date="opaque" ext:a="one" w:initials="XY" w:id="17" ext:b="two"><w:p/></w:comment>"#),
            ("modeled layout", br#"<w:comment w:author='A&amp;B' w:date="opaque" w:initials="XY" w:id="17" ext:a="one" ext:b="two"><w:p/></w:comment>"#),
            ("modeled duplicate", br#"<w:comment w:author="A&amp;B" w:date="opaque" w:initials="XY" w:id="17" w:id = "17" ext:b="two"><w:p/></w:comment>"#),
            ("qualified name", br#"<q:comment w:author="A&amp;B" w:date="opaque" w:initials="XY" w:id="17" ext:a="one" ext:b="two"><w:p/></q:comment>"#),
            ("element tail", br#"<w:comment w:author="A&amp;B" w:date="opaque" w:initials="XY" w:id="17" ext:a="one" ext:b="two"><w:r/></w:comment>"#),
        ];
        for (change, row) in altered {
            assert_eq!(row.len(), original.len(), "{change}");
            assert!(
                !template_comment_definition_matches_writer_order(original, row),
                "{change}",
            );
        }
    }

    #[test]
    #[cfg(debug_assertions)]
    fn q3464_comment_definition_writer_order_measures_reached_work() {
        use crate::document::{take_staging_work, take_template_comment_work};

        let original =
            br#"<w:comment w:id="17" w:author="A" ext:date="one" ext:b=""  ><w:p/></w:comment>"#;
        let emitted =
            br#"<w:comment w:author="A" w:id="17" ext:date="one" ext:b=""  ><w:p/></w:comment>"#;
        let refused =
            br#"<w:comment w:author="A" ext:date="one" w:id="17" ext:b=""  ><w:p/></w:comment>"#;
        let malformed =
            br#"<w:comment broken w:id="17" ext:date="one" ext:b=""  ><w:p/></w:comment>"#;
        let observe = |original: &[u8], decoded: &[u8]| {
            let _ = take_staging_work();
            template_comment_proof_active(true);
            let result = template_comment_definition_matches_writer_order(original, decoded);
            template_comment_proof_active(false);
            let work = take_template_comment_work();
            assert!(!work.invalid);
            (result, work)
        };
        let opening_len = |row: &[u8]| row.iter().position(|byte| *byte == b'>').unwrap() + 1;
        let shell_bytes = b"<w:comment>".len();
        let opening = opening_len(original);
        let all_attributes = opening - shell_bytes;
        let root_checks = b"w:comment".len() + shell_bytes;
        let known_id_checks = b"w:id".len() + b" w:id=\"\"".len();
        let known_author_checks = b"w:author".len() + b" w:author=\"\"".len();
        // The opaque ext:date key reaches only the first byte of w:author.
        let row_checks = root_checks + known_id_checks + known_author_checks + 1;

        let (accepted, complete) = observe(original, emitted);
        assert!(accepted);
        assert_eq!(complete.proof_scan_bytes, 2 * (opening + all_attributes));
        assert_eq!(
            complete.compared_bytes,
            2 * row_checks + original.len() - shell_bytes
        );

        let (accepted, stopped) = observe(original, refused);
        assert!(!accepted);
        let refused_prefix =
            br#"<w:comment w:author="A" ext:date="one" w:id="17""#.len() - b"<w:comment".len();
        assert_eq!(
            stopped.proof_scan_bytes,
            2 * opening + all_attributes + refused_prefix
        );
        assert_eq!(stopped.compared_bytes, 2 * row_checks - b" w:id=\"\"".len());

        let (accepted, failed) = observe(malformed, malformed);
        assert!(!accepted);
        // The lexical parser reads the first byte of the next key before
        // reporting that the first key had no equals sign.
        let malformed_prefix = b" broken w".len();
        assert_eq!(
            failed.proof_scan_bytes,
            opening_len(malformed) + malformed_prefix
        );
        assert_eq!(failed.compared_bytes, root_checks);
    }

    // F-X298 stage 2e, review pass 3 D1: the comment anchoring walk detaches
    // only the slot holding the anchored paragraph. The literal guard that
    // follows it republishes the main story and is not part of this walk.
    #[test]
    fn fx298_comment_anchor_walk_detaches_only_its_slot() {
        let body = r#"<w:p><w:r><w:t>zero</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>t1</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>two</w:t></w:r></w:p><w:sdt><w:sdtContent><w:p><w:r><w:t>three</w:t></w:r></w:p></w:sdtContent></w:sdt><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>t4</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>five</w:t></w:r></w:p>"#;
        let source = format!(
            r#"<w:document xmlns:w="{}"><w:body>{body}</w:body></w:document>"#,
            rdocx_oxml::namespace::W_NS
        );
        let mut seed = Document::new();
        seed.document = crate::document::DocumentModel::unproved(
            rdocx_oxml::document::CT_Document::from_xml(source.as_bytes()).unwrap(),
        );
        let opened = Document::from_bytes(&seed.to_bytes().unwrap()).unwrap();
        let slots = |document: &Document| {
            document
                .document
                .body
                .content
                .iter()
                .map(|slot| Arc::as_ptr(slot) as usize)
                .collect::<Vec<_>>()
        };
        let values = |document: &Document| {
            document
                .document
                .body
                .content
                .iter()
                .map(|slot| format!("{slot:?}"))
                .collect::<Vec<_>>()
        };
        let mut outcomes = Vec::new();
        for anchor in ["five", "three", "t4", "zero"] {
            let mut candidate = opened.clone_for_staging();
            assert_eq!(slots(&candidate), slots(&opened));
            candidate.anchor_comment_in_body(9, anchor, 0).unwrap();
            let (before, after) = (values(&opened), values(&candidate));
            let changed = (0..before.len())
                .filter(|slot| before[*slot] != after[*slot])
                .collect::<Vec<_>>();
            let (before, after) = (slots(&opened), slots(&candidate));
            let detached = (0..before.len())
                .filter(|slot| before[*slot] != after[*slot])
                .collect::<Vec<_>>();
            outcomes.push((anchor, changed, detached));
        }
        eprintln!("FX298_COMMENT_ANCHOR_WALK {outcomes:?}");
        assert_eq!(
            outcomes,
            [
                ("five", vec![5], vec![5]),
                ("three", vec![3], vec![3]),
                ("t4", vec![4], vec![4]),
                ("zero", vec![0], vec![0]),
            ],
            "only the anchored slot changes and detaches"
        );
        // The clean literal guard reads the selected paragraph. Moving an
        // existing comment still publishes and reopens the complete document.
        let mut added = opened.clone_for_staging();
        let id = added
            .add_comment_on_text("five", 0, "Reviewer", None, "noted", None)
            .unwrap();
        let (before, after) = (slots(&opened), slots(&added));
        assert_eq!(
            (0..before.len())
                .filter(|&slot| before[slot] != after[slot])
                .collect::<Vec<_>>(),
            [5],
            "the clean public add detaches only its anchored paragraph"
        );
        assert_eq!(
            added.comment_anchor_text(id).unwrap().as_deref(),
            Some("five")
        );
        let mut moved = added.clone_for_staging();
        let before = slots(&moved);
        moved.move_comment_to_text(id, "three", 0).unwrap();
        let after = slots(&moved);
        assert!(
            (0..before.len()).all(|slot| before[slot] != after[slot]),
            "move_comment_to_text republishes every slot"
        );
    }

    #[test]
    fn story_comment_addition_after_a_crossing_reply_keeps_both_story_owners() {
        for note_first in [false, true] {
            let mut document = Document::new();
            document.add_paragraph("body anchor");
            let at = document.paragraph_story_location(0).unwrap().unwrap();
            document.create_endnote(&at, "note anchor").unwrap();
            let range = |document: &Document, kind| {
                let location = document
                    .story_range_paragraphs()
                    .unwrap()
                    .into_iter()
                    .find(|(location, _)| location.story().kind() == kind)
                    .unwrap()
                    .0;
                StoryRunRange {
                    start: StoryRunPosition {
                        location: location.clone(),
                        run_index: 0,
                    },
                    end: StoryRunPosition {
                        location,
                        run_index: 1,
                    },
                }
            };
            let first = if note_first {
                crate::StoryKind::Endnote
            } else {
                crate::StoryKind::Body
            };
            let target = if note_first {
                crate::StoryKind::Body
            } else {
                crate::StoryKind::Endnote
            };
            let root = document
                .add_story_comment(range(&document, first), "Ada", None, "root")
                .unwrap();
            let reply = document.reply_to(root, "Ben", "reply").unwrap();
            assert!(
                document.story_ranges().is_err(),
                "generic nesting policy stays strict"
            );
            let original = document.comment_anchor_text(root).unwrap();
            let added = document
                .add_story_comment(range(&document, target), "Cy", None, "other owner")
                .unwrap();
            document.validate_comment_ownership().unwrap();
            assert!(document.story_ranges().is_err());
            assert_eq!(document.comments().len(), 3);
            assert_eq!(document.comment_anchor_text(root).unwrap(), original);
            assert!(document.comment_anchor(added).unwrap().is_some());
            let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
            reopened.validate_comment_ownership().unwrap();
            assert_eq!(
                reopened
                    .comments()
                    .iter()
                    .find(|comment| comment.id() == reply)
                    .unwrap()
                    .parent_id(),
                Some(root)
            );
            assert_eq!(reopened.comment_anchor_text(root).unwrap(), original);
        }
    }

    #[test]
    fn story_comment_addition_still_refuses_mixed_or_malformed_markers_atomically() {
        for defect in ["mixed", "unmatched", "duplicate-reference"] {
            let mut document = Document::new();
            document.add_paragraph("body anchor");
            document.set_raw_header_with_images(
                br#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>a</w:t></w:r><w:r><w:t>b</w:t></w:r><w:r><w:t>c</w:t></w:r></w:p></w:hdr>"#.to_vec(),
                &[], crate::HdrFtrType::Default,
            );
            let range = |document: &Document, start, end| {
                let location = document
                    .story_range_paragraphs()
                    .unwrap()
                    .into_iter()
                    .find(|(location, _)| location.story().kind() == crate::StoryKind::Header)
                    .unwrap()
                    .0;
                StoryRunRange {
                    start: StoryRunPosition {
                        location: location.clone(),
                        run_index: start,
                    },
                    end: StoryRunPosition {
                        location,
                        run_index: end,
                    },
                }
            };
            let bookmark = document
                .add_story_bookmark("mixed", range(&document, 0, 2))
                .unwrap();
            let root = document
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
                    "Ada",
                    None,
                    "root",
                )
                .unwrap();
            document.reply_to(root, "Ben", "reply").unwrap();
            if defect == "unmatched" {
                document.flush_to_package(None).unwrap();
                let part = range(&document, 0, 2)
                    .start
                    .location
                    .story()
                    .part_name()
                    .to_owned();
                let raw =
                    String::from_utf8(document.package.get_part(&part).unwrap().to_vec()).unwrap();
                let end = format!(r#"<w:bookmarkEnd w:id="{bookmark}"/>"#);
                assert_eq!(raw.matches(&end).count(), 1);
                document
                    .package
                    .set_part(&part, raw.replacen(&end, "", 1).into_bytes());
                let mut bytes = std::io::Cursor::new(Vec::new());
                document.package.write_to(&mut bytes).unwrap();
                document = Document::from_bytes(bytes.get_ref()).unwrap();
            }
            if defect == "duplicate-reference" {
                document.flush_to_package(None).unwrap();
                let raw = String::from_utf8(
                    document
                        .package
                        .get_part(&document.doc_part_name)
                        .unwrap()
                        .to_vec(),
                )
                .unwrap();
                let reference = format!(r#"<w:commentReference w:id="{root}"/>"#);
                assert_eq!(raw.matches(&reference).count(), 1);
                document.package.set_part(
                    &document.doc_part_name.clone(),
                    raw.replacen(&reference, &format!("{reference}{reference}"), 1)
                        .into_bytes(),
                );
                let mut bytes = std::io::Cursor::new(Vec::new());
                document.package.write_to(&mut bytes).unwrap();
                document = Document::from_bytes(bytes.get_ref()).unwrap();
            }
            let before = document.to_bytes().unwrap();
            let next = Arc::make_mut(&mut document.identifiers)
                .clone()
                .reserve_comment_id()
                .unwrap();
            let target = if defect == "duplicate-reference" {
                range(&document, 1, 1)
            } else {
                range(&document, 1, 3)
            };
            assert!(
                document
                    .add_story_comment(target, "Cy", None, "must refuse")
                    .is_err()
            );
            assert_eq!(document.to_bytes().unwrap(), before);
            assert_eq!(
                Arc::make_mut(&mut document.identifiers)
                    .clone()
                    .reserve_comment_id()
                    .unwrap(),
                next
            );
            assert_eq!(document.comments().len(), 2);
            if defect == "duplicate-reference" {
                assert!(document.comment_anchor_text(root).is_err());
            } else {
                assert_eq!(
                    document.comment_anchor_text(root).unwrap().as_deref(),
                    Some("body anchor")
                );
            }
        }
    }

    #[test]
    fn issue434_comment_markup_and_optional_ids() {
        let mut document = Document::new();
        document.add_paragraph("anchor");
        let root = document
            .add_comment_on_text("anchor", 0, "Ada", Some("AL"), "first\nsecond", None)
            .unwrap();
        document.reply_to(root, "Ben", "reply\nline").unwrap();
        let comments = document.comments.as_deref().unwrap();
        assert_eq!(comments.comments.len(), 2);
        for comment in &comments.comments {
            assert_eq!(comment.paragraphs.len(), 2);
            for (index, paragraph) in comment.paragraphs.iter().enumerate() {
                assert_eq!(
                    paragraph
                        .properties
                        .as_ref()
                        .and_then(|p| p.style_id.as_deref()),
                    Some("CommentText")
                );
                let annotation = paragraph
                    .runs
                    .iter()
                    .filter(|run| {
                        run.extra_xml
                            .iter()
                            .any(|raw| raw.windows(13).any(|part| part == b"annotationRef"))
                    })
                    .count();
                assert_eq!(annotation, usize::from(index == 0));
                if index == 0 {
                    assert_eq!(
                        paragraph.runs[0]
                            .properties
                            .as_ref()
                            .and_then(|p| p.style_id.as_deref()),
                        Some("CommentReference")
                    );
                }
            }
        }
        let xml = String::from_utf8(comments.to_xml().unwrap()).unwrap();
        assert_eq!(xml.matches("<w:annotationRef").count(), 2);
        assert!(xml.find("<w:pPr>").unwrap() < xml.find("<w:annotationRef").unwrap());
        let mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        assert!(
            comments
                .root_attributes
                .iter()
                .any(|(name, value)| name == "xmlns:mc" && value == mc)
        );
        assert!(
            comments
                .root_attributes
                .iter()
                .any(|(name, value)| name == "mc:Ignorable"
                    && value.split_ascii_whitespace().any(|token| token == "w14"))
        );
        assert!(
            document
                .package
                .parts
                .keys()
                .any(|name| name.ends_with("commentsIds.xml"))
        );
        let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
        assert_eq!(reopened.comments().len(), 2);
        assert_eq!(
            reopened.style("CommentText").unwrap().style_type(),
            rdocx_oxml::styles::StyleType::Paragraph
        );
        assert_eq!(
            reopened.style("CommentReference").unwrap().style_type(),
            rdocx_oxml::styles::StyleType::Character
        );
    }

    #[test]
    fn issue434_comment_styles_without_bases_keep_existing_order_and_definitions() {
        use crate::style::StyleBuilder;
        let mut document = Document::new();
        let styles = std::sync::Arc::make_mut(&mut document.styles);
        styles.styles.retain(|style| {
            !matches!(
                style.style_id.as_str(),
                "Normal" | "DefaultParagraphFont" | "CommentText" | "CommentReference"
            )
        });
        styles.extra_xml.push(b"<w:latentStyles/>".to_vec());
        document
            .add_style(StyleBuilder::paragraph("ExistingC2", "Existing C2"))
            .unwrap();
        let previous = document.styles.get_by_id("ExistingC2").unwrap().clone();
        document.add_paragraph("anchor");
        document
            .add_comment_on_text("anchor", 0, "Ada", None, "text", None)
            .unwrap();
        assert_eq!(document.styles.get_by_id("ExistingC2"), Some(&previous));
        for id in ["CommentText", "CommentReference"] {
            assert!(document.styles.get_by_id(id).unwrap().based_on.is_none());
        }
        let xml = String::from_utf8(document.styles.to_xml().unwrap()).unwrap();
        assert!(
            xml.find("<w:latentStyles").unwrap() < xml.find("w:styleId=\"ExistingC2\"").unwrap()
        );
        assert!(
            xml.find("w:styleId=\"ExistingC2\"").unwrap()
                < xml.find("w:styleId=\"CommentText\"").unwrap()
        );
        assert!(
            xml.find("w:styleId=\"CommentText\"").unwrap()
                < xml.find("w:styleId=\"CommentReference\"").unwrap()
        );
    }

    #[test]
    fn issue434_comment_wrong_style_types_refuse_both_add_and_reply_atomically() {
        use crate::style::StyleBuilder;
        for reply in [false, true] {
            for (id, kind) in [
                ("CommentText", rdocx_oxml::styles::StyleType::Character),
                ("CommentReference", rdocx_oxml::styles::StyleType::Paragraph),
            ] {
                let mut document = Document::new();
                document.add_paragraph("anchor");
                let parent = reply.then(|| {
                    document
                        .add_comment_on_text("anchor", 0, "Ada", None, "root", None)
                        .unwrap()
                });
                if let Some(style) = std::sync::Arc::make_mut(&mut document.styles)
                    .styles
                    .iter_mut()
                    .find(|style| style.style_id == id)
                {
                    style.style_type = kind;
                } else {
                    document
                        .add_style(if kind == rdocx_oxml::styles::StyleType::Character {
                            StyleBuilder::character(id, id)
                        } else {
                            StyleBuilder::paragraph(id, id)
                        })
                        .unwrap();
                }
                let before_comments = document.comments.clone();
                let before_styles = std::sync::Arc::clone(&document.styles);
                let before_parts = document.package.parts.clone();
                let before_body = document.document.clone();
                let result = if let Some(parent) = parent {
                    document.reply_to(parent, "Ben", "reply")
                } else {
                    document.add_comment_on_text("anchor", 0, "Ada", None, "new", None)
                };
                assert!(result.is_err(), "{id} wrong type, reply={reply}");
                assert_eq!(document.comments, before_comments);
                assert_eq!(document.styles, before_styles);
                assert_eq!(document.package.parts, before_parts);
                assert_eq!(document.document, before_body);
            }
        }
    }

    #[test]
    fn issue434_comment_mc_aliases_preserve_tokens_and_foreign_prefixes() {
        const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        for alias in [false, true] {
            let mut document = Document::new();
            document.add_paragraph("anchor");
            let parent = document
                .add_comment_on_text("anchor", 0, "Ada", None, "root", None)
                .unwrap();
            let comments = document.comments.as_mut().map(Arc::make_mut).unwrap();
            comments.root_attributes = vec![
                ("xmlns:mc".into(), "urn:foreign-mc".into()),
                ("mc:opaque".into(), "preserved".into()),
                ("xmlns:mc1".into(), "urn:occupied".into()),
            ];
            if alias {
                comments.root_attributes.extend([
                    ("xmlns:compat".into(), MC.into()),
                    ("compat:Ignorable".into(), "w15 custom".into()),
                ]);
            }
            document.reply_to(parent, "Ben", "reply").unwrap();
            let comments = document.comments.as_deref().unwrap();
            assert!(
                comments
                    .root_attributes
                    .contains(&("xmlns:mc".into(), "urn:foreign-mc".into()))
            );
            assert!(
                comments
                    .root_attributes
                    .contains(&("mc:opaque".into(), "preserved".into()))
            );
            let binding = |prefix: &str| {
                comments
                    .root_attributes
                    .iter()
                    .find(|(name, _)| name == &format!("xmlns:{prefix}"))
                    .map(|(_, value)| value.as_str())
            };
            let lists: Vec<_> = comments
                .root_attributes
                .iter()
                .filter(|(name, _)| {
                    name.split_once(':').is_some_and(|(prefix, local)| {
                        local == "Ignorable" && binding(prefix) == Some(MC)
                    })
                })
                .collect();
            assert_eq!(lists.len(), 1);
            assert_eq!(lists[0].1, if alias { "w15 custom w14" } else { "w14" });
            if alias {
                assert_eq!(lists[0].0, "compat:Ignorable");
            }
        }
    }

    #[test]
    fn issue434_comment_imported_bytes_optional_ids_and_original_binding_rollback() {
        for foreign in [None, Some("w"), Some("w14")] {
            let mut seed = Document::new();
            seed.add_paragraph("anchor");
            let id = seed
                .add_comment_on_text("anchor", 0, "Ada", None, "root", None)
                .unwrap();
            seed.flush_to_package(None).unwrap();
            let part = seed.comments_part_name.clone().unwrap();
            let original =
                String::from_utf8(seed.package.get_part(&part).unwrap().to_vec()).unwrap();
            let mut source = original.replace(" mc:Ignorable=\"w14\"", "");
            source = source.replace("<w:p ", "<w:p xmlns:unused=\"urn:unused\" ");
            if let Some(prefix) = foreign {
                let namespace = if prefix == "w" {
                    rdocx_oxml::namespace::W_NS
                } else {
                    "http://schemas.microsoft.com/office/word/2010/wordml"
                };
                let alias = if prefix == "w" { "word" } else { "ext" };
                source = source.replace(&format!("{prefix}:"), &format!("{alias}:"));
                source = source.replace(
                    &format!("xmlns:{prefix}=\"{namespace}\""),
                    &format!("xmlns:{alias}=\"{namespace}\" xmlns:{prefix}=\"urn:producer\""),
                );
                source = source.replace(
                    &format!("</{}comments>", if prefix == "w" { "word:" } else { "w:" }),
                    &format!(
                        "<{prefix}:opaque/></{}comments>",
                        if prefix == "w" { "word:" } else { "w:" }
                    ),
                );
            }
            seed.package.set_part(&part, source.as_bytes().to_vec());
            f293_use_legacy_companions(&mut seed.package, &seed.doc_part_name);
            let ids = b"<w16cid:commentsIds xmlns:w16cid=\"http://schemas.microsoft.com/office/word/2016/wordml/cid\"/>".to_vec();
            seed.package.set_part("/word/commentsIds.xml", ids.clone());
            seed.package.content_types.add_override(
                "/word/commentsIds.xml",
                "application/vnd.ms-word.commentsIds+xml",
            );
            seed.package
                .get_or_create_part_rels(&seed.doc_part_name)
                .add(
                    "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
                    "commentsIds.xml",
                );
            let mut zip = std::io::Cursor::new(Vec::new());
            seed.package.write_to(&mut zip).unwrap();
            let mut document = Document::from_bytes(&zip.into_inner()).unwrap();
            let before = document.to_bytes().unwrap();
            assert_eq!(document.package.get_part(&part).unwrap(), source.as_bytes());
            let parts = document.package.parts.clone();
            let styles = std::sync::Arc::clone(&document.styles);
            let result = document.reply_to(id, "Ben", "reply");
            if foreign.is_some() {
                assert!(result.is_err());
                assert_eq!(document.package.parts, parts);
                assert_eq!(document.styles, styles);
                assert_eq!(document.to_bytes().unwrap(), before);
            } else {
                result.unwrap();
                document.to_bytes().unwrap();
                let authored_ids = document.package.get_part("/word/commentsIds.xml").unwrap();
                let entries = comment_part_entries(
                    authored_ids,
                    COMMENT_IDS.namespace,
                    b"commentsIds",
                    b"commentId",
                )
                .unwrap();
                assert_eq!(entries.len(), 2);
                assert!(authored_ids.starts_with(&ids[..ids.len() - 2]));
                let admitted_edges = &seed
                    .package
                    .get_part_rels(&seed.doc_part_name)
                    .unwrap()
                    .items;
                let saved_edges = &document
                    .package
                    .get_part_rels(&document.doc_part_name)
                    .unwrap()
                    .items;
                assert_eq!(saved_edges.len(), admitted_edges.len() + 2);
                for prior in admitted_edges {
                    assert!(saved_edges.iter().any(|edge| {
                        edge.id == prior.id
                            && edge.rel_type == prior.rel_type
                            && edge.target == prior.target
                            && edge.target_mode == prior.target_mode
                    }));
                }
                assert_eq!(
                    document
                        .package
                        .content_types
                        .override_for("/word/commentsIds.xml"),
                    Some("application/vnd.ms-word.commentsIds+xml")
                );
            }
        }
    }

    fn issue434_reply_markers(document: &mut Document, part: &str) -> Vec<(usize, i32)> {
        document.flush_to_package(None).unwrap();
        comment_source_markers(document.package.get_part(part).unwrap())
            .unwrap()
            .into_iter()
            .map(|marker| (marker.family, marker.id))
            .collect()
    }

    fn fx292_definition_bytes(document: &mut Document) -> BTreeMap<String, Vec<u8>> {
        document.flush_to_package(None).unwrap();
        document
            .package
            .parts
            .keys()
            .filter(|name| name.to_ascii_lowercase().contains("comments"))
            .map(|name| {
                (
                    name.clone(),
                    document.package.get_part(name).unwrap().to_vec(),
                )
            })
            .collect()
    }

    fn fx292_reporter_seed() -> Document {
        let mut document = Document::new();
        document.add_paragraph("Keep the bearing positions here.");
        document.add_paragraph("The bearing at pier 2 moved about 12 mm.");
        let root = document
            .add_comment_on_text("about 12 mm", 0, "R", None, "Which reference?", None)
            .unwrap();
        let reply = document
            .reply_to(root, "A", "The 2019 survey marks.")
            .unwrap();
        assert_eq!((root, reply), (0, 1));
        document
    }

    #[test]
    fn fx292_issue446_thread_move_then_delete_old_source() {
        // Exact reporter operation order, without a byte-open substitute.
        let mut document = fx292_reporter_seed();
        document
            .move_comment_to_text(0, "bearing positions", 0)
            .unwrap();
        let anchors = [0, 1].map(|id| (id, document.comment_anchor_text(id).unwrap()));
        assert_eq!(anchors[0].1.as_deref(), Some("bearing positions"));
        eprintln!("F292 reporter root move succeeds, anchors={anchors:?}");
        assert!(document.remove_content(1));
        let ids = document
            .comments()
            .iter()
            .map(|comment| comment.id())
            .collect::<Vec<_>>();
        eprintln!("F292 reporter source deletion succeeds, remaining={ids:?}");
        assert_eq!(
            ids,
            vec![0, 1],
            "removing old source must preserve the complete moved thread"
        );
        for id in [0, 1] {
            assert_eq!(
                document.comment_anchor_text(id).unwrap().as_deref(),
                Some("bearing positions")
            );
        }
        assert_eq!(document.comments()[1].parent_id(), Some(0));
        let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
        assert_eq!(reopened.comments().len(), 2);
        assert_eq!(
            reopened.comment_anchor_text(1).unwrap().as_deref(),
            Some("bearing positions")
        );
    }

    fn fx292_import_body(
        mut seed: Document,
        body: &str,
        sparse: bool,
        root_declarations: &str,
    ) -> Document {
        seed.flush_to_package(None).unwrap();
        let name = seed.doc_part_name.clone();
        let xml = String::from_utf8(seed.package.get_part(&name).unwrap().to_vec()).unwrap();
        let start = xml.find("<w:body>").unwrap() + "<w:body>".len();
        let end = xml.rfind("</w:body>").unwrap();
        let section = xml[start..end]
            .find("<w:sectPr")
            .map(|at| &xml[start + at..end])
            .unwrap_or("");
        let source = format!("{}{body}{section}{}", &xml[..start], &xml[end..]);
        let source = if root_declarations.is_empty() {
            source
        } else {
            assert_eq!(source.matches("<w:document ").count(), 1);
            source.replacen(
                "<w:document ",
                &format!("<w:document {root_declarations} "),
                1,
            )
        };
        seed.package.set_part(&name, source.into_bytes());
        if sparse {
            let names = seed
                .package
                .parts
                .keys()
                .filter(|name| {
                    **name == seed.doc_part_name || name.to_ascii_lowercase().contains("comments")
                })
                .cloned()
                .collect::<Vec<_>>();
            for name in names {
                let mut xml =
                    String::from_utf8(seed.package.get_part(&name).unwrap().to_vec()).unwrap();
                for (old, new) in [(0, 10), (1, 40), (2, 70), (3, 90)] {
                    xml = xml.replace(&format!("w:id=\"{old}\""), &format!("w:id=\"{new}\""));
                }
                seed.package.set_part(&name, xml.into_bytes());
            }
        }
        let mut bytes = std::io::Cursor::new(Vec::new());
        seed.package.write_to(&mut bytes).unwrap();
        Document::from_bytes(&bytes.into_inner()).unwrap()
    }

    fn fx292_imported_shape(shape: usize) -> Document {
        let mut seed = Document::new();
        seed.add_paragraph("ROOT");
        let root = seed
            .add_comment_on_text(
                "ROOT",
                0,
                "Ada",
                Some("A"),
                "root",
                Some("2026-11-09T00:00:00Z"),
            )
            .unwrap();
        assert_eq!(
            seed.reply_to_with_initials(root, "Ben", Some(""), "reply", None)
                .unwrap(),
            1
        );
        let start = if shape >= 2 {
            "<w:commentRangeStart w:id=\"1\"/>"
        } else {
            ""
        };
        let end = if shape >= 2 {
            "<w:commentRangeEnd w:id=\"1\"/>"
        } else {
            ""
        };
        let reference = if shape == 1 || shape == 3 {
            "<w:r><w:rPr><w:b/></w:rPr><w:commentReference w:id=\"1\"/></w:r>"
        } else {
            ""
        };
        let body = format!(
            "<w:p>{start}<w:r><w:t>CHILD</w:t></w:r>{end}{reference}</w:p><w:p><w:commentRangeStart w:id=\"0\"/><w:r><w:t>ROOT</w:t></w:r><w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r></w:p><w:p><w:r><w:t>DEST</w:t></w:r></w:p>"
        );
        fx292_import_body(seed, &body, false, "")
    }

    fn fx292_check_imported_shape(shape: usize) {
        let mut document = fx292_imported_shape(shape);
        let original = fx292_definition_bytes(&mut document);
        assert_eq!(
            document.comment_anchor_text(0).unwrap().as_deref(),
            Some("ROOT")
        );
        let expected_count = [[0, 0, 0], [0, 0, 1], [1, 1, 0], [1, 1, 1]][shape];
        let owned = document
            .comment_ownership_at(&document.doc_part_name)
            .unwrap();
        assert_eq!(
            CommentOwnership::marker_counts(&owned.markers)
                .get(&1)
                .copied()
                .unwrap_or_default(),
            expected_count
        );
        assert_eq!(document.comments()[1].parent_id(), Some(0));
        if shape >= 2 {
            assert_eq!(
                document.comment_anchor_text(1).unwrap().as_deref(),
                Some("CHILD")
            );
        }
        let before = issue434_reply_markers(&mut document, "/word/document.xml");
        let starts = before.iter().copied().filter(|(family, _)| *family == 0);
        let terminal = before.iter().copied().filter(|(family, _)| *family != 0);
        let expected_events = starts.chain(terminal).collect::<Vec<_>>();
        eprintln!("F292 imported shape{shape} accepted, counts={expected_count:?}");
        document.move_comment_to_text(0, "DEST", 0).unwrap();
        assert_eq!(
            document.comment_anchor_text(0).unwrap().as_deref(),
            Some("DEST")
        );
        assert_eq!(fx292_definition_bytes(&mut document), original);
        let main = String::from_utf8(
            document
                .package
                .get_part("/word/document.xml")
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        if shape >= 2 {
            assert_eq!(
                document.comment_anchor_text(1).unwrap().as_deref(),
                Some("DEST"),
                "independently ranged child wholly before root must use exact destination"
            );
        } else {
            assert!(document.comment_anchor(1).unwrap().is_none());
            if shape == 1 {
                let dest = main.find("DEST").unwrap();
                let reference = comment_source_markers(main.as_bytes())
                    .unwrap()
                    .into_iter()
                    .find(|marker| marker.id == 1 && marker.family == 2)
                    .unwrap();
                assert!(
                    reference.span.start > dest,
                    "reference-only child must transport its existing reference to destination"
                );
            }
        }
        let owned = document
            .comment_ownership_at(&document.doc_part_name)
            .unwrap();
        assert_eq!(
            CommentOwnership::marker_counts(&owned.markers)
                .get(&1)
                .copied()
                .unwrap_or_default(),
            expected_count
        );
        assert_eq!(
            issue434_reply_markers(&mut document, "/word/document.xml"),
            expected_events
        );
        let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
        assert_eq!(reopened.comments().len(), 2);
        if shape >= 2 {
            assert_eq!(
                reopened.comment_anchor_text(1).unwrap().as_deref(),
                Some("DEST")
            );
        }
    }

    #[test]
    fn fx292_markerless_child_stays_markerless() {
        fx292_check_imported_shape(0);
    }
    #[test]
    fn fx292_reference_only_child_moves_without_invented_range() {
        fx292_check_imported_shape(1);
    }
    #[test]
    fn fx292_pair_only_child_before_root_moves_without_invented_reference() {
        fx292_check_imported_shape(2);
    }
    #[test]
    fn fx292_full_child_wholly_before_root_keeps_boundary_group_order() {
        fx292_check_imported_shape(3);
    }

    #[test]
    fn fx292_direct_story_move_selects_transitive_sparse_graph_only() {
        let mut seed = Document::new();
        seed.add_paragraph("SOURCE");
        seed.add_paragraph("TARGET");
        let root = seed
            .add_comment_on_text("SOURCE", 0, "Ada", Some("A"), "root", None)
            .unwrap();
        let child = seed.reply_to(root, "Ben", "child").unwrap();
        seed.reply_to(child, "Cy", "grandchild").unwrap();
        seed.add_comment_on_text("SOURCE", 0, "Other", None, "unrelated", None)
            .unwrap();
        seed.flush_to_package(None).unwrap();
        let main = String::from_utf8(
            seed.package
                .get_part("/word/document.xml")
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        let body = main
            .split("<w:body>")
            .nth(1)
            .unwrap()
            .split("<w:sectPr")
            .next()
            .unwrap()
            .split("</w:body>")
            .next()
            .unwrap()
            .to_owned();
        let mut document = fx292_import_body(seed, &body, true, "");
        let metadata = fx292_definition_bytes(&mut document);
        for id in [10, 40, 70, 90] {
            assert_eq!(
                document.comment_anchor_text(id).unwrap().as_deref(),
                Some("SOURCE")
            );
        }
        assert_eq!(
            document
                .comments()
                .iter()
                .find(|c| c.id() == 70)
                .unwrap()
                .parent_id(),
            Some(40)
        );
        let events = issue434_reply_markers(&mut document, "/word/document.xml")
            .into_iter()
            .filter(|(_, id)| [10, 40, 70].contains(id))
            .collect::<Vec<_>>();
        let expected = events
            .iter()
            .copied()
            .filter(|(f, _)| *f == 0)
            .chain(events.iter().copied().filter(|(f, _)| *f != 0))
            .collect::<Vec<_>>();
        let selected = document.checked_movable_comment(10).unwrap();
        let location = document.paragraph_story_location(1).unwrap().unwrap();
        let target = StoryRunRange {
            start: StoryRunPosition {
                location: location.clone(),
                run_index: 0,
            },
            end: StoryRunPosition {
                location,
                run_index: 1,
            },
        };
        document.move_story_range(&selected, target).unwrap();
        assert_eq!(
            document.comment_anchor_text(10).unwrap().as_deref(),
            Some("TARGET")
        );
        assert_eq!(fx292_definition_bytes(&mut document), metadata);
        eprintln!("F292 direct story move root succeeds, full sparse parent graph retained");
        for id in [40, 70] {
            assert_eq!(
                document.comment_anchor_text(id).unwrap().as_deref(),
                Some("TARGET"),
                "transitive sparse descendant {id} must move"
            );
        }
        assert_eq!(
            document.comment_anchor_text(90).unwrap().as_deref(),
            Some("SOURCE")
        );
        let actual = issue434_reply_markers(&mut document, "/word/document.xml")
            .into_iter()
            .filter(|(_, id)| [10, 40, 70].contains(id))
            .collect::<Vec<_>>();
        assert_eq!(actual, expected);
        assert!(
            document.story_ranges().is_err(),
            "generic crossing pairing remains strict"
        );
    }

    #[test]
    fn fx292_root_equal_destination_does_not_skip_incoherent_child() {
        let mut document = fx292_imported_shape(3);
        let root = document.comment_anchor(0).unwrap().unwrap();
        let metadata = fx292_definition_bytes(&mut document);
        document.move_comment(0, root).unwrap();
        assert_eq!(
            document.comment_anchor_text(0).unwrap().as_deref(),
            Some("ROOT")
        );
        assert_eq!(
            document.comment_anchor_text(1).unwrap().as_deref(),
            Some("ROOT"),
            "root equality cannot leave imported child on different old text"
        );
        assert_eq!(fx292_definition_bytes(&mut document), metadata);
        let coherent = document.comment_anchor(0).unwrap().unwrap();
        let before = document.to_bytes().unwrap();
        document.move_comment(0, coherent).unwrap();
        assert_eq!(document.to_bytes().unwrap(), before);
    }

    #[test]
    fn fx292_physical_prefixes_prevent_false_coherent_noop() {
        for prefix in [
            r#"<w:sym w:font="Wingdings" w:char="F0B7"/>"#,
            r#"<w:noBreakHyphen/>"#,
            r#"<w:commentReference w:id="2"/>"#,
        ] {
            let mut seed = fx292_destination_seed();
            let unrelated = prefix.contains("commentReference");
            let (start, end) = if unrelated {
                assert_eq!(
                    seed.add_comment_on_text("SOURCE", 0, "Other", None, "unrelated", None)
                        .unwrap(),
                    2
                );
                (
                    r#"<w:commentRangeStart w:id="2"/>"#,
                    r#"<w:commentRangeEnd w:id="2"/>"#,
                )
            } else {
                ("", "")
            };
            let body = format!(
                r#"<w:p><w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="1"/>{start}<w:r><w:t>SOURCE</w:t></w:r><w:commentRangeEnd w:id="0"/><w:commentRangeEnd w:id="1"/>{end}<w:r>{prefix}<w:commentReference w:id="0"/><w:commentReference w:id="1"/></w:r></w:p>"#
            );
            let mut document = fx292_import_body(seed, &body, false, "");
            for id in 0..if unrelated { 3 } else { 2 } {
                assert_eq!(
                    document.comment_anchor_text(id).unwrap().as_deref(),
                    Some("SOURCE")
                );
            }
            let target = document.comment_anchor(0).unwrap().unwrap();
            assert_eq!((target.start.run_index, target.end.run_index), (0, 1));
            let definitions = fx292_definition_bytes(&mut document);
            let before = String::from_utf8(
                document
                    .package
                    .get_part(&document.doc_part_name)
                    .unwrap()
                    .to_vec(),
            )
            .unwrap();
            assert!(
                before.find(prefix).unwrap()
                    < before.find(r#"<w:commentReference w:id="0""#).unwrap()
            );
            eprintln!("F292 physical-prefix prelude admitted: {prefix}");
            document.move_comment(0, target).unwrap();
            let after = String::from_utf8(
                document
                    .package
                    .get_part(&document.doc_part_name)
                    .unwrap()
                    .to_vec(),
            )
            .unwrap();
            let root = after.find(r#"<w:commentReference w:id="0""#).unwrap();
            let child = after.find(r#"<w:commentReference w:id="1""#).unwrap();
            let payload = after.find(prefix).unwrap();
            assert!(
                root < child && child < payload,
                "selected terminal group must precede retained physical prefix {prefix}"
            );
            assert_eq!(after.matches(prefix).count(), 1);
            assert_eq!(fx292_definition_bytes(&mut document), definitions);
            let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
            for id in 0..if unrelated { 3 } else { 2 } {
                assert_eq!(
                    reopened.comment_anchor_text(id).unwrap().as_deref(),
                    Some("SOURCE")
                );
            }
            assert_eq!(
                reopened
                    .comments()
                    .iter()
                    .find(|c| c.id() == 1)
                    .unwrap()
                    .parent_id(),
                Some(0)
            );
        }
    }

    #[test]
    fn fx292_pure_selected_reference_prefix_keeps_coherent_noop() {
        let body = r#"<w:p><w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="1"/><w:r><w:t>SOURCE</w:t></w:r><w:commentRangeEnd w:id="0"/><w:commentRangeEnd w:id="1"/><w:r><w:rPr><w:b/></w:rPr><w:commentReference w:id="0"/><w:commentReference w:id="1"/></w:r></w:p>"#;
        let mut document = fx292_import_body(fx292_destination_seed(), body, false, "");
        let target = document.comment_anchor(0).unwrap().unwrap();
        assert_eq!(
            document.comment_anchor_text(1).unwrap().as_deref(),
            Some("SOURCE")
        );
        let before = document.to_bytes().unwrap();
        document.move_comment(0, target).unwrap();
        assert_eq!(document.to_bytes().unwrap(), before);
    }

    #[test]
    fn fx292_shared_reference_run_moves_selected_atoms_once() {
        let mut seed = Document::new();
        seed.add_paragraph("SOURCE");
        let root = seed
            .add_comment_on_text("SOURCE", 0, "Ada", None, "root", None)
            .unwrap();
        seed.reply_to(root, "Ben", "reply").unwrap();
        seed.add_comment_on_text("SOURCE", 0, "Other", None, "unrelated", None)
            .unwrap();
        let body = r#"<w:p><w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="1"/><w:commentRangeStart w:id="2"/><w:r><w:t>SOURCE</w:t></w:r><w:commentRangeEnd w:id="0"/><w:commentRangeEnd w:id="1"/><w:commentRangeEnd w:id="2"/><q:r x:flag="retained"><q:rPr><q:b/></q:rPr><q:commentReference q:id="0"/><q:commentReference q:id="1"/><q:commentReference q:id="2"/><q:t xml:space="preserve"> kept </q:t><x:keep x:flag="unchanged"/></q:r></w:p><w:p><w:r><w:t>TARGET</w:t></w:r></w:p>"#;
        let mut document = fx292_import_body(
            seed,
            body,
            false,
            r#"xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:producer""#,
        );
        let metadata = fx292_definition_bytes(&mut document);
        for id in [0, 1, 2] {
            assert_eq!(
                document.comment_anchor_text(id).unwrap().as_deref(),
                Some("SOURCE")
            );
        }
        eprintln!("F292 aliased shared reference run accepted before move");
        document.move_comment_to_text(0, "TARGET", 0).unwrap();
        assert_eq!(
            document.comment_anchor_text(0).unwrap().as_deref(),
            Some("TARGET")
        );
        assert_eq!(
            document.comment_anchor_text(1).unwrap().as_deref(),
            Some("TARGET"),
            "selected shared-run child must move exactly once"
        );
        assert_eq!(
            document.comment_anchor_text(2).unwrap().as_deref(),
            Some("SOURCE")
        );
        assert_eq!(fx292_definition_bytes(&mut document), metadata);
        let main = document.package.get_part("/word/document.xml").unwrap();
        assert!(String::from_utf8_lossy(main).contains("kept"));
        assert!(String::from_utf8_lossy(main).contains("urn:producer"));
        let counts = CommentOwnership::marker_counts(
            &comment_source_markers(main)
                .map(|m| BTreeMap::from([("/word/document.xml".to_owned(), m)]))
                .unwrap(),
        );
        for id in [0, 1, 2] {
            assert_eq!(counts[&id], [1, 1, 1]);
        }
    }

    #[test]
    fn fx292_noop_refuses_unprojectable_selected_child_atomically() {
        let mut document = fx292_imported_shape(3);
        document.flush_to_package(None).unwrap();
        let main = String::from_utf8(
            document
                .package
                .get_part("/word/document.xml")
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        let body = main
            .split("<w:body>")
            .nth(1)
            .unwrap()
            .split("<w:sectPr")
            .next()
            .unwrap()
            .split("</w:body>")
            .next()
            .unwrap();
        let first_end = body.find("</w:p>").unwrap();
        let first = &body[..first_end + "</w:p>".len()];
        let opening = first.find('>').unwrap() + 1;
        let wrapped = format!(
            "{}<w:customXml>{}</w:customXml></w:p>",
            &first[..opening],
            &first[opening..first.len() - "</w:p>".len()]
        );
        let replaced = body.replacen(first, &wrapped, 1);
        let mut document = fx292_import_body(document, &replaced, false, "");
        assert!(
            document.comment_anchor_text(1).is_err(),
            "fixture child must lack faithful accepted-run projection"
        );
        let current = document.comment_anchor(0).unwrap().unwrap();
        let before = document.to_bytes().unwrap();
        let result = document.move_comment(0, current);
        assert!(
            result.is_err(),
            "complete no-op closure must reject an unprojectable selected child"
        );
        assert_eq!(document.to_bytes().unwrap(), before);
    }

    #[test]
    fn fx292_shared_input_preserves_thread_metadata_and_source_deletion() {
        let source = if let Some(path) = std::env::var_os("RDOCX_FX292_SHARED_INPUT") {
            fs::read(path).unwrap()
        } else {
            fx292_reporter_seed().to_bytes().unwrap()
        };
        let mut document = Document::from_bytes(&source).unwrap();
        assert_eq!(
            document.comment_anchor_text(1).unwrap().as_deref(),
            Some("about 12 mm")
        );
        let metadata = fx292_definition_bytes(&mut document);
        document
            .move_comment_to_text(0, "bearing positions", 0)
            .unwrap();
        assert_eq!(
            document.comment_anchor_text(0).unwrap().as_deref(),
            Some("bearing positions")
        );
        assert_eq!(fx292_definition_bytes(&mut document), metadata);
        assert_eq!(
            document.comment_anchor_text(1).unwrap().as_deref(),
            Some("bearing positions"),
            "same frozen input requires complete selected closure"
        );
        let bytes = document.to_bytes().unwrap();
        if let Some(path) = std::env::var_os("RDOCX_FX292_NATIVE_OUTPUT") {
            fs::write(path, &bytes).unwrap();
        }
        let mut reopened = Document::from_bytes(&bytes).unwrap();
        assert_eq!(
            reopened.comment_anchor_text(1).unwrap().as_deref(),
            Some("bearing positions")
        );
        let next = document.reply_to(1, "Cy", "post-move reply").unwrap();
        assert_eq!(next, 2, "move must not consume comment IDs");
        assert_eq!(
            document.comment_anchor_text(next).unwrap().as_deref(),
            Some("bearing positions")
        );
        document.resolve_comment(0, true).unwrap();
        assert!(document.try_remove_content(1).unwrap());
        assert_eq!(
            document
                .comments()
                .iter()
                .map(|c| c.id())
                .collect::<Vec<_>>(),
            vec![0, 1, 2]
        );
        assert!(document.remove_comment(0).unwrap());
        assert!(document.comments().is_empty());
        assert!(reopened.try_remove_content(1).unwrap());
        assert_eq!(
            reopened
                .comments()
                .iter()
                .map(|c| c.id())
                .collect::<Vec<_>>(),
            vec![0, 1]
        );
        assert_eq!(reopened.comments()[1].parent_id(), Some(0));
    }

    #[test]
    fn fx292_unicode_second_literal_rebases_both_thread_anchors() {
        let mut document = Document::new();
        document.add_paragraph("π TARGET old π TARGET");
        let root = document
            .add_comment_on_text("old", 0, "Ada", None, "root", None)
            .unwrap();
        let child = document.reply_to(root, "Ben", "reply").unwrap();
        let original = fx292_definition_bytes(&mut document);
        assert_eq!(
            document.comment_anchor_text(child).unwrap().as_deref(),
            Some("old")
        );
        document.move_comment_to_text(root, "π TARGET", 1).unwrap();
        assert_eq!(
            document.comment_anchor_text(root).unwrap().as_deref(),
            Some("π TARGET")
        );
        assert_eq!(fx292_definition_bytes(&mut document), original);
        eprintln!("F292 Unicode occurrence1 root move succeeds");
        assert_eq!(
            document.comment_anchor_text(child).unwrap().as_deref(),
            Some("π TARGET"),
            "UTF-8 second occurrence must rebase the whole thread"
        );
        assert_eq!(
            document.paragraph(0).unwrap().text(),
            "π TARGET old π TARGET"
        );
    }

    fn fx292_destination_seed() -> Document {
        let mut document = Document::new();
        document.add_paragraph("SOURCE");
        let root = document
            .add_comment_on_text(
                "SOURCE",
                0,
                "Ada",
                Some("A"),
                "root",
                Some("2026-11-09T00:00:00Z"),
            )
            .unwrap();
        assert_eq!(
            document
                .reply_to_with_initials(root, "Ben", Some(""), "one\ntwo", None)
                .unwrap(),
            1
        );
        document
    }

    fn fx292_exact_run_range(document: &Document, needle: &str) -> StoryRunRange {
        let mut found = None;
        for (location, raw) in document.story_range_paragraphs().unwrap() {
            let paragraph = CT_P::from_xml_fragment(&raw).unwrap();
            for (index, path) in paragraph.accepted_run_paths().iter().enumerate() {
                if paragraph.accepted_run(path).unwrap().text() == needle {
                    assert!(found.is_none(), "unique target run required");
                    found = Some(StoryRunRange {
                        start: StoryRunPosition {
                            location: location.clone(),
                            run_index: index,
                        },
                        end: StoryRunPosition {
                            location: location.clone(),
                            run_index: index + 1,
                        },
                    });
                }
            }
        }
        found.expect("actual supported accepted target run")
    }

    fn fx292_move_to_unique_target(document: &mut Document, target: StoryRunRange, expected: &str) {
        let definitions = fx292_definition_bytes(document);
        document.move_comment(0, target).unwrap();
        assert_eq!(
            document.comment_anchor_text(0).unwrap().as_deref(),
            Some(expected)
        );
        assert_eq!(fx292_definition_bytes(document), definitions);
        assert_eq!(
            document.comment_anchor_text(1).unwrap().as_deref(),
            Some(expected),
            "complete thread must follow this admitted destination"
        );
        let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
        assert_eq!(
            reopened.comment_anchor_text(1).unwrap().as_deref(),
            Some(expected)
        );
        assert_eq!(reopened.comments()[1].parent_id(), Some(0));
    }

    #[test]
    fn fx292_moves_complete_thread_to_table_cell() {
        let mut document = fx292_destination_seed();
        document
            .add_table(1, 1)
            .row(0)
            .unwrap()
            .cell(0)
            .unwrap()
            .set_text("CELL TARGET");
        let target = fx292_exact_run_range(&document, "CELL TARGET");
        assert_eq!(
            target.start.location.story().kind(),
            crate::StoryKind::TableCell
        );
        fx292_move_to_unique_target(&mut document, target, "CELL TARGET");
    }

    #[test]
    fn fx292_refuses_new_thread_anchor_in_header_owner() {
        let mut document = fx292_destination_seed();
        document.set_header("HEADER TARGET");
        let target = fx292_exact_run_range(&document, "HEADER TARGET");
        assert_eq!(
            target.start.location.story().kind(),
            crate::StoryKind::Header
        );
        let before = document.to_bytes().unwrap();
        assert!(document.move_comment(0, target).is_err());
        assert_eq!(document.to_bytes().unwrap(), before);
        assert_eq!(
            document.comment_anchor_text(1).unwrap().as_deref(),
            Some("SOURCE")
        );
    }

    fn fx292_control_destination(nested: bool) -> Document {
        let mut seed = fx292_destination_seed();
        seed.flush_to_package(None).unwrap();
        let source =
            String::from_utf8(seed.package.get_part(&seed.doc_part_name).unwrap().to_vec())
                .unwrap();
        let start = source.find("<w:body>").unwrap() + "<w:body>".len();
        let end = source[start..]
            .find("<w:sectPr")
            .map(|at| start + at)
            .unwrap_or_else(|| source.find("</w:body>").unwrap());
        let target = if nested {
            r#"<w:p><w:sdt><w:sdtPr><w:tag w:val="outer"/></w:sdtPr><w:sdtContent><w:r><w:t>prefix</w:t></w:r><w:sdt><w:sdtPr><w:tag w:val="inner"/></w:sdtPr><w:sdtContent><w:r><w:t>left</w:t></w:r><w:r><w:t>CONTROL TARGET</w:t></w:r><w:r><w:t>right</w:t></w:r></w:sdtContent></w:sdt><w:r><w:t>suffix</w:t></w:r></w:sdtContent></w:sdt><keep:opaque xmlns:keep="urn:producer" keep:flag="unchanged"/></w:p>"#
        } else {
            r#"<w:sdt><w:sdtPr><w:tag w:val="block"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>CONTROL TARGET</w:t></w:r><keep:opaque xmlns:keep="urn:producer" keep:flag="unchanged"/></w:p></w:sdtContent></w:sdt>"#
        };
        let body = format!("{}{target}", &source[start..end]);
        fx292_import_body(seed, &body, false, "")
    }

    #[test]
    fn fx292_moves_complete_thread_to_block_control() {
        let mut document = fx292_control_destination(false);
        let target = fx292_exact_run_range(&document, "CONTROL TARGET");
        fx292_move_to_unique_target(&mut document, target, "CONTROL TARGET");
        let main = String::from_utf8(
            document
                .package
                .get_part(&document.doc_part_name)
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        assert!(main.contains(r#"<keep:opaque xmlns:keep="urn:producer" keep:flag="unchanged"/>"#));
    }

    #[test]
    fn fx292_moves_complete_thread_inside_nested_inline_control() {
        let mut document = fx292_control_destination(true);
        let target = fx292_exact_run_range(&document, "CONTROL TARGET");
        fx292_move_to_unique_target(&mut document, target, "CONTROL TARGET");
        let main = String::from_utf8(
            document
                .package
                .get_part(&document.doc_part_name)
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        assert!(main.contains(r#"<keep:opaque xmlns:keep="urn:producer" keep:flag="unchanged"/>"#));
    }

    #[test]
    fn fx292_moves_complete_thread_to_multiple_paragraphs() {
        let mut document = fx292_destination_seed();
        document.add_paragraph("FIRST TARGET");
        document.add_paragraph("LAST TARGET");
        let first = fx292_exact_run_range(&document, "FIRST TARGET");
        let last = fx292_exact_run_range(&document, "LAST TARGET");
        let target = StoryRunRange {
            start: first.start,
            end: last.end,
        };
        fx292_move_to_unique_target(&mut document, target, "FIRST TARGET\nLAST TARGET");
        assert!(document.try_remove_content(0).unwrap());
        assert_eq!(document.comments().len(), 2);
    }

    fn fx292_same_paragraph_target(after: bool) {
        let mut document = Document::new();
        document.add_paragraph("BEFORE SOURCE AFTER");
        let root = document
            .add_comment_on_text("SOURCE", 0, "Ada", None, "root", None)
            .unwrap();
        assert_eq!(document.reply_to(root, "Ben", "reply").unwrap(), 1);
        let text = if after { " AFTER" } else { "BEFORE " };
        let target = fx292_exact_run_range(&document, text);
        fx292_move_to_unique_target(&mut document, target, text);
        assert_eq!(document.paragraphs()[0].text(), "BEFORE SOURCE AFTER");
    }

    #[test]
    fn fx292_range_after_removed_reference_runs_rebases_once() {
        fx292_same_paragraph_target(true);
    }
    #[test]
    fn fx292_range_before_removed_reference_runs_keeps_boundary() {
        fx292_same_paragraph_target(false);
    }

    #[test]
    fn fx292_refusal_matrix_keeps_first_errors_and_atomic_source() {
        let mut document = fx292_destination_seed();
        document.add_paragraph("TARGET");
        document.set_header("HEADER");
        let target = fx292_exact_run_range(&document, "TARGET");
        let header = fx292_exact_run_range(&document, "HEADER");
        let mut out_of_range = target.clone();
        out_of_range.start.run_index = usize::MAX;
        out_of_range.end.run_index = usize::MAX;
        let before = document.to_bytes().unwrap();
        let parts = document.package.parts.clone();
        let body = document.document.clone();
        let styles = std::sync::Arc::clone(&document.styles);
        let next = Arc::make_mut(&mut document.identifiers)
            .clone()
            .reserve_comment_id()
            .unwrap();
        for (id, range, expected) in [
            (999, out_of_range.clone(), "unknown comment 999"),
            (
                1,
                out_of_range.clone(),
                "comment 1 is a reply, not a movable root",
            ),
        ] {
            assert_eq!(
                document.move_comment(id, range).unwrap_err().to_string(),
                expected
            );
        }
        assert!(document.move_comment(0, out_of_range).is_err());
        assert!(
            document
                .move_comment(
                    0,
                    StoryRunRange {
                        start: target.start.clone(),
                        end: header.end
                    }
                )
                .is_err()
        );
        assert_eq!(document.to_bytes().unwrap(), before);
        assert_eq!(document.package.parts, parts);
        assert_eq!(document.document, body);
        assert!(std::sync::Arc::ptr_eq(&document.styles, &styles));
        assert_eq!(
            Arc::make_mut(&mut document.identifiers)
                .clone()
                .reserve_comment_id()
                .unwrap(),
            next
        );
        let stale = document.checked_movable_comment(0).unwrap();
        document.add_paragraph("change the current source");
        let before = document.to_bytes().unwrap();
        let current = fx292_exact_run_range(&document, "TARGET");
        assert_eq!(
            document
                .move_story_range(&stale, current)
                .unwrap_err()
                .to_string(),
            "selected comment range is stale"
        );
        assert_eq!(document.to_bytes().unwrap(), before);
    }

    #[test]
    fn fx292_local_reference_alias_payload_and_unrelated_source_survive() {
        let mut seed = fx292_destination_seed();
        assert_eq!(
            seed.add_comment_on_text("SOURCE", 0, "Other", None, "unrelated", None)
                .unwrap(),
            2
        );
        let body = r#"<w:p><w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="1"/><w:commentRangeStart w:id="2"/><w:r><w:t>SOURCE</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:rPr><w:b/></w:rPr><q:commentReference xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:producer" q:id="0" x:keep="root"/></w:r><w:commentRangeEnd w:id="1"/><w:r><w:rPr><w:i/></w:rPr><q:commentReference xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:producer" q:id="1" x:keep="child"/></w:r><w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r><keep:opaque xmlns:keep="urn:producer" keep:flag="unchanged"/></w:p><w:p><w:r><w:t>TARGET</w:t></w:r></w:p>"#;
        let mut document = fx292_import_body(seed, body, false, "");
        for id in [0, 1, 2] {
            assert_eq!(
                document.comment_anchor_text(id).unwrap().as_deref(),
                Some("SOURCE")
            );
        }
        let definitions = fx292_definition_bytes(&mut document);
        document.move_comment_to_text(0, "TARGET", 0).unwrap();
        for id in [0, 1] {
            assert_eq!(
                document.comment_anchor_text(id).unwrap().as_deref(),
                Some("TARGET")
            );
        }
        assert_eq!(
            document.comment_anchor_text(2).unwrap().as_deref(),
            Some("SOURCE")
        );
        assert_eq!(fx292_definition_bytes(&mut document), definitions);
        let xml = String::from_utf8(
            document
                .package
                .get_part(&document.doc_part_name)
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        assert!(xml.contains(r#"x:keep="root""#) && xml.contains(r#"x:keep="child""#));
        assert!(xml.contains(r#"<keep:opaque xmlns:keep="urn:producer" keep:flag="unchanged"/>"#));
        let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
        assert_eq!(
            reopened.comment_anchor_text(1).unwrap().as_deref(),
            Some("TARGET")
        );
        assert_eq!(
            reopened.comment_anchor_text(2).unwrap().as_deref(),
            Some("SOURCE")
        );
    }

    #[test]
    fn issue434_root_moves_keep_crossing_replies_and_generic_pairing_strict() {
        for reply_count in [1, 3] {
            let mut document = Document::new();
            document.add_paragraph("SOURCE");
            document.add_paragraph("TARGET TARGET");
            let root = document
                .add_comment_on_text("SOURCE", 0, "Ada", Some("A"), "root", None)
                .unwrap();
            let mut replies = Vec::new();
            for _ in 0..reply_count {
                replies.push(
                    document
                        .reply_to_with_initials(root, "Ben", Some("B"), "reply", None)
                        .unwrap(),
                );
            }
            document.resolve_comment(root, true).unwrap();
            assert!(document.story_ranges().is_err());
            document.flush_to_package(None).unwrap();
            let comments_part = document.comments_part_name.clone().unwrap();
            let extended_part = document.comments_extended_part_name.clone().unwrap();
            let original_comments = document.package.get_part(&comments_part).unwrap().to_vec();
            let original_extended = document.package.get_part(&extended_part).unwrap().to_vec();
            let location = document.paragraph_story_location(1).unwrap().unwrap();
            let target = StoryRunRange {
                start: StoryRunPosition {
                    location: location.clone(),
                    run_index: 0,
                },
                end: StoryRunPosition {
                    location,
                    run_index: 1,
                },
            };
            document.move_comment(root, target.clone()).unwrap();
            assert_eq!(
                document.comment_anchor_text(root).unwrap().as_deref(),
                Some("TARGET TARGET")
            );
            assert_eq!(
                document.package.get_part(&comments_part).unwrap(),
                original_comments
            );
            assert_eq!(
                document.package.get_part(&extended_part).unwrap(),
                original_extended
            );
            eprintln!("F292 range root move and immutable definitions succeed");
            for reply in &replies {
                assert_eq!(
                    document.comment_anchor_text(*reply).unwrap().as_deref(),
                    Some("TARGET TARGET")
                );
            }
            document.move_comment_to_text(root, "TARGET", 1).unwrap();
            assert_eq!(
                document.comment_anchor_text(root).unwrap().as_deref(),
                Some("TARGET")
            );
            let before = document.to_bytes().unwrap();
            assert_eq!(
                document.package.get_part(&comments_part).unwrap(),
                original_comments
            );
            assert_eq!(
                document.package.get_part(&extended_part).unwrap(),
                original_extended
            );
            for id in [999, replies[0]] {
                assert!(document.move_comment(id, target.clone()).is_err());
                assert_eq!(document.to_bytes().unwrap(), before);
            }
            assert!(document.move_comment_to_text(root, "absent", 0).is_err());
            assert_eq!(document.to_bytes().unwrap(), before);
            let mut invalid = document.comment_anchor(root).unwrap().unwrap();
            invalid.end.run_index = usize::MAX;
            assert!(document.move_comment(root, invalid).is_err());
            assert_eq!(document.to_bytes().unwrap(), before);
            if reply_count > 1 {
                assert!(document.story_ranges().is_err());
            }
            let reopened = Document::from_bytes(&before).unwrap();
            assert_eq!(
                reopened.comment_anchor_text(root).unwrap().as_deref(),
                Some("TARGET")
            );
            for reply in replies {
                assert_eq!(
                    reopened.comment_anchor_text(reply).unwrap().as_deref(),
                    Some("TARGET")
                );
            }
        }
    }

    #[test]
    fn fx268_reply_shares_actual_endpoint_and_refreshed_owner_sources() {
        let mut seed = Document::new();
        for text in ["neighbor", "ANCHOR", "after"] {
            seed.add_paragraph(text);
        }
        let root = seed
            .add_comment_on_text("ANCHOR", 0, "Ada", None, "root", None)
            .unwrap();
        let mut reference = seed.clone_for_staging();
        crate::document::REPLY_FORCE_LEGACY_SOURCE_READS.set(true);
        let old = reference.reply_to(root, "Ben", "reply").unwrap();
        crate::document::REPLY_FORCE_LEGACY_SOURCE_READS.set(false);
        crate::document::REPLY_SOURCE_READS.set(Some([0; 2]));
        let reply = seed.reply_to(root, "Ben", "reply").unwrap();
        let work = crate::document::REPLY_SOURCE_READS.replace(None).unwrap();
        assert_eq!(reply, old);
        assert_eq!(seed.package.parts, reference.package.parts);
        assert_eq!(
            seed.comment_anchor(reply).unwrap(),
            reference.comment_anchor(old).unwrap()
        );
        assert_eq!(
            seed.comment_anchor_text(reply).unwrap().as_deref(),
            Some("ANCHOR")
        );
        let reopened = Document::from_bytes(&seed.to_bytes().unwrap()).unwrap();
        assert_eq!(reopened.comments().len(), 2);
        assert_eq!(
            reopened.comment_anchor_text(reply).unwrap().as_deref(),
            Some("ANCHOR")
        );
        assert_eq!(
            work,
            [1, 1],
            "actual endpoint and post-refresh source preparations: {work:?}"
        );
    }

    #[test]
    fn fx285_reply_refresh_direct_main_reuses_one_layout_evaluation() {
        let mut observed = Vec::new();
        for paragraphs in [25, 100] {
            let mut document = Document::new();
            let target = paragraphs / 2;
            for index in 0..paragraphs {
                document.add_paragraph(if index == target {
                    "ANCHOR"
                } else {
                    "neighbor"
                });
            }
            let root = document
                .add_comment_on_text("ANCHOR", 0, "Ada", None, "root", None)
                .unwrap();
            let mut reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
            for (receiver, seed) in [("authored", &mut document), ("reopened", &mut reopened)] {
                let date = Some("2026-09-29T10:45:00Z");
                crate::document::REPLY_REFRESH_LAYOUT_WORK.set(Some([0; 3]));
                let reply = seed
                    .reply_to_with_initials(root, "Ben", Some("B"), "one\ntwo", date)
                    .unwrap();
                let work = crate::document::REPLY_REFRESH_LAYOUT_WORK
                    .replace(None)
                    .unwrap();
                assert_eq!((root, reply), (0, 1));
                let part = seed.doc_part_name.clone();
                assert_eq!(
                    issue434_reply_markers(seed, &part),
                    [(0, 0), (0, 1), (1, 0), (2, 0), (1, 1), (2, 1)]
                );
                let result = Document::from_bytes(&seed.to_bytes().unwrap()).unwrap();
                let comments = result.comments();
                assert_eq!(comments.len(), 2);
                assert_eq!(comments[0].author(), Some("Ada"));
                assert_eq!(comments[1].author(), Some("Ben"));
                assert_eq!(comments[1].initials(), Some("B"));
                assert_eq!(comments[1].date(), date);
                assert_eq!(comments[1].parent_id(), Some(root));
                assert_eq!(comments[1].text(), "one\ntwo");
                assert_eq!(
                    comments[1].anchor_text().unwrap().as_deref(),
                    Some("ANCHOR")
                );
                assert_eq!(result.paragraphs().len(), paragraphs);
                assert_eq!(result.paragraphs()[target - 1].text(), "neighbor");
                assert_eq!(result.paragraphs()[target + 1].text(), "neighbor");
                observed.push((paragraphs, receiver, work));
            }
        }
        assert_eq!(
            observed,
            [
                (25, "authored", [1, 1, 1]),
                (25, "reopened", [1, 1, 1]),
                (100, "authored", [1, 1, 1]),
                (100, "reopened", [1, 1, 1]),
            ],
            "post-write main layout evaluations, refreshed sources and strict owner checks"
        );
    }

    #[test]
    fn fx268_reply_distinct_endpoints_keep_both_reads_and_shared_refresh() {
        let mut document = Document::new();
        document.add_paragraph("first");
        document.add_paragraph("second");
        let positions = document
            .story_range_paragraphs()
            .unwrap()
            .into_iter()
            .filter(|(location, _)| location.story().kind() == crate::StoryKind::Body)
            .map(|(location, _)| location)
            .collect::<Vec<_>>();
        let root = document
            .add_story_comment(
                StoryRunRange {
                    start: StoryRunPosition {
                        location: positions[0].clone(),
                        run_index: 0,
                    },
                    end: StoryRunPosition {
                        location: positions[1].clone(),
                        run_index: 1,
                    },
                },
                "Ada",
                None,
                "root",
            )
            .unwrap();
        let mut old = document.clone_for_staging();
        crate::document::REPLY_FORCE_LEGACY_SOURCE_READS.set(true);
        let old_reply = old.reply_to(root, "Ben", "reply").unwrap();
        crate::document::REPLY_FORCE_LEGACY_SOURCE_READS.set(false);
        crate::document::REPLY_SOURCE_READS.set(Some([0; 2]));
        let reply = document.reply_to(root, "Ben", "reply").unwrap();
        let work = crate::document::REPLY_SOURCE_READS.replace(None).unwrap();
        assert_eq!(reply, old_reply);
        assert_eq!(document.package.parts, old.package.parts);
        assert_eq!(
            document.comment_anchor(reply).unwrap(),
            old.comment_anchor(old_reply).unwrap()
        );
        assert_eq!(
            work,
            [2, 1],
            "distinct endpoint qualification must remain independent"
        );
    }

    #[test]
    fn fx268_reply_refreshed_owner_keeps_complete_discovery_errors() {
        let mut document = Document::new();
        document.add_paragraph("body");
        document.set_header("header");
        document.flush_to_package(None).unwrap();
        let body = document
            .stories()
            .unwrap()
            .into_iter()
            .find(|story| story.kind() == crate::StoryKind::Body)
            .unwrap();
        let expected = document.story_owner_span(&body).unwrap();
        assert_eq!(
            document
                .refreshed_story_owner_span(&body, None)
                .unwrap()
                .unwrap(),
            expected
        );
        let part = document
            .package
            .parts
            .keys()
            .find(|name| name.contains("header") && name.ends_with(".xml"))
            .unwrap()
            .clone();
        document
            .package
            .set_part(&part, b"<w:hdr xmlns:w='unterminated".to_vec());
        let old = document.stories().unwrap_err().to_string();
        assert_eq!(
            document
                .refreshed_story_owner_span(&body, None)
                .unwrap_err()
                .to_string(),
            old
        );
    }

    #[test]
    fn fx268_reply_parent_read_uses_one_all_paragraph_factory_pass() {
        let mut document = Document::new();
        for text in ["neighbor one", "ANCHOR", "neighbor two"] {
            document.add_paragraph(text);
        }
        let root = document
            .add_comment_on_text("ANCHOR", 0, "Ada", None, "root", None)
            .unwrap();
        COMMENT_PARENT_READ_COUNTS.with(|counts| counts.set(Some([0; 2])));
        let reply = document.reply_to(root, "Ben", "reply").unwrap();
        let work = COMMENT_PARENT_READ_COUNTS.with(|counts| counts.replace(None).unwrap());
        assert!(!COMMENT_PARENT_READ_ACTIVE.with(std::cell::Cell::get));
        assert_eq!(
            document.comment_anchor_text(reply).unwrap().as_deref(),
            Some("ANCHOR")
        );
        let bytes = document.to_bytes().unwrap();
        let reopened = Document::from_bytes(&bytes).unwrap();
        assert_eq!(
            reopened.comment_anchor_text(reply).unwrap().as_deref(),
            Some("ANCHOR")
        );
        assert_eq!(reopened.comments().len(), 2);
        // Q4351: only the parent's paragraph value is read, not its neighbours,
        // with the root comment's own paragraph, since the comments part is
        // read whole.
        assert_eq!(work[1], 2, "actual parent paragraph value reads: {work:?}");
        assert_eq!(
            work[0], 1,
            "actual pre-ID all-paragraph factory passes: {work:?}"
        );
    }

    #[test]
    fn fx268_reply_prepared_parent_read_equals_old_second_flush() {
        for mode in 0..4 {
            let mut document = Document::new();
            document.add_paragraph("ANCHOR");
            document.add_paragraph("neighbor");
            let root = if mode == 2 {
                let at = document.paragraph_story_location(0).unwrap().unwrap();
                document.create_endnote(&at, "related anchor").unwrap();
                let location = document
                    .story_range_paragraphs()
                    .unwrap()
                    .into_iter()
                    .find(|(location, _)| location.story().kind() == crate::StoryKind::Endnote)
                    .unwrap()
                    .0;
                document
                    .add_story_comment(
                        StoryRunRange {
                            start: StoryRunPosition {
                                location: location.clone(),
                                run_index: 0,
                            },
                            end: StoryRunPosition {
                                location,
                                run_index: 1,
                            },
                        },
                        "Ada",
                        None,
                        "root",
                    )
                    .unwrap()
            } else {
                document
                    .add_comment_on_text("ANCHOR", 0, "Ada", None, "root", None)
                    .unwrap()
            };
            if mode == 3 {
                document.flush_to_package(None).unwrap();
                let part = document.doc_part_name.clone();
                let raw =
                    String::from_utf8(document.package.get_part(&part).unwrap().to_vec()).unwrap();
                document.package.set_part(
                    &part,
                    raw.replace("w:", "q:")
                        .replace("xmlns:w=", "xmlns:q=")
                        .into_bytes(),
                );
                let mut bytes = std::io::Cursor::new(Vec::new());
                document.package.write_to(&mut bytes).unwrap();
                document = Document::from_bytes(bytes.get_ref()).unwrap();
            }
            document.add_paragraph("unsaved current paragraph");
            if mode != 0 {
                document
                    .add_paragraph("rich ")
                    .add_run("")
                    .add_field(r#"DATE \@ "yyyy""#, "2026")
                    .unwrap();
                let complex = format!(
                    r#"<w:p xmlns:w="{}"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>QUOTE "constant"</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>rich cached</w:t></w:r><w:r><w:tab/><w:t>tail</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
                    rdocx_oxml::namespace::W_NS
                );
                let complex = CT_P::from_xml_fragment(complex.as_bytes()).unwrap();
                assert!(complex.runs.iter().flat_map(|run| &run.content).any(|content| {
                    matches!(content, RunContent::Field(field) if field.is_complex() && field.cached_result.contains("rich cached") && field.cached_result.contains("tail"))
                }));
                *document.add_paragraph("").inner = complex;
                let raw = format!(
                    r#"<w:p xmlns:w="{}"><w:ins w:id="77" w:author="Reviewer" w:date="2026-01-01T00:00:00Z"><w:r><w:t>tracked unrelated</w:t></w:r></w:ins></w:p>"#,
                    rdocx_oxml::namespace::W_NS
                );
                *document.add_paragraph("").inner =
                    CT_P::from_xml_fragment(raw.as_bytes()).unwrap();
            }
            // Actual first producer, then the predecessor's extra cloned flush.
            document.flush_to_package(None).unwrap();
            let mut old_source = document.clone_for_staging();
            old_source.flush_to_package(None).unwrap();
            assert_eq!(
                document.package.parts, old_source.package.parts,
                "mode={mode}"
            );
            // The reply's parent-only read projects as the complete read does.
            let current =
                CommentAnchorRead::from_prepared(&document, AnchorReadScope::Parent(root)).unwrap();
            let old = CommentAnchorRead::from_prepared(
                &old_source,
                AnchorReadScope::Complete(Some(root)),
            )
            .unwrap();
            let current_anchor = current.project(root).unwrap();
            let old_anchor = old.project(root).unwrap();
            assert_eq!(current_anchor, old_anchor, "mode={mode}");
            assert_eq!(
                current
                    .reply_boundary(root, current_anchor.0.as_ref().unwrap())
                    .unwrap(),
                old.reply_boundary(root, old_anchor.0.as_ref().unwrap())
                    .unwrap(),
                "mode={mode}",
            );
            drop((current, old));
            let mut legacy = document.clone_for_staging();
            crate::document::REPLY_FORCE_LEGACY_SOURCE_READS.set(true);
            let legacy_reply = legacy.reply_to(root, "Ben", "reply").unwrap();
            crate::document::REPLY_FORCE_LEGACY_SOURCE_READS.set(false);
            let reply = document.reply_to(root, "Ben", "reply").unwrap();
            assert_eq!(reply, legacy_reply, "mode={mode}");
            assert_eq!(document.package.parts, legacy.package.parts, "mode={mode}");
            assert_eq!(
                document.comment_anchor(reply).unwrap(),
                legacy.comment_anchor(legacy_reply).unwrap(),
                "mode={mode}"
            );
            assert_eq!(
                document.comment_anchor_text(reply).unwrap(),
                current_anchor.1
            );
        }
    }

    #[test]
    fn fx285_reply_skips_unrelated_malformed_paragraph_in_the_parent_owner() {
        // The parent's header owner overlaps its markers, so all its paragraphs
        // are listed, but only the parent's paragraph bounds are closed and
        // read. Paragraphs before and after the parent in the same owner and
        // flow, one of them typed malformed, are neither closed nor read and do
        // not refuse the reply. A typed malformed paragraph between the
        // parent's start and end paragraphs is read and still refuses.
        let mut document = Document::new();
        document.add_paragraph("body");
        document.set_header("header anchor");
        let root = f293_imported_header_root(&mut document, "root");
        document.flush_to_package(None).unwrap();
        let header = document
            .package
            .parts
            .keys()
            .find(|name| name.contains("header") && name.ends_with(".xml"))
            .unwrap()
            .clone();
        let raw = String::from_utf8(document.package.get_part(&header).unwrap().to_vec()).unwrap();
        let end = raw.rfind("</w:p>").unwrap() + "</w:p>".len();
        let bad = r#"<w:p><w:r><w:rPr><w:sz w:val="x"/></w:rPr><w:t>bad</w:t></w:r></w:p>"#;
        let mut source = raw.clone();
        source.insert_str(
            end,
            &format!("<w:p><w:r><w:t>between</w:t></w:r></w:p>{bad}"),
        );
        let first = ["<w:p>", "<w:p "]
            .iter()
            .filter_map(|tag| source.find(tag))
            .min()
            .unwrap();
        source.insert_str(first, "<w:p><w:r><w:t>before</w:t></w:r></w:p>");
        // The parent split over three paragraphs around the malformed one.
        let mut spanning = raw.clone();
        let range_end = spanning.find("<w:commentRangeEnd").unwrap();
        spanning.insert_str(range_end, &format!("</w:p>{bad}<w:p>"));
        let mut split = document.clone_for_staging();
        split.package.set_part(&header, spanning.into_bytes());
        let anchor_error = split.comment_anchor(root).unwrap_err().to_string();
        assert_eq!(
            anchor_error,
            "OXML parsing error: invalid value: w:sz/@w:val \"x\" is not an integer measurement"
        );
        let before = split.to_bytes().unwrap();
        assert_eq!(
            split
                .reply_to(root, "Ben", "reply")
                .unwrap_err()
                .to_string(),
            anchor_error
        );
        assert_eq!(split.to_bytes().unwrap(), before);
        document
            .package
            .set_part(&header, source.clone().into_bytes());
        let read =
            CommentAnchorRead::from_prepared(&document, AnchorReadScope::Parent(root)).unwrap();
        let header_paragraphs = read
            .paragraphs
            .iter()
            .filter(|paragraph| paragraph.0.story().kind() == crate::StoryKind::Header)
            .map(|paragraph| (paragraph.1.is_some(), !paragraph.3.is_empty()))
            .collect::<Vec<_>>();
        assert_eq!(
            header_paragraphs,
            [(false, false), (true, true), (false, false), (false, false)]
        );
        let parent = read.project(root).unwrap().0.unwrap();
        assert!(read.reply_boundary(root, &parent).is_ok());
        drop(read);
        assert_eq!(
            document.comment_anchor(root).unwrap_err().to_string(),
            "OXML parsing error: invalid value: w:sz/@w:val \"x\" is not an integer measurement"
        );
        let before = document.to_bytes().unwrap();
        assert_eq!(
            document
                .reply_to(root, "Ben", "reply")
                .unwrap_err()
                .to_string(),
            F293_EXCLUDED_ANCHOR
        );
        assert_eq!(document.to_bytes().unwrap(), before);
        // Only the parent's own markers bound the read. A typed malformed
        // paragraph inside another comment's header range lies outside the
        // range of a body parent, so it does not refuse a reply to that parent.
        let mut other = Document::new();
        other.add_paragraph("body");
        other.set_header("header anchor");
        let header_comment = f293_imported_header_root(&mut other, "other");
        let body_root = other
            .add_comment_on_text("body", 0, "Ada", None, "root", None)
            .unwrap();
        other.flush_to_package(None).unwrap();
        let header = other
            .package
            .parts
            .keys()
            .find(|name| name.contains("header") && name.ends_with(".xml"))
            .unwrap()
            .clone();
        let mut raw = String::from_utf8(other.package.get_part(&header).unwrap().to_vec()).unwrap();
        let range_end = raw.find("<w:commentRangeEnd").unwrap();
        raw.insert_str(range_end, &format!("</w:p>{bad}<w:p>"));
        other.package.set_part(&header, raw.into_bytes());
        assert_eq!(
            other
                .comment_anchor(header_comment)
                .unwrap_err()
                .to_string(),
            "OXML parsing error: invalid value: w:sz/@w:val \"x\" is not an integer measurement"
        );
        let reply = other.reply_to(body_root, "Ben", "reply").unwrap();
        other.flush_to_package(None).unwrap();
        let saved = String::from_utf8(other.package.get_part(&header).unwrap().to_vec()).unwrap();
        assert!(saved.contains(r#"<w:sz w:val="x"/>"#));
        let reopened = Document::from_bytes(&other.to_bytes().unwrap()).unwrap();
        let saved_reply = reopened
            .comments()
            .into_iter()
            .find(|comment| comment.id() == reply)
            .unwrap();
        assert_eq!(saved_reply.parent_id(), Some(body_root));
    }

    #[test]
    fn fx285_reply_parent_read_keeps_model_hints_past_unread_paragraphs() {
        // The parent read leaves the paragraph before the parent's range
        // unread, but still advances the model hint past it, so each
        // paragraph in the range keeps its own hint. A second read then
        // reuses the value the first proved for the plain middle paragraph,
        // one hit, where a misaligned hint would miss.
        let mut document = Document::new();
        for text in ["before", "start", "middle", "end"] {
            document.add_paragraph(text);
        }
        let root = document
            .add_comment_on_text("start", 0, "Ada", None, "root", None)
            .unwrap();
        document.flush_to_package(None).unwrap();
        let main = String::from_utf8(
            document
                .package
                .get_part(&document.doc_part_name)
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        let end = format!(
            r#"<w:commentRangeEnd w:id="{root}"/><w:r><w:commentReference w:id="{root}"/></w:r>"#
        );
        assert_eq!(main.matches(&end).count(), 1);
        let main = main.replace(&end, "").replace(
            "<w:t>end</w:t></w:r></w:p>",
            &format!("<w:t>end</w:t></w:r>{end}</w:p>"),
        );
        let part = document.doc_part_name.clone();
        document.package.set_part(&part, main.into_bytes());
        let mut bytes = std::io::Cursor::new(Vec::new());
        document.package.write_to(&mut bytes).unwrap();
        let document = Document::from_bytes(bytes.get_ref()).unwrap();
        let read = || {
            let read =
                CommentAnchorRead::from_prepared(&document, AnchorReadScope::Parent(root)).unwrap();
            read.paragraphs
                .iter()
                .filter(|paragraph| paragraph.0.story().kind() == crate::StoryKind::Body)
                .map(|paragraph| paragraph.1.is_some())
                .collect::<Vec<_>>()
        };
        let work = || crate::document::STANDALONE_VALUE_WORK.with(std::cell::Cell::get);
        crate::document::STANDALONE_VALUE_WORK.with(|work| work.set([0; 5]));
        assert_eq!(read(), [false, true, true, true]);
        let first = work();
        assert_eq!(read(), [false, true, true, true]);
        let second = work();
        assert_eq!(first[1], 0);
        assert_eq!(second[1], 1, "{first:?} then {second:?}");
    }

    #[test]
    fn fx285_reply_encoded_alias_reference_after_the_parent_still_refuses() {
        // A header declares an alias whose Word URI is character encoded. The
        // raw marker scan does not resolve it, so a second reference to the
        // parent through that alias lies outside the marker bounds. The
        // decoded closing sees it, and the complete read refuses. A tokenizer
        // pass sends the parent read to the complete read whenever a namespace
        // declaration value holds a reference. The decoys put `xmlns"` in an
        // attribute value, text, a comment, CDATA or a processing instruction
        // ahead of the declaration, where a byte search for declarations would
        // pair the wrong quotes. The default namespace case declares the URI
        // as `xmlns` on the reference itself.
        let build = |encoded: bool, decoy: &str| {
            let mut document = Document::new();
            document.add_paragraph("body");
            document.set_header("header anchor");
            let root = f293_imported_header_root(&mut document, "root");
            document.flush_to_package(None).unwrap();
            let header = document
                .package
                .parts
                .keys()
                .find(|name| name.contains("header") && name.ends_with(".xml"))
                .unwrap()
                .clone();
            let raw =
                String::from_utf8(document.package.get_part(&header).unwrap().to_vec()).unwrap();
            let uri = if encoded {
                rdocx_oxml::namespace::W_NS.replace("2006", "200&#54;")
            } else {
                rdocx_oxml::namespace::W_NS.to_string()
            };
            let reference = format!(r#"<w:r><q:commentReference q:id="{root}"/></w:r>"#);
            let declared = format!(r#"<w:p xmlns:q="{uri}">{reference}</w:p>"#);
            let mut source = raw.clone();
            let added = match decoy {
                "root" => {
                    let root_end = source.find("<w:hdr").unwrap() + "<w:hdr".len();
                    source.insert_str(root_end, &format!(r#" xmlns:q="{uri}""#));
                    format!("<w:p>{reference}</w:p>")
                }
                "attribute value" => format!(
                    r#"<w:p xmlns:x="urn:x" x:note="xmlns" xmlns:q="{uri}">{reference}</w:p>"#
                ),
                "text" => format!(r#"<w:p><w:r><w:t>xmlns"</w:t></w:r></w:p>{declared}"#),
                "comment" => {
                    format!(r#"<w:p><!--xmlns"--><w:r><w:t>c</w:t></w:r></w:p>{declared}"#)
                }
                "CDATA" => {
                    format!(r#"<w:p><w:r><w:t><![CDATA[xmlns"]]></w:t></w:r></w:p>{declared}"#)
                }
                "default namespace" => format!(
                    r#"<w:p><w:r><commentReference xmlns="{uri}" w:id="{root}"/></w:r></w:p>"#
                ),
                _ => format!(r#"<w:p><?x xmlns"?><w:r><w:t>c</w:t></w:r></w:p>{declared}"#),
            };
            let end = source.rfind("</w:p>").unwrap() + "</w:p>".len();
            source.insert_str(end, &added);
            document.package.set_part(&header, source.into_bytes());
            (document, root)
        };
        for decoy in [
            "root",
            "attribute value",
            "text",
            "comment",
            "CDATA",
            "processing instruction",
            "default namespace",
        ] {
            for encoded in [false, true] {
                let (mut document, root) = build(encoded, decoy);
                let before = document.package.parts.clone();
                let error = document
                    .reply_to(root, "Ben", "reply")
                    .unwrap_err()
                    .to_string();
                // Unencoded, the raw scan sees the second reference itself.
                let expected = if encoded {
                    format!("comment id {root} has no range to reply to")
                } else {
                    format!("comment {root} has duplicate or unmatched source markers")
                };
                assert_eq!(error, expected, "{decoy} {encoded}");
                assert_eq!(document.package.parts, before, "{decoy} {encoded}");
            }
        }
    }

    #[test]
    fn fx285_reply_typed_fault_in_a_nested_flow_inside_the_parent_paragraph_still_refuses() {
        // A text box is its own flow, so the per flow bounds alone never
        // close it. A flow whose holder starts inside a closed paragraph is
        // closed whole, at any depth, so a typed fault in a text box inside
        // the parent's range, in a table cell of that text box, or in a text
        // box after the reference in the parent's paragraph refuses as the
        // base does, with unchanged bytes. A text box in a separate paragraph
        // after the parent's lies outside the bounds and is accepted, and a
        // well formed text box in the range keeps the reply working. A well
        // formed text box in the range ends before a faulty one after the
        // reference in the same paragraph, so only the furthest end among the
        // paragraphs before the faulty box, the parent's own, shows it is
        // nested, and a check of the last of them alone would accept the
        // reply. A header text box that holds the parent's whole paragraph
        // after a faulty paragraph overlaps the reach, so only the whole flow
        // rule for owners inside the reach closes the faulty paragraph before
        // the first marker. When the range ends a paragraph after its start,
        // the paragraph holding the first marker starts before it, so only
        // the first marker, not the last, shows the marker check that the
        // faulty run in that paragraph is in range.
        let bad = r#"<w:p><w:r><w:rPr><w:sz w:val="x"/></w:rPr><w:t>tb</w:t></w:r></w:p>"#;
        let fine = "<w:p><w:r><w:t>fine</w:t></w:r></w:p>";
        let text_box = |inner: &str| {
            format!(
                r#"<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent>{inner}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"#
            )
        };
        let refusal =
            "OXML parsing error: invalid value: w:sz/@w:val \"x\" is not an integer measurement";
        let cases = [
            ("in range", text_box(bad), Some(refusal)),
            (
                "in range, table cell",
                text_box(&format!(
                    "<w:tbl><w:tr><w:tc>{bad}</w:tc></w:tr></w:tbl><w:p/>"
                )),
                Some(refusal),
            ),
            ("after the reference", text_box(bad), Some(refusal)),
            (
                "in range, well formed, and after the reference",
                text_box(bad),
                Some(refusal),
            ),
            (
                "next paragraph",
                format!("<w:p>{}</w:p>", text_box(bad)),
                None,
            ),
            ("in range, well formed", text_box(fine), None),
            (
                "a two paragraph range, the fault in its start paragraph",
                r#"<w:r><w:rPr><w:sz w:val="x"/></w:rPr><w:t>f</w:t></w:r></w:p><w:p>"#.to_string(),
                Some(refusal),
            ),
            (
                "the parent's own text box, before its paragraph",
                String::new(),
                Some(refusal),
            ),
        ];
        for (placement, added, expected) in cases {
            let mut document = Document::new();
            document.add_paragraph("body");
            document.set_header("header anchor");
            let root = f293_imported_header_root(&mut document, "root");
            document.flush_to_package(None).unwrap();
            let header = document
                .package
                .parts
                .keys()
                .find(|name| name.contains("header") && name.ends_with(".xml"))
                .unwrap()
                .clone();
            let mut source =
                String::from_utf8(document.package.get_part(&header).unwrap().to_vec()).unwrap();
            let at = match placement {
                "after the reference" | "in range, well formed, and after the reference" => {
                    source.rfind("</w:p>").unwrap()
                }
                "next paragraph" => source.rfind("</w:p>").unwrap() + "</w:p>".len(),
                _ => {
                    let start = source.find("<w:commentRangeStart").unwrap();
                    start + source[start..].find("/>").unwrap() + "/>".len()
                }
            };
            if placement == "the parent's own text box, before its paragraph" {
                // The parent's paragraph moves into a text box after the
                // faulty paragraph, inside a new paragraph of the header.
                let start = source
                    .find("<w:p>")
                    .or_else(|| source.find("<w:p "))
                    .unwrap();
                let end = source.rfind("</w:p>").unwrap() + "</w:p>".len();
                let inner = format!("{bad}{}", &source[start..end]);
                source = format!(
                    "{}<w:p>{}</w:p>{}",
                    &source[..start],
                    text_box(&inner),
                    &source[end..]
                );
            } else {
                source.insert_str(at, &added);
            }
            if placement == "in range, well formed, and after the reference" {
                let start = source.find("<w:commentRangeStart").unwrap();
                let at = start + source[start..].find("/>").unwrap() + "/>".len();
                source.insert_str(at, &text_box(fine));
            }
            document.package.set_part(&header, source.into_bytes());
            let mut bytes = std::io::Cursor::new(Vec::new());
            document.package.write_to(&mut bytes).unwrap();
            let mut opened = Document::from_bytes(bytes.get_ref()).unwrap();
            let before = opened.to_bytes().unwrap();
            let result = opened.reply_to(root, "Ben", "reply");
            match expected {
                Some(message) => {
                    assert_eq!(result.unwrap_err().to_string(), message, "{placement}");
                    assert_eq!(opened.to_bytes().unwrap(), before, "{placement}");
                }
                None => {
                    let read =
                        CommentAnchorRead::from_prepared(&opened, AnchorReadScope::Parent(root))
                            .unwrap();
                    let parent = read.project(root).unwrap().0.unwrap();
                    assert!(read.reply_boundary(root, &parent).is_ok(), "{placement}");
                    assert_eq!(
                        result.unwrap_err().to_string(),
                        F293_EXCLUDED_ANCHOR,
                        "{placement}"
                    );
                    assert_eq!(opened.to_bytes().unwrap(), before, "{placement}");
                }
            }
        }
    }

    #[test]
    fn fx285_reply_typed_fault_in_a_footnote_or_endnote_still_refuses() {
        // A save re-reads the footnote part through its typed model, so a
        // typed fault there is not kept verbatim, and a reply that skipped it
        // would succeed on a document it cannot save. Endnote parts are read
        // whole as a precaution. Every paragraph of a footnote or endnote part
        // is read, so the reply refuses as the base does, with the package
        // unchanged, whether the note is referenced from the parent's
        // paragraph or from another one.
        let bad = r#"<w:p><w:r><w:rPr><w:sz w:val="x"/></w:rPr><w:t>z</w:t></w:r></w:p>"#;
        for endnote in [false, true] {
            for referenced_from_parent in [true, false] {
                let mut document = Document::new();
                document.add_paragraph("anchor text");
                document.add_paragraph("other text");
                let root = document
                    .add_comment_on_text("anchor text", 0, "Ada", None, "root", None)
                    .unwrap();
                let needle = if referenced_from_parent {
                    "anchor"
                } else {
                    "other"
                };
                let location = document
                    .story_range_paragraphs()
                    .unwrap()
                    .into_iter()
                    .find(|(location, xml)| {
                        location.story().kind() == crate::StoryKind::Body
                            && String::from_utf8_lossy(xml).contains(needle)
                    })
                    .unwrap()
                    .0;
                if endnote {
                    document.create_endnote(&location, "NOTETEXT").unwrap();
                } else {
                    document.create_footnote(&location, "NOTETEXT").unwrap();
                }
                document.flush_to_package(None).unwrap();
                let part = if endnote {
                    "/word/endnotes.xml"
                } else {
                    "/word/footnotes.xml"
                };
                let mut raw =
                    String::from_utf8(document.package.get_part(part).unwrap().to_vec()).unwrap();
                let at = raw.find("NOTETEXT").unwrap();
                let end = at + raw[at..].find("</w:p>").unwrap() + "</w:p>".len();
                raw.insert_str(end, bad);
                document.package.set_part(part, raw.into_bytes());
                let mut bytes = std::io::Cursor::new(Vec::new());
                document.package.write_to(&mut bytes).unwrap();
                let mut opened = Document::from_bytes(bytes.get_ref()).unwrap();
                let before = opened.package.parts.clone();
                let error = opened
                    .reply_to(root, "Ben", "reply")
                    .unwrap_err()
                    .to_string();
                assert_eq!(
                    error,
                    "OXML parsing error: invalid value: w:sz/@w:val \"x\" is not an integer measurement",
                    "{part} {referenced_from_parent}"
                );
                assert_eq!(
                    opened.package.parts, before,
                    "{part} {referenced_from_parent}"
                );
            }
        }
    }

    #[test]
    fn fx285_reply_parent_range_from_a_block_or_row_level_start_reads_every_paragraph_inside() {
        // A commentRangeStart at owner or row level sits outside every
        // paragraph, so the first marker paragraph is the end's. A paragraph
        // that starts between the first and last marker is in bounds too, so a
        // typed fault there gives the base's first error instead of the
        // projection error, with unchanged bytes.
        let bad = r#"<w:p><w:r><w:rPr><w:sz w:val="x"/></w:rPr><w:t>bad</w:t></w:r></w:p>"#;
        let typed =
            "OXML parsing error: invalid value: w:sz/@w:val \"x\" is not an integer measurement";
        for (shape, body, expected) in [
            (
                "block",
                format!(r#"[S]<w:p><w:r><w:t>a</w:t></w:r></w:p>{bad}<w:p><w:r><w:t>b</w:t></w:r>[E][R]</w:p>"#),
                typed.to_string(),
            ),
            (
                "row",
                format!(r#"<w:tbl><w:tr>[S]<w:tc>{bad}</w:tc><w:tc><w:p><w:r><w:t>b</w:t></w:r>[E][R]</w:p></w:tc></w:tr></w:tbl><w:p/>"#),
                typed.to_string(),
            ),
            (
                "block, no fault",
                r#"[S]<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r>[E][R]</w:p>"#.to_string(),
                "OXML parsing error: invalid value: comment ROOT: unmatched or reversed selected end".to_string(),
            ),
        ] {
            let mut document = Document::new();
            document.add_paragraph("body");
            document.set_header("header anchor");
            let root = f293_imported_header_root(&mut document, "root");
            document.flush_to_package(None).unwrap();
            let header = document
                .package
                .parts
                .keys()
                .find(|name| name.contains("header") && name.ends_with(".xml"))
                .unwrap()
                .clone();
            let raw =
                String::from_utf8(document.package.get_part(&header).unwrap().to_vec()).unwrap();
            let open_end = raw.find("<w:hdr").unwrap() + raw[raw.find("<w:hdr").unwrap()..].find('>').unwrap() + 1;
            let close = raw.rfind("</w:hdr>").unwrap();
            let content = body
                .replace("[S]", &format!(r#"<w:commentRangeStart w:id="{root}"/>"#))
                .replace("[E]", &format!(r#"<w:commentRangeEnd w:id="{root}"/>"#))
                .replace(
                    "[R]",
                    &format!(r#"<w:r><w:commentReference w:id="{root}"/></w:r>"#),
                );
            let source = format!("{}{content}{}", &raw[..open_end], &raw[close..]);
            document.package.set_part(&header, source.into_bytes());
            let mut bytes = std::io::Cursor::new(Vec::new());
            document.package.write_to(&mut bytes).unwrap();
            let mut opened = Document::from_bytes(bytes.get_ref()).unwrap();
            let before = opened.to_bytes().unwrap();
            let error = opened
                .reply_to(root, "Ben", "reply")
                .unwrap_err()
                .to_string();
            assert_eq!(error, expected.replace("ROOT", &root.to_string()), "{shape}");
            assert_eq!(opened.to_bytes().unwrap(), before, "{shape}");
        }
    }

    #[test]
    fn fx285_reply_siblings_share_the_relaxed_parent_read() {
        // reply_to_with_date and reply_to_with_initials take the same parent
        // read as reply_to, and the CLI comment reply calls
        // reply_to_with_initials. Beside an unrelated header paragraph with a
        // typed fault, all three reply, where the base refused with the typed
        // error.
        for method in ["reply_to", "reply_to_with_date", "reply_to_with_initials"] {
            let mut document = Document::new();
            document.add_paragraph("anchor text");
            document.set_header("header text");
            let root = document
                .add_comment_on_text("anchor text", 0, "Ada", None, "root", None)
                .unwrap();
            document.flush_to_package(None).unwrap();
            let header = document
                .package
                .parts
                .keys()
                .find(|name| name.contains("header") && name.ends_with(".xml"))
                .unwrap()
                .clone();
            let mut raw =
                String::from_utf8(document.package.get_part(&header).unwrap().to_vec()).unwrap();
            let end = raw.rfind("</w:p>").unwrap() + "</w:p>".len();
            raw.insert_str(
                end,
                r#"<w:p><w:r><w:rPr><w:sz w:val="x"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
            );
            document.package.set_part(&header, raw.into_bytes());
            let mut bytes = std::io::Cursor::new(Vec::new());
            document.package.write_to(&mut bytes).unwrap();
            let mut opened = Document::from_bytes(bytes.get_ref()).unwrap();
            let reply = match method {
                "reply_to" => opened.reply_to(root, "Ben", "reply"),
                "reply_to_with_date" => {
                    opened.reply_to_with_date(root, "Ben", "reply", Some("2026-12-09T12:00:00Z"))
                }
                _ => opened.reply_to_with_initials(
                    root,
                    "Ben",
                    Some("BN"),
                    "reply",
                    Some("2026-12-09T12:00:00Z"),
                ),
            }
            .unwrap();
            let reopened = Document::from_bytes(&opened.to_bytes().unwrap()).unwrap();
            assert_eq!(
                reopened
                    .comments()
                    .into_iter()
                    .find(|comment| comment.id() == reply)
                    .unwrap()
                    .parent_id(),
                Some(root),
                "{method}"
            );
        }
    }

    #[test]
    fn fx285_reply_attribute_and_text_decode_faults_refuse_as_before() {
        // An attribute value that does not decode, or text, CDATA or deleted
        // text that is not UTF-8, is not a typed value fault. The tokenizer
        // pass sends the reply to the complete read, so it refuses with the
        // base's first error, the one comment_anchor gives, with unchanged
        // parts, both in an unrelated header and later in the parent's own
        // header owner.
        let entity = "OXML parsing error: XML error: at 1..6: unrecognized entity `bogus`";
        let utf8 = |index: usize| {
            format!(
                "field instruction decode failed: cannot decode input using UTF-8: invalid utf-8 sequence of 1 bytes from index {index}"
            )
        };
        let cases: [(&str, &[u8], String); 8] = [
            (
                "hyperlink anchor entity",
                b"<w:p><w:hyperlink w:anchor=\"&bogus;\"><w:r><w:t>z</w:t></w:r></w:hyperlink></w:p>",
                entity.to_string(),
            ),
            (
                "unknown attribute entity",
                b"<w:p w:rsidR=\"&bogus;\"><w:r><w:t>z</w:t></w:r></w:p>",
                entity.to_string(),
            ),
            (
                "hyperlink relationship entity",
                b"<w:p><w:hyperlink r:id=\"&bogus;\"><w:r><w:t>z</w:t></w:r></w:hyperlink></w:p>",
                entity.to_string(),
            ),
            (
                "attribute invalid UTF-8",
                b"<w:p><w:pPr><w:pStyle w:val=\"a\xff\"/></w:pPr><w:r><w:t>z</w:t></w:r></w:p>",
                "OXML parsing error: UTF-8 error: invalid utf-8 sequence of 1 bytes from index 1"
                    .to_string(),
            ),
            (
                "text invalid UTF-8",
                b"<w:p><w:r><w:t>a\xff\xfeb</w:t></w:r></w:p>",
                utf8(1),
            ),
            (
                "instrText invalid UTF-8",
                b"<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> PAGE \xff</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>",
                utf8(6),
            ),
            (
                "instrText CDATA invalid UTF-8",
                b"<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText><![CDATA[ PAGE \xff]]></w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>",
                "field instruction CDATA decode failed: cannot decode input using UTF-8: invalid utf-8 sequence of 1 bytes from index 6".to_string(),
            ),
            (
                "delText invalid UTF-8",
                b"<w:p><w:del w:id=\"9\" w:author=\"a\"><w:r><w:delText>\xff</w:delText></w:r></w:del></w:p>",
                utf8(0),
            ),
        ];
        for parent_in_header in [false, true] {
            for (name, fault, expected) in &cases {
                let mut document = Document::new();
                document.add_paragraph("anchor text");
                document.set_header("header text");
                let root = if parent_in_header {
                    f293_imported_header_root(&mut document, "root")
                } else {
                    document
                        .add_comment_on_text("anchor text", 0, "Ada", None, "root", None)
                        .unwrap()
                };
                document.flush_to_package(None).unwrap();
                let header = document
                    .package
                    .parts
                    .keys()
                    .find(|name| name.contains("header") && name.ends_with(".xml"))
                    .unwrap()
                    .clone();
                let mut raw = document.package.get_part(&header).unwrap().to_vec();
                let close = raw
                    .windows(8)
                    .rposition(|window| window == b"</w:hdr>")
                    .unwrap();
                raw.splice(close..close, fault.iter().copied());
                document.package.set_part(&header, raw);
                let mut bytes = std::io::Cursor::new(Vec::new());
                document.package.write_to(&mut bytes).unwrap();
                let mut opened = Document::from_bytes(bytes.get_ref()).unwrap();
                let label = format!("{name}, parent in header {parent_in_header}");
                assert_eq!(
                    opened.comment_anchor(root).unwrap_err().to_string(),
                    *expected,
                    "{label}"
                );
                let before = opened.package.parts.clone();
                let error = opened
                    .reply_to(root, "Ben", "reply")
                    .unwrap_err()
                    .to_string();
                assert_eq!(error, *expected, "{label}");
                assert_eq!(opened.package.parts, before, "{label}");
            }
        }
    }

    #[test]
    fn fx285_compare_reply_replay_shares_the_relaxed_parent_read() {
        // Document::compare replays a reply the edited document adds through
        // reply_to_with_initials. Beside an unrelated typed fault in a header,
        // a footer or a main body text box, the comparison now succeeds when
        // that story is ignored and keeps the fault on save, where the base
        // refused with "cannot remove part of comment 0". Otherwise it still
        // refuses. A main body text box fault now gives the typed error first
        // instead of that comment graph error, and a header or footer fault
        // both documents hold already did. A header or footer text box fault
        // only the original holds now gives the typed error instead of the
        // nested text box host shell error.
        let mut seed = Document::new();
        seed.add_paragraph("anchor text");
        seed.add_paragraph("other text");
        seed.set_header("header text");
        seed.set_footer("footer text");
        let root = seed
            .add_comment_on_text("anchor text", 0, "Ada", None, "root", None)
            .unwrap();
        let original = seed.to_bytes().unwrap();
        let mut edited = Document::from_bytes(&original).unwrap();
        edited
            .reply_to_with_initials(
                root,
                "Ben",
                Some("BN"),
                "reply",
                Some("2026-12-01T00:00:00Z"),
            )
            .unwrap();
        let edited = edited.to_bytes().unwrap();
        let bad = r#"<w:p><w:r><w:rPr><w:sz w:val="x"/></w:rPr><w:t>bad</w:t></w:r></w:p>"#;
        let text_box = format!(
            r#"<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent>{bad}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"#
        );
        let fault = |bytes: &[u8], story: &str| {
            let mut document = Document::from_bytes(bytes).unwrap();
            let (part, at) = match story {
                "header text box" => {
                    let name = document
                        .package
                        .parts
                        .keys()
                        .find(|name| name.contains("header") && name.ends_with(".xml"))
                        .unwrap()
                        .clone();
                    (name, "header text".to_string())
                }
                "header" | "footer" => {
                    let name = document
                        .package
                        .parts
                        .keys()
                        .find(|name| name.contains(story) && name.ends_with(".xml"))
                        .unwrap()
                        .clone();
                    let close = if story == "header" {
                        "</w:hdr>"
                    } else {
                        "</w:ftr>"
                    };
                    (name, close.to_string())
                }
                _ => (document.doc_part_name.clone(), "other text".to_string()),
            };
            let mut raw =
                String::from_utf8(document.package.get_part(&part).unwrap().to_vec()).unwrap();
            if !story.ends_with("text box") {
                let close = raw.rfind(&at).unwrap();
                raw.insert_str(close, bad);
            } else {
                let text = raw.find(&at).unwrap();
                let end = text + raw[text..].find("</w:p>").unwrap();
                raw.insert_str(end, &text_box);
            }
            document.package.set_part(&part, raw.into_bytes());
            let mut out = std::io::Cursor::new(Vec::new());
            document.package.write_to(&mut out).unwrap();
            out.into_inner()
        };
        let typed =
            "OXML parsing error: invalid value: w:sz/@w:val \"x\" is not an integer measurement";
        use crate::comparison::ComparisonStoryKind::{Footer, Footnote, Header, TextBox};
        // Rows ending in "original only" put the fault in the original
        // document and not in the edited one.
        for (story, ignored, expected) in [
            ("header", vec![Header], None),
            ("footer", vec![Footer], None),
            ("text box", vec![TextBox], None),
            ("header", Vec::new(), Some(typed)),
            ("footer", Vec::new(), Some(typed)),
            ("text box", Vec::new(), Some(typed)),
            // Success needs the story that holds the fault to be ignored. With
            // another story ignored a main body text box fault refuses with
            // the typed error, where the base gave the comment graph error,
            // and a header or footer fault keeps the typed error it gave on
            // the base.
            ("text box", vec![Header], Some(typed)),
            ("text box", vec![Footer], Some(typed)),
            ("header", vec![Footer], Some(typed)),
            ("footer", vec![Header], Some(typed)),
            // A header text box fault only the original holds gives the
            // typed error, where the base refused with the nested text box
            // host shell error, under default options and with the footer
            // or a note story ignored. With the header ignored it succeeds,
            // where the base gave the comment graph error.
            ("header text box, original only", Vec::new(), Some(typed)),
            ("header text box, original only", vec![Footer], Some(typed)),
            (
                "header text box, original only",
                vec![Footnote],
                Some(typed),
            ),
            ("header text box, original only", vec![Header], None),
            ("header text box", vec![TextBox], None),
        ] {
            let label = format!("{story}, ignored {ignored:?}");
            let (story, one_sided) = match story.strip_suffix(", original only") {
                Some(story) => (story, true),
                None => (story, false),
            };
            let mut old = Document::from_bytes(&fault(&original, story)).unwrap();
            let new = if one_sided {
                Document::from_bytes(&edited).unwrap()
            } else {
                Document::from_bytes(&fault(&edited, story)).unwrap()
            };
            let options = crate::comparison::ComparisonOptions {
                ignored_stories: ignored,
                ..Default::default()
            };
            let result = old.compare_with_options(&new, "Rev", "2026-12-09T00:00:00Z", &options);
            match expected {
                Some(error) => assert_eq!(result.unwrap_err().to_string(), error, "{label}"),
                None => {
                    result.unwrap();
                    let saved = old.to_bytes().unwrap();
                    let reopened = Document::from_bytes(&saved).unwrap();
                    assert!(
                        reopened
                            .package
                            .parts
                            .values()
                            .any(|part| part.windows(9).any(|w| w == br#"w:val="x""#)),
                        "{label}"
                    );
                    assert!(
                        reopened
                            .comments()
                            .into_iter()
                            .any(|comment| comment.parent_id() == Some(root)),
                        "{label}"
                    );
                }
            }
        }
    }

    #[test]
    fn fx285_reply_parent_read_matches_the_complete_read_on_mutated_paragraphs() {
        // Differential oracle for the Q4351 guarantees, over the listed
        // shapes. Each is placed outside the parent's bounds, in an unrelated
        // header, later in the parent's own header owner, in a footer and in a
        // main body text box, inside them, between the parent's marker
        // paragraphs and in a text box nested in its marker paragraph, and in
        // the comments part, in a VML and an mc:AlternateContent text box of
        // an unrelated comment, which is read whole. The parent read and the
        // complete read run on the same prepared document.
        // I1: inside the bounds, in the comments part, and for every shape
        // that refers to the parent, the outcomes are equal, the same error
        // or the same success.
        // I2: guard shapes, which can change namespace resolution or marker
        // visibility, have equal outcomes everywhere. A successful parent read
        // projects the parent's range, lists its marker paragraphs and finds
        // its reply boundary as the complete read of the same document does,
        // or, when that refuses, as the complete read of the fault free
        // control does, with story fingerprints left out.
        // I3: outside the bounds the parent read either equals the complete
        // read or succeeds where it refused, and then the public reply
        // succeeds, saves, reopens natively and keeps the faulty bytes.
        // When both reads succeed, the public reply through each, the complete
        // one selected by COMMENT_REPLY_COMPLETE_READ, saves the same bytes,
        // and for each matched save the paragraph value reads show the hook
        // selected it, unless the parent read fell back to the complete read.
        const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const M: &str = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        let mut shapes: Vec<(&str, Vec<u8>)> = Vec::new();
        let mut add = |class, bytes: &[u8]| shapes.push((class, bytes.to_vec()));
        // Typed values.
        add(
            "other",
            b"<w:p><w:r><w:rPr><w:sz w:val=\"x\"/></w:rPr><w:t>z</w:t></w:r></w:p>",
        );
        add("other", b"<w:p><w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"x\"/></w:tabs></w:pPr><w:r><w:t>z</w:t></w:r></w:p>");
        // Decode faults in names, keys, values and text.
        add("other", b"<w:p w:x\xff=\"1\"><w:r><w:t>z</w:t></w:r></w:p>");
        add("other", b"<w:p><w:r><\xff:e/></w:r></w:p>");
        add("other", b"<w:p><w:r><w:e\xff/></w:r></w:p>");
        add(
            "other",
            b"<w:p><w:hyperlink w:anchor=\"&bogus;\"><w:r><w:t>z</w:t></w:r></w:hyperlink></w:p>",
        );
        add(
            "other",
            b"<w:p w:rsidR=\"&bogus;\"><w:r><w:t>z</w:t></w:r></w:p>",
        );
        add(
            "other",
            b"<w:p><w:hyperlink r:id=\"&bogus;\"><w:r><w:t>z</w:t></w:r></w:hyperlink></w:p>",
        );
        add(
            "other",
            b"<w:p><w:pPr><w:pStyle w:val=\"a\xff\"/></w:pPr><w:r><w:t>z</w:t></w:r></w:p>",
        );
        add(
            "other",
            b"<w:p w:rsidR=\"&#0;\"><w:r><w:t>z</w:t></w:r></w:p>",
        );
        add(
            "other",
            b"<w:p w:rsidR=\"&#xD800;\"><w:r><w:t>z</w:t></w:r></w:p>",
        );
        add("other", b"<w:p><w:r><w:t>a\xff\xfeb</w:t></w:r></w:p>");
        add("other", b"<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> PAGE \xff</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>");
        add("other", b"<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText><![CDATA[ PAGE \xff]]></w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>");
        add("other", b"<w:p><w:del w:id=\"9\" w:author=\"a\"><w:r><w:delText>\xff</w:delText></w:r></w:del></w:p>");
        add("other", b"<w:p><w:r><w:t>&#1;&bogus;</w:t></w:r></w:p>");
        add(
            "other",
            b"<w:p><w:r><w:t>z</w:t></w:r><!-- \xff --><?pi \xff?></w:p>",
        );
        // Unbound prefixes.
        add("other", b"<w:p zz:a=\"1\"><w:r><w:t>z</w:t></w:r></w:p>");
        add("other", b"<w:p zz:a=\"1\"/>");
        add("other", b"<w:p><w:r zz:a=\"1\"><w:t>z</w:t></w:r></w:p>");
        add("other", b"<w:p><w:r><w:t zz:a=\"1\">z</w:t></w:r></w:p>");
        add("other", b"<p xmlns=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" foo:bar=\"1\"><r><t>z</t></r></p>");
        add("other", b"<w:p><w:r><zz:e/><w:t>z</w:t></w:r></w:p>");
        // Duplicate expanded attributes and duplicate keys.
        add("other", b"<w:p xmlns:a=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" a:rsidR=\"00\" w:rsidR=\"00\"><w:r><w:t>z</w:t></w:r></w:p>");
        add("other", b"<w:p xmlns:a=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" a:rsidR=\"00\" w:rsidR=\"00\"/>");
        add("other", b"<w:p><w:r xmlns:a=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" a:rsidR=\"00\" w:rsidR=\"00\"><w:t>z</w:t></w:r></w:p>");
        add(
            "guard",
            b"<w:p w:rsidR=\"1\" w:rsidR=\"2\"><w:r><w:t>z</w:t></w:r></w:p>",
        );
        add(
            "guard",
            b"<w:p xmlns:q=\"urn:q\" xmlns:q=\"urn:q\"><w:r><w:t>z</w:t></w:r></w:p>",
        );
        // Document type declarations inside a fragment.
        add("guard", b"<w:p><!DOCTYPE x><w:r><w:t>z</w:t></w:r></w:p>");
        add(
            "guard",
            b"<w:p><w:r><!DOCTYPE x [<!ENTITY e \"v\">]><w:t>z</w:t></w:r></w:p>",
        );
        // Namespace declaration prefixes that are not UTF-8.
        add(
            "guard",
            b"<w:p><w:r><w:t>z</w:t><w:br xmlns:\xff=\"urn:x\"/></w:r></w:p>",
        );
        add(
            "guard",
            b"<w:p><w:r xmlns:\xff=\"urn:x\"><w:t>z</w:t></w:r></w:p>",
        );
        add("guard", b"<w:p xmlns:\xff=\"urn:x\"/>");
        // Encoded namespace declarations, decoys and rebinding.
        add(
            "guard",
            b"<w:p xmlns:q=\"&#104;ttp://x\"><w:r><w:t>z</w:t></w:r></w:p>",
        );
        // Namespace values equal only after attribute value normalization,
        // which turns a literal TAB, LF or CR into a space.
        add(
            "guard",
            b"<w:p xmlns:q=\"urn:x y\" xmlns:r=\"urn:x\ty\" q:a=\"1\" r:a=\"1\"><w:r><w:t>z</w:t></w:r></w:p>",
        );
        add(
            "guard",
            b"<w:p xmlns:q=\"urn:x y\" xmlns:r=\"urn:x\ny\" q:a=\"1\" r:a=\"1\"><w:r><w:t>z</w:t></w:r></w:p>",
        );
        add(
            "guard",
            b"<w:p xmlns:q=\"urn:x y\" xmlns:r=\"urn:x\ry\" q:a=\"1\" r:a=\"1\"><w:r><w:t>z</w:t></w:r></w:p>",
        );
        add(
            "guard",
            b"<w:p xmlns:q=\"urn:x y\" xmlns:r=\"urn:x\ty\" q:a=\"1\" r:a=\"1\"/>",
        );
        add(
            "other",
            b"<w:p><w:r><w:t>xmlns:w=\"x\" &lt;</w:t></w:r><!-- xmlns=\"y\" --></w:p>",
        );
        add(
            "guard",
            b"<w:p xmlns:xml=\"urn:x\"><w:r><w:t>z</w:t></w:r></w:p>",
        );
        add(
            "other",
            b"<w:p xmlns:w=\"urn:other\"><w:r><w:t>z</w:t></w:r></w:p>",
        );
        // Structure.
        add("other", b"<w:p><w:r><w:t>z</w:t><w:rPr/></w:r></w:p>");
        add("other", b"<w:p><w:p/></w:p>");
        add(
            "other",
            b"<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:t>z</w:t></w:r></w:p>",
        );
        add("other", b"<w:p><w:sdt/><w:pPr/><w:pPr/></w:p>");
        add(
            "other",
            b"<w:p><w:r><w:t>z</w:t></w:r><?xml version=\"1.0\"?></w:p>",
        );
        // A drawing extent and a section page size that are not integers, a 70
        // deep content control nest and a paragraph with 3000 attributes.
        add("other", b"<w:p><w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"x\" cy=\"1\"/></wp:inline></w:drawing></w:r></w:p>");
        add("other", b"<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"x\"/></w:sectPr></w:pPr><w:r><w:t>z</w:t></w:r></w:p>");
        add(
            "other",
            format!(
                "<w:p>{}<w:r><w:t>z</w:t></w:r>{}</w:p>",
                "<w:sdt><w:sdtContent>".repeat(70),
                "</w:sdtContent></w:sdt>".repeat(70)
            )
            .as_bytes(),
        );
        let attributes: String = (0..3000)
            .map(|index| format!(" q:a{index}=\"1\""))
            .collect();
        add(
            "other",
            format!("<w:p xmlns:q=\"urn:q\"{attributes}><w:r><w:t>z</w:t></w:r></w:p>").as_bytes(),
        );
        // OfficeMath entity, character reference and depth faults.
        for text in ["&bogus;", "&#0;"] {
            add("other", format!("<w:p><m:oMath xmlns:m=\"{M}\"><m:r><m:t>{text}</m:t></m:r></m:oMath><w:r><w:t>z</w:t></w:r></w:p>").as_bytes());
            add("other", format!("<w:p><m:oMathPara xmlns:m=\"{M}\"><m:oMath><m:r><m:t>{text}</m:t></m:r></m:oMath></m:oMathPara></w:p>").as_bytes());
        }
        add(
            "other",
            format!(
                "<w:p><m:oMath xmlns:m=\"{M}\">{}<m:r><m:t>x</m:t></m:r>{}</m:oMath></w:p>",
                "<m:d><m:e>".repeat(70),
                "</m:e></m:d>".repeat(70)
            )
            .as_bytes(),
        );
        // Shapes that refer to the parent, whose id is ROOT, or ENC encoded.
        add(
            "refers",
            b"<w:p><w:commentRangeStart w:id=\"ROOT\"/><w:r><w:t>z</w:t></w:r></w:p>",
        );
        add(
            "refers",
            b"<w:p><w:r><w:commentReference w:id=\"ROOT\"/></w:r></w:p>",
        );
        add(
            "refers",
            b"<w:p><w:commentRangeEnd w:id=\"ENC\"/><w:r><w:t>z</w:t></w:r></w:p>",
        );
        add("refers", format!("<w:p xmlns:q=\"{W}\"><q:commentRangeEnd q:id=\"ROOT\"/><w:r><w:t>z</w:t></w:r></w:p>").as_bytes());
        // A reference in the default namespace, declared with an encoded URI.
        add(
            "refers",
            format!(
                "<w:p><w:r><commentReference xmlns=\"{}\" w:id=\"ROOT\"/></w:r></w:p>",
                W.replace("2006", "200&#54;")
            )
            .as_bytes(),
        );

        let header = |document: &Document| {
            document
                .package
                .parts
                .keys()
                .find(|name| name.contains("header") && name.ends_with(".xml"))
                .unwrap()
                .clone()
        };
        let find = |raw: &[u8], needle: &[u8], from: usize| {
            from + raw[from..]
                .windows(needle.len())
                .position(|window| window == needle)
                .unwrap()
        };
        let holder = |fault: &[u8]| {
            let mut holder = b"<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:textbox><w:txbxContent>".to_vec();
            holder.extend_from_slice(fault);
            holder.extend_from_slice(b"</w:txbxContent></v:textbox></v:shape></w:pict></w:r>");
            holder
        };
        let alternate = |fault: &[u8]| {
            let mut holder = br#"<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="wps"><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="100" cy="100"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="77" name="TB"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:txbx><w:txbxContent>"#.to_vec();
            holder.extend_from_slice(fault);
            holder.extend_from_slice(br#"</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent></w:r>"#);
            holder
        };
        // The package with `fault` placed, or the fault free control.
        let build = |placement: &str, fault: Option<&[u8]>| -> (Vec<u8>, i32) {
            let mut document = Document::new();
            document.add_paragraph("anchor text");
            document.add_paragraph("other text");
            document.set_header("header text");
            document.set_footer("footer text");
            let in_header = matches!(
                placement,
                "own header owner" | "between markers" | "parent text box"
            );
            let root = if in_header {
                f293_imported_header_root(&mut document, "root")
            } else {
                document
                    .add_comment_on_text("anchor text", 0, "Ada", None, "root", None)
                    .unwrap()
            };
            document.flush_to_package(None).unwrap();
            let id = root.to_string();
            let encoded: String = id.bytes().map(|digit| format!("&#{digit};")).collect();
            let fault = fault.map(|fault| {
                let text = String::from_utf8_lossy(fault);
                if text.contains("ROOT") || text.contains("ENC") {
                    text.replace("ROOT", &id)
                        .replace("ENC", &encoded)
                        .into_bytes()
                } else {
                    fault.to_vec()
                }
            });
            let part = match placement {
                "footer" => document
                    .package
                    .parts
                    .keys()
                    .find(|name| name.contains("footer") && name.ends_with(".xml"))
                    .unwrap()
                    .clone(),
                "body text box" => document.doc_part_name.clone(),
                "comment vml text box" | "comment alternate text box" => document
                    .package
                    .parts
                    .keys()
                    .find(|name| name.ends_with("/comments.xml"))
                    .unwrap()
                    .clone(),
                _ => header(&document),
            };
            let mut raw = document.package.get_part(&part).unwrap().to_vec();
            let fault = fault.unwrap_or_default();
            match placement {
                "footer" | "unrelated header" | "own header owner" => {
                    let close = if placement == "footer" {
                        b"</w:ftr>".as_slice()
                    } else {
                        b"</w:hdr>"
                    };
                    let at = raw
                        .windows(close.len())
                        .rposition(|window| window == close)
                        .unwrap();
                    raw.splice(at..at, fault);
                }
                "body text box" => {
                    let end = find(&raw, b"</w:p>", find(&raw, b"other text", 0)) + 6;
                    if !fault.is_empty() {
                        let mut paragraph = b"<w:p>".to_vec();
                        paragraph.extend(holder(&fault));
                        paragraph.extend_from_slice(b"</w:p>");
                        raw.splice(end..end, paragraph);
                    }
                }
                "comment vml text box" | "comment alternate text box" => {
                    if !fault.is_empty() {
                        let mut comment = b"<w:comment w:id=\"900\" w:author=\"x\"><w:p>".to_vec();
                        if placement == "comment vml text box" {
                            comment.extend(holder(&fault));
                        } else {
                            comment.extend(alternate(&fault));
                        }
                        comment.extend_from_slice(b"</w:p></w:comment>");
                        let at = find(&raw, b"</w:comments>", 0);
                        raw.splice(at..at, comment);
                    }
                }
                "between markers" => {
                    let end = find(&raw, b"<w:commentRangeEnd", 0);
                    let mut split = b"</w:p>".to_vec();
                    split.extend_from_slice(&fault);
                    split.extend_from_slice(b"<w:p>");
                    raw.splice(end..end, split);
                }
                _ => {
                    let end = find(&raw, b"</w:p>", find(&raw, b"<w:commentRangeStart", 0));
                    if !fault.is_empty() {
                        raw.splice(end..end, holder(&fault));
                    }
                }
            }
            document.package.set_part(&part, raw);
            let mut bytes = std::io::Cursor::new(Vec::new());
            document.package.write_to(&mut bytes).unwrap();
            (bytes.into_inner(), root)
        };
        let read = |document: &Document, scope| {
            std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
                CommentAnchorRead::from_prepared(document, scope).map_err(|error| error.to_string())
            }))
            .unwrap_or_else(|panic| {
                Err(format!(
                    "panic: {}",
                    panic.downcast_ref::<String>().cloned().unwrap_or_default()
                ))
            })
        };
        // What the reply takes from a read: the parent's marker paragraphs,
        // its projected range and its reply boundary, with the story content
        // fingerprint left out because the fault changes it.
        let markers = |read: &CommentAnchorRead, root: i32| {
            let paragraphs = read.marker_paragraphs.get(&root).map(|indexes| {
                indexes
                    .iter()
                    .map(|index| read.paragraphs[*index].3.clone())
                    .collect::<Vec<_>>()
            });
            let projected = read.project(root);
            let boundary = projected
                .as_ref()
                .ok()
                .and_then(|(range, _)| range.as_ref())
                .map(|range| format!("{:?}", read.reply_boundary(root, range)));
            let mut range = format!("{projected:?} {boundary:?}");
            while let Some(at) = range.find("fingerprint: ") {
                let digits = range[at + 13..]
                    .find(|character: char| !character.is_ascii_digit())
                    .unwrap_or(0);
                range.replace_range(at..at + 13 + digits, "");
            }
            (paragraphs, range)
        };
        // The public reply's saved bytes, through the parent read or, with
        // the hook set, through the complete read, and the paragraph values
        // the reply's read parsed, which tell the two reads apart.
        let reply_reads = |bytes: &[u8], root: i32, complete: bool| {
            COMMENT_REPLY_COMPLETE_READ.with(|hook| hook.set(complete));
            COMMENT_PARENT_READ_COUNTS.with(|counts| counts.set(Some([0; 2])));
            let mut replied = Document::from_bytes(bytes).unwrap();
            let saved = replied
                .reply_to_with_initials(root, "Ben", None, "reply", Some("2026-12-01T00:00:00Z"))
                .map_err(|error| error.to_string())
                .and_then(|_| replied.to_bytes().map_err(|error| error.to_string()));
            let reads = COMMENT_PARENT_READ_COUNTS.with(|counts| counts.replace(None).unwrap())[1];
            COMMENT_REPLY_COMPLETE_READ.with(|hook| hook.set(false));
            (saved, reads)
        };
        let reply = |bytes: &[u8], root: i32, complete: bool| reply_reads(bytes, root, complete).0;
        let placements = [
            ("unrelated header", false),
            ("own header owner", false),
            ("footer", false),
            ("body text box", false),
            ("between markers", true),
            ("parent text box", true),
            ("comment vml text box", true),
            ("comment alternate text box", true),
        ];
        let mut failures = Vec::new();
        let (mut compared, mut relaxed, mut matched, mut distinguished, mut fallbacks) =
            (0usize, 0usize, 0usize, 0usize, 0usize);
        for (class, fault) in &shapes {
            for (placement, strict_placement) in placements {
                let label = format!("{placement}, {class}: {}", String::from_utf8_lossy(fault));
                let (bytes, root) = build(placement, Some(fault));
                let Ok(mut opened) = Document::from_bytes(&bytes) else {
                    continue;
                };
                opened.flush_to_package(None).unwrap();
                let limited = read(&opened, AnchorReadScope::Parent(root));
                let complete = read(&opened, AnchorReadScope::Complete(Some(root)));
                compared += 1;
                let outcome = |read: &std::result::Result<CommentAnchorRead, String>| {
                    read.as_ref().map(|_| ()).map_err(Clone::clone)
                };
                let equal = outcome(&limited) == outcome(&complete);
                let strict = strict_placement || *class != "other";
                if !(equal || !strict && limited.is_ok() && complete.is_err()) {
                    failures.push(format!(
                        "{label}\n  parent read {:?}\n  complete read {:?}",
                        outcome(&limited),
                        outcome(&complete)
                    ));
                    continue;
                }
                let Ok(limited) = limited else {
                    continue;
                };
                // The reference is the complete read of the same document when
                // it succeeds, and otherwise that of the fault free control.
                let reference = match complete {
                    Ok(complete) => complete,
                    Err(_) => {
                        let mut control = Document::from_bytes(&build(placement, None).0).unwrap();
                        control.flush_to_package(None).unwrap();
                        read(&control, AnchorReadScope::Complete(Some(root))).unwrap()
                    }
                };
                if markers(&limited, root) != markers(&reference, root) {
                    failures.push(format!(
                        "{label}\n  parent markers, range or boundary differ from the reference"
                    ));
                }
                if equal {
                    // Both reads succeed, so the reply through each must save
                    // the same bytes or refuse with the same error.
                    // Every input has paragraphs outside the bounds, the
                    // header, footer and body text the parent does not hold,
                    // so for every matched save the complete reply parses
                    // more values than the parent reply, unless the parent
                    // read fell back to the complete read, seen as a parent
                    // read holding as many values as the complete read. That
                    // proves the hook chose the complete read.
                    let (parent, parent_reads) = reply_reads(&bytes, root, false);
                    let (complete, complete_reads) = reply_reads(&bytes, root, true);
                    if parent != complete {
                        failures.push(format!(
                            "{label}\n  reply through the parent read differs from the complete read"
                        ));
                    }
                    if parent.is_ok()
                        || parent
                            .as_ref()
                            .is_err_and(|error| error == F293_EXCLUDED_ANCHOR)
                    {
                        matched += 1;
                        let values = |read: &CommentAnchorRead| {
                            read.paragraphs
                                .iter()
                                .filter(|paragraph| paragraph.1.is_some())
                                .count()
                        };
                        let fell_back = values(&limited) == values(&reference);
                        let told_apart = parent_reads < complete_reads;
                        if told_apart == fell_back || parent_reads > complete_reads {
                            failures.push(format!(
                                "{label}\n  the complete reply read {complete_reads} values, the parent reply {parent_reads}, fallback {fell_back}"
                            ));
                        }
                        distinguished += usize::from(told_apart);
                        fallbacks += usize::from(fell_back);
                    }
                    continue;
                }
                relaxed += 1;
                if placement == "own header owner" {
                    let mut candidate = Document::from_bytes(&bytes).unwrap();
                    let before = candidate.to_bytes().unwrap();
                    let refused = candidate.reply_to(root, "Ben", "reply").unwrap_err();
                    assert_eq!(refused.to_string(), F293_EXCLUDED_ANCHOR, "{label}");
                    assert_eq!(candidate.to_bytes().unwrap(), before, "{label}");
                    continue;
                }
                let kept = reply(&bytes, root, false).and_then(|saved| {
                    let reopened =
                        Document::from_bytes(&saved).map_err(|error| error.to_string())?;
                    Ok(reopened.package.parts.values().any(|part| {
                        part.windows(fault.len())
                            .any(|window| window == fault.as_slice())
                    }))
                });
                if kept != Ok(true) {
                    failures.push(format!(
                        "{label}\n  relaxed reply, save, reopen and kept bytes {kept:?}"
                    ));
                }
            }
        }
        assert!(failures.is_empty(), "{}", failures.join("\n"));
        eprintln!(
            "{compared} inputs opened, {matched} matched replies or policy refusals, {distinguished} of them told apart by their reads, {fallbacks} parent read fallbacks, {relaxed} relaxed replies"
        );
        // Exact counts, so a reply that newly falls back to the complete read
        // fails here even though each matched save passed. When the shapes or
        // placements change, check the new inputs' classes in the failures
        // above and the printed line, then update these five counts.
        assert_eq!(
            (compared, matched, distinguished, fallbacks, relaxed),
            (459, 126, 88, 38, 36),
            "inputs opened, matched replies or policy refusals, told apart, fallbacks, relaxed replies"
        );
    }

    #[test]
    fn fx285_reply_parent_reference_behind_a_duplicate_declaration_still_refuses() {
        // The raw marker scan keeps the last of two declarations of one
        // prefix, so a parent reference whose prefix is declared twice can
        // resolve away from Word and fall outside the bounds. The owner scan
        // reads start tag attributes only, so on a self-closing reference
        // nothing but the typed read sees the duplicate. The tokenizer pass
        // sends the parent read to the complete read, which refuses as before.
        for (shape, refusal) in [
            (
                "self-closing",
                "OXML parsing error: XML attribute error: position 90: duplicated attribute, previous declaration at position 19",
            ),
            (
                "start tag",
                "story namespace declaration scan failed: position 75: duplicated attribute, previous declaration at position 4",
            ),
        ] {
            let mut document = Document::new();
            document.add_paragraph("body");
            document.set_header("header anchor");
            let root = f293_imported_header_root(&mut document, "root");
            document.flush_to_package(None).unwrap();
            let header = document
                .package
                .parts
                .keys()
                .find(|name| name.contains("header") && name.ends_with(".xml"))
                .unwrap()
                .clone();
            let mut source =
                String::from_utf8(document.package.get_part(&header).unwrap().to_vec()).unwrap();
            let w = rdocx_oxml::namespace::W_NS;
            let added = if shape == "self-closing" {
                format!(
                    r#"<w:p><w:r><q:commentReference xmlns:q="{w}" xmlns:q="urn:x" q:id="{root}"/></w:r></w:p>"#
                )
            } else {
                format!(
                    r#"<w:p><w:r xmlns:q="{w}" xmlns:q="urn:x"><q:commentReference q:id="{root}"/></w:r></w:p>"#
                )
            };
            let end = source.rfind("</w:p>").unwrap() + "</w:p>".len();
            source.insert_str(end, &added);
            document.package.set_part(&header, source.into_bytes());
            let before = document.package.parts.clone();
            let error = document
                .reply_to(root, "Ben", "reply")
                .unwrap_err()
                .to_string();
            assert_eq!(error, refusal, "{shape}");
            assert_eq!(document.package.parts, before, "{shape}");
        }
    }

    #[test]
    fn fx285_reply_outcomes_for_attribute_and_namespace_faults_outside_the_bounds() {
        // Q4351: each fault sits in a header paragraph that is unrelated,
        // before the parent or after it. The package is saved and opened
        // through the public Document::from_bytes, which admits all of them.
        // The tokenizer pass sends the parent read to the complete read on any
        // tokenizer or attribute error, so every attribute fault of a start
        // tag or a self-closing element refuses exactly as before, with state
        // unchanged. Only the typed value is new to accept, and an edit of its
        // own paragraph still refuses. The rest were accepted before and still
        // are, and the saved part keeps their bytes. The base refusals were
        // read from a d83b30367 build.
        let dup_self = "OXML parsing error: XML attribute error: position 16: duplicated attribute, previous declaration at position 5";
        let dup_start = "story namespace declaration scan failed: position 16: duplicated attribute, previous declaration at position 5";
        let faults = [
            (
                r#"<w:p><w:r><w:rPr><w:sz w:val="x"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
                None,
            ),
            (
                r#"<w:p><w:r><w:rPr><w:sz w:val="20" w:val="22"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
                Some(dup_self),
            ),
            (
                r#"<w:p><w:r><w:rPr><w:sz w:val="20" w:val="22"></w:sz></w:rPr><w:t>x</w:t></w:r></w:p>"#,
                Some(dup_start),
            ),
            (
                r#"<w:p><w:r><w:t xml:space="preserve" xml:space="preserve">x</w:t></w:r></w:p>"#,
                Some(
                    "story namespace declaration scan failed: position 25: duplicated attribute, previous declaration at position 4",
                ),
            ),
            (
                r#"<w:p><w:r><w:rPr><w:sz w:val=20/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
                Some(
                    "OXML parsing error: XML attribute error: position 11: attribute value must be enclosed in `\"` or `'`",
                ),
            ),
            (
                r#"<w:p><w:r><w:t xml:space=preserve>x</w:t></w:r></w:p>"#,
                Some(
                    "story namespace declaration scan failed: position 14: attribute value must be enclosed in `\"` or `'`",
                ),
            ),
            (
                r#"<w:p><w:r><w:rPr><w:sz w:val/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
                Some(
                    "OXML parsing error: XML attribute error: position 10: attribute key must be directly followed by `=` or space",
                ),
            ),
            (
                r#"<w:p><w:r><w:t xml:space>x</w:t></w:r></w:p>"#,
                Some(
                    "story namespace declaration scan failed: position 13: attribute key must be directly followed by `=` or space",
                ),
            ),
            (
                r#"<w:p><w:r><w:rPr><w:b xmlns:k="urn:a" xmlns:k="urn:b"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
                Some(
                    "OXML parsing error: XML attribute error: position 20: duplicated attribute, previous declaration at position 4",
                ),
            ),
            (
                r#"<w:p><w:r xmlns:k="urn:a" xmlns:k="urn:b"><w:t>x</w:t></w:r></w:p>"#,
                Some(
                    "story namespace declaration scan failed: position 20: duplicated attribute, previous declaration at position 4",
                ),
            ),
            (r#"<w:p><w:r><w:t w:a="1"w:b="2">x</w:t></w:r></w:p>"#, None),
            (r#"<w:p><w:r><w:t w:a="<">x</w:t></w:r></w:p>"#, None),
            (r#"<w:p><w:r><w:t>&bogus;</w:t></w:r></w:p>"#, None),
            (r#"<w:p><w:r><zz:foo/><w:t>x</w:t></w:r></w:p>"#, None),
            (r#"<w:p><w:r><w:t zz:a="1">x</w:t></w:r></w:p>"#, None),
            (
                r#"<w:p><w:r><w:t>x</w:t></w:r></w:q>"#,
                Some("ill-formed document: expected `</w:p>`, but `</w:q>` was found"),
            ),
        ];
        for placement in ["unrelated", "before", "after"] {
            for (bad, refusal) in faults {
                let mut document = Document::new();
                document.add_paragraph("anchor text");
                document.set_header("header anchor");
                let root = if placement == "unrelated" {
                    document
                        .add_comment_on_text("anchor text", 0, "Ada", None, "root", None)
                        .unwrap()
                } else {
                    f293_imported_header_root(&mut document, "root")
                };
                document.flush_to_package(None).unwrap();
                let header = document
                    .package
                    .parts
                    .keys()
                    .find(|name| name.contains("header") && name.ends_with(".xml"))
                    .unwrap()
                    .clone();
                let mut raw =
                    String::from_utf8(document.package.get_part(&header).unwrap().to_vec())
                        .unwrap();
                if placement == "before" {
                    let first = ["<w:p>", "<w:p "]
                        .iter()
                        .filter_map(|tag| raw.find(tag))
                        .min()
                        .unwrap();
                    raw.insert_str(first, bad);
                } else {
                    let end = raw.rfind("</w:p>").unwrap() + "</w:p>".len();
                    raw.insert_str(end, bad);
                }
                document.package.set_part(&header, raw.into_bytes());
                let mut bytes = std::io::Cursor::new(Vec::new());
                document.package.write_to(&mut bytes).unwrap();
                let mut opened = Document::from_bytes(bytes.get_ref()).unwrap();
                let before = opened.to_bytes().unwrap();
                let result = opened.reply_to(root, "Ben", "reply");
                match refusal {
                    Some(message) => {
                        assert_eq!(
                            result.unwrap_err().to_string(),
                            message,
                            "{placement} {bad}"
                        );
                        assert_eq!(opened.to_bytes().unwrap(), before, "{placement} {bad}");
                    }
                    None => {
                        if placement != "unrelated" {
                            assert_eq!(
                                result.unwrap_err().to_string(),
                                F293_EXCLUDED_ANCHOR,
                                "{placement} {bad}"
                            );
                            let read = CommentAnchorRead::from_prepared(
                                &opened,
                                AnchorReadScope::Parent(root),
                            )
                            .unwrap();
                            let parent = read.project(root).unwrap().0.unwrap();
                            assert!(
                                read.reply_boundary(root, &parent).is_ok(),
                                "{placement} {bad}"
                            );
                            assert_eq!(opened.to_bytes().unwrap(), before, "{placement} {bad}");
                            continue;
                        }
                        let reply = result.unwrap();
                        let saved = opened.to_bytes().unwrap();
                        let package =
                            OpcPackage::from_reader(std::io::Cursor::new(saved.clone())).unwrap();
                        assert!(
                            String::from_utf8_lossy(package.get_part(&header).unwrap())
                                .contains(bad),
                            "{placement} {bad}"
                        );
                        if bad.contains(r#"w:val="x""#) {
                            // The user's option text: the content is still
                            // refused on its own edits.
                            let location = opened
                                .story_range_paragraphs()
                                .unwrap()
                                .into_iter()
                                .find(|(_, xml)| {
                                    String::from_utf8_lossy(xml).contains(r#"w:val="x""#)
                                })
                                .unwrap()
                                .0;
                            let edit = opened.add_story_comment(
                                StoryRunRange {
                                    start: StoryRunPosition {
                                        location: location.clone(),
                                        run_index: 0,
                                    },
                                    end: StoryRunPosition {
                                        location,
                                        run_index: 1,
                                    },
                                },
                                "Cy",
                                None,
                                "edit",
                            );
                            assert_eq!(
                                edit.unwrap_err().to_string(),
                                F293_EXCLUDED_ANCHOR,
                                "{placement}"
                            );
                        }
                        let reopened = Document::from_bytes(&saved).unwrap();
                        assert_eq!(
                            reopened
                                .comments()
                                .into_iter()
                                .find(|comment| comment.id() == reply)
                                .unwrap()
                                .parent_id(),
                            Some(root),
                            "{placement} {bad}"
                        );
                    }
                }
            }
        }
    }

    #[test]
    fn fx285_reply_aliased_raw_marker_under_nested_owner_reads_every_paragraph() {
        // The marker reach scans the canonical main bytes, where a raw marker
        // aliased through a declaration on a nested modeled owner is not a
        // Word marker. When the namespace-restored main bytes differ from the
        // canonical bytes, every paragraph of every story part is listed and
        // closed again, as the complete read does. With only the cell
        // declaring the alias, the canonical bytes leave its prefix unbound,
        // so the admission check
        // sends the read to the complete read before that relist. With the
        // root binding the same prefix to another namespace, the canonical
        // bytes admit, the relist runs, and the parent read equals the
        // complete read. No input is known where the reply's outcome
        // differs without the relist, so this pins the read, not an
        // outcome.
        let word = rdocx_oxml::namespace::W_NS;
        let build = |aliased: bool, shadowed: bool| {
            let mut seed = Document::new();
            seed.add_paragraph("lead");
            seed.add_table(1, 1)
                .row(0)
                .unwrap()
                .cell(0)
                .unwrap()
                .set_text("other");
            let root = seed
                .add_comment_on_text("lead", 0, "Ada", None, "root", None)
                .unwrap();
            seed.flush_to_package(None).unwrap();
            let part = seed.doc_part_name.clone();
            let mut raw =
                String::from_utf8(seed.package.get_part(&part).unwrap().to_vec()).unwrap();
            if shadowed {
                raw = raw.replacen("<w:document ", r#"<w:document xmlns:xx="urn:other" "#, 1);
            }
            if aliased {
                raw = raw.replacen("<w:tc>", &format!(r#"<w:tc xmlns:xx="{word}">"#), 1);
                raw = raw.replacen(
                    "<w:t>other</w:t></w:r>",
                    &format!(
                        r#"<w:t>other</w:t></w:r><q:wrap xmlns:q="urn:q"><xx:commentRangeStart xx:id="{root}"/></q:wrap>"#
                    ),
                    1,
                );
            }
            seed.package.set_part(&part, raw.into_bytes());
            let mut bytes = std::io::Cursor::new(Vec::new());
            seed.package.write_to(&mut bytes).unwrap();
            let mut document = Document::from_bytes(bytes.get_ref()).unwrap();
            document.flush_to_package(None).unwrap();
            (document, root)
        };
        let located = |read: &CommentAnchorRead| {
            read.paragraphs
                .iter()
                .filter(|paragraph| !paragraph.3.is_empty())
                .map(|paragraph| paragraph.0.clone())
                .collect::<Vec<_>>()
        };
        for (aliased, shadowed) in [(false, false), (true, false), (true, true)] {
            let (mut document, root) = build(aliased, shadowed);
            let relists = || crate::document::RESTORED_MAIN_RELISTS.with(std::cell::Cell::get);
            let before_read = relists();
            let parent =
                CommentAnchorRead::from_prepared(&document, AnchorReadScope::Parent(root)).unwrap();
            assert_eq!(relists() - before_read, usize::from(shadowed), "{shadowed}");
            let complete =
                CommentAnchorRead::from_prepared(&document, AnchorReadScope::Complete(Some(root)))
                    .unwrap();
            if aliased {
                assert_eq!(located(&parent), located(&complete));
                assert_eq!(
                    parent
                        .paragraphs
                        .iter()
                        .map(|paragraph| (&paragraph.0, &paragraph.3))
                        .collect::<Vec<_>>(),
                    complete
                        .paragraphs
                        .iter()
                        .map(|paragraph| (&paragraph.0, &paragraph.3))
                        .collect::<Vec<_>>()
                );
            } else {
                // Without the nested owner the cell owner is outside the reach.
                assert!(located(&parent).len() < located(&complete).len());
            }
            drop((parent, complete));
            if aliased {
                // Replayed, the alias is a second start of the parent, which
                // the complete read refuses, as the base does.
                let before = document.to_bytes().unwrap();
                assert_eq!(
                    document
                        .reply_to(root, "Ben", "reply")
                        .unwrap_err()
                        .to_string(),
                    format!("comment {root} has duplicate or unmatched source markers")
                );
                assert_eq!(document.to_bytes().unwrap(), before);
                continue;
            }
            let reply = document.reply_to(root, "Ben", "reply").unwrap();
            let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
            let saved = reopened
                .comments()
                .into_iter()
                .find(|comment| comment.id() == reply)
                .unwrap();
            assert_eq!(saved.parent_id(), Some(root));
        }
    }

    #[test]
    fn fx268_reply_unrelated_malformed_header_and_unknown_parent_remain_atomic() {
        // Q4351: the reply reads typed values only for its parent. An
        // ill-formed header still refuses, since every part is marker scanned
        // to locate the parent. A well-formed header paragraph whose typed
        // value is malformed no longer refuses the reply.
        let build = |header_body: &str| {
            let mut document = Document::new();
            document.add_paragraph("ANCHOR");
            document.set_header("header");
            let root = document
                .add_comment_on_text("ANCHOR", 0, "Ada", None, "root", None)
                .unwrap();
            document.flush_to_package(None).unwrap();
            let header = document
                .package
                .parts
                .keys()
                .find(|name| name.contains("header") && name.ends_with(".xml"))
                .unwrap()
                .clone();
            let source = format!(
                r#"<w:hdr xmlns:w="{}">{header_body}</w:hdr>"#,
                rdocx_oxml::namespace::W_NS
            )
            .into_bytes();
            document.package.set_part(&header, source.clone());
            (document, root, header, source)
        };
        for (header_body, succeeds) in [
            ("<w:p><w:r><w:t>bad</w:t></w:r></w:q>", false),
            (
                r#"<w:p><w:r><w:rPr><w:sz w:val="x"/></w:rPr><w:t>bad</w:t></w:r></w:p>"#,
                true,
            ),
        ] {
            let (mut document, root, header, source) = build(header_body);
            if succeeds {
                // Q4351 is reachable through the public Rust API: open admits
                // the malformed header value and the reply succeeds.
                let mut bytes = std::io::Cursor::new(Vec::new());
                document.package.write_to(&mut bytes).unwrap();
                let mut opened = Document::from_bytes(bytes.get_ref()).unwrap();
                assert!(opened.comment_anchor(root).is_err());
                let reply = opened.reply_to(root, "Ben", "reply").unwrap();
                let reopened = Document::from_bytes(&opened.to_bytes().unwrap()).unwrap();
                assert_eq!(
                    reopened
                        .comments()
                        .into_iter()
                        .find(|comment| comment.id() == reply)
                        .unwrap()
                        .parent_id(),
                    Some(root)
                );
            }
            let parts = document.package.parts.clone();
            let body = document.document.clone();
            let comments = document.comments.clone();
            let styles = std::sync::Arc::clone(&document.styles);
            let main_source = std::sync::Arc::clone(
                document
                    .package
                    .get_part_shared(&document.doc_part_name)
                    .unwrap(),
            );
            let header_source =
                std::sync::Arc::clone(document.package.get_part_shared(&header).unwrap());
            let next = Arc::make_mut(&mut document.identifiers)
                .clone()
                .reserve_comment_id()
                .unwrap();
            // Unknown parent is rejected before unrelated source admission.
            assert_eq!(
                document
                    .reply_to(9999, "Ben", "reply")
                    .unwrap_err()
                    .to_string(),
                "comment id 9999 does not exist"
            );
            // The public anchor read still admits every paragraph.
            let old_error = document.comment_anchor(root).unwrap_err().to_string();
            if succeeds {
                assert_eq!(
                    old_error,
                    "OXML parsing error: invalid value: w:sz/@w:val \"x\" is not an integer measurement"
                );
                let reply = document.reply_to(root, "Ben", "reply").unwrap();
                assert_eq!(reply, next);
                assert!(!COMMENT_PARENT_READ_ACTIVE.with(std::cell::Cell::get));
                // The same reply beside a well-formed header writes the same
                // parts, and the malformed header source is kept verbatim.
                let (mut control, control_root, _, _) =
                    build("<w:p><w:r><w:t>bad</w:t></w:r></w:p>");
                assert_eq!(
                    control.reply_to(control_root, "Ben", "reply").unwrap(),
                    reply
                );
                document.flush_to_package(None).unwrap();
                control.flush_to_package(None).unwrap();
                let mut saved = document.package.parts.clone();
                assert_eq!(saved.remove(&header).unwrap().as_slice(), source);
                let mut expected = control.package.parts.clone();
                expected.remove(&header).unwrap();
                assert_eq!(saved, expected);
                let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
                let saved_reply = reopened
                    .comments()
                    .into_iter()
                    .find(|comment| comment.id() == reply)
                    .unwrap();
                assert_eq!(saved_reply.parent_id(), Some(root));
                continue;
            }
            let error = document
                .reply_to(root, "Ben", "reply")
                .unwrap_err()
                .to_string();
            assert_eq!(error, old_error);
            assert_eq!(document.package.parts, parts);
            assert_eq!(document.document, body);
            assert_eq!(document.comments, comments);
            assert!(std::sync::Arc::ptr_eq(&document.styles, &styles));
            assert!(std::sync::Arc::ptr_eq(
                document
                    .package
                    .get_part_shared(&document.doc_part_name)
                    .unwrap(),
                &main_source
            ));
            assert!(std::sync::Arc::ptr_eq(
                document.package.get_part_shared(&header).unwrap(),
                &header_source
            ));
            assert_eq!(
                Arc::make_mut(&mut document.identifiers)
                    .clone()
                    .reserve_comment_id()
                    .unwrap(),
                next
            );
            assert!(!COMMENT_PARENT_READ_ACTIVE.with(std::cell::Cell::get));
        }
    }

    #[test]
    fn fx268_reply_reference_count_and_nonmetadata_payload_still_refuse() {
        for missing in [false, true] {
            let mut seed = Document::new();
            seed.add_paragraph("ANCHOR");
            let root = seed
                .add_comment_on_text("ANCHOR", 0, "Ada", None, "root", None)
                .unwrap();
            seed.flush_to_package(None).unwrap();
            let part = seed.doc_part_name.clone();
            let mut raw = seed.package.get_part(&part).unwrap().to_vec();
            let reference = comment_source_markers(&raw)
                .unwrap()
                .into_iter()
                .find(|marker| marker.id == root && marker.family == 2)
                .unwrap()
                .empty_run
                .unwrap();
            let replacement = if missing {
                String::new()
            } else {
                format!(
                    r#"<w:r><w:commentReference w:id="{root}"/><w:t>unrelated payload</w:t></w:r>"#
                )
            };
            raw.splice(reference, replacement.bytes());
            seed.package.set_part(&part, raw);
            let mut bytes = std::io::Cursor::new(Vec::new());
            seed.package.write_to(&mut bytes).unwrap();
            let mut document = Document::from_bytes(bytes.get_ref()).unwrap();
            let parts = document.package.parts.clone();
            let body = document.document.clone();
            let styles = std::sync::Arc::clone(&document.styles);
            let main = std::sync::Arc::clone(document.package.get_part_shared(&part).unwrap());
            let next = Arc::make_mut(&mut document.identifiers)
                .clone()
                .reserve_comment_id()
                .unwrap();
            assert!(document.reply_to(root, "Ben", "reply").is_err());
            assert_eq!(document.package.parts, parts);
            assert_eq!(document.document, body);
            assert!(std::sync::Arc::ptr_eq(&document.styles, &styles));
            assert!(std::sync::Arc::ptr_eq(
                document.package.get_part_shared(&part).unwrap(),
                &main
            ));
            assert_eq!(
                Arc::make_mut(&mut document.identifiers)
                    .clone()
                    .reserve_comment_id()
                    .unwrap(),
                next
            );
        }
    }

    #[test]
    fn issue434_reply_crossing_repeated_and_selected_parent() {
        let mut document = Document::new();
        document.add_paragraph("thirty");
        let root = document
            .add_comment_on_text("thirty", 0, "Ada", None, "root", None)
            .unwrap();
        let first = document.reply_to(root, "Ben", "one\ntwo").unwrap();
        let part = document.doc_part_name.clone();
        assert_eq!(
            issue434_reply_markers(&mut document, &part),
            [
                (0, root),
                (0, first),
                (1, root),
                (2, root),
                (1, first),
                (2, first)
            ]
        );
        let sibling = document.reply_to(root, "Cy", "sibling").unwrap();
        let child = document.reply_to(first, "Dee", "child").unwrap();
        assert_eq!(
            issue434_reply_markers(&mut document, &part),
            [
                (0, root),
                (0, sibling),
                (0, first),
                (0, child),
                (1, root),
                (2, root),
                (1, sibling),
                (2, sibling),
                (1, first),
                (2, first),
                (1, child),
                (2, child)
            ]
        );
        assert_eq!(
            document.comment_anchor_text(child).unwrap().as_deref(),
            Some("thirty")
        );
        assert!(document.remove_comment(child).unwrap());
        assert!(document.resolve_comment(first, true).unwrap());
        assert_eq!(
            document
                .comments()
                .iter()
                .find(|comment| comment.id() == root)
                .unwrap()
                .resolved(),
            Some(true)
        );
        assert_eq!(
            document
                .comments()
                .iter()
                .find(|comment| comment.id() == first)
                .unwrap()
                .resolved(),
            Some(false)
        );
        assert!(document.move_comment_to_text(first, "thirty", 0).is_err());
        let mut reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
        assert_eq!(
            issue434_reply_markers(&mut reopened, &part),
            [
                (0, root),
                (0, sibling),
                (0, first),
                (1, root),
                (2, root),
                (1, sibling),
                (2, sibling),
                (1, first),
                (2, first)
            ]
        );
    }

    #[test]
    fn issue434_reply_missing_parent_range_refuses_atomically() {
        for point in [false, true] {
            let mut seed = Document::new();
            seed.add_paragraph("anchor");
            let root = seed
                .add_comment_on_text("anchor", 0, "Ada", None, "root", None)
                .unwrap();
            seed.flush_to_package(None).unwrap();
            let main = seed.doc_part_name.clone();
            let raw = String::from_utf8(seed.package.get_part(&main).unwrap().to_vec()).unwrap();
            let markers = comment_source_markers(raw.as_bytes()).unwrap();
            let mut updated = raw.into_bytes();
            for marker in markers.into_iter().rev() {
                if marker.family < 2 || !point {
                    updated.drain(marker.span);
                }
            }
            seed.package.set_part(&main, updated);
            let mut zip = std::io::Cursor::new(Vec::new());
            seed.package.write_to(&mut zip).unwrap();
            let mut document = Document::from_bytes(&zip.into_inner()).unwrap();
            let before = document.to_bytes().unwrap();
            let error = document.reply_to(root, "Ben", "reply").unwrap_err();
            assert_eq!(
                error.to_string(),
                format!("comment id {root} has no range to reply to")
            );
            assert_eq!(document.to_bytes().unwrap(), before);
        }
    }

    #[test]
    fn issue434_reply_multiparagraph_and_endnote_owner() {
        for endnote in [false, true] {
            let mut document = Document::new();
            document.add_paragraph("first");
            document.add_paragraph("last");
            if endnote {
                let at = document.paragraph_story_location(0).unwrap().unwrap();
                document.create_endnote(&at, "related anchor").unwrap();
            }
            let root = if endnote {
                let location = document
                    .story_range_paragraphs()
                    .unwrap()
                    .into_iter()
                    .find(|(location, _)| location.story().kind() == crate::StoryKind::Endnote)
                    .unwrap()
                    .0;
                document
                    .add_story_comment(
                        StoryRunRange {
                            start: StoryRunPosition {
                                location: location.clone(),
                                run_index: 0,
                            },
                            end: StoryRunPosition {
                                location,
                                run_index: 1,
                            },
                        },
                        "Ada",
                        None,
                        "root",
                    )
                    .unwrap()
            } else {
                document
                    .add_comment(
                        RunRange {
                            start: RunPosition {
                                body_index: 0,
                                run_index: 0,
                            },
                            end: RunPosition {
                                body_index: 1,
                                run_index: 1,
                            },
                        },
                        "Ada",
                        None,
                        "root",
                    )
                    .unwrap()
            };
            let part = document
                .comment_anchor(root)
                .unwrap()
                .unwrap()
                .start
                .location
                .story()
                .part_name()
                .to_owned();
            let reply = document.reply_to(root, "Ben", "one\ntwo").unwrap();
            assert_eq!(
                issue434_reply_markers(&mut document, &part),
                [
                    (0, root),
                    (0, reply),
                    (1, root),
                    (2, root),
                    (1, reply),
                    (2, reply)
                ]
            );
            assert_eq!(
                document.comment_anchor_text(root).unwrap(),
                document.comment_anchor_text(reply).unwrap()
            );
            let reread = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
            assert_eq!(
                reread
                    .comments()
                    .iter()
                    .find(|item| item.id() == reply)
                    .unwrap()
                    .parent_id(),
                Some(root)
            );
        }
    }

    #[test]
    fn issue434_reply_duplicate_and_split_story_refusals_preserve_state() {
        for mode in 0..4 {
            let mut seed = Document::new();
            seed.add_paragraph("thirty");
            seed.set_header("header");
            let root = seed
                .add_comment_on_text("thirty", 0, "Ada", None, "root", None)
                .unwrap();
            seed.flush_to_package(None).unwrap();
            let main = seed.doc_part_name.clone();
            let raw = seed.package.get_part(&main).unwrap().to_vec();
            let markers = comment_source_markers(&raw).unwrap();
            let chosen = &markers[if mode < 3 { mode } else { 1 }];
            let fragment = raw[chosen.span.clone()].to_vec();
            let mut main_xml = raw.clone();
            if mode < 3 {
                main_xml.splice(chosen.span.end..chosen.span.end, fragment);
            } else {
                main_xml.drain(chosen.span.clone());
                let header = seed
                    .package
                    .parts
                    .keys()
                    .find(|name| name.contains("header") && name.ends_with(".xml"))
                    .unwrap()
                    .clone();
                let mut source =
                    String::from_utf8(seed.package.get_part(&header).unwrap().to_vec()).unwrap();
                source = source.replace(
                    "</w:p>",
                    &format!("{}</w:p>", String::from_utf8(fragment).unwrap()),
                );
                seed.package.set_part(&header, source.into_bytes());
            }
            seed.package.set_part(&main, main_xml);
            let mut zip = std::io::Cursor::new(Vec::new());
            seed.package.write_to(&mut zip).unwrap();
            let mut document = Document::from_bytes(&zip.into_inner()).unwrap();
            let parts = document.package.parts.clone();
            let comments = document.comments.clone();
            let styles = std::sync::Arc::clone(&document.styles);
            let body = document.document.clone();
            let next = Arc::make_mut(&mut document.identifiers)
                .clone()
                .reserve_comment_id()
                .unwrap();
            assert!(
                document.reply_to(root, "Ben", "reply").is_err(),
                "mode={mode}"
            );
            assert_eq!(document.package.parts, parts);
            assert_eq!(document.comments, comments);
            assert_eq!(document.styles, styles);
            assert_eq!(document.document, body);
            assert_eq!(
                Arc::make_mut(&mut document.identifiers)
                    .clone()
                    .reserve_comment_id()
                    .unwrap(),
                next
            );
        }
    }

    #[test]
    fn issue434_reply_cell_owner_and_aliased_producer_source() {
        let mut seed = Document::new();
        seed.add_table(1, 1)
            .row(0)
            .unwrap()
            .cell(0)
            .unwrap()
            .set_text("cell text");
        let location = seed
            .story_range_paragraphs()
            .unwrap()
            .into_iter()
            .find(|(location, _)| location.story().kind() == crate::StoryKind::TableCell)
            .unwrap()
            .0;
        let root = seed
            .add_story_comment(
                StoryRunRange {
                    start: StoryRunPosition {
                        location: location.clone(),
                        run_index: 0,
                    },
                    end: StoryRunPosition {
                        location,
                        run_index: 1,
                    },
                },
                "Ada",
                None,
                "root",
            )
            .unwrap();
        seed.flush_to_package(None).unwrap();
        let part = seed.doc_part_name.clone();
        let raw = String::from_utf8(seed.package.get_part(&part).unwrap().to_vec()).unwrap();
        let raw = raw
            .replace("w:", "alias:")
            .replace("xmlns:w=", "xmlns:alias=")
            .replace(
                "</alias:p>",
                "<keep:opaque xmlns:keep=\"urn:producer\" keep:value=\"unchanged\"/></alias:p>",
            );
        seed.package.set_part(&part, raw.into_bytes());
        let mut zip = std::io::Cursor::new(Vec::new());
        seed.package.write_to(&mut zip).unwrap();
        let mut document = Document::from_bytes(&zip.into_inner()).unwrap();
        let reply = document.reply_to(root, "Ben", "reply").unwrap();
        assert_eq!(
            document.comment_anchor_text(reply).unwrap().as_deref(),
            Some("cell text")
        );
        document.flush_to_package(None).unwrap();
        let source = String::from_utf8(document.package.get_part(&part).unwrap().to_vec()).unwrap();
        assert!(
            source.contains("<keep:opaque xmlns:keep=\"urn:producer\" keep:value=\"unchanged\"/>")
        );
        assert_eq!(
            issue434_reply_markers(&mut document, &part),
            [
                (0, root),
                (0, reply),
                (1, root),
                (2, root),
                (1, reply),
                (2, reply)
            ]
        );
    }

    #[test]
    fn issue434_reply_empty_word_text_metadata_keeps_namespace_identity() {
        for local_alias in [false, true] {
            for kind in 0..3 {
                let mut seed = Document::new();
                seed.add_paragraph("alpha beta");
                let root = seed
                    .add_comment_on_text("alpha beta", 0, "Ada", None, "root", None)
                    .unwrap();
                seed.flush_to_package(None).unwrap();
                let part = seed.doc_part_name.clone();
                let mut xml = seed.package.get_part(&part).unwrap().to_vec();
                let reference = comment_source_markers(&xml)
                    .unwrap()
                    .into_iter()
                    .find(|marker| marker.family == 2)
                    .unwrap()
                    .empty_run
                    .unwrap();
                let suffix = match kind {
                    0 => "<d:t/>",
                    1 => "<d:t></d:t>",
                    _ => {
                        if local_alias {
                            "<m:t/>"
                        } else {
                            "<meta:t/>"
                        }
                    }
                };
                let source = if local_alias {
                    format!(
                        r#"<w:r xmlns:d="{}" xmlns:m="urn:producer" m:run="keep"><w:rPr><w:b/></w:rPr><d:commentReference d:id="{root}" m:reference="keep"/>{suffix}</w:r>"#,
                        rdocx_oxml::namespace::W_NS
                    )
                } else {
                    format!(
                        r#"<w:r meta:run="keep"><w:rPr><w:b/></w:rPr><d:commentReference d:id="{root}" meta:reference="keep"/>{suffix}</w:r>"#
                    )
                };
                xml.splice(reference, source.bytes());
                if !local_alias {
                    xml = String::from_utf8(xml)
                        .unwrap()
                        .replace("w:", "d:")
                        .replace("xmlns:w=", "xmlns:d=")
                        .replace("<d:document ", "<d:document xmlns:meta=\"urn:producer\" ")
                        .into_bytes();
                }
                seed.package.set_part(&part, xml);
                let mut zip = std::io::Cursor::new(Vec::new());
                seed.package.write_to(&mut zip).unwrap();
                let mut document = Document::from_bytes(&zip.into_inner()).unwrap();
                let before = document.to_bytes().unwrap();
                let result = document.reply_to(root, "Ben", "reply");
                if local_alias || kind == 2 {
                    // The unchanged namespace transport already refuses this
                    // local-run alias form on the archived predecessor.
                    assert!(result.is_err());
                    assert_eq!(document.to_bytes().unwrap(), before);
                } else {
                    let reply = result.unwrap();
                    assert_eq!(
                        document.comment_anchor_text(reply).unwrap().as_deref(),
                        Some("alpha beta")
                    );
                }
            }
        }
    }

    #[test]
    fn issue434_comment_owned_cleanup_preserves_producer_metadata_and_imported_aliases() {
        for mode in 0..8 {
            let mut document = Document::new();
            document.add_paragraph("anchor");
            document
                .add_comment_on_text("anchor", 0, "Ada", None, "root", None)
                .unwrap();
            if mode == 7 {
                document = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
                assert!(!document.comments_owned);
            }
            let comments = document.comments.as_mut().map(Arc::make_mut).unwrap();
            comments.comments.clear();
            if mode == 1 {
                for (name, _) in &mut comments.root_attributes {
                    if name == "xmlns:mc" {
                        *name = "xmlns:compat".to_owned();
                    } else if name == "mc:Ignorable" {
                        *name = "compat:Ignorable".to_owned();
                    }
                }
            } else if mode == 2 {
                comments
                    .root_attributes
                    .iter_mut()
                    .find(|(name, _)| name == "xmlns:w14")
                    .unwrap()
                    .1 = "urn:producer".to_owned();
            } else if mode == 3 {
                comments
                    .root_attributes
                    .iter_mut()
                    .find(|(name, _)| name == "mc:Ignorable")
                    .unwrap()
                    .1 = "w14 producer".to_owned();
            } else if mode == 4 {
                comments
                    .root_attributes
                    .iter_mut()
                    .find(|(name, _)| name == "xmlns:mc")
                    .unwrap()
                    .1 = "urn:producer".to_owned();
            } else if mode == 5 {
                comments
                    .root_attributes
                    .push(("producer".to_owned(), "keep".to_owned()));
            } else if mode == 6 {
                comments
                    .extra_xml
                    .push((0, b"<keep xmlns=\"urn:producer\"/>".to_vec()));
            }
            let before = comments.clone();
            document.remove_owned_empty_comment_parts();
            if mode < 2 {
                assert!(document.comments_part_name.is_none(), "mode={mode}");
            } else {
                assert!(document.comments_part_name.is_some(), "mode={mode}");
                assert_eq!(document.comments.as_deref(), Some(&before));
            }
        }
    }

    const WORD_VERSION: &str = "16.115.3";
    const WORD_BUILD: &str = "16.115.26112915";
    const WORD_COMMENT_CANDIDATE_SHA256: &str =
        "1189834a3dad8fbaef2867d590e01adfcd3d520aa1181c7a6871bab26f61543b";

    fn word_comment_candidate() -> Document {
        let mut document =
            Document::new_with_profile(crate::document::WordCreationProfile::Minimal(
                crate::document::WordPackageClass::Document,
            ));
        let mut paragraph = document.add_paragraph("");
        paragraph.add_run("Review ");
        paragraph.add_run("this sentence.");
        drop(paragraph);
        let root = document
            .add_comment(
                RunRange {
                    start: RunPosition {
                        body_index: 0,
                        run_index: 0,
                    },
                    end: RunPosition {
                        body_index: 0,
                        run_index: 2,
                    },
                },
                "Ada Lovelace",
                Some("AL"),
                "Please verify this sentence.",
            )
            .expect("add candidate comment");
        document
            .reply_to(root, "Ben", "Verified and ready.")
            .expect("add candidate reply");
        assert!(
            document
                .resolve_comment(root, true)
                .expect("resolve candidate thread")
        );
        // Keep the recorded F-148 Word witness's historical package profile.
        f293_use_legacy_companions(&mut document.package, &document.doc_part_name);
        document
    }

    #[test]
    fn comment_reference_is_inserted_at_the_half_open_end() {
        let mut document = Document::new();
        let mut paragraph = document.add_paragraph("");
        paragraph.add_run("left");
        paragraph.add_run("right");
        drop(paragraph);
        let id = document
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
                "Ada",
                None,
                "Review",
            )
            .unwrap();

        let BodyContent::Paragraph(paragraph) = document.document.body.content[0].as_ref() else {
            panic!("body item should remain a paragraph");
        };
        assert!(matches!(
            paragraph.runs[1].content.as_slice(),
            [RunContent::CommentReference { id: reference, .. }] if *reference == id
        ));
        assert!(paragraph.comment_ranges.iter().any(|marker| matches!(
            marker,
            CommentRangeMarker::End {
                id: marker_id,
                run_index: 1,
                ..
            } if *marker_id == id
        )));
    }

    #[test]
    fn adding_a_comment_reserves_both_relationships_before_publication() {
        let mut source = Document::new_with_profile(crate::document::WordCreationProfile::Minimal(
            crate::document::WordPackageClass::Document,
        ));
        source.add_paragraph("review");
        let source_bytes = source.to_bytes().unwrap();
        let mut package =
            oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(source_bytes)).unwrap();
        package
            .get_or_create_part_rels("/word/document.xml")
            .add_with_id(
                &format!("rId{}", u32::MAX),
                "urn:exhaustion",
                "unchanged.bin",
            );
        let mut bytes = std::io::Cursor::new(Vec::new());
        package.write_to(&mut bytes).unwrap();
        let mut document = Document::from_bytes(bytes.get_ref()).unwrap();
        let package_bytes = |document: &Document| {
            let mut bytes = std::io::Cursor::new(Vec::new());
            document.package.write_to(&mut bytes).unwrap();
            bytes.into_inner()
        };
        let before = package_bytes(&document);

        let error = document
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
                "Ada",
                None,
                "Review",
            )
            .unwrap_err();

        assert!(
            error
                .to_string()
                .contains("comments relationship allocation failed")
        );
        assert_eq!(package_bytes(&document), before);
        assert!(document.comments.is_none());
        assert!(document.comments_extended.is_none());
        assert!(document.comments_part_name.is_none());
        assert!(document.comments_extended_part_name.is_none());
    }

    #[test]
    fn reply_and_resolve_roll_back_comments_extended_relationship_exhaustion() {
        fn exhausted_document() -> Document {
            let mut source =
                Document::new_with_profile(crate::document::WordCreationProfile::Minimal(
                    crate::document::WordPackageClass::Document,
                ));
            source.add_paragraph("review");
            source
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
                    "Ada",
                    None,
                    "Review",
                )
                .unwrap();
            let mut package =
                OpcPackage::from_reader(std::io::Cursor::new(source.to_bytes().unwrap())).unwrap();
            package.parts.remove(DEFAULT_COMMENTS_EXTENDED_PART);
            package
                .content_types
                .overrides
                .remove(DEFAULT_COMMENTS_EXTENDED_PART);
            let relationships = package.get_or_create_part_rels("/word/document.xml");
            relationships
                .items
                .retain(|relationship| relationship.rel_type != COMMENTS_EXTENDED_REL_TYPE);
            relationships.add_with_id(
                &format!("rId{}", u32::MAX),
                "urn:exhaustion",
                "unchanged.bin",
            );
            let mut bytes = std::io::Cursor::new(Vec::new());
            package.write_to(&mut bytes).unwrap();
            Document::from_bytes(bytes.get_ref()).unwrap()
        }

        let package_bytes = |document: &Document| {
            let mut bytes = std::io::Cursor::new(Vec::new());
            document.package.write_to(&mut bytes).unwrap();
            bytes.into_inner()
        };

        let mut reply = exhausted_document();
        let root = reply.comments()[0].id();
        let before = package_bytes(&reply);
        let error = reply.reply_to(root, "Ben", "Done").unwrap_err();
        assert!(
            error
                .to_string()
                .contains("comments-extended relationship allocation failed")
        );
        assert_eq!(package_bytes(&reply), before);
        assert!(reply.comments_extended.is_none());
        assert!(reply.comments_extended_part_name.is_none());
        assert_eq!(reply.comments().len(), 1);

        let mut resolved = exhausted_document();
        let root = resolved.comments()[0].id();
        let before = package_bytes(&resolved);
        let error = resolved.resolve_comment(root, true).unwrap_err();
        assert!(
            error
                .to_string()
                .contains("comments-extended relationship allocation failed")
        );
        assert_eq!(package_bytes(&resolved), before);
        assert!(resolved.comments_extended.is_none());
        assert!(resolved.comments_extended_part_name.is_none());
        assert_eq!(resolved.comments()[0].resolved(), None);
    }

    #[test]
    fn successful_legacy_comment_upgrades_keep_reserved_relationships_and_parts() {
        fn legacy_document() -> Document {
            let mut source =
                Document::new_with_profile(crate::document::WordCreationProfile::Minimal(
                    crate::document::WordPackageClass::Document,
                ));
            source.add_paragraph("review");
            source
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
                    "Ada",
                    None,
                    "Review",
                )
                .unwrap();
            let mut package =
                OpcPackage::from_reader(std::io::Cursor::new(source.to_bytes().unwrap())).unwrap();
            package.parts.remove(DEFAULT_COMMENTS_EXTENDED_PART);
            package
                .content_types
                .overrides
                .remove(DEFAULT_COMMENTS_EXTENDED_PART);
            package
                .get_or_create_part_rels("/word/document.xml")
                .items
                .retain(|relationship| relationship.rel_type != COMMENTS_EXTENDED_REL_TYPE);
            let mut bytes = std::io::Cursor::new(Vec::new());
            package.write_to(&mut bytes).unwrap();
            Document::from_bytes(bytes.get_ref()).unwrap()
        }

        for reply in [false, true] {
            let mut document = legacy_document();
            let root = document.comments()[0].id();
            if reply {
                document.reply_to(root, "Ben", "Done").unwrap();
            } else {
                assert!(document.resolve_comment(root, true).unwrap());
            }
            let extended_part = document.comments_extended_part_name.clone().unwrap();
            let extended_relationship = document
                .package
                .get_part_rels("/word/document.xml")
                .and_then(|relationships| relationships.get_by_type(COMMENTS_EXTENDED_REL_TYPE))
                .unwrap()
                .id
                .clone();

            let hyperlink = document.add_hyperlink_relationship("https://example.com");
            let imported_part = Arc::make_mut(&mut document.identifiers)
                .reserve_fragment_part_name(&extended_part)
                .unwrap();

            assert_ne!(hyperlink, extended_relationship);
            assert_ne!(imported_part, extended_part);
        }
    }

    #[test]
    fn comment_removal_retains_owned_empty_parts_with_opaque_root_payload() {
        let mut document = Document::new();
        document.add_paragraph("anchor");
        let id = document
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
                "Ada",
                None,
                "root",
            )
            .unwrap();
        let raw =
            br#"<x:opaque xmlns:x="urn:producer" x:flag='exact'><x:child /></x:opaque>"#.to_vec();
        document
            .comments
            .as_mut()
            .map(Arc::make_mut)
            .unwrap()
            .extra_xml
            .push((1, raw.clone()));
        document
            .comments_extended
            .as_mut()
            .map(Arc::make_mut)
            .unwrap()
            .extra_xml
            .push((1, raw.clone()));
        document.comments_dirty = true;
        assert!(document.remove_comment(id).unwrap());
        assert!(document.comments().is_empty());
        let saved = document.to_bytes().unwrap();
        let package = OpcPackage::from_reader(std::io::Cursor::new(saved)).unwrap();
        for part in [DEFAULT_COMMENTS_PART, DEFAULT_COMMENTS_EXTENDED_PART] {
            let xml = package.get_part(part).unwrap();
            assert!(xml.windows(raw.len()).any(|window| window == raw), "{part}");
        }
    }

    #[test]
    fn removing_the_last_owned_comment_retires_its_complete_identifier_bundle() {
        fn final_document(with_history: bool) -> Document {
            let mut document =
                Document::new_with_profile(crate::document::WordCreationProfile::Minimal(
                    crate::document::WordPackageClass::Document,
                ));
            document.add_paragraph("review");
            let range = RunRange {
                start: RunPosition {
                    body_index: 0,
                    run_index: 0,
                },
                end: RunPosition {
                    body_index: 0,
                    run_index: 1,
                },
            };
            if with_history {
                let old = document.add_comment(range, "Ada", None, "Old").unwrap();
                assert!(document.remove_comment(old).unwrap());
                assert!(document.comments_part_name.is_none());
                assert!(document.comments_extended_part_name.is_none());
                assert!(document.package.get_part(DEFAULT_COMMENTS_PART).is_none());
                assert!(
                    document
                        .package
                        .get_part(DEFAULT_COMMENTS_EXTENDED_PART)
                        .is_none()
                );
            }
            let id = document.add_comment(range, "Ada", None, "Final").unwrap();
            assert_eq!(id, 0);
            document
        }

        let mut history = final_document(true);
        let mut direct = final_document(false);
        let history_bytes = history.to_bytes().unwrap();
        let direct_bytes = direct.to_bytes().unwrap();
        assert_eq!(history_bytes, direct_bytes);
        let history_package = OpcPackage::from_reader(std::io::Cursor::new(history_bytes)).unwrap();
        let direct_package = OpcPackage::from_reader(std::io::Cursor::new(direct_bytes)).unwrap();
        assert_eq!(
            history_package.get_part(DEFAULT_COMMENTS_PART),
            direct_package.get_part(DEFAULT_COMMENTS_PART)
        );
    }

    #[test]
    fn comment_reference_splits_a_hyperlink_at_the_range_end() {
        let mut document = Document::new();
        let mut paragraph = document.add_paragraph("");
        paragraph.add_run("left");
        paragraph.add_run("right");
        drop(paragraph);
        let BodyContent::Paragraph(paragraph) =
            std::sync::Arc::make_mut(&mut document.document.body.content[0])
        else {
            panic!("body item should remain a paragraph");
        };
        paragraph.hyperlinks.push(HyperlinkSpan {
            rel_id: Some("rIdLink".to_owned()),
            anchor: None,
            tooltip: None,
            doc_location: None,
            run_start: 0,
            run_end: 2,
            extra_attributes: Vec::new(),
            extra_xml: Vec::new(),
            preserved_raw_before: None,
        });

        document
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
                "Ada",
                None,
                "Review",
            )
            .unwrap();

        let BodyContent::Paragraph(paragraph) = document.document.body.content[0].as_ref() else {
            panic!("body item should remain a paragraph");
        };
        assert_eq!(paragraph.hyperlinks.len(), 2);
        assert_eq!(paragraph.hyperlinks[0].run_start, 0);
        assert_eq!(paragraph.hyperlinks[0].run_end, 1);
        assert_eq!(paragraph.hyperlinks[1].run_start, 2);
        assert_eq!(paragraph.hyperlinks[1].run_end, 3);
    }

    #[test]
    fn resolving_a_reply_resolves_the_thread_root() {
        let mut document = Document::new();
        document.add_paragraph("thread");
        let root = document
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
                "Ada",
                None,
                "Review",
            )
            .unwrap();
        let reply = document.reply_to(root, "Ben", "Done").unwrap();

        assert!(document.resolve_comment(reply, true).unwrap());
        let comments = document.comments();
        assert_eq!(comments[0].resolved(), Some(true));
        assert_eq!(comments[1].resolved(), Some(false));
    }

    /// Five comments whose `w15:commentEx` rows are keyed, as Word and Google
    /// Docs key them, by the paraId of each comment's last paragraph: a reply
    /// of two paragraphs, a reply to a parent of two paragraphs and a
    /// resolved comment of two paragraphs.
    fn multi_paragraph_threads() -> Document {
        const COMMENTS: [(&str, &[&str]); 5] = [
            ("Ada", &["1A000001"]),
            ("Ben", &["1B000001", "1B000002"]),
            ("Ada", &["2A000001", "2A000002"]),
            ("Ben", &["2B000001"]),
            ("Ada", &["3A000001", "3A000002"]),
        ];
        let mut document = Document::new();
        let mut paragraph = document.add_paragraph("");
        paragraph.add_run("anchor");
        let range = RunRange {
            start: RunPosition {
                body_index: 0,
                run_index: 0,
            },
            end: RunPosition {
                body_index: 0,
                run_index: 1,
            },
        };
        drop(paragraph);
        let ids = COMMENTS
            .iter()
            .map(|(author, _)| document.add_comment(range, author, None, "x").unwrap())
            .collect::<Vec<_>>();
        let comments = ids
            .iter()
            .zip(COMMENTS)
            .map(|(id, (author, para_ids))| {
                let paragraphs = para_ids
                    .iter()
                    .map(|para_id| {
                        format!(
                            r#"<w:p w14:paraId="{para_id}"><w:r><w:t>{para_id}</w:t></w:r></w:p>"#
                        )
                    })
                    .collect::<String>();
                format!(r#"<w:comment w:id="{id}" w:author="{author}">{paragraphs}</w:comment>"#)
            })
            .collect::<String>();
        let comments = format!(
            r#"<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">{comments}</w:comments>"#
        );
        let extended = r#"<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="1A000001" w15:done="0"/><w15:commentEx w15:paraId="1B000002" w15:paraIdParent="1A000001" w15:done="0"/><w15:commentEx w15:paraId="2A000002" w15:done="0"/><w15:commentEx w15:paraId="2B000001" w15:paraIdParent="2A000002" w15:done="0"/><w15:commentEx w15:paraId="3A000002" w15:done="1"/></w15:commentsEx>"#;
        let mut package =
            OpcPackage::from_reader(std::io::Cursor::new(document.to_bytes().unwrap())).unwrap();
        f293_use_legacy_companions(&mut package, &document.doc_part_name);
        package.parts.insert(
            DEFAULT_COMMENTS_PART.to_owned(),
            comments.into_bytes().into(),
        );
        package.parts.insert(
            DEFAULT_COMMENTS_EXTENDED_PART.to_owned(),
            extended.as_bytes().to_vec().into(),
        );
        let mut bytes = std::io::Cursor::new(Vec::new());
        package.write_to(&mut bytes).unwrap();
        Document::from_bytes(bytes.get_ref()).unwrap()
    }

    fn comment_extensions(document: &Document) -> Vec<(String, Option<String>, Option<bool>)> {
        document
            .comments_extended
            .as_deref()
            .unwrap()
            .comments
            .iter()
            .map(|entry| {
                (
                    entry.para_id.clone(),
                    entry.para_id_parent.clone(),
                    entry.done,
                )
            })
            .collect()
    }

    #[test]
    fn threads_and_resolved_state_read_through_the_last_paragraph() {
        let document = multi_paragraph_threads();
        let comments = document.comments();
        let ids = comments.iter().map(CommentRef::id).collect::<Vec<_>>();
        let observed = comments
            .iter()
            .map(|comment| (comment.parent_id(), comment.resolved()))
            .collect::<Vec<_>>();

        assert_eq!(
            observed,
            [
                (None, Some(false)),
                (Some(ids[0]), Some(false)),
                (None, Some(false)),
                (Some(ids[2]), Some(false)),
                (None, Some(true)),
            ]
        );
        assert_eq!(comments[1].text(), "1B000001\n1B000002");
    }

    #[test]
    fn reply_and_resolve_write_the_parent_last_paragraph() {
        let mut document = multi_paragraph_threads();
        let parent = document.comments()[2].id();

        let reply = document.reply_to(parent, "Cy", "new reply").unwrap();
        assert!(document.resolve_comment(parent, true).unwrap());

        let extensions = comment_extensions(&document);
        let reply_row = extensions.last().unwrap();
        assert_eq!(reply_row.1.as_deref(), Some("2A000002"));
        assert!(
            extensions
                .iter()
                .any(|(para_id, _, done)| para_id == "2A000002" && *done == Some(true))
        );
        assert!(
            extensions
                .iter()
                .all(|(para_id, _, _)| para_id != "2A000001")
        );
        let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
        let comments = reopened.comments();
        let reread = comments
            .iter()
            .find(|comment| comment.id() == reply)
            .unwrap();
        assert_eq!(reread.parent_id(), Some(parent));
        assert_eq!(comments[2].resolved(), Some(true));
    }

    #[test]
    fn removing_a_parent_of_several_paragraphs_removes_its_reply() {
        let mut document = multi_paragraph_threads();
        let ids = document
            .comments()
            .iter()
            .map(CommentRef::id)
            .collect::<Vec<_>>();

        assert!(document.remove_comment(ids[2]).unwrap());

        let remaining = document
            .comments()
            .iter()
            .map(CommentRef::id)
            .collect::<Vec<_>>();
        assert_eq!(remaining, [ids[0], ids[1], ids[4]]);
        assert!(
            comment_extensions(&document)
                .iter()
                .all(|(para_id, _, _)| para_id != "2A000002" && para_id != "2B000001")
        );
    }

    #[test]
    fn a_windows_line_ending_starts_a_paragraph_without_a_carriage_return() {
        let mut document = multi_paragraph_threads();
        let root = document.comments()[0].id();

        let reply = document.reply_to(root, "Cy", "first\r\nsecond").unwrap();

        let comments = document.comments();
        let reply = comments
            .iter()
            .find(|comment| comment.id() == reply)
            .unwrap();
        assert_eq!(reply.text(), "first\nsecond");
    }

    #[test]
    fn each_line_of_a_comment_text_becomes_one_paragraph() {
        let mut document = multi_paragraph_threads();
        let read = document.comments()[1].text();

        let root = document.comments()[0].id();
        let reply = document.reply_to(root, "Cy", &read).unwrap();
        let comment = document
            .comments
            .as_deref()
            .unwrap()
            .comments
            .iter()
            .find(|comment| comment.id == reply)
            .unwrap();
        assert_eq!(comment.paragraphs.len(), 2);
        let last = comment.paragraph_ids[1].clone().unwrap();
        assert_ne!(comment.paragraph_ids[0].as_deref(), Some(last.as_str()));
        assert_eq!(
            comment_extensions(&document).last().unwrap(),
            &(last, Some("1A000001".to_owned()), None)
        );
        let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
        let comments = reopened.comments();
        let reread = comments
            .iter()
            .find(|comment| comment.id() == reply)
            .unwrap();
        assert_eq!(reread.text(), read);
        assert_eq!(reread.parent_id(), Some(root));
    }

    #[test]
    fn every_comment_entry_point_preserves_empty_lines_and_unique_paragraph_ids() {
        let mut document = Document::new();
        document.add_paragraph("anchor");
        let range = RunRange {
            start: RunPosition {
                body_index: 0,
                run_index: 0,
            },
            end: RunPosition {
                body_index: 0,
                run_index: 1,
            },
        };
        let text = "first\n\nlast\n";
        let root = document.add_comment(range, "Ada", None, text).unwrap();
        let found = document
            .add_comment_on_text("anchor", 0, "Ben", None, text, None)
            .unwrap();
        let location = document.paragraph_story_location(0).unwrap().unwrap();
        let story = document
            .add_story_comment(
                StoryRunRange {
                    start: StoryRunPosition {
                        location: location.clone(),
                        run_index: 0,
                    },
                    end: StoryRunPosition {
                        location,
                        run_index: 1,
                    },
                },
                "Cy",
                None,
                text,
            )
            .unwrap();
        let reply = document.reply_to(root, "Dee", text).unwrap();
        let empty = document.reply_to(root, "Eve", "").unwrap();
        let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
        let model = reopened.comments.as_deref().unwrap();
        let mut occupied = HashSet::new();
        for id in [root, found, story, reply, empty] {
            let comment = model.comments.iter().find(|item| item.id == id).unwrap();
            let expected = if id == empty { "" } else { text };
            assert_eq!(comment.paragraphs.len(), expected.split('\n').count());
            assert_eq!(
                reopened
                    .comments()
                    .iter()
                    .find(|item| item.id() == id)
                    .unwrap()
                    .text(),
                expected
            );
            for (index, paragraph) in comment.paragraphs.iter().enumerate() {
                assert_eq!(
                    paragraph
                        .properties
                        .as_ref()
                        .and_then(|p| p.style_id.as_deref()),
                    Some("CommentText")
                );
                assert_eq!(
                    paragraph
                        .runs
                        .iter()
                        .flat_map(|run| &run.extra_xml)
                        .filter(|raw| raw.windows(13).any(|part| part == b"annotationRef"))
                        .count(),
                    usize::from(index == 0)
                );
            }
            for para_id in comment.paragraph_ids.iter().flatten() {
                assert!(occupied.insert(para_id.clone()));
            }
        }
        let xml = std::str::from_utf8(reopened.package.parts.get(DEFAULT_COMMENTS_PART).unwrap())
            .unwrap();
        assert!(!xml.contains("first\n"));
    }

    #[test]
    fn missing_final_paragraph_ids_are_allocated_without_replacing_earlier_ids() {
        for reply in [false, true] {
            let mut document = multi_paragraph_threads();
            let parent = document.comments()[2].id();
            document
                .comments
                .as_mut()
                .map(Arc::make_mut)
                .unwrap()
                .comments[2]
                .paragraph_ids[1] = None;
            if reply {
                document.reply_to(parent, "Cy", "reply\nlast").unwrap();
            } else {
                document.resolve_comment(parent, true).unwrap();
            }
            let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
            let comment = &reopened.comments.as_deref().unwrap().comments[2];
            assert_eq!(comment.paragraph_ids[0].as_deref(), Some("2A000001"));
            let last = comment.paragraph_ids[1].as_deref().unwrap();
            assert_ne!(last, "2A000001");
            assert!(
                comment_extensions(&reopened)
                    .iter()
                    .any(|(id, _, done)| id == last && (reply || *done == Some(true)))
            );
            if reply {
                assert_eq!(
                    reopened.comments().last().unwrap().parent_id(),
                    Some(parent)
                );
            }
        }
    }

    #[test]
    fn fragment_import_keeps_last_paragraph_threads_and_unsupported_xml() {
        let mut source = multi_paragraph_threads();
        let root = source.comments()[2].id();
        let raw = br#"<x:keep xmlns:x="urn:producer" x:flag='exact'><x:child /></x:keep>"#.to_vec();
        source
            .comments
            .as_mut()
            .map(Arc::make_mut)
            .unwrap()
            .comments[2]
            .extra_xml
            .push((1, raw.clone()));
        let mut destination = Document::new();
        let remap = destination
            .import_fragment_comments_staged(
                source.comments.as_deref(),
                source.comments_extended.as_deref(),
                &[root.to_string()],
                source.comments_part_name.as_deref(),
            )
            .unwrap();
        assert_eq!(remap.comment_ids.len(), 2);
        let bytes = destination.to_bytes().unwrap();
        let reopened = Document::from_bytes(&bytes).unwrap();
        let comments = reopened.comments();
        assert_eq!(comments.len(), 2);
        assert_eq!(comments[1].parent_id(), Some(comments[0].id()));
        let xml = reopened.package.parts.get(DEFAULT_COMMENTS_PART).unwrap();
        assert!(xml.windows(raw.len()).any(|window| window == raw));
    }

    #[test]
    fn removing_a_root_removes_nested_replies_linked_to_legacy_first_paragraphs() {
        let mut document = multi_paragraph_threads();
        let root = document.comments()[0].id();
        let child = document.comments()[1].id();
        let grandchild = document.reply_to(child, "Cy", "nested").unwrap();
        let own = document
            .comments
            .as_deref()
            .unwrap()
            .comments
            .last()
            .unwrap()
            .paragraph_ids[0]
            .clone()
            .unwrap();
        let row = document
            .comments_extended
            .as_mut()
            .map(Arc::make_mut)
            .unwrap()
            .comments
            .iter_mut()
            .find(|row| row.para_id == own)
            .unwrap();
        row.para_id_parent = Some("1B000001".to_owned());
        assert_eq!(document.comments().last().unwrap().parent_id(), Some(child));
        assert!(document.remove_comment(root).unwrap());
        assert!(
            document
                .comments()
                .iter()
                .all(|comment| ![root, child, grandchild].contains(&comment.id()))
        );
        let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
        assert_eq!(reopened.comments().len(), 3);
    }

    #[test]
    fn removing_a_reference_run_keeps_an_unrelated_empty_run() {
        let mut paragraph = CT_P::new();
        paragraph.runs.push(CT_R {
            properties: None,
            content: Vec::new(),
            extra_xml: Vec::new(),
            extra_xml_positions: Vec::new(),
            alt_drawings: Vec::new(),
        });
        paragraph.runs.push(CT_R {
            properties: Some(Default::default()),
            content: vec![RunContent::CommentReference {
                id: 7,
                raw_before: 0,
            }],
            extra_xml: Vec::new(),
            extra_xml_positions: Vec::new(),
            alt_drawings: Vec::new(),
        });

        remove_anchors_from_paragraph(&mut paragraph, &HashSet::from([7]));

        assert_eq!(paragraph.runs.len(), 1);
        assert!(paragraph.runs[0].content.is_empty());
    }

    #[test]
    fn word_comment_candidate_is_bound_to_recorded_sha() {
        let output = std::env::temp_dir().join(format!(
            "rdocx-f148-word-comment-{}.docx",
            std::process::id()
        ));
        word_comment_candidate()
            .save(&output)
            .expect("write SHA-bound candidate");
        assert_eq!(sha256(&output), WORD_COMMENT_CANDIDATE_SHA256);
        fs::remove_file(output).expect("remove temporary candidate");
    }

    #[test]
    #[ignore = "requires pinned Microsoft Word and human thread UI evidence"]
    fn word_opens_comment_reply_and_resolved_thread_without_repair() {
        let output = std::env::var_os("RDOCX_WORD_COMMENT_GATE_OUTPUT")
            .map(PathBuf::from)
            .expect("set RDOCX_WORD_COMMENT_GATE_OUTPUT to the SHA-bound .docx path");
        word_comment_candidate()
            .save(&output)
            .expect("write Word comment candidate");
        assert_eq!(sha256(&output), WORD_COMMENT_CANDIDATE_SHA256);
        let plist = "/Applications/Microsoft Word.app/Contents/Info.plist";
        assert_eq!(
            plist_value(plist, "CFBundleShortVersionString"),
            WORD_VERSION
        );
        assert_eq!(plist_value(plist, "CFBundleVersion"), WORD_BUILD);
    }

    fn sha256(path: &Path) -> String {
        let output = Command::new("shasum")
            .args(["-a", "256"])
            .arg(path)
            .output()
            .unwrap_or_else(|error| panic!("{}: run shasum: {error}", path.display()));
        assert!(
            output.status.success(),
            "shasum failed: {}",
            String::from_utf8_lossy(&output.stderr)
        );
        String::from_utf8(output.stdout)
            .expect("shasum output is utf8")
            .split_whitespace()
            .next()
            .expect("shasum digest")
            .to_owned()
    }

    fn plist_value(path: &str, key: &str) -> String {
        let output = Command::new("/usr/libexec/PlistBuddy")
            .args(["-c", &format!("Print :{key}"), path])
            .output()
            .expect("read application plist");
        assert!(output.status.success());
        String::from_utf8(output.stdout)
            .expect("plist value is utf8")
            .trim()
            .to_owned()
    }
    #[test]
    fn glossary_omission_preserves_mixed_carriers_and_refuses_opaque_marker_payload() {
        let marker = r#"<q:commentReference q:id="4"/>"#;
        let xml = format!(
            r#"<q:p xmlns:q="{}" xmlns:x="urn:producer"><q:r x:keep="yes"><q:rPr><q:b/></q:rPr><?keep same?>{marker}<!--stay--><x:commentReference x:id="4"/></q:r></q:p>"#,
            rdocx_oxml::namespace::W_NS
        );
        assert_eq!(
            Document::omit_comment_markers(xml.as_bytes()).unwrap(),
            xml.replace(marker, "").as_bytes()
        );
        for invalid in [
            r#"<q:commentReference/>"#,
            r#"<q:commentReference q:id="bad"/>"#,
            r#"<q:commentReference q:id="4"><x:opaque/></q:commentReference>"#,
        ] {
            let invalid = xml.replace(marker, invalid);
            assert!(Document::omit_comment_markers(invalid.as_bytes()).is_err());
        }
    }

    #[test]
    fn fx285_reply_direct_runs_keep_reference_and_avoid_path_builders() {
        for run_count in [0, 1, 9] {
            let mut document = Document::new();
            document.add_paragraph("thirty");
            let root = document
                .add_comment_on_text("thirty", 0, "Ada", None, "root", None)
                .unwrap();
            let mut neighbor = CT_P::new();
            for _ in 0..run_count {
                neighbor.add_run("neighbor");
            }
            *document.add_paragraph("").inner = neighbor;
            COMMENT_REPLY_PATH_BUILDERS.with(|counts| counts.set(Some([0; 2])));
            let reply = document
                .reply_to_with_initials(
                    root,
                    "Ben",
                    Some("B"),
                    "one\ntwo",
                    Some("2026-09-29T10:45:00Z"),
                )
                .unwrap();
            let work = COMMENT_REPLY_PATH_BUILDERS.with(|counts| counts.replace(None).unwrap());
            assert_eq!((root, reply), (0, 1));
            let part = document.doc_part_name.clone();
            assert_eq!(
                issue434_reply_markers(&mut document, &part),
                [(0, 0), (0, 1), (1, 0), (2, 0), (1, 1), (2, 1)]
            );
            let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
            let comments = reopened.comments();
            assert_eq!(comments.len(), 2);
            assert_eq!(comments[1].parent_id(), Some(root));
            assert_eq!(comments[1].text(), "one\ntwo");
            assert_eq!(comments[1].initials(), Some("B"));
            assert_eq!(comments[1].date(), Some("2026-09-29T10:45:00Z"));
            assert_eq!(
                comments[1].anchor_text().unwrap().as_deref(),
                Some("thirty")
            );
            assert_eq!(
                reopened.paragraphs()[1].text(),
                "neighbor".repeat(run_count)
            );
            // Old-source RED: the actual completed builder calls are positive,
            // after successful public reply, exact range and reopen semantics.
            assert_eq!(
                work[0], 0,
                "eligible paragraph builder calls, runs={run_count}: {work:?}"
            );
            assert_eq!(work[1], 0);
        }
        if let Some(input) = std::env::var_os("RDOCX_FX285_SHARED_INPUT") {
            let output = std::env::var_os("RDOCX_FX285_NATIVE_OUTPUT")
                .expect("shared-source qualification requires the Native output path");
            let source = std::fs::read(&input).unwrap();
            let mut document = Document::from_bytes(&source).unwrap();
            let reply = document
                .reply_to_with_initials(
                    0,
                    "Ben",
                    Some("B"),
                    "one\ntwo",
                    Some("2026-09-29T10:45:00Z"),
                )
                .unwrap();
            assert_eq!(reply, 1);
            let bytes = document.to_bytes().unwrap();
            let reopened = Document::from_bytes(&bytes).unwrap();
            let comments = reopened.comments();
            assert_eq!(comments.len(), 2);
            assert_eq!(
                (comments[0].id(), comments[0].author(), comments[0].text()),
                (0, Some("Ada"), "root".to_owned())
            );
            assert_eq!(
                (
                    comments[1].id(),
                    comments[1].parent_id(),
                    comments[1].author(),
                    comments[1].initials(),
                    comments[1].date(),
                    comments[1].text()
                ),
                (
                    1,
                    Some(0),
                    Some("Ben"),
                    Some("B"),
                    Some("2026-09-29T10:45:00Z"),
                    "one\ntwo".to_owned()
                )
            );
            assert_eq!(
                comments[1].anchor_text().unwrap().as_deref(),
                Some("thirty")
            );
            let part = document.doc_part_name.clone();
            assert_eq!(
                issue434_reply_markers(&mut document, &part),
                [(0, 0), (0, 1), (1, 0), (2, 0), (1, 1), (2, 1)]
            );
            std::fs::write(output, &bytes).unwrap();
            let mut refused = Document::from_bytes(&source).unwrap();
            let before = refused.to_bytes().unwrap();
            let error = refused
                .reply_to_with_initials(
                    999,
                    "Ben",
                    Some("B"),
                    "one\ntwo",
                    Some("2026-09-29T10:45:00Z"),
                )
                .unwrap_err();
            assert!(
                matches!(&error, Error::Other(message) if message == "comment id 999 does not exist")
            );
            assert_eq!(refused.to_bytes().unwrap(), before);
            assert_eq!(std::fs::read(input).unwrap(), source);
        }
    }

    #[test]
    fn fx285_reply_recursive_and_namespace_refusals_keep_original_guards() {
        let mut document = Document::new();
        document.add_paragraph("thirty");
        let root = document
            .add_comment_on_text("thirty", 0, "Ada", None, "root", None)
            .unwrap();
        let word = rdocx_oxml::namespace::W_NS;
        let control = format!(
            r#"<w:p xmlns:w="{word}"><w:sdt><w:sdtPr/><w:sdtContent><w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>controlled neighbor</w:t></w:r></w:sdtContent></w:sdt></w:sdtContent></w:sdt></w:p>"#
        );
        *document.add_paragraph("").inner = CT_P::from_xml_fragment(control.as_bytes()).unwrap();
        for (offset, kind) in ["ins", "del", "moveTo", "moveFrom"].into_iter().enumerate() {
            let id = 77 + offset;
            let leaf = if matches!(kind, "del" | "moveFrom") {
                "delText"
            } else {
                "t"
            };
            let xml = format!(
                r#"<w:p xmlns:w="{word}"><w:{kind} w:id="{id}" w:author="Reviewer"><w:r><w:{leaf}>revision neighbor</w:{leaf}></w:r></w:{kind}></w:p>"#
            );
            *document.add_paragraph("").inner = CT_P::from_xml_fragment(xml.as_bytes()).unwrap();
        }
        COMMENT_REPLY_PATH_BUILDERS.with(|counts| counts.set(Some([0; 2])));
        let reply = document.reply_to(root, "Ben", "reply").unwrap();
        let work = COMMENT_REPLY_PATH_BUILDERS.with(|counts| counts.replace(None).unwrap());
        assert_eq!(
            document.comment_anchor_text(reply).unwrap().as_deref(),
            Some("thirty")
        );
        let reopened = Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
        assert_eq!(reopened.comments()[1].parent_id(), Some(root));
        // Q4351: the controlled and revision neighbours hold no parent
        // marker, so the parent-only reply reads no value for them.
        assert_eq!(
            work,
            [0, 0],
            "actual builder calls for unrelated recursive neighbours: {work:?}"
        );
        // A parent paragraph that itself holds a nested control and a revision
        // still builds recursive accepted run paths for the reply (A285-8).
        let mut recursive = Document::new();
        let parent_xml = format!(
            r#"<w:p xmlns:w="{word}"><w:r><w:t>thirty</w:t></w:r><w:sdt><w:sdtPr/><w:sdtContent><w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>controlled</w:t></w:r></w:sdtContent></w:sdt></w:sdtContent></w:sdt><w:ins w:id="90" w:author="Reviewer"><w:r><w:t>inserted</w:t></w:r></w:ins></w:p>"#
        );
        *recursive.add_paragraph("").inner =
            CT_P::from_xml_fragment(parent_xml.as_bytes()).unwrap();
        let recursive_root = recursive
            .add_comment_on_text("thirty", 0, "Ada", None, "root", None)
            .unwrap();
        COMMENT_REPLY_PATH_BUILDERS.with(|counts| counts.set(Some([0; 2])));
        let recursive_reply = recursive.reply_to(recursive_root, "Ben", "reply").unwrap();
        let recursive_work =
            COMMENT_REPLY_PATH_BUILDERS.with(|counts| counts.replace(None).unwrap());
        assert!(
            recursive_work[1] > 0,
            "actual recursive builder calls for the parent: {recursive_work:?}"
        );
        assert_eq!(
            recursive
                .comment_anchor_text(recursive_reply)
                .unwrap()
                .as_deref(),
            Some("thirty")
        );
        let before = document.to_bytes().unwrap();
        let error = document
            .reply_to_with_initials(999, "Ben", None, "reply", Some("not a date"))
            .unwrap_err();
        assert!(
            error
                .to_string()
                .starts_with("invalid RFC 3339 comment timestamp:")
        );
        assert_eq!(document.to_bytes().unwrap(), before);

        // A source-derived encoded-URI duplicate. Its exact earlier admission
        // or range refusal is retained; it is not a positive admission claim.
        let mut seed = Document::new();
        seed.add_paragraph("thirty");
        seed.add_paragraph("neighbor");
        seed.add_comment_on_text("thirty", 0, "Ada", None, "root", None)
            .unwrap();
        seed.flush_to_package(None).unwrap();
        let part = seed.doc_part_name.clone();
        let xml = String::from_utf8(seed.package.get_part(&part).unwrap().to_vec()).unwrap();
        let duplicate = r#"<w:r><q:commentReference xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/200&#54;/main" q:id="0"/></w:r>"#;
        let xml = xml.replacen(
            "<w:t>neighbor</w:t>",
            &format!("<w:t>neighbor</w:t></w:r>{duplicate}<w:r>"),
            1,
        );
        seed.package.set_part(&part, xml.into_bytes());
        let mut bytes = std::io::Cursor::new(Vec::new());
        seed.package.write_to(&mut bytes).unwrap();
        match Document::from_bytes(bytes.get_ref()) {
            Ok(mut candidate) => {
                let before = candidate.to_bytes().unwrap();
                let error = candidate.reply_to(0, "Ben", "reply").unwrap_err();
                eprintln!("FX285_ENCODED_DUPLICATE reply refusal: {error}");
                assert_eq!(candidate.to_bytes().unwrap(), before);
            }
            Err(error) => eprintln!("FX285_ENCODED_DUPLICATE earlier admission refusal: {error}"),
        }
    }
    #[test]
    #[cfg(debug_assertions)]
    fn f407_parser_attribute_work_retains_failed_prefixes() {
        use crate::document::{take_staging_work, take_template_comment_work};

        for (case, tail, copied_bytes, map_entries, records, success) in [
            (
                "decode-error",
                r#"<w:comment w:id="1" w:author="&F407missing;"/>"#,
                12,
                2,
                1,
                false,
            ),
            (
                "attribute-error",
                r#"<w:comment w:id="1" w:id="2"/>"#,
                6,
                2,
                1,
                false,
            ),
            (
                "body-error",
                r#"<w:comment w:id="1" w:author="A"></w:wrong>"#,
                13,
                3,
                1,
                false,
            ),
            (
                "complete",
                r#"<w:comment w:id="1" w:author="A"/>"#,
                13,
                3,
                2,
                true,
            ),
        ] {
            let xml = format!(
                r#"<w:comments xmlns:w="{}"><w:comment w:id="0"/>{tail}</w:comments>"#,
                rdocx_oxml::namespace::W_NS,
            );
            let _ = take_staging_work();
            let inactive = comment_part_entries(
                xml.as_bytes(),
                rdocx_oxml::namespace::W_NS,
                b"comments",
                b"comment",
            )
            .map(|entries| entries.len())
            .map_err(|error| error.to_string());
            assert_eq!(inactive.is_ok(), success, "{case}");
            assert_eq!(take_template_comment_work(), TemplateCommentWork::default());

            template_comment_proof_active(true);
            let active = comment_part_entries(
                xml.as_bytes(),
                rdocx_oxml::namespace::W_NS,
                b"comments",
                b"comment",
            )
            .map(|entries| entries.len())
            .map_err(|error| error.to_string());
            template_comment_proof_active(false);
            let work = take_template_comment_work();
            assert_eq!(active, inactive, "{case}");
            assert_eq!(work.copied_string_bytes, copied_bytes, "{case}");
            assert_eq!(work.map_entries, map_entries, "{case}");
            assert_eq!(work.entry_records, records, "{case}");
            assert!(work.vec_capacity_bytes >= copied_bytes, "{case}");
            assert!(!work.invalid, "{case}");
            assert_eq!(take_template_comment_work(), TemplateCommentWork::default());
        }
    }

    #[test]
    fn f407_common_selected_graph_keeps_none_scope_and_physical_alias_guards() {
        let source = multi_paragraph_threads();
        let owner = source.doc_part_name.clone();
        let selected = HashSet::from([0, 1]);
        let strict = source
            .comment_owned_graph_at(&owner, None, None, None, false, None)
            .unwrap();
        assert_eq!(strict.parents.len(), 5);
        assert!(
            !strict.markers.is_empty(),
            "None retains its actual physical inventory"
        );
        let projected = source
            .comment_owned_graph_at(&owner, None, None, Some(&selected), false, None)
            .unwrap();
        assert!(
            projected.markers.is_empty(),
            "Some suppresses only its internal marker inventory"
        );
        assert_eq!(projected.parents, BTreeMap::from([(0, None), (1, Some(0))]));
        assert!(
            !source
                .comment_source_inventory_at(&owner)
                .unwrap()
                .is_empty(),
            "logical projection never proves physical absence"
        );

        let mut unrelated = source.clone_for_staging();
        let part = unrelated
            .comment_relationship_part_at(&owner, COMMENTS_EXTENDED_REL_TYPE)
            .unwrap()
            .unwrap();
        let original = std::str::from_utf8(unrelated.package.get_part(&part).unwrap()).unwrap();
        unrelated.package.set_part(
            &part,
            original
                .replace(
                    "w15:paraIdParent=\"2A000002\"",
                    "w15:paraIdParent=\"FFFFFFFF\"",
                )
                .into_bytes(),
        );
        assert!(
            matches!(unrelated.comment_owned_graph_at(&owner, None, None, None, false, None), Err(Error::Other(message)) if message == "comment 3 has unknown parent FFFFFFFF")
        );
        assert_eq!(
            unrelated
                .comment_owned_graph_at(&owner, None, None, Some(&selected), false, None)
                .unwrap()
                .parents,
            projected.parents
        );
        let empty = unrelated
            .comment_owned_graph_at(&owner, None, None, Some(&HashSet::new()), false, None)
            .unwrap();
        assert!(empty.parents.is_empty() && empty.entries.is_empty() && empty.markers.is_empty());
        assert!(
            unrelated
                .comment_definition_entries_at(&owner, Some(&HashSet::new()))
                .unwrap()
                .unwrap()
                .1
                .is_empty()
        );

        let comment_part = source
            .comment_relationship_part_at(&owner, oxml_opc::relationship::rel_types::COMMENTS)
            .unwrap()
            .unwrap();
        for collision in ["1A000001", "1B000001"] {
            let mut ambiguous = source.clone_for_staging();
            let original =
                std::str::from_utf8(ambiguous.package.get_part(&comment_part).unwrap()).unwrap();
            ambiguous.package.set_part(
                &comment_part,
                original.replace("3A000002", collision).into_bytes(),
            );
            assert!(
                matches!(ambiguous.comment_owned_graph_at(&owner, None, None, Some(&selected), false, None), Err(Error::Other(message)) if message == "comment paragraph identity is ambiguous"),
                "selected terminal or nonterminal parent key must be compared with unselected owners"
            );
            assert!(
                ambiguous
                    .comment_owned_graph_at(&owner, None, None, None, false, None)
                    .is_err()
            );
        }

        let mut nonterminal = source.clone_for_staging();
        let part = nonterminal
            .comment_relationship_part_at(&owner, COMMENTS_EXTENDED_REL_TYPE)
            .unwrap()
            .unwrap();
        let original = std::str::from_utf8(nonterminal.package.get_part(&part).unwrap()).unwrap();
        nonterminal.package.set_part(
            &part,
            original
                .replace("w15:paraId=\"1B000002\"", "w15:paraId=\"1B000001\"")
                .into_bytes(),
        );
        assert!(
            matches!(nonterminal.comment_owned_graph_at(&owner, None, None, Some(&selected), false, None), Err(Error::Other(message)) if message == "comment companion paraId 1B000001 has unprovable linkage"),
            "a known selected nonterminal cannot be skipped as an unrelated row"
        );
        assert!(
            nonterminal
                .comment_owned_graph_at(&owner, None, None, None, false, None)
                .is_err()
        );

        let mut durable = source.clone_for_staging();
        let path = "/word/F407-selected-commentsIds.xml";
        let rows = r#"<m:commentsIds xmlns:m="http://schemas.microsoft.com/office/word/2016/wordml/cid"><m:commentId m:paraId="1A000001" m:durableId="AA000001"/><m:commentId m:paraId="1B000002" m:durableId="AA000002"/><m:commentId m:paraId="2A000002" m:durableId="AA000003"/><m:commentId m:paraId="2B000001" m:durableId="AA000004"/><m:commentId m:paraId="3A000002" m:durableId="aa000001"/></m:commentsIds>"#;
        durable.package.set_part(path, rows.as_bytes().to_vec());
        durable.package.get_or_create_part_rels(&owner).add_with_id(
            "rF407selectedIds",
            "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
            path,
        );
        assert!(
            matches!(durable.comment_owned_graph_at(&owner, None, None, Some(&selected), false, None), Err(Error::Other(message)) if message == "comment has invalid or duplicate durable identity")
        );
        durable.package.set_part(
            path,
            rows.replace("durableId=\"aa000001\"", "durableId=\"AA000005\"")
                .into_bytes(),
        );
        assert_eq!(
            durable
                .comment_owned_graph_at(&owner, None, None, Some(&selected), false, None)
                .unwrap()
                .parents,
            projected.parents
        );
        durable.package.set_part(
            path,
            rows.replace("paraId=\"3A000002\"", "paraId=\"FFFFFFFF\"")
                .replace("durableId=\"aa000001\"", "durableId=\"AA000005\"")
                .into_bytes(),
        );
        assert_eq!(
            durable
                .comment_owned_graph_at(&owner, None, None, Some(&selected), false, None)
                .unwrap()
                .parents,
            projected.parents,
            "a distinct unknown unrelated logical row is preserved rather than globally validated"
        );
        assert!(
            durable
                .comment_owned_graph_at(&owner, None, None, None, false, None)
                .is_err()
        );
    }

    fn f381_projection_mode_source() -> Document {
        let mut source = multi_paragraph_threads();
        let owner = source.doc_part_name.clone();
        for (part, relation, namespace, root, item, key) in [
            (
                "/word/F381-mode-ids.xml",
                "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
                "http://schemas.microsoft.com/office/word/2016/wordml/cid",
                "commentsIds",
                "commentId",
                "paraId",
            ),
            (
                "/word/F381-mode-cex.xml",
                "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible",
                "http://schemas.microsoft.com/office/word/2018/wordml/cex",
                "commentsExtensible",
                "commentExtensible",
                "durableId",
            ),
        ] {
            let mut xml =
                format!("<m:{root} xmlns:m=\"{namespace}\" xmlns:x=\"urn:F381-mode-foreign\">");
            for (para, durable) in [
                ("1A000001", "AA000001"),
                ("1B000002", "AA000002"),
                ("2A000002", "AA000003"),
                ("2B000001", "AA000004"),
                ("3A000002", "AA000005"),
            ] {
                let value = if key == "paraId" { para } else { durable };
                xml.push_str(&format!(
                    "<m:{item} m:{key}=\"{value}\"{} x:{key}=\"unowned\"/>",
                    if key == "paraId" {
                        format!(" m:durableId=\"{durable}\"")
                    } else {
                        String::new()
                    }
                ));
            }
            xml.push_str(&format!("</m:{root}>"));
            source.package.set_part(part, xml.into_bytes());
            source.package.content_types.add_override(
                part,
                &format!(
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.{root}+xml"
                ),
            );
            source.package.get_or_create_part_rels(&owner).add_with_id(
                if key == "paraId" {
                    "rF381ModeIds"
                } else {
                    "rF381ModeCex"
                },
                relation,
                part,
            );
        }
        source
    }

    #[test]
    fn f381_selected_transport_requires_proved_unselected_ownership() {
        let source = f381_projection_mode_source();
        let owner = source.doc_part_name.clone();
        let selected = HashSet::from([0, 1]);
        for mode in [false, true] {
            let graph = source
                .comment_owned_graph_at(&owner, None, None, Some(&selected), mode, None)
                .unwrap();
            assert_eq!(graph.parents, BTreeMap::from([(0, None), (1, Some(0))]));
            assert!(graph.markers.is_empty());
            for part in ["/word/F381-mode-ids.xml", "/word/F381-mode-cex.xml"] {
                assert_eq!(
                    graph.entries[part]
                        .iter()
                        .map(|(id, _)| *id)
                        .collect::<Vec<_>>(),
                    [0, 1]
                );
            }
            let empty = source
                .comment_owned_graph_at(&owner, None, None, Some(&HashSet::new()), mode, None)
                .unwrap();
            assert!(
                empty.parents.is_empty() && empty.entries.is_empty() && empty.markers.is_empty()
            );
        }
        let strict = source
            .comment_owned_graph_at(&owner, None, None, None, false, None)
            .unwrap();
        let ignored_flag = source
            .comment_owned_graph_at(&owner, None, None, None, true, None)
            .unwrap();
        assert_eq!(strict.parents, ignored_flag.parents);
        assert_eq!(strict.entries, ignored_flag.entries);
        let marker_fields = |markers: &BTreeMap<String, Vec<CommentSourceMarker>>| {
            markers
                .iter()
                .map(|(part, markers)| {
                    (
                        part.clone(),
                        markers
                            .iter()
                            .map(|marker| {
                                (
                                    marker.id,
                                    marker.family,
                                    marker.span.clone(),
                                    marker.empty_run.clone(),
                                )
                            })
                            .collect::<Vec<_>>(),
                    )
                })
                .collect::<BTreeMap<_, _>>()
        };
        assert_eq!(
            marker_fields(&strict.markers),
            marker_fields(&ignored_flag.markers)
        );

        let mut duplicate = source.clone_for_staging();
        let raw = String::from_utf8(
            duplicate
                .package
                .get_part("/word/F381-mode-ids.xml")
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        duplicate.package.set_part(
            "/word/F381-mode-ids.xml",
            raw.replace("m:durableId=\"AA000002\"", "m:durableId=\"AA000001\"")
                .into_bytes(),
        );
        for mode in [false, true] {
            assert!(
                matches!(duplicate.comment_owned_graph_at(&owner,None,None,Some(&selected),mode, None),Err(Error::Other(ref message)) if message=="comment 1 has invalid or duplicate durable identity")
            );
        }
        let mut invalid_first = duplicate.clone_for_staging();
        let raw = String::from_utf8(
            invalid_first
                .package
                .get_part("/word/F381-mode-ids.xml")
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        invalid_first.package.set_part(
            "/word/F381-mode-ids.xml",
            raw.replace("m:durableId=\"AA000001\"", "m:durableId=\"BAD\"")
                .into_bytes(),
        );
        assert!(
            matches!(invalid_first.comment_owned_graph_at(&owner,None,None,Some(&selected),true, None),Err(Error::Other(ref message)) if message=="comment 0 has invalid or duplicate durable identity")
        );

        let mut terminal = source.clone_for_staging();
        let raw = String::from_utf8(
            terminal
                .package
                .get_part("/word/F381-mode-ids.xml")
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        terminal.package.set_part(
            "/word/F381-mode-ids.xml",
            raw.replace("m:paraId=\"1A000001\"", "m:paraId=\"DEADBEEF\"")
                .into_bytes(),
        );
        let logical = terminal
            .comment_owned_graph_at(&owner, None, None, Some(&selected), false, None)
            .unwrap();
        assert_eq!(
            logical.entries["/word/F381-mode-ids.xml"]
                .iter()
                .map(|(id, _)| *id)
                .collect::<Vec<_>>(),
            [1]
        );
        assert!(
            matches!(terminal.comment_owned_graph_at(&owner,None,None,Some(&selected),true, None),Err(Error::Other(ref message)) if message=="comment companion paraId DEADBEEF has unprovable linkage")
        );

        let mut missing = source.clone_for_staging();
        missing
            .package
            .get_or_create_part_rels(&owner)
            .items
            .retain(|edge| {
                edge.rel_type
                    != "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds"
            });
        assert!(
            missing
                .package
                .get_part("/word/F381-mode-ids.xml")
                .is_some(),
            "a physical orphan is not mapping authority"
        );
        assert!(
            missing
                .comment_relationship_part_at(
                    &owner,
                    "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds"
                )
                .unwrap()
                .is_none()
        );
        let logical = missing
            .comment_owned_graph_at(&owner, None, None, Some(&selected), false, None)
            .unwrap();
        assert!(logical.entries["/word/F381-mode-cex.xml"].is_empty());
        assert!(
            matches!(missing.comment_owned_graph_at(&owner,None,None,Some(&selected),true, None),Err(Error::Other(ref message)) if message=="comment companion durableId AA000001 has unprovable linkage")
        );

        let mut ids_only = source.clone_for_staging();
        ids_only.package.get_or_create_part_rels(&owner).items.retain(|edge|edge.rel_type!="http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible");
        assert_eq!(
            ids_only
                .comment_owned_graph_at(&owner, None, None, Some(&selected), true, None)
                .unwrap()
                .entries["/word/F381-mode-ids.xml"]
                .len(),
            2
        );
        let mut empty_parts = source.clone_for_staging();
        empty_parts.package.set_part("/word/F381-mode-ids.xml",b"<m:commentsIds xmlns:m=\"http://schemas.microsoft.com/office/word/2016/wordml/cid\"/>".to_vec());
        empty_parts.package.set_part("/word/F381-mode-cex.xml",b"<m:commentsExtensible xmlns:m=\"http://schemas.microsoft.com/office/word/2018/wordml/cex\"/>".to_vec());
        let graph = empty_parts
            .comment_owned_graph_at(&owner, None, None, Some(&selected), true, None)
            .unwrap();
        assert!(
            graph.entries["/word/F381-mode-ids.xml"].is_empty()
                && graph.entries["/word/F381-mode-cex.xml"].is_empty()
        );
    }

    #[test]
    #[cfg(debug_assertions)]
    fn f381_selected_transport_work_counts_keys_and_failed_prefix() {
        use crate::document::{take_staging_work, take_template_comment_work};
        let source = f381_projection_mode_source();
        let selected = HashSet::from([0, 1]);
        let observe = |document: &Document, mode| {
            let _ = take_staging_work();
            template_comment_proof_active(true);
            let result = document.comment_owned_graph_at(
                &document.doc_part_name,
                None,
                None,
                Some(&selected),
                mode,
                None,
            );
            template_comment_proof_active(false);
            let work = take_template_comment_work();
            (result, work)
        };
        let (logical, logical_work) = observe(&source, false);
        let (transport, transport_work) = observe(&source, true);
        assert!(logical.is_ok() && transport.is_ok());
        assert_eq!(
            logical_work.set_capacity_entries, 0,
            "logical-only call has no transport evidence set"
        );
        assert!(transport_work.set_capacity_entries > 0);
        assert_eq!(
            transport_work
                .copied_string_bytes
                .checked_sub(logical_work.copied_string_bytes),
            Some(24),
            "three actual unselected eight-byte CID keys are copied by the transport producer"
        );
        assert!(
            transport_work.vec_capacity_bytes >= 24,
            "actual key buffers cover the copied bytes without assuming allocator reuse across calls"
        );
        assert!(!logical_work.invalid && !transport_work.invalid);

        let mut repeated = source.clone_for_staging();
        let raw = String::from_utf8(
            repeated
                .package
                .get_part("/word/F381-mode-ids.xml")
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        repeated.package.set_part(
            "/word/F381-mode-ids.xml",
            raw.replace(
                "</m:commentsIds>",
                "<m:commentId m:paraId=\"2A000002\" m:durableId=\"AA000003\"/></m:commentsIds>",
            )
            .into_bytes(),
        );
        let (logical, logical_work) = observe(&repeated, false);
        let (transport, transport_work) = observe(&repeated, true);
        assert!(
            logical.is_ok() && transport.is_ok(),
            "unrelated duplicated claims remain outside selected logical validation"
        );
        assert_eq!(
            transport_work
                .copied_string_bytes
                .checked_sub(logical_work.copied_string_bytes),
            Some(32),
            "the duplicate key's transient owned normalization is real work too"
        );
        assert!(!transport_work.invalid);

        let mut failed = source.clone_for_staging();
        let raw = String::from_utf8(
            failed
                .package
                .get_part("/word/F381-mode-ids.xml")
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        failed.package.set_part(
            "/word/F381-mode-ids.xml",
            raw.replace(
                "</m:commentsIds>",
                "<m:commentId m:paraId=\"DEADBEEF\" m:durableId=\"AA000006\"/></m:commentsIds>",
            )
            .into_bytes(),
        );
        let (result, work) = observe(&failed, true);
        assert!(
            matches!(result,Err(Error::Other(ref message)) if message=="comment companion paraId DEADBEEF has unprovable linkage")
        );
        assert!(
            work.set_capacity_entries > 0,
            "actual proven-key set growth survives the later error"
        );
        assert!(work.copied_string_bytes >= 24 && work.vec_capacity_bytes >= 24);
        assert!(!work.invalid);
        let _ = take_staging_work();
        template_comment_proof_active(true);
        let empty = failed.comment_owned_graph_at(
            &failed.doc_part_name,
            None,
            None,
            Some(&HashSet::new()),
            true,
            None,
        );
        template_comment_proof_active(false);
        assert!(empty.is_ok());
        assert_eq!(
            take_template_comment_work(),
            TemplateCommentWork::default(),
            "Some(empty) does not enter the evidence producer"
        );
    }
}

#[cfg(test)]
#[test]
fn fx309_comment_marker_ranges_use_original_bom_source() {
    let raw = r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:commentRangeStart w:id="7"></w:commentRangeStart><w:r><w:t>π</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r></w:p></w:hdr>"#.as_bytes();
    for bom in [false, true] {
        let mut source = if bom {
            b"\xef\xbb\xbf".to_vec()
        } else {
            Vec::new()
        };
        source.extend_from_slice(raw);
        let markers = comment_source_markers(&source).unwrap();
        assert_eq!(markers.len(), 3);
        for (marker, expected) in markers.iter().zip([
            b"<w:commentRangeStart w:id=\"7\"></w:commentRangeStart>".as_slice(),
            b"<w:commentRangeEnd w:id=\"7\"/>".as_slice(),
            b"<w:commentReference w:id=\"7\"/>".as_slice(),
        ]) {
            let at = source
                .windows(expected.len())
                .position(|bytes| bytes == expected)
                .unwrap();
            assert_eq!(marker.span, at..at + expected.len());
            assert_eq!(&source[marker.span.clone()], expected);
        }
        assert_eq!(
            &source[markers[2].empty_run.clone().unwrap()],
            b"<w:r><w:commentReference w:id=\"7\"/></w:r>"
        );
        eprintln!(
            "FX309 marker bom={bom} stage=all original slices and nonempty read_to_end verified"
        );
    }
}

#[cfg(test)]
#[test]
fn fx394_comment_marker_scan_keeps_qualified_ids_and_physical_run_ranges() {
    let word = rdocx_oxml::namespace::W_NS;
    let source = format!(
        r#"<root xmlns="{word}" xmlns:q="{word}" xmlns:x="urn:other"><r xmlns:local="urn:local"><commentReference q:id="7"></commentReference></r><q:r x:attribute="kept"><q:commentReference q:id="8"/></q:r><r> <commentReference q:id="9"/></r><x:commentReference x:id="ignored"/></root>"#
    );
    let markers = comment_source_markers(source.as_bytes()).unwrap();
    assert_eq!(
        markers.iter().map(|marker| marker.id).collect::<Vec<_>>(),
        [7, 8, 9]
    );
    assert_eq!(
        &source[markers[0].empty_run.clone().unwrap()],
        r#"<r xmlns:local="urn:local"><commentReference q:id="7"></commentReference></r>"#
    );
    assert!(markers[1..].iter().all(|marker| marker.empty_run.is_none()));
    let misplaced_id = source.replacen(r#"q:id="7""#, r#"x:id="7""#, 1);
    assert!(
        comment_source_markers(misplaced_id.as_bytes())
            .unwrap_err()
            .to_string()
            .contains("missing or ambiguous qualified id")
    );
    let malformed_id = source.replacen(r#"q:id="7""#, r#"q:id="invalid""#, 1);
    assert!(
        comment_source_markers(malformed_id.as_bytes())
            .unwrap_err()
            .to_string()
            .contains("invalid qualified id")
    );
    assert!(comment_source_markers(b"<root><child></root>").is_err());
    assert!(
        comment_source_markers(b"<root><child/>")
            .unwrap()
            .is_empty()
    );
}

#[cfg(test)]
#[test]
fn fx309_comment_entries_use_original_bom_source() {
    let raw = br#"<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="7" w:author="A"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment></w:comments>"#;
    for bom in [false, true] {
        let mut source = if bom {
            b"\xef\xbb\xbf".to_vec()
        } else {
            Vec::new()
        };
        source.extend_from_slice(raw);
        let entries = comment_part_entries(
            &source,
            rdocx_oxml::namespace::W_NS,
            b"comments",
            b"comment",
        )
        .unwrap();
        assert_eq!(entries.len(), 1);
        let expected = br#"<w:comment w:id="7" w:author="A"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment>"#;
        let at = source
            .windows(expected.len())
            .position(|bytes| bytes == expected)
            .unwrap();
        assert_eq!(entries[0].span, at..at + expected.len());
        assert_eq!(&source[entries[0].span.clone()], expected);
        assert_eq!(
            entries[0].attributes.get("id").map(String::as_str),
            Some("7")
        );
        eprintln!("FX309 entries bom={bom} stage=original entry and metadata verified");
    }
}

#[cfg(test)]
#[test]
fn fx374_shared_comment_entry_context_preserves_resolved_grants() {
    const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
    const W15: &str = "http://schemas.microsoft.com/office/word/2012/wordml";
    const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    let grants = |root: &[(String, String)], own: &[(String, String)]| {
        let mut namespaces = BTreeMap::new();
        for (name, uri) in root.iter().chain(own) {
            if let Some(prefix) = name.strip_prefix("xmlns:") {
                namespaces.insert(prefix.to_owned(), uri.to_owned());
            }
        }
        own.iter()
            .filter_map(|(name, tokens)| {
                let (prefix, local) = name.split_once(':')?;
                (local == "Ignorable" && namespaces.get(prefix).is_some_and(|uri| uri == MC))
                    .then_some(tokens)
            })
            .flat_map(|tokens| tokens.split_whitespace())
            .filter_map(|token| namespaces.get(token).cloned())
            .collect::<HashSet<_>>()
    };
    for (label, own, extra, root_alias, tokens) in [
        ("inherited", "", None, "mc", "x"),
        ("blank", " mc:Ignorable=\"\"", None, "mc", "x"),
        (
            "additional",
            " xmlns:y=\"urn:F374-own\" mc:Ignorable=\"y\"",
            Some("urn:F374-own"),
            "mc",
            "x",
        ),
        (
            "rebound",
            " xmlns:x=\"urn:F374-own\" mc:Ignorable=\"x\"",
            Some("urn:F374-own"),
            "mc",
            "x",
        ),
        (
            "foreign-mc",
            " xmlns:mc=\"urn:F374-foreign-mc\"",
            None,
            "mc",
            "x",
        ),
        ("actual-alias", "", None, "compat", "x"),
        ("unresolved-legacy", "", None, "mc", "x missing"),
    ] {
        let source = CT_Comments::from_xml(
            format!(
                r#"<w:comments xmlns:w="{W}" xmlns:w14="{W14}" xmlns:x="urn:F374-root" xmlns:{root_alias}="{MC}" {root_alias}:Ignorable="{tokens}" {root_alias}:ProcessContent="x:keep"><w:comment w:id="8" w:author="synthetic"{own}><w:p w14:paraId="00112233"><w:r><w:t>context</w:t></w:r><x:keep x:role="exact"/></w:p></w:comment></w:comments>"#
            )
            .as_bytes(),
        )
        .unwrap();
        let extended = CT_CommentsEx::from_xml(
            format!(
                r#"<w15:commentsEx xmlns:w15="{W15}" xmlns:x="urn:F374-root" xmlns:{root_alias}="{MC}" {root_alias}:Ignorable="{tokens}"><w15:commentEx w15:paraId="00112233" x:keep="exact"{own}/></w15:commentsEx>"#
            )
            .as_bytes(),
        )
        .unwrap();
        let mut destination = Document::new();
        destination.add_paragraph("existing");
        destination
            .add_comment_on_text("existing", 0, "Host", None, "host comment", None)
            .unwrap();
        let mut destination = Document::from_bytes(&destination.to_bytes().unwrap()).unwrap();
        let old_comments = destination.comments.as_ref().unwrap().as_ref().clone();
        let old_extended = destination
            .comments_extended
            .as_ref()
            .unwrap()
            .as_ref()
            .clone();
        let mut completed = destination
            .import_fragment_comments_staged(
                Some(&source),
                Some(&extended),
                &["8".to_owned()],
                Some("/word/comments.xml"),
            )
            .unwrap();
        let id = completed.comment_ids["8"].parse::<i32>().unwrap();
        let check = |document: &Document| {
            let comments = document.comments.as_ref().unwrap();
            let extensions = document.comments_extended.as_ref().unwrap();
            assert_eq!(
                comments.root_attributes, old_comments.root_attributes,
                "{label}"
            );
            assert_eq!(
                extensions.root_attributes, old_extended.root_attributes,
                "{label}"
            );
            assert_eq!(
                &comments.comments[..old_comments.comments.len()],
                &old_comments.comments
            );
            assert_eq!(
                &extensions.comments[..old_extended.comments.len()],
                &old_extended.comments
            );
            let imported = comments
                .comments
                .iter()
                .find(|comment| comment.id == id)
                .unwrap();
            let para = imported.paragraph_ids[0].as_ref().unwrap();
            let extension = extensions
                .comments
                .iter()
                .find(|entry| &entry.para_id == para)
                .unwrap();
            let expected = std::iter::once("urn:F374-root".to_owned())
                .chain(extra.map(str::to_owned))
                .collect::<HashSet<_>>();
            assert_eq!(
                grants(&comments.root_attributes, &imported.extra_attributes),
                expected,
                "{label}"
            );
            assert_eq!(
                grants(&extensions.root_attributes, &extension.extra_attributes),
                expected,
                "{label}"
            );
            assert!(
                !imported
                    .extra_attributes
                    .iter()
                    .any(|(name, _)| name.ends_with(":ProcessContent"))
            );
            assert!(
                extension
                    .extra_attributes
                    .contains(&("x:keep".into(), "exact".into()))
            );
        };
        check(&destination);
        let first = destination.comments.as_ref().unwrap().clone();
        destination
            .extend_fragment_comment_import_staged(
                &source,
                Some(&extended),
                &["8".to_owned()],
                "/word/comments.xml",
                &mut completed,
            )
            .unwrap();
        assert_eq!(
            destination.comments.as_deref(),
            Some(first.as_ref()),
            "repeat unchanged {label}"
        );
        let reopened = Document::from_bytes(&destination.to_bytes().unwrap()).unwrap();
        check(&reopened);
    }
}
