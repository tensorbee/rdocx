//! Input types for the layout engine.

use std::collections::HashMap;
use std::sync::Arc;

use oxml_chart::CT_ChartSpace;
use oxml_drawing::color::ColorMap;
use oxml_drawing::theme::CT_OfficeStyleSheet;
use oxml_layout::Diagnostic;
pub use oxml_layout::FontFile;
use oxml_layout::MediaId;
use rdocx_oxml::core_properties::CoreProperties;
use rdocx_oxml::document::{CT_Body, CT_Document, CT_NoteProperties};
use rdocx_oxml::footnotes::CT_Footnotes;
use rdocx_oxml::header_footer::CT_HdrFtr;
use rdocx_oxml::math::MathProperties;
use rdocx_oxml::numbering::CT_Numbering;
use rdocx_oxml::styles::CT_Styles;
use rdocx_oxml::theme::Theme;
use rdocx_oxml::units::Twips;

/// One checked physical embedded font body and its owned source aliases.
pub type EmbeddedFontSource = (Vec<String>, Arc<[u8]>);

/// The tracked-revision projection used for Word layout.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum RevisionView {
    /// Render the document as though all modeled revisions were accepted.
    #[default]
    Accepted,
    /// Render both sides of modeled revisions with tracked decorations.
    Tracked,
}

/// How the tracked view marks revisions. The accepted view shows none.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum RevisionStyle {
    /// Insertions underlined, deletions struck through, change bars black,
    /// all in the text colour of the run.
    #[default]
    Plain,
    /// The colours of legal comparison tools: insertions blue with a double
    /// underline, deletions red and struck through, moved text green, struck
    /// through where it moved from and double underlined where it moved to.
    /// A change bar takes the colour of its change, black for a property
    /// change.
    Legal,
    /// Color ordinary main-story insertions by author in Word palette order.
    WordAuthors,
}

/// Image data keyed by relationship/embed ID.
///
/// The payload is an immutable shared slice. Build it from owned or borrowed
/// bytes, and copy on write or replace the field to change it.
///
/// ```
/// use std::sync::Arc;
/// let mut image = rdocx_layout::ImageData {
///     data: vec![0x89, b'P', b'N', b'G'].into(),
///     content_type: "image/png".into(),
/// };
/// let read: &[u8] = &image.data;
/// assert_eq!(read.len(), 4);
/// Arc::make_mut(&mut image.data)[0] = 0;
/// image.data = Arc::from(&b"replaced"[..]);
/// let owned: Vec<u8> = image.data.to_vec();
/// assert_eq!(owned, b"replaced");
/// ```
///
/// The earlier `Vec<u8>` construction and in-place growth no longer compile.
///
/// ```compile_fail
/// let image = rdocx_layout::ImageData {
///     data: vec![0x89, b'P', b'N', b'G'],
///     content_type: "image/png".into(),
/// };
/// ```
///
/// ```compile_fail
/// let mut image = rdocx_layout::ImageData {
///     data: vec![0x89, b'P', b'N', b'G'].into(),
///     content_type: "image/png".into(),
/// };
/// image.data.push(0);
/// ```
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ImageData {
    /// Raw image bytes (PNG, JPEG, etc.), shared immutably.
    pub data: Arc<[u8]>,
    /// MIME content type (e.g., "image/png").
    pub content_type: String,
}

/// Concrete result-local owner list shared by capture and VML cache custody.
pub(crate) type PictureDrawOwners = Vec<(String, Option<String>)>;

#[cfg(test)]
thread_local! {
    /// Cold registry work in this test thread: completed hash calls, bytes
    /// passed through them and sort comparator invocations.
    pub(crate) static FX301_REGISTRY_WORK: std::cell::Cell<(usize, usize, usize)> =
        const { std::cell::Cell::new((0, 0, 0)) };
}

/// The immutable complete mapping one cold registry construction produced.
/// It holds no scope, capture or diagnostic state.
pub(crate) struct MediaRegistryBase {
    relationship_ids: HashMap<String, MediaId>,
    media: HashMap<MediaId, ImageData>,
    missing_id: MediaId,
}

impl MediaRegistryBase {
    /// Logical retained `(bytes, slots)` of this completed base: its Arc
    /// allocation request, both maps' capacity times entry size, every key and
    /// MIME String capacity and one image Arc request per media occurrence,
    /// the missing-media sentinel included. `None` on overflow.
    pub(crate) fn checked_retention_terms(&self) -> Option<(usize, usize)> {
        let atomic = std::alloc::Layout::new::<std::sync::atomic::AtomicUsize>();
        let prefix = atomic
            .extend(atomic)
            .ok()?
            .0
            .align_to(2)
            .ok()?
            .pad_to_align();
        let mut bytes = prefix
            .extend(std::alloc::Layout::new::<Self>())
            .ok()?
            .0
            .pad_to_align()
            .size();
        bytes = bytes.checked_add(
            self.relationship_ids
                .capacity()
                .checked_mul(std::mem::size_of::<(String, MediaId)>())?,
        )?;
        for key in self.relationship_ids.keys() {
            bytes = bytes.checked_add(key.capacity())?;
        }
        bytes = bytes.checked_add(
            self.media
                .capacity()
                .checked_mul(std::mem::size_of::<(MediaId, ImageData)>())?,
        )?;
        for image in self.media.values() {
            bytes = bytes
                .checked_add(image.content_type.capacity())?
                .checked_add(crate::engine::shared_image_request_bytes(image.data.len())?)?;
        }
        let slots = self.relationship_ids.len().checked_add(self.media.len())?;
        Some((bytes, slots))
    }
}

/// Collision-safe media lookup shared by layout and pagination.
#[derive(Clone)]
pub struct MediaRegistry {
    pub(crate) base: Arc<MediaRegistryBase>,
    scoped_relationship_ids: Option<HashMap<String, MediaId>>,
    scope: Option<String>,
    note_chart_scope: Option<String>,
    picture_draw_owners: Arc<std::sync::Mutex<PictureDrawOwners>>,
}

impl std::fmt::Debug for MediaRegistry {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("MediaRegistry")
            .field("relationship_ids", self.relationship_ids())
            .field("media", &self.base.media)
            .field("missing_id", &self.base.missing_id)
            .field("scope", &self.scope)
            .field("picture_draw_owners", &self.picture_draw_owners)
            .finish()
    }
}

impl MediaRegistry {
    /// Resolve relationship IDs and image bytes once for a layout operation.
    pub fn new(images: &HashMap<String, ImageData>) -> Self {
        Self::with_hasher(images, MediaId::from_bytes)
    }

    /// A root registry over a completed base, with a brand new empty capture.
    pub(crate) fn from_base(base: Arc<MediaRegistryBase>) -> Self {
        Self {
            base,
            scoped_relationship_ids: None,
            scope: None,
            note_chart_scope: None,
            picture_draw_owners: Arc::default(),
        }
    }

    /// The effective relationship map, scoped or global.
    fn relationship_ids(&self) -> &HashMap<String, MediaId> {
        self.scoped_relationship_ids
            .as_ref()
            .unwrap_or(&self.base.relationship_ids)
    }

    /// Resolve the renderer-local ID for one package relationship.
    pub fn id_for_relationship(&self, relationship_id: &str) -> MediaId {
        self.relationship_ids()
            .get(relationship_id)
            .copied()
            .unwrap_or(self.base.missing_id)
    }

    pub(crate) fn id_for_relationship_with_diagnostic(
        &self,
        relationship_id: &str,
        diagnostics: &mut Vec<Diagnostic>,
    ) -> MediaId {
        let Some(media_id) = self.relationship_ids().get(relationship_id).copied() else {
            if let Some(scope) = self.scope.as_deref() {
                let message = format!(
                    "image relationship {relationship_id} in related story {scope} was not resolved"
                );
                if !diagnostics
                    .iter()
                    .any(|diagnostic| diagnostic.message == message)
                {
                    diagnostics.push(Diagnostic { message });
                }
            }
            return self.base.missing_id;
        };
        media_id
    }

    /// Return a registry that resolves relationships owned by one related
    /// story while sharing the immutable media payloads.
    pub(crate) fn scoped_to_part(&self, part_relationship_id: &str) -> Self {
        let prefix = format!("{part_relationship_id}\0");
        Self {
            base: Arc::clone(&self.base),
            scoped_relationship_ids: Some(
                self.relationship_ids()
                    .iter()
                    .filter_map(|(id, media_id)| {
                        Some((id.strip_prefix(&prefix)?.to_owned(), *media_id))
                    })
                    .collect(),
            ),
            scope: Some(part_relationship_id.to_owned()),
            note_chart_scope: None,
            picture_draw_owners: Arc::clone(&self.picture_draw_owners),
        }
    }

    pub(crate) fn scope(&self) -> Option<&str> {
        self.scope.as_deref()
    }

    pub(crate) fn scoped_to_note_charts(&self, part_name: &str) -> Self {
        let mut media = self.clone();
        media.note_chart_scope = Some(part_name.to_owned());
        media
    }

    pub(crate) fn chart_scope(&self) -> Option<&str> {
        self.note_chart_scope.as_deref().or(self.scope())
    }

    pub(crate) fn record_picture_draw_owner(&self, relationship_id: &str) {
        self.replay_picture_draw_owners(&[(relationship_id.to_owned(), self.scope.clone())]);
    }

    pub(crate) fn record_related_picture_draw_owner(&self, relationship_id: &str, story_id: &str) {
        self.replay_picture_draw_owners(&[(relationship_id.to_owned(), Some(story_id.to_owned()))]);
    }

    pub(crate) fn picture_draw_owner_checkpoint(&self) -> usize {
        self.picture_draw_owners
            .lock()
            .expect("picture owner lock")
            .len()
    }

    pub(crate) fn picture_draw_owners_since(
        &self,
        checkpoint: usize,
    ) -> Vec<(String, Option<String>)> {
        self.picture_draw_owners.lock().expect("picture owner lock")[checkpoint..].to_vec()
    }

    pub(crate) fn replay_picture_draw_owners(&self, owners: &[(String, Option<String>)]) {
        self.picture_draw_owners
            .lock()
            .expect("picture owner lock")
            .extend_from_slice(owners);
    }

    /// Return the image bytes and content types keyed by resolved media ID.
    pub fn media(&self) -> &HashMap<MediaId, ImageData> {
        &self.base.media
    }

    pub(crate) fn with_hasher<F>(images: &HashMap<String, ImageData>, media_id_for_bytes: F) -> Self
    where
        F: Fn(&[u8]) -> MediaId,
    {
        // Count only completed hashing over each input slice.
        let media_id_for_bytes = |bytes: &[u8]| {
            let media_id = media_id_for_bytes(bytes);
            #[cfg(test)]
            FX301_REGISTRY_WORK.with(|work| {
                let (hashes, hashed_bytes, comparisons) = work.get();
                work.set((hashes + 1, hashed_bytes + bytes.len(), comparisons));
            });
            media_id
        };
        let missing_id = media_id_for_bytes(&[]);
        let mut media = HashMap::from([(
            missing_id,
            ImageData {
                data: Arc::from([]),
                content_type: String::new(),
            },
        )]);
        let mut relationship_ids = HashMap::new();
        let mut images = images.iter().collect::<Vec<_>>();
        images.sort_unstable_by(|(left_id, left), (right_id, right)| {
            #[cfg(test)]
            FX301_REGISTRY_WORK.with(|work| {
                let (hashes, hashed_bytes, comparisons) = work.get();
                work.set((hashes, hashed_bytes, comparisons + 1));
            });
            left.data
                .cmp(&right.data)
                .then_with(|| left.content_type.cmp(&right.content_type))
                .then_with(|| left_id.cmp(right_id))
        });

        for (relationship_id, image) in images {
            let mut media_id = media_id_for_bytes(&image.data);
            loop {
                match media.get(&media_id) {
                    Some(existing) if existing.data == image.data => break,
                    Some(_) => media_id.0 = media_id.0.wrapping_add(1),
                    None => {
                        media.insert(media_id, image.clone());
                        break;
                    }
                }
            }
            relationship_ids.insert(relationship_id.clone(), media_id);
        }

        Self::from_base(Arc::new(MediaRegistryBase {
            relationship_ids,
            media,
            missing_id,
        }))
    }
}

/// All inputs needed to lay out a DOCX document.
#[derive(Debug, Clone)]
pub struct LayoutInput {
    /// Result-local sequence decisions supplied only by complete layout entry points.
    /// Full layout regenerates this member from the current physical model.
    /// Detached measurement ignores it.
    #[doc(hidden)]
    pub sequence_snapshot: Option<Arc<crate::WordSequenceSnapshot>>,
    /// The parsed document content.
    pub document: CT_Document,
    /// Whether document settings enable automatic hyphenation.
    pub automatic_hyphenation: bool,
    /// The document `w:defaultTabStop`, which sets the implicit tab interval.
    ///
    /// `None` reproduces Word's half-inch default.
    pub default_tab_stop: Option<Twips>,
    /// Whether the document's `w:compatibilityMode` is 15 or later, where Word
    /// moves a tab stop past the right margin to the end of its line.
    pub clamp_tabs_past_margin: bool,
    /// Whether compatibility mode is absent or below 15, selecting legacy
    /// positioning for eligible top-level tables and suppressing own-story
    /// wrap around qualified footer frames with an explicit text anchor.
    pub legacy_table_positioning: bool,
    /// Modern continuous-section footnote flow selected by compatibility mode 15.
    pub modern_footnote_layout: bool,
    /// Explicit `w:compat/w:footnoteLayoutLikeWW8` legacy flow override.
    pub footnote_layout_like_word8: bool,
    /// Whether `w:mirrorMargins` makes even displayed pages swap their inside
    /// and outside margins.
    pub mirror_margins: bool,
    /// Whether `w:gutterAtTop` puts the binding allowance on the top edge
    /// rather than the inside edge. Read only when mirroring is on.
    pub gutter_at_top: bool,
    /// Whether `w:compat/w:doNotUseHTMLParagraphAutoSpacing` is on, which makes
    /// Word add one paragraph's space after to the next one's space before.
    /// Word otherwise keeps only the larger of the two.
    pub do_not_use_html_paragraph_auto_spacing: bool,
    /// Whether `w:compat/w:doNotExpandShiftReturn` is on, which suppresses full
    /// justification expansion on lines ending with a soft line break (`<w:br/>`).
    pub do_not_expand_shift_return: bool,
    /// Whether `w:compat/w:wpJustification` is on, which enables WordPerfect
    /// uniform glyph and space compression on justified lines.
    pub wp_justification: bool,
    /// Whether `w:compat/w:doNotUseIndentAsNumberingTabStop` is on, which makes
    /// Word honor legacy `w:tab w:val="num"` stops instead of the hanging indent.
    pub do_not_use_indent_as_numbering_tab_stop: bool,
    /// Whether `w:compat/w:allowSpaceOfSameStyleInTable` is on, which disables
    /// `w:contextualSpacing` collapse between same-style paragraphs in table cells.
    pub allow_space_of_same_style_in_table: bool,
    /// Whether legacy `w:compat/w:splitPgBreakAndParaMark` (under `compatibilityMode < 15`)
    /// renders the trailing empty paragraph mark line after `<w:br w:type="page"/>` on the
    /// newly opened page instead of suppressing it.
    pub split_pg_break_and_para_mark: bool,
    /// Whether `w:displayBackgroundShape` is enabled in `word/settings.xml`,
    /// controlling whether `<w:background>` paints in Print Layout / PDF output.
    pub display_background_shape: bool,
    /// Document-wide OfficeMath defaults from the settings part.
    pub math_properties: Option<MathProperties>,
    /// Document-wide note policies from the settings part, footnotes then endnotes.
    pub note_defaults: [Option<CT_NoteProperties>; 2],
    /// The tracked-revision projection to lay out.
    pub revision_view: RevisionView,
    /// How the tracked view marks revisions.
    pub revision_style: RevisionStyle,
    /// Style definitions.
    pub styles: CT_Styles,
    /// Numbering definitions (optional).
    pub numbering: Option<CT_Numbering>,
    /// Physical OPC part names keyed by their modeled story identity.
    ///
    /// An absent mapping disables text-box provenance for that story.
    pub story_part_names: HashMap<crate::WordStory, String>,
    /// Rich block content keyed by physical story identity.
    ///
    /// A present entry replaces the paragraph-only header, footer or note
    /// projection during layout. An absent entry retains the legacy projection.
    pub story_bodies: HashMap<crate::WordStory, CT_Body>,
    /// Header parts keyed by relationship ID.
    pub headers: HashMap<String, CT_HdrFtr>,
    /// Footer parts keyed by relationship ID.
    pub footers: HashMap<String, CT_HdrFtr>,
    /// Images keyed by embed ID.
    pub images: HashMap<String, ImageData>,
    /// Parsed chart parts, or relationship failures, keyed by owner-local ID.
    /// Related stories prefix the ID with their part scope and a NUL separator.
    pub charts: HashMap<String, std::result::Result<Box<CT_ChartSpace>, String>>,
    /// Pre-rendered SmartArt diagram drawings (`word/diagrams/drawing*.xml`)
    /// keyed by the data relationship ID in the producing chart/story scope.
    pub diagram_drawings: HashMap<String, rdocx_oxml::drawing::CT_GroupShape>,
    /// DrawingML theme used by the shared chart renderer.
    pub chart_theme: CT_OfficeStyleSheet,
    /// Standard Word chart colour mapping.
    pub chart_color_map: ColorMap,
    /// Document core properties (metadata).
    pub core_properties: Option<CoreProperties>,
    /// Hyperlink URLs keyed by relationship ID.
    pub hyperlink_urls: HashMap<String, String>,
    /// Footnote definitions.
    pub footnotes: Option<CT_Footnotes>,
    /// Endnote definitions.
    pub endnotes: Option<CT_Footnotes>,
    /// Document theme (colors + fonts).
    pub theme: Option<Theme>,
    /// Genuine caller font files, with priority over embedded and fallback faces.
    pub fonts: Vec<FontFile>,
    /// Checked physical embedded font bodies with every owned source alias.
    pub embedded_fonts: Vec<EmbeddedFontSource>,
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn scoped_media_never_falls_back_and_reports_a_missing_relationship_once() {
        let images = HashMap::from([
            (
                "rId7".to_owned(),
                ImageData {
                    data: b"body".to_vec().into(),
                    content_type: "image/png".to_owned(),
                },
            ),
            (
                "ownerHeader\0rId7".to_owned(),
                ImageData {
                    data: b"header".to_vec().into(),
                    content_type: "image/png".to_owned(),
                },
            ),
        ]);
        let media = MediaRegistry::new(&images);
        let header = media.scoped_to_part("ownerHeader");
        let header_id = header.id_for_relationship("rId7");
        assert_eq!(&*header.media()[&header_id].data, b"header");

        let footer = media.scoped_to_part("ownerFooter");
        let mut diagnostics = Vec::new();
        let first = footer.id_for_relationship_with_diagnostic("rId7", &mut diagnostics);
        let second = footer.id_for_relationship_with_diagnostic("rId7", &mut diagnostics);
        assert_eq!(first, second);
        assert!(footer.media()[&first].data.is_empty());
        assert_eq!(diagnostics.len(), 1);
        assert_eq!(
            diagnostics[0].message,
            "image relationship rId7 in related story ownerFooter was not resolved"
        );
    }
}
