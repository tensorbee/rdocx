//! Pagination: distribute blocks across pages with constraints.
//!
//! Handles page breaks, widow/orphan control, keep-with-next,
//! keep-lines-together, and header/footer placement.

use crate::block::{
    AnchoredContent, AnchoredDrawing, CellBlockSemantics, FieldPaintOwner, LayoutBlock,
    LayoutBlockLike, PaintLayers, PaintPolicies, PaintedElements, ParagraphBlock,
    ParagraphPaintBaseline, ParagraphView, RowSemantics, ShapePreset, SharedLayoutBlock, TableView,
    WordAnchorPaint, WordParagraphPaint, WordRowPaint,
};
use crate::table::{CellBlock, FloatingTable, TableRow};
use std::collections::HashMap;
use std::sync::Arc;

use oxml_layout::{
    Align, Color, FontManager, ForcedBreakKind, GlyphRun, GroupElement, LayoutLine, LineItem,
    MediaId, MultilingualGlyphRun, NoteRef, NoteStream, OutlineEntry, PageFrame, Path, Point,
    PositionedElement, Rect, TabAlign, TabAlignedField, Transform,
};
#[cfg(test)]
use oxml_layout::{TextDirection, break_into_lines, break_multilingual_into_lines};

use rdocx_oxml::borders::{CT_BorderEdge, CT_PBdr};
use rdocx_oxml::document::{ST_LineNumberRestart, ST_PageBorderDisplay, ST_PageBorderOffset};
use rdocx_oxml::drawing::{
    AnchorAlignH, AnchorAlignV, ST_RelativeFromH, ST_RelativeFromV, WrapType,
};
use rdocx_oxml::footnotes::NoteType;
use rdocx_oxml::shared::ST_Border;
use rdocx_oxml::table::ST_VerticalJc;

use crate::WordBodyLayoutFragment;
use crate::input::{ImageData, MediaRegistry};
use crate::notes::{
    NOTE_SEPARATOR_OFFSET, NoteLayout, NoteRegistry, NoteRenderParagraph, SEPARATOR_WIDTH_FRACTION,
};

/// Private source line ranges, shared by note prediction and publication.
struct NoteFragmentPlan {
    placed: Vec<(NoteRef, usize, usize, bool)>,
    carried: Vec<(NoteRef, usize)>,
    height: f64,
    accepts_fresh: bool,
}

impl Default for NoteFragmentPlan {
    fn default() -> Self {
        Self {
            placed: Vec::new(),
            carried: Vec::new(),
            height: 0.0,
            accepts_fresh: true,
        }
    }
}

/// A wrapping drawing that has been placed on the page being built.
#[derive(Debug, Clone, Copy)]
struct PlacedWrap {
    rect: Rect,
    wrap: WrapType,
    dist_top: f64,
    dist_bottom: f64,
    dist_left: f64,
    dist_right: f64,
}

impl PlacedWrap {
    /// Top of the band this drawing keeps text out of.
    fn keep_out_top(&self) -> f64 {
        self.rect.y - self.dist_top
    }

    /// Bottom of the band this drawing keeps text out of.
    fn keep_out_bottom(&self) -> f64 {
        self.rect.y + self.rect.height + self.dist_bottom
    }
}

/// A resolved border edge: (thickness in pt, color, optional dash pattern as (dash, gap)).
type BorderEdge = (f64, Color, Option<(f64, f64)>);

/// One resolved column track in points, left to right.
#[derive(Debug, Clone, Copy)]
pub struct ColumnTrack {
    /// Left edge, measured from the page's left edge.
    pub x: f64,
    /// Track measure.
    pub width: f64,
}

/// A section's page border frame, resolved to points.
#[derive(Debug, Clone)]
pub struct PageBorderFrame {
    /// Which physical pages of the section carry the frame.
    pub display: ST_PageBorderDisplay,
    /// Whether the edge offsets are measured from the page or from the text.
    pub offset_from: ST_PageBorderOffset,
    /// Whether the frame draws in front of the page content.
    pub in_front: bool,
    /// The four edges, reusing the paragraph border carrier so the frame goes
    /// through the same renderer.
    pub edges: CT_PBdr,
}

/// A section's margin line numbering.
#[derive(Debug, Clone)]
pub struct LineNumbering {
    /// Interval at which a number is printed.
    pub count_by: u32,
    /// First line number of the section.
    pub start: u32,
    /// Gap between the number and the track it labels, in points.
    pub distance: f64,
    /// Where numbering starts over.
    pub restart: ST_LineNumberRestart,
    /// Number font, resolved before pagination because the paginator holds the
    /// font manager immutably. `None` when no font resolved, and then nothing
    /// is drawn.
    pub font_id: Option<oxml_layout::FontId>,
}

/// Page geometry derived from section properties.
#[derive(Debug, Clone)]
pub struct PageGeometry {
    pub page_width: f64,
    pub page_height: f64,
    pub margin_top: f64,
    pub margin_right: f64,
    pub margin_bottom: f64,
    pub margin_left: f64,
    pub header_distance: f64,
    pub footer_distance: f64,
    /// Resolved column tracks, left to right.
    ///
    /// **Empty for a single-column section**, which is what keeps that section
    /// on the exact `text_measure` expression it has always used. A neutral
    /// one-track form would reassociate the arithmetic and move every
    /// recorded baseline in the workspace.
    pub columns: Vec<ColumnTrack>,
    /// Whether a rule is drawn between the tracks.
    pub column_separator: bool,
    /// The page border frame, when the section declares one.
    pub page_borders: Option<PageBorderFrame>,
    /// Margin line numbering, when the section declares it.
    pub line_numbers: Option<LineNumbering>,
    /// Vertical alignment of the body band within the page.
    ///
    /// `None` and `Top` take the untouched code path, and so does `Both`,
    /// which preserves its source value and lays out as `Top`.
    pub vertical_alignment: Option<ST_VerticalJc>,
    /// Whether even displayed pages swap their inside and outside margins.
    ///
    /// The gutter is already folded into the inside margin when this is set,
    /// so the swap alone puts it on the binding edge of either page.
    pub mirror_margins: bool,
    /// Whether two consecutive paragraphs are separated by the sum of the
    /// first one's space after and the second one's space before, rather than
    /// by the larger of the two.
    ///
    /// A document setting, carried with the geometry like `mirror_margins`
    /// because every pagination pass reads the geometry.
    pub do_not_use_html_paragraph_auto_spacing: bool,
    /// Degrees the section's body band rotates for `w:sectPr/w:textDirection`.
    ///
    /// `None` is the horizontal section, which keeps the band and the
    /// arithmetic it always had. F-269 authors and preserves the property, and
    /// this is the render projection over it.
    pub body_rotation: Option<f64>,
}

impl PageGeometry {
    /// Content area width, which is one column track's measure.
    pub fn content_width(&self) -> f64 {
        match self.columns.first() {
            Some(track) => track.width,
            None => self.text_measure(),
        }
    }

    /// The full text measure, ignoring any column tracks.
    ///
    /// Headers, footers and page furniture span the text width whatever the
    /// body's columns do.
    pub fn text_measure(&self) -> f64 {
        self.page_width - self.margin_left - self.margin_right
    }

    /// Content area height.
    pub fn content_height(&self) -> f64 {
        self.page_height - self.margin_top - self.margin_bottom
    }

    /// The measure body blocks are broken at.
    ///
    /// A section whose `w:textDirection` is vertical lays its body out in a
    /// same-centre transposed box, so the measure runs down the page instead
    /// of across it. Every other section takes `content_width` unchanged.
    pub fn body_measure(&self) -> f64 {
        match self.body_rotation {
            Some(_) => self.content_height(),
            None => self.content_width(),
        }
    }

    /// The same page with its column tracks removed.
    fn without_columns(&self) -> PageGeometry {
        PageGeometry {
            columns: Vec::new(),
            column_separator: false,
            ..self.clone()
        }
    }
}

impl Default for PageGeometry {
    fn default() -> Self {
        // US Letter with 1" margins
        PageGeometry {
            page_width: 612.0,
            page_height: 792.0,
            margin_top: 72.0,
            margin_right: 72.0,
            margin_bottom: 72.0,
            margin_left: 72.0,
            header_distance: 36.0,
            footer_distance: 36.0,
            columns: Vec::new(),
            column_separator: false,
            page_borders: None,
            line_numbers: None,
            vertical_alignment: None,
            mirror_margins: false,
            do_not_use_html_paragraph_auto_spacing: false,
            body_rotation: None,
        }
    }
}

/// Header/footer content already laid out as paragraph blocks.
pub struct HeaderFooterContent {
    pub header_blocks: Vec<ParagraphBlock>,
    pub footer_blocks: Vec<ParagraphBlock>,
    /// First-page header blocks (used when title_pg is true).
    pub first_header_blocks: Vec<ParagraphBlock>,
    /// First-page footer blocks (used when title_pg is true).
    pub first_footer_blocks: Vec<ParagraphBlock>,
    /// Even-page header blocks.
    pub even_header_blocks: Vec<ParagraphBlock>,
    /// Even-page footer blocks.
    pub even_footer_blocks: Vec<ParagraphBlock>,
    /// Whether Word selects the even header and footer variants.
    pub even_headers_active: bool,
    /// Default-header watermark, already positioned in page coordinates.
    pub watermark: Option<oxml_layout::GroupElement>,
    /// First-page-header watermark.
    pub first_watermark: Option<oxml_layout::GroupElement>,
    /// Even-page-header watermark.
    pub even_watermark: Option<oxml_layout::GroupElement>,
}

/// The header and footer variant Word selects for one page.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum StoryVariant {
    First,
    Even,
    Default,
}

impl HeaderFooterContent {
    fn header(&self, variant: StoryVariant) -> &[ParagraphBlock] {
        match variant {
            StoryVariant::First => &self.first_header_blocks,
            StoryVariant::Even => &self.even_header_blocks,
            StoryVariant::Default => &self.header_blocks,
        }
    }

    fn footer(&self, variant: StoryVariant) -> &[ParagraphBlock] {
        match variant {
            StoryVariant::First => &self.first_footer_blocks,
            StoryVariant::Even => &self.even_footer_blocks,
            StoryVariant::Default => &self.footer_blocks,
        }
    }

    fn watermark(&self, variant: StoryVariant) -> Option<&oxml_layout::GroupElement> {
        match variant {
            StoryVariant::First => self.first_watermark.as_ref(),
            StoryVariant::Even => self.even_watermark.as_ref(),
            StoryVariant::Default => self.watermark.as_ref(),
        }
    }
}

/// Source-free placement policy beside the existing shaped story blocks.
#[derive(Debug, Clone, Default)]
pub(crate) enum HeaderFooterPlacement {
    #[default]
    Flow,
    Frame {
        properties: Box<rdocx_oxml::CT_FramePr>,
        paragraphs: usize,
    },
    FrameContinuation,
    TableRow {
        table: Arc<crate::table::TableBlock>,
        semantics: Arc<crate::block::TableSemantics>,
        row: usize,
    },
}

#[derive(Debug, Clone, Default)]
pub(crate) struct HeaderFooterBlockSemantics {
    pub paint: Arc<WordParagraphPaint>,
    pub direction: oxml_layout::TextDirection,
    pub border_gap: f64,
    pub flow_gap: f64,
    pub frame_exact_line_height: Option<f64>,
    pub placement: HeaderFooterPlacement,
}

impl HeaderFooterBlockSemantics {
    fn is_flow(&self) -> bool {
        matches!(&self.placement, HeaderFooterPlacement::Flow)
            || matches!(&self.placement, HeaderFooterPlacement::TableRow { table, .. } if table.floating.is_none())
    }

    pub(crate) fn retained_bytes(&self) -> usize {
        let mut bytes = std::mem::size_of::<Self>().saturating_add(
            self.paint
                .retained_bytes()
                .and_then(|bytes| bytes.checked_add(2 * std::mem::size_of::<usize>()))
                .unwrap_or(usize::MAX),
        );
        if let HeaderFooterPlacement::Frame { properties, .. } = &self.placement {
            bytes = bytes.saturating_add(std::mem::size_of_val(properties.as_ref()));
            for value in [
                &properties.drop_cap,
                &properties.wrap,
                &properties.h_anchor,
                &properties.v_anchor,
                &properties.x_align,
                &properties.y_align,
                &properties.h_rule,
            ]
            .into_iter()
            .flatten()
            {
                bytes = bytes.saturating_add(value.capacity());
            }
            bytes = bytes.saturating_add(
                properties
                    .extra_attributes
                    .capacity()
                    .saturating_mul(std::mem::size_of::<(String, String)>()),
            );
            for (name, value) in &properties.extra_attributes {
                bytes = bytes
                    .saturating_add(name.capacity())
                    .saturating_add(value.capacity());
            }
        }
        // Rich table stories are excluded by the existing retained-cache gate.
        debug_assert!(!matches!(
            self.placement,
            HeaderFooterPlacement::TableRow { .. }
        ));
        bytes
    }
}

#[derive(Debug, Clone, Default)]
pub(crate) struct HeaderFooterSemantics {
    pub skip_exact_footer_own_wrap: bool,
    // Each private entry carries direction and the priced interior frame gap.
    pub header_directions: Vec<HeaderFooterBlockSemantics>,
    pub footer_directions: Vec<HeaderFooterBlockSemantics>,
    pub first_header_directions: Vec<HeaderFooterBlockSemantics>,
    pub first_footer_directions: Vec<HeaderFooterBlockSemantics>,
    pub even_header_directions: Vec<HeaderFooterBlockSemantics>,
    pub even_footer_directions: Vec<HeaderFooterBlockSemantics>,
}

impl HeaderFooterSemantics {
    fn header(&self, variant: StoryVariant) -> &[HeaderFooterBlockSemantics] {
        match variant {
            StoryVariant::First => &self.first_header_directions,
            StoryVariant::Even => &self.even_header_directions,
            StoryVariant::Default => &self.header_directions,
        }
    }

    fn footer(&self, variant: StoryVariant) -> &[HeaderFooterBlockSemantics] {
        match variant {
            StoryVariant::First => &self.first_footer_directions,
            StoryVariant::Even => &self.even_footer_directions,
            StoryVariant::Default => &self.footer_directions,
        }
    }
}

/// Height of a header or footer flow as `render_hf_blocks` stacks it.
///
/// Anchored drawings are positioned apart from the flow, so they add nothing.
fn story_flow_height(
    blocks: &[ParagraphBlock],
    directions: Option<&[HeaderFooterBlockSemantics]>,
) -> f64 {
    let mut height = 0.0;
    let mut after: f64 = 0.0;
    for (index, block) in blocks.iter().enumerate() {
        let facts = directions.and_then(|values| values.get(index));
        if facts.is_some_and(|facts| !facts.is_flow()) {
            continue;
        }
        height += facts.map_or_else(|| after.max(block.space_before), |facts| facts.flow_gap)
            + block.content_height();
        after = block.space_after;
    }
    height + after
}

/// One selected story at one demonstrated origin. The same prepared blocks and
/// placements price the body band and paint the page. Cached source blocks stay
/// immutable throughout candidate preparation.
#[derive(Debug, Clone)]
struct PreparedFurniture {
    paints: Vec<Option<Arc<WordParagraphPaint>>>,
    blocks: Vec<ParagraphBlock>,
    before_lines: Vec<Vec<f64>>,
    origin: f64,
    height: f64,
    starts: Vec<f64>,
    placements: Vec<Option<Rect>>,
    wraps: Vec<PlacedWrap>,
    // Qualified text-footer frames also use this same rectangle in own-story wraps.
    body_frame_wraps: Vec<PlacedWrap>,
}

impl PreparedFurniture {
    fn block_height(&self, index: usize) -> f64 {
        self.blocks[index].content_height() + self.before_lines[index].iter().sum::<f64>()
    }

    fn state(&self) -> String {
        format!(
            "{:?}",
            (
                self.origin,
                self.height,
                &self.blocks,
                &self.paints,
                &self.before_lines,
                &self.starts,
                &self.placements,
                &self.wraps,
                &self.body_frame_wraps
            )
        )
    }
}

#[derive(Clone, Copy)]
enum FurnitureStory {
    Header,
    Footer { skip_exact_own_wrap: bool },
}

fn locate_furniture(
    blocks: Vec<ParagraphBlock>,
    before_lines: Vec<Vec<f64>>,
    paints: Option<Vec<Option<Arc<WordParagraphPaint>>>>,
    facts: Option<&[HeaderFooterBlockSemantics]>,
    geometry: &PageGeometry,
    story: FurnitureStory,
    origin: f64,
) -> PreparedFurniture {
    let paints = paints.unwrap_or_else(|| {
        (0..blocks.len())
            .map(|index| {
                facts
                    .and_then(|facts| facts.get(index))
                    .map(|facts| Arc::clone(&facts.paint))
            })
            .collect()
    });
    let mut starts = vec![origin; blocks.len()];
    let mut placements = vec![None; blocks.len()];
    let mut wraps = Vec::new();
    let mut body_frame_wraps = Vec::new();
    let mut floating_tables = Vec::new();
    let mut y = origin;
    let mut after: f64 = 0.0;
    for (index, paragraph) in blocks.iter().enumerate() {
        let entry = facts.and_then(|facts| facts.get(index));
        match entry.map(|entry| &entry.placement) {
            Some(HeaderFooterPlacement::Frame {
                properties,
                paragraphs,
            }) => {
                let end = index + paragraphs;
                let frame_facts = &facts.expect("frame facts accompany blocks")[index..end];
                let anchor_gap = facts
                    .and_then(|facts| {
                        facts[end..]
                            .iter()
                            .find(|facts| matches!(facts.placement, HeaderFooterPlacement::Flow))
                    })
                    .map_or(0.0, |facts| facts.flow_gap);
                let mut rect = frame_rect(
                    properties,
                    &blocks[index..end],
                    frame_facts,
                    geometry,
                    y + anchor_gap,
                );
                let qualified =
                    ordinary_exact_frame(properties, &blocks[index..end], frame_facts, geometry);
                if qualified
                    && matches!(story, FurnitureStory::Footer { .. })
                    && properties.v_anchor.as_deref() == Some("text")
                    && properties.y.is_some_and(|value| value.0 > 0)
                    && [rect.x, rect.y, rect.width, rect.height]
                        .into_iter()
                        .all(f64::is_finite)
                    && rect.x >= 0.0
                    && rect.x + rect.width <= geometry.page_width
                    && rect.y + rect.height > geometry.page_height
                {
                    rect.y = rect.y.min(geometry.page_height - rect.height);
                }
                placements[index] = Some(rect);
                let placed = PlacedWrap {
                    rect,
                    wrap: if matches!(properties.wrap.as_deref(), Some("none" | "notBeside")) {
                        WrapType::TopAndBottom
                    } else {
                        WrapType::Square
                    },
                    dist_top: properties.v_space.map_or(0.0, |value| value.to_pt()),
                    dist_bottom: properties.v_space.map_or(0.0, |value| value.to_pt()),
                    dist_left: properties.h_space.map_or(0.0, |value| value.to_pt()),
                    dist_right: properties.h_space.map_or(0.0, |value| value.to_pt()),
                };
                body_frame_wraps.push(placed);
                if qualified
                    && matches!(
                        story,
                        FurnitureStory::Footer {
                            skip_exact_own_wrap: false
                        }
                    )
                    && properties.v_anchor.as_deref() == Some("text")
                {
                    wraps.push(placed);
                }
                continue;
            }
            Some(HeaderFooterPlacement::FrameContinuation) => continue,
            Some(HeaderFooterPlacement::TableRow { table, row, .. }) => {
                let rect = if let Some(floating) = &table.floating {
                    let placed = if *row == 0 {
                        let mut placed = floating_wrap(
                            floating,
                            table.table_width,
                            table.content_height(),
                            geometry,
                            geometry,
                            y - geometry.margin_top,
                        );
                        settle_float(&mut placed, floating.overlap_allowed, &floating_tables);
                        floating_tables.push((placed, floating.overlap_allowed));
                        wraps.push(placed);
                        placed
                    } else {
                        // Later rows share the last physical table's settled
                        // whole rectangle. Drawings never enter this inventory.
                        floating_tables
                            .last()
                            .expect("floating furniture starts at row0")
                            .0
                    };
                    Rect {
                        y: placed.rect.y
                            + table.rows[..*row].iter().map(|row| row.height).sum::<f64>(),
                        height: table.rows[*row].height,
                        ..placed.rect
                    }
                } else {
                    y += entry.expect("table entry").flow_gap;
                    let rect = Rect {
                        x: geometry.margin_left + table.table_indent,
                        y,
                        width: table.table_width,
                        height: table.rows[*row].height,
                    };
                    y += rect.height;
                    after = 0.0;
                    rect
                };
                starts[index] = rect.y;
                placements[index] = Some(rect);
                continue;
            }
            Some(HeaderFooterPlacement::Flow) | None => {}
        }
        y += entry.map_or_else(|| after.max(paragraph.space_before), |entry| entry.flow_gap);
        starts[index] = y;
        for anchor in paragraph
            .anchored
            .iter()
            .filter(|anchor| anchor.wrap != WrapType::None)
        {
            wraps.push(PlacedWrap {
                rect: anchored_rect(
                    anchor,
                    geometry,
                    geometry,
                    y - geometry.margin_top,
                    paragraph.indent_left,
                ),
                wrap: anchor.wrap,
                dist_top: anchor.dist_top,
                dist_bottom: anchor.dist_bottom,
                dist_left: anchor.dist_left,
                dist_right: anchor.dist_right,
            });
        }
        y += paragraph.content_height() + before_lines[index].iter().sum::<f64>();
        after = paragraph.space_after;
    }
    PreparedFurniture {
        paints,
        blocks,
        before_lines,
        origin,
        height: y - origin + after,
        starts,
        placements,
        wraps,
        body_frame_wraps,
    }
}

fn prepare_furniture(
    original: &[ParagraphBlock],
    facts: Option<&[HeaderFooterBlockSemantics]>,
    geometry: &PageGeometry,
    story: FurnitureStory,
    fm: &FontManager,
) -> Result<PreparedFurniture, String> {
    let footer = matches!(story, FurnitureStory::Footer { .. });
    let origin = if footer {
        geometry.page_height - geometry.footer_distance - story_flow_height(original, facts)
    } else {
        geometry.header_distance
    };
    let mut previous = locate_furniture(
        original.to_vec(),
        vec![Vec::new(); original.len()],
        None,
        facts,
        geometry,
        story,
        origin,
    );
    // The legacy public interface carries no private source placement metadata.
    // Its existing positioned-furniture policy stays unchanged. Ordinary flow
    // spacing and clearance still use this same priced result.
    if facts.is_none() || previous.wraps.is_empty() {
        return Ok(previous);
    }
    let mut seen = vec![previous.state()];
    for _ in 0..32 {
        let origin = if footer {
            geometry.page_height - geometry.footer_distance - previous.height
        } else {
            geometry.header_distance
        };
        let obstacles = locate_furniture(
            previous.blocks.clone(),
            previous.before_lines.clone(),
            Some(previous.paints.clone()),
            facts,
            geometry,
            story,
            origin,
        )
        .wraps;
        let mut blocks = original.to_vec();
        let mut before_lines = vec![Vec::new(); original.len()];
        let mut paints = (0..original.len())
            .map(|index| {
                facts
                    .and_then(|facts| facts.get(index))
                    .map(|facts| Arc::clone(&facts.paint))
            })
            .collect::<Vec<_>>();
        let mut y = origin;
        let mut after: f64 = 0.0;
        for (index, source) in original.iter().enumerate() {
            let entry = facts.and_then(|facts| facts.get(index));
            if entry.is_some_and(|entry| !entry.is_flow()) {
                continue;
            }
            y += entry.map_or_else(|| after.max(source.space_before), |entry| entry.flow_gap);
            if entry.is_none_or(|entry| matches!(entry.placement, HeaderFooterPlacement::Flow))
                && let Some(reflowed) = reflow_around_wraps(
                    source,
                    (
                        entry.map_or(oxml_layout::TextDirection::Auto, |entry| entry.direction),
                        entry.map(|entry| entry.paint.as_ref()),
                    ),
                    &obstacles,
                    y - geometry.margin_top,
                    geometry,
                    fm,
                    WrapReflowPolicy::Furniture,
                )?
            {
                paints[index] = reflowed.paint.map(Arc::new);
                blocks[index] = reflowed.paragraph;
                before_lines[index] = reflowed.before_lines;
            }
            y += blocks[index].content_height() + before_lines[index].iter().sum::<f64>();
            after = source.space_after;
        }
        let current = locate_furniture(
            blocks,
            before_lines,
            Some(paints),
            facts,
            geometry,
            story,
            origin,
        );
        let state = current.state();
        // This validates both the offered obstacles and the footer origin at
        // the actual resulting line/placement state, not just equal heights.
        if state == previous.state() {
            return Ok(current);
        }
        if seen.contains(&state) {
            return Err("positioned furniture preparation repeats a non-stable state".into());
        }
        seen.push(state);
        previous = current;
    }
    Err("positioned furniture preparation did not stabilize within 32 candidates".into())
}

/// A section with its blocks, geometry, and header/footer content.
pub struct Section {
    pub blocks: Vec<LayoutBlock>,
    pub geometry: PageGeometry,
    pub header_footer: Option<HeaderFooterContent>,
    /// Whether this section uses a different first page header/footer.
    pub title_pg: bool,
    /// Displayed page number assigned to the first page of this section.
    pub page_number_start: Option<usize>,
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct WordLineNumberStyle {
    pub font_id: Option<oxml_layout::FontId>,
    pub size: f64,
    pub bold: bool,
    pub italic: bool,
    pub kerning: bool,
}

pub(crate) struct SharedSection {
    pub line_number_style: Option<WordLineNumberStyle>,
    pub written_tb_rl_band: bool,
    pub modern_footnote_layout: bool,
    pub footnote_layout_like_word8: bool,
    pub continuous: bool,
    pub blocks: Vec<SharedLayoutBlock>,
    pub geometry: PageGeometry,
    pub header_footer: Option<HeaderFooterContent>,
    pub header_footer_semantics: Option<HeaderFooterSemantics>,
    pub title_pg: bool,
    pub page_number_start: Option<usize>,
    pub endnotes_at_section_end: bool,
    pub footnotes_beneath_text: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct PaginationCheckpoint {
    pub next_block_index: usize,
    pub page_count: usize,
    pub next_header_page_number: usize,
}

#[derive(Debug, Clone)]
pub(crate) struct FurnitureFailure {
    pub section: usize,
    pub page: usize,
    pub reason: String,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct PagePaintBoundary {
    pub behind_end: usize,
    pub regular_end: usize,
    pub body_front_end: usize,
    pub furniture_front_end: usize,
    pub elements_len: usize,
}

impl PagePaintBoundary {
    pub(crate) fn validate(self, elements_len: usize) -> oxml_layout::Result<()> {
        if self.behind_end > self.regular_end
            || self.regular_end > self.body_front_end
            || self.body_front_end > self.furniture_front_end
            || self.furniture_front_end > self.elements_len
            || self.elements_len != elements_len
        {
            return Err(oxml_layout::LayoutError::Layout(
                "inconsistent physical page paint boundary".into(),
            ));
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct PagePaintRecords {
    pub policies: Vec<PaintPolicies>,
    pub boundaries: Vec<PagePaintBoundary>,
}

impl PagePaintRecords {
    pub(crate) fn validate(&self, pages: &[PageFrame]) -> oxml_layout::Result<()> {
        if self.policies.len() != pages.len() || self.boundaries.len() != pages.len() {
            return Err(oxml_layout::LayoutError::Layout(
                "page paint companion count mismatch".into(),
            ));
        }
        for ((page, policies), boundary) in pages.iter().zip(&self.policies).zip(&self.boundaries) {
            policies.validate(&page.elements)?;
            boundary.validate(page.elements.len())?;
        }
        Ok(())
    }

    fn neutral(pages: &[PageFrame]) -> oxml_layout::Result<Self> {
        let mut records = Self::default();
        for page in pages {
            let (_, policies) = PaintedElements::neutral(page.elements.clone())?.into_parts()?;
            let len = page.elements.len();
            records.policies.push(policies);
            records.boundaries.push(PagePaintBoundary {
                behind_end: 0,
                regular_end: len,
                body_front_end: len,
                furniture_front_end: len,
                elements_len: len,
            });
        }
        Ok(records)
    }

    fn append_late(
        &mut self,
        pages: &mut [PageFrame],
        mut layers: PaintLayers,
    ) -> oxml_layout::Result<()> {
        self.validate(pages)?;
        let index = pages.len().checked_sub(1).ok_or_else(|| {
            oxml_layout::LayoutError::Layout("late notes have no owning page".into())
        })?;
        let mut boundary = self.boundaries[index];
        let mut painted = PaintedElements::from_parts(
            std::mem::take(&mut pages[index].elements),
            std::mem::take(&mut self.policies[index]),
        )?;
        let count = layers.behind.len();
        painted.splice_at(
            &[],
            boundary.behind_end..boundary.behind_end,
            &mut layers.behind,
        )?;
        boundary.behind_end = boundary
            .behind_end
            .checked_add(count)
            .ok_or_else(|| oxml_layout::LayoutError::Layout("late note paint overflow".into()))?;
        boundary.regular_end = boundary
            .regular_end
            .checked_add(count)
            .ok_or_else(|| oxml_layout::LayoutError::Layout("late note paint overflow".into()))?;
        boundary.body_front_end = boundary
            .body_front_end
            .checked_add(count)
            .ok_or_else(|| oxml_layout::LayoutError::Layout("late note paint overflow".into()))?;
        boundary.furniture_front_end = boundary
            .furniture_front_end
            .checked_add(count)
            .ok_or_else(|| oxml_layout::LayoutError::Layout("late note paint overflow".into()))?;
        let count = layers.regular.len();
        painted.splice_at(
            &[],
            boundary.regular_end..boundary.regular_end,
            &mut layers.regular,
        )?;
        boundary.regular_end = boundary
            .regular_end
            .checked_add(count)
            .ok_or_else(|| oxml_layout::LayoutError::Layout("late note paint overflow".into()))?;
        boundary.body_front_end = boundary
            .body_front_end
            .checked_add(count)
            .ok_or_else(|| oxml_layout::LayoutError::Layout("late note paint overflow".into()))?;
        boundary.furniture_front_end = boundary
            .furniture_front_end
            .checked_add(count)
            .ok_or_else(|| oxml_layout::LayoutError::Layout("late note paint overflow".into()))?;
        let count = layers.front.len();
        painted.splice_at(
            &[],
            boundary.body_front_end..boundary.body_front_end,
            &mut layers.front,
        )?;
        boundary.body_front_end = boundary
            .body_front_end
            .checked_add(count)
            .ok_or_else(|| oxml_layout::LayoutError::Layout("late note paint overflow".into()))?;
        boundary.furniture_front_end = boundary
            .furniture_front_end
            .checked_add(count)
            .ok_or_else(|| oxml_layout::LayoutError::Layout("late note paint overflow".into()))?;
        boundary.elements_len = painted.len();
        boundary.validate(painted.len())?;
        (pages[index].elements, self.policies[index]) = painted.into_parts()?;
        self.boundaries[index] = boundary;
        Ok(())
    }
}

/// A comment anchor placed onto a physical page during pagination.
#[derive(Debug, Clone, Copy)]
pub(crate) struct PlacedCommentAnchor {
    pub page_index: usize,
    pub id: i32,
    pub x0: f64,
    pub y0: f64,
    pub x1: f64,
    pub y1: f64,
}

pub(crate) struct RecordedPagination {
    pub paint: PagePaintRecords,
    pub furniture_failure: Option<FurnitureFailure>,
    pub pages: Vec<PageFrame>,
    pub outlines: Vec<OutlineEntry>,
    pub body_fragments: Vec<(usize, WordBodyLayoutFragment)>,
    pub comment_anchors: Vec<PlacedCommentAnchor>,
    pub checkpoints: Vec<PaginationCheckpoint>,
    pub stopped_at: Option<PaginationCheckpoint>,
    pub last_flow_space: Option<PageFlowSpace>,
}

/// Remaining vertical body band after the last body mark and before footnotes.
#[derive(Debug, Clone, Copy)]
pub(crate) struct PageFlowSpace {
    pub body_bottom: f64,
    pub note_top: f64,
}

pub(crate) struct SharedPagination {
    pub paint: PagePaintRecords,
    pub furniture_failure: Option<FurnitureFailure>,
    pub page_sections: Vec<crate::WordPageSection>,
    pub pages: Vec<PageFrame>,
    pub outlines: Vec<OutlineEntry>,
    pub body_fragments: Vec<(usize, WordBodyLayoutFragment)>,
    pub comment_anchors: Vec<PlacedCommentAnchor>,
    pub last_flow_space: Option<PageFlowSpace>,
    pub endnotes_placed: Vec<NoteRef>,
}

/// Paginate across multiple sections, each with its own geometry and header/footer.
pub fn paginate_sections(
    sections: &[Section],
    fm: &FontManager,
    media: &MediaRegistry,
    notes: &NoteRegistry,
) -> (Vec<PageFrame>, Vec<OutlineEntry>) {
    let media = media.media();
    if sections.is_empty() {
        return (
            vec![PageFrame::new(1, 612.0, 792.0, Vec::new())],
            Vec::new(),
        );
    }

    // For a single section, delegate to the existing paginate function
    if sections.len() == 1 {
        let s = &sections[0];
        return paginate_with_media(
            &s.blocks,
            s.geometry.clone(),
            s.header_footer.as_ref(),
            None,
            s.title_pg,
            fm,
            media,
            notes,
            1,
            s.page_number_start.unwrap_or(1),
        );
    }

    // Multi-section pagination
    let mut all_pages = Vec::new();
    let mut all_outlines = Vec::new();
    let mut page_offset = 0;
    let mut next_section_page_number = 1usize;

    for section in sections {
        let section_page_number = section
            .page_number_start
            .unwrap_or(next_section_page_number);
        let (mut pages, mut outlines) = paginate_with_media(
            &section.blocks,
            section.geometry.clone(),
            section.header_footer.as_ref(),
            None,
            section.title_pg,
            fm,
            media,
            notes,
            page_offset + 1,
            section_page_number,
        );

        next_section_page_number = section_page_number.saturating_add(pages.len());
        page_offset += pages.len();
        all_pages.append(&mut pages);
        all_outlines.append(&mut outlines);
    }

    // If a section produced no pages (empty blocks), we might have duplicates
    // Renumber pages sequentially
    for (i, page) in all_pages.iter_mut().enumerate() {
        page.page_number = i + 1;
    }

    (all_pages, all_outlines)
}

pub(crate) fn paginate_shared_sections(
    sections: &[SharedSection],
    fm: &FontManager,
    media: &MediaRegistry,
    notes: &NoteRegistry,
) -> SharedPagination {
    let media = media.media();
    if sections.is_empty() {
        return SharedPagination {
            paint: PagePaintRecords {
                policies: vec![PaintPolicies::default()],
                boundaries: vec![PagePaintBoundary {
                    behind_end: 0,
                    regular_end: 0,
                    body_front_end: 0,
                    furniture_front_end: 0,
                    elements_len: 0,
                }],
            },
            furniture_failure: None,
            page_sections: vec![crate::WordPageSection {
                physical_page: 1,
                displayed_page: 1,
                section_index: 0,
            }],
            pages: vec![PageFrame::new(1, 612.0, 792.0, Vec::new())],
            outlines: Vec::new(),
            body_fragments: Vec::new(),
            comment_anchors: Vec::new(),
            last_flow_space: None,
            endnotes_placed: Vec::new(),
        };
    }
    if sections.len() == 1 {
        let section = &sections[0];
        let mut result = paginate_with_media_recorded(
            &section.blocks,
            section.geometry.clone(),
            section.header_footer.as_ref(),
            section.header_footer_semantics.as_ref(),
            section.title_pg,
            section.footnotes_beneath_text,
            section.written_tb_rl_band,
            section.line_number_style,
            fm,
            media,
            notes,
            1,
            section.page_number_start.unwrap_or(1),
            None,
        );
        let mut endnotes_placed = Vec::new();
        if section.endnotes_at_section_end {
            endnotes_placed =
                collect_endnote_refs(&result.pages, notes, section.geometry.content_width());
            if let Err(failure) = append_endnote_pages_at_document_end(
                &mut result.pages,
                &mut result.paint,
                notes,
                section.geometry.clone(),
                result.last_flow_space,
                &[],
                Some(&EndnoteFurniture {
                    section,
                    section_index: 0,
                    fm,
                    media,
                }),
            ) {
                result.furniture_failure.get_or_insert(failure);
            }
        }
        return SharedPagination {
            paint: result.paint,
            furniture_failure: result.furniture_failure,
            page_sections: result
                .pages
                .iter()
                .map(|page| crate::WordPageSection {
                    physical_page: page.page_number,
                    displayed_page: page.displayed_page_number,
                    section_index: 0,
                })
                .collect(),
            pages: result.pages,
            outlines: result.outlines,
            body_fragments: result.body_fragments,
            comment_anchors: result.comment_anchors,
            last_flow_space: result.last_flow_space,
            endnotes_placed,
        };
    }

    let mut furniture_failure = None;
    let mut page_sections = Vec::new();
    let mut pages = Vec::new();
    let mut paint = PagePaintRecords::default();
    let mut outlines = Vec::new();
    let mut body_fragments = Vec::new();
    let mut comment_anchors = Vec::new();
    let mut page_offset = 0;
    let mut next_section_page_number = 1usize;
    let mut last_flow_space = None;
    let mut endnotes_placed = Vec::new();
    let mut section_index = 0;
    while section_index < sections.len() {
        let section = &sections[section_index];
        let mut group_end = section_index + 1;
        while group_end < sections.len()
            && sections[group_end].continuous
            && section.written_tb_rl_band == sections[group_end].written_tb_rl_band
            && !sections[group_end - 1].endnotes_at_section_end
            && continuous_geometry_matches(&section.geometry, &sections[group_end].geometry)
        {
            group_end += 1;
        }
        let blocks = sections[section_index..group_end]
            .iter()
            .flat_map(|section| section.blocks.iter().cloned())
            .collect::<Vec<_>>();
        let section_page_number = section
            .page_number_start
            .unwrap_or(next_section_page_number);
        let mut result = paginate_with_media_recorded(
            &blocks,
            section.geometry.clone(),
            section.header_footer.as_ref(),
            section.header_footer_semantics.as_ref(),
            section.title_pg,
            section.footnotes_beneath_text,
            section.written_tb_rl_band,
            section.line_number_style,
            fm,
            media,
            notes,
            page_offset + 1,
            section_page_number,
            (group_end > section_index + 1).then_some(&sections[section_index..group_end]),
        );
        if let Some(mut failure) = result.furniture_failure.take() {
            failure.section += section_index;
            furniture_failure.get_or_insert(failure);
        }
        let boundary = &sections[group_end - 1];
        let mut section_end_last_page = None;
        if boundary.endnotes_at_section_end {
            let mut ordered = Vec::new();
            for block in &boundary.blocks {
                let references = block
                    .paragraph()
                    .map(|paragraph| {
                        paragraph
                            .lines
                            .iter()
                            .flat_map(notes_in_line)
                            .collect::<Vec<_>>()
                    })
                    .or_else(|| block.table().map(|table| table_note_references(&table)))
                    .unwrap_or_default();
                for note in references {
                    if note.stream == NoteStream::Endnote
                        && notes.get(note, boundary.geometry.content_width()).is_some()
                        && !ordered.contains(&note)
                    {
                        ordered.push(note);
                    }
                }
            }
            endnotes_placed.extend(&ordered);
            match append_ordered_endnote_pages(
                &mut result.pages,
                &mut result.paint,
                &ordered,
                notes,
                boundary.geometry.clone(),
                0,
                1,
                result.last_flow_space,
                Some(&EndnoteFurniture {
                    section: boundary,
                    section_index: group_end - 1,
                    fm,
                    media,
                }),
            ) {
                Ok(space) => result.last_flow_space = space,
                Err(failure) => {
                    furniture_failure.get_or_insert(failure);
                }
            }
            section_end_last_page = result.pages.last().map(|page| page.page_number);
        }
        for (offset, member) in sections[section_index..group_end].iter().enumerate() {
            let body_indices = member
                .blocks
                .iter()
                .filter_map(|block| match block {
                    SharedLayoutBlock::Owned { body_index, .. }
                    | SharedLayoutBlock::Paragraph { body_index, .. }
                    | SharedLayoutBlock::Table { body_index, .. } => *body_index,
                })
                .collect::<std::collections::HashSet<_>>();
            let occupied = result
                .body_fragments
                .iter()
                .filter(|(index, _)| body_indices.contains(index))
                .map(|(_, fragment)| fragment.physical_page)
                .collect::<std::collections::HashSet<_>>();
            let first = occupied
                .iter()
                .min()
                .copied()
                .or_else(|| result.pages.first().map(|page| page.page_number));
            let last = if section_index + offset + 1 == group_end {
                section_end_last_page
                    .or_else(|| occupied.iter().max().copied())
                    .or(first)
            } else {
                occupied.iter().max().copied().or(first)
            };
            for page in &result.pages {
                if first
                    .zip(last)
                    .is_some_and(|(first, last)| (first..=last).contains(&page.page_number))
                {
                    page_sections.push(crate::WordPageSection {
                        physical_page: page.page_number,
                        displayed_page: page.displayed_page_number,
                        section_index: section_index + offset,
                    });
                }
            }
        }
        next_section_page_number = result.pages.last().map_or(section_page_number, |page| {
            page.displayed_page_number.saturating_add(1)
        });
        last_flow_space = result.last_flow_space;
        page_offset += result.pages.len();
        paint.policies.append(&mut result.paint.policies);
        paint.boundaries.append(&mut result.paint.boundaries);
        pages.append(&mut result.pages);
        outlines.append(&mut result.outlines);
        body_fragments.append(&mut result.body_fragments);
        comment_anchors.append(&mut result.comment_anchors);
        section_index = group_end;
    }
    for (index, page) in pages.iter_mut().enumerate() {
        page.page_number = index + 1;
    }
    SharedPagination {
        paint,
        furniture_failure,
        page_sections,
        pages,
        outlines,
        body_fragments,
        comment_anchors,
        last_flow_space,
        endnotes_placed,
    }
}

pub(crate) fn continuous_geometry_matches(left: &PageGeometry, right: &PageGeometry) -> bool {
    left.page_width == right.page_width
        && left.page_height == right.page_height
        && left.margin_left == right.margin_left
        && left.margin_right == right.margin_right
        && left.margin_top == right.margin_top
        && left.margin_bottom == right.margin_bottom
        && left.body_rotation == right.body_rotation
        && left.columns.len() == right.columns.len()
        && left
            .columns
            .iter()
            .zip(&right.columns)
            .all(|(left, right)| left.width == right.width && left.x == right.x)
}

pub(crate) fn paginate_shared_single_section_recorded(
    section: &SharedSection,
    fm: &FontManager,
    media: &MediaRegistry,
    notes: &NoteRegistry,
    restart: Option<PaginationCheckpoint>,
    stop_at: Option<PaginationCheckpoint>,
) -> RecordedPagination {
    let checkpoint = restart.unwrap_or(PaginationCheckpoint {
        next_block_index: 0,
        page_count: 0,
        next_header_page_number: section.page_number_start.unwrap_or(1),
    });
    let context = PassContext {
        line_number_style: section.line_number_style,
        written_tb_rl_band: section.written_tb_rl_band,
        geometry: section.geometry.clone(),
        header_footer: section.header_footer.as_ref(),
        header_footer_semantics: section.header_footer_semantics.as_ref(),
        title_pg: section.title_pg,
        footnotes_beneath_text: section.footnotes_beneath_text,
        fm,
        media: media.media(),
        notes,
        first_page_number: checkpoint.page_count + 1,
        first_header_page_number: checkpoint.next_header_page_number,
        continuous_sections: None,
    };
    let result = paginate_pass_from(
        &section.blocks,
        &context,
        &ResolvedWraps::new(),
        checkpoint.next_block_index,
        checkpoint.page_count == 0,
        stop_at,
    );
    let mut checkpoints = result.checkpoints;
    if checkpoint.page_count == 0 {
        checkpoints.insert(0, checkpoint);
    }
    RecordedPagination {
        paint: result.paint,
        furniture_failure: result.furniture_failure,
        pages: result.pages,
        outlines: result.outlines,
        body_fragments: result.body_fragments,
        comment_anchors: result.comment_anchors,
        checkpoints,
        stopped_at: result.stopped_at,
        last_flow_space: result.last_flow_space,
    }
}

/// Paginate a sequence of blocks into pages.
pub fn paginate(
    blocks: &[LayoutBlock],
    geometry: PageGeometry,
    header_footer: Option<&HeaderFooterContent>,
    title_pg: bool,
    _fm: &FontManager,
    media: &MediaRegistry,
    notes: &NoteRegistry,
) -> (Vec<PageFrame>, Vec<OutlineEntry>) {
    paginate_with_media(
        blocks,
        geometry,
        header_footer,
        None,
        title_pg,
        _fm,
        media.media(),
        notes,
        1,
        1,
    )
}

/// Where a pass placed the wrapping drawings whose vertical anchor is their own
/// paragraph, keyed by block index and the drawing's index within that block.
///
/// The key is stable across passes because both passes walk the same block list
/// in the same order.
type ResolvedWraps = HashMap<(usize, usize), (usize, PlacedWrap)>;

/// Whether any block anchors a wrapping drawing, or a floating table, to its
/// own paragraph or line.
///
/// A document without one paginates in a single pass, which is every sample and
/// every corpus document today. A table that does not float, or that floats
/// against the page or a margin, keeps it that way: its vertical position does
/// not depend on where the flow put it, so one pass already knows where it is.
fn has_paragraph_relative_wrap<B: LayoutBlockLike>(blocks: &[B]) -> bool {
    blocks.iter().any(|block| {
        if let Some(table) = block.table() {
            return table
                .floating
                .as_deref()
                .is_some_and(is_paragraph_relative_float);
        }
        let Some(para) = block.paragraph() else {
            return false;
        };
        if let Some(frame) = para.frame.as_deref()
            && frame.wrap.as_deref() != Some("none")
            && frame.v_anchor.as_deref() == Some("text")
        {
            return true;
        }
        para.anchored.iter().any(is_paragraph_relative_wrap)
    })
}

/// The filter both the look-ahead and the two-pass predicate agree on.
fn is_paragraph_relative_wrap(anchored: &AnchoredDrawing) -> bool {
    anchored.wrap != WrapType::None
        && matches!(
            anchored.rel_v,
            ST_RelativeFromV::Paragraph | ST_RelativeFromV::Line
        )
}

/// The same filter for a floating table, which always wraps.
///
/// A `w:vertAnchor="text"` float is measured from the block that carries it, so
/// it has no vertical position until the flow has placed that block.
fn is_paragraph_relative_float(floating: &FloatingTable) -> bool {
    matches!(
        floating.rel_v,
        ST_RelativeFromV::Paragraph | ST_RelativeFromV::Line
    )
}

/// Drop a floating table below every float on the page it may not overlap.
///
/// `w:tblOverlap` is a rule between floating tables, so `placed` holds only
/// those, each with whether it lets another float overlap it. Two floats that
/// both allow the overlap are left intersecting, and otherwise the later one in
/// body order is the one that moves. Each sweep moves the candidate strictly
/// downward, so one sweep per already placed float settles it.
///
/// Resolution is within one page. Facing-page and section-scoped resolution is
/// out of scope for F-268b, because no reviewed geometry exercises it.
fn settle_float(candidate: &mut PlacedWrap, overlap_allowed: bool, placed: &[(PlacedWrap, bool)]) {
    for _ in 0..placed.len() {
        let mut moved = false;
        for (other, other_allows) in placed {
            if (overlap_allowed && *other_allows) || !rects_intersect(&candidate.rect, &other.rect)
            {
                continue;
            }
            candidate.rect.y = other.keep_out_bottom() + candidate.dist_top;
            moved = true;
        }
        if !moved {
            break;
        }
    }
}

/// Whether two placed rectangles share any area.
///
/// Touching edges do not count, so two floats stacked exactly band to band are
/// settled rather than pushed again.
fn rects_intersect(left: &Rect, right: &Rect) -> bool {
    left.x < right.x + right.width
        && right.x < left.x + left.width
        && left.y < right.y + right.height
        && right.y < left.y + left.height
}

/// The keep-out band a floating table asks the text around it to respect.
///
/// A float takes its origin entirely from the resolved anchor, which is what
/// `w:tblpPr` means, so `table_indent` does not reach this function.
fn floating_wrap(
    floating: &FloatingTable,
    width: f64,
    height: f64,
    geometry: &PageGeometry,
    written: &PageGeometry,
    para_top: f64,
) -> PlacedWrap {
    PlacedWrap {
        rect: Rect {
            x: resolve_anchor_h(
                floating.rel_h,
                floating.off_h,
                floating.align_h,
                width,
                if matches!(
                    floating.rel_h,
                    ST_RelativeFromH::Column | ST_RelativeFromH::Character
                ) {
                    geometry
                } else {
                    written
                },
                0.0,
            ),
            y: resolve_anchor_v(
                floating.rel_v,
                floating.off_v,
                floating.align_v,
                height,
                written,
                geometry.margin_top + para_top - written.margin_top,
            ),
            width,
            height,
        },
        wrap: WrapType::Square,
        dist_top: floating.dist_top,
        dist_bottom: floating.dist_bottom,
        dist_left: floating.dist_left,
        dist_right: floating.dist_right,
    }
}

fn paginate_with_media<B: LayoutBlockLike>(
    blocks: &[B],
    geometry: PageGeometry,
    header_footer: Option<&HeaderFooterContent>,
    header_footer_semantics: Option<&HeaderFooterSemantics>,
    title_pg: bool,
    _fm: &FontManager,
    media: &HashMap<MediaId, ImageData>,
    notes: &NoteRegistry,
    first_page_number: usize,
    first_header_page_number: usize,
) -> (Vec<PageFrame>, Vec<OutlineEntry>) {
    let result = paginate_with_media_recorded(
        blocks,
        geometry,
        header_footer,
        header_footer_semantics,
        title_pg,
        false,
        false,
        None,
        _fm,
        media,
        notes,
        first_page_number,
        first_header_page_number,
        None,
    );
    (result.pages, result.outlines)
}

#[allow(clippy::too_many_arguments)]
fn paginate_with_media_recorded<B: LayoutBlockLike>(
    blocks: &[B],
    geometry: PageGeometry,
    header_footer: Option<&HeaderFooterContent>,
    header_footer_semantics: Option<&HeaderFooterSemantics>,
    title_pg: bool,
    footnotes_beneath_text: bool,
    written_tb_rl_band: bool,
    line_number_style: Option<WordLineNumberStyle>,
    _fm: &FontManager,
    media: &HashMap<MediaId, ImageData>,
    notes: &NoteRegistry,
    first_page_number: usize,
    first_header_page_number: usize,
    continuous_sections: Option<&[SharedSection]>,
) -> PassResult {
    let context = PassContext {
        line_number_style,
        written_tb_rl_band,
        geometry,
        header_footer,
        header_footer_semantics,
        title_pg,
        footnotes_beneath_text,
        fm: _fm,
        media,
        notes,
        first_page_number,
        first_header_page_number,
        continuous_sections,
    };
    let first = paginate_pass(blocks, &context, &ResolvedWraps::new());

    // A paragraph-relative drawing has no vertical position until its own
    // paragraph is placed, so the first pass cannot offer one to the text above
    // it. The second pass can, because the first recorded where each landed.
    //
    // Two passes, not a fixed point. The second pass reflows earlier text, which
    // can move the drawing's own paragraph, so the rect it offered may be
    // slightly stale. Iterating is not guaranteed to terminate: growing a
    // paragraph can push a drawing to the next page, which shrinks the
    // paragraph, which pulls it back.
    if !has_paragraph_relative_wrap(blocks) {
        return first;
    }

    paginate_pass(blocks, &context, &first.resolved)
}

/// One pagination pass, and what it learned about paragraph-relative wraps.
struct PassResult {
    paint: PagePaintRecords,
    furniture_failure: Option<FurnitureFailure>,
    pages: Vec<PageFrame>,
    outlines: Vec<OutlineEntry>,
    body_fragments: Vec<(usize, WordBodyLayoutFragment)>,
    comment_anchors: Vec<PlacedCommentAnchor>,
    resolved: ResolvedWraps,
    checkpoints: Vec<PaginationCheckpoint>,
    stopped_at: Option<PaginationCheckpoint>,
    last_flow_space: Option<PageFlowSpace>,
}

/// Everything a pass needs that is the same for both passes.
///
/// Built once and borrowed twice, so the eight-value argument list appears in
/// one place rather than at each call.
struct PassContext<'a> {
    line_number_style: Option<WordLineNumberStyle>,
    written_tb_rl_band: bool,
    geometry: PageGeometry,
    header_footer: Option<&'a HeaderFooterContent>,
    header_footer_semantics: Option<&'a HeaderFooterSemantics>,
    title_pg: bool,
    footnotes_beneath_text: bool,
    fm: &'a FontManager,
    media: &'a HashMap<MediaId, ImageData>,
    notes: &'a NoteRegistry,
    first_page_number: usize,
    first_header_page_number: usize,
    continuous_sections: Option<&'a [SharedSection]>,
}

fn paginate_pass<B: LayoutBlockLike>(
    blocks: &[B],
    context: &PassContext,
    resolved_in: &ResolvedWraps,
) -> PassResult {
    paginate_pass_from(blocks, context, resolved_in, 0, true, None)
}

fn paginate_pass_from<B: LayoutBlockLike>(
    blocks: &[B],
    context: &PassContext,
    resolved_in: &ResolvedWraps,
    first_block_index: usize,
    is_first_page: bool,
    stop_at: Option<PaginationCheckpoint>,
) -> PassResult {
    if first_block_index >= blocks.len() && !is_first_page {
        return PassResult {
            paint: PagePaintRecords::default(),
            furniture_failure: None,
            pages: Vec::new(),
            outlines: Vec::new(),
            resolved: resolved_in.clone(),
            body_fragments: Vec::new(),
            comment_anchors: Vec::new(),
            checkpoints: Vec::new(),
            stopped_at: None,
            last_flow_space: None,
        };
    }
    let mut pager = Pager::new(
        context.geometry.clone(),
        context.header_footer,
        context.header_footer_semantics,
        context.title_pg,
        context.footnotes_beneath_text,
        context.written_tb_rl_band,
        context.line_number_style,
        context.media,
        context.notes,
        context.fm,
        resolved_in,
        context.first_page_number,
        context.first_header_page_number,
        is_first_page,
        stop_at,
        None,
    );

    pager.continuous_sections = context.continuous_sections;
    let mut block_idx = first_block_index;
    while block_idx < blocks.len() {
        let member = context.continuous_sections.map_or(0, |sections| {
            let mut end = 0;
            sections
                .iter()
                .position(|section| {
                    end += section.blocks.len();
                    block_idx < end
                })
                .unwrap_or(sections.len() - 1)
        });
        let Some(next_idx) = pager.step_block(blocks, block_idx, member, context.fm) else {
            break;
        };
        block_idx = next_idx;
    }

    let resolved = std::mem::take(&mut pager.resolved_out);
    let checkpoints = std::mem::take(&mut pager.checkpoints);
    let stopped_at = pager.stopped_at;
    let (pages, outlines, last_flow_space, furniture_failure) =
        if stopped_at.is_some() || pager.reached_max_pages {
            (
                std::mem::take(&mut pager.pages),
                std::mem::take(&mut pager.outlines),
                pager.page_flow_spaces.last().copied(),
                pager.furniture_failure.take(),
            )
        } else {
            pager.flush(context.fm)
        };
    let body_fragments = std::mem::take(&mut pager.body_fragments);
    let comment_anchors = std::mem::take(&mut pager.comment_anchors);
    PassResult {
        paint: PagePaintRecords {
            policies: std::mem::take(&mut pager.page_policies),
            boundaries: std::mem::take(&mut pager.page_boundaries),
        },
        furniture_failure,
        pages,
        outlines,
        body_fragments,
        comment_anchors,
        resolved,
        checkpoints,
        stopped_at,
        last_flow_space,
    }
}

/// Split plain flowed cells at paragraph or guarded line boundaries. Rows with
/// merges, exact-height clipping, rotations, or anchored content retain the
/// existing whole-row path until those cases have their own safe break model.
/// A cell's vertical alignment does not move the break: each part of the cell
/// is aligned in its own part of the row.
fn split_simple_table_row(
    row: &TableRow,
    semantics: Option<&RowSemantics>,
    space: f64,
) -> Option<(
    TableRow,
    TableRow,
    Option<RowSemantics>,
    Option<RowSemantics>,
)> {
    if row.height <= space || row.cant_split || row.is_header || row.cells.is_empty() {
        return None;
    }
    let mut first = row.clone();
    let mut rest = row.clone();
    let mut first_semantics = semantics.cloned();
    let mut rest_semantics = semantics.cloned();
    let mut first_height: f64 = 0.0;
    let mut rest_height: f64 = 0.0;
    let mut placed_any = false;
    let mut remains_any = false;
    for (cell_index, cell) in row.cells.iter().enumerate() {
        if cell.is_vmerge_continue
            || cell.starts_vmerge
            || cell.merge_with_below
            || cell.clip_content
            || cell.rotation.is_some()
        {
            return None;
        }
        let mut used = cell.margin_top + cell.border_band_top;
        let mut count = 0;
        let mut split_lines = None;
        for block in &cell.blocks {
            let CellBlock::Paragraph(paragraph) = block else {
                return None;
            };
            if !paragraph.anchored.is_empty() || paragraph.keep_next || paragraph.page_break_before
            {
                return None;
            }
            if used + paragraph.total_height() > space {
                if !paragraph.keep_lines && paragraph.lines.len() >= 4 {
                    let mut line_height =
                        used + paragraph.space_before + paragraph.content_offset_top;
                    let mut lines = 0;
                    for line in &paragraph.lines {
                        if line_height + line.height > space {
                            break;
                        }
                        line_height += line.height;
                        lines += 1;
                    }
                    let minimum = if paragraph.widow_control { 2 } else { 1 };
                    if lines >= minimum && paragraph.lines.len() - lines >= minimum {
                        used = line_height;
                        split_lines = Some(lines);
                    }
                }
                break;
            }
            used += paragraph.total_height();
            count += 1;
        }
        let has_more = count < cell.blocks.len();
        placed_any |= count > 0 || split_lines.is_some();
        remains_any |= has_more;
        if !has_more {
            used += cell.margin_bottom;
        }
        first_height = first_height.max(used);
        let first_cell = &mut first.cells[cell_index];
        let rest_cell = &mut rest.cells[cell_index];
        first_cell
            .blocks
            .truncate(count + usize::from(split_lines.is_some()));
        rest_cell.blocks.drain(..count);
        if let Some(lines) = split_lines {
            let CellBlock::Paragraph(first_paragraph) = &mut first_cell.blocks[count] else {
                unreachable!("checked paragraph blocks above")
            };
            first_paragraph.lines.truncate(lines);
            if let Some(borders) = &mut first_paragraph.borders {
                borders.bottom = None;
            }
            first_paragraph.space_after = 0.0;
            let CellBlock::Paragraph(rest_paragraph) = &mut rest_cell.blocks[0] else {
                unreachable!("checked paragraph blocks above")
            };
            rest_paragraph.lines.drain(..lines);
            if let Some(borders) = &mut rest_paragraph.borders {
                borders.top = None;
            }
            rest_paragraph.space_before = 0.0;
            rest_paragraph.content_offset_top = 0.0;
        }
        first_cell.margin_bottom = if has_more { 0.0 } else { cell.margin_bottom };
        first_cell.border_band_bottom = 0.0;
        rest_cell.margin_top = 0.0;
        rest_cell.border_band_top = 0.0;
        if !has_more {
            rest_cell.margin_bottom = 0.0;
        }
        let remaining_content = rest_cell
            .blocks
            .iter()
            .map(CellBlock::total_height)
            .sum::<f64>();
        rest_height = rest_height
            .max(remaining_content + rest_cell.margin_bottom + rest_cell.border_band_bottom);
        if let Some(lines) = split_lines {
            let CellBlock::Paragraph(original) = &cell.blocks[count] else {
                return None;
            };
            if let Some(CellBlockSemantics::Paragraph(companion)) = first_semantics
                .as_mut()
                .and_then(|row| row.cells.get_mut(cell_index))
                .and_then(|cell| cell.blocks.get_mut(count))
            {
                companion.paint = Arc::new(
                    companion
                        .paint
                        .for_line_range(&original.lines, 0..lines)
                        .ok()?,
                );
            }
            if let Some(CellBlockSemantics::Paragraph(companion)) = rest_semantics
                .as_mut()
                .and_then(|row| row.cells.get_mut(cell_index))
                .and_then(|cell| cell.blocks.get_mut(count))
            {
                companion.paint = Arc::new(
                    companion
                        .paint
                        .for_line_range(&original.lines, lines..original.lines.len())
                        .ok()?,
                );
            }
        }
        if let Some(row_semantics) = &mut first_semantics {
            row_semantics.cells[cell_index]
                .blocks
                .truncate(count + usize::from(split_lines.is_some()));
        }
        if let Some(row_semantics) = &mut rest_semantics {
            row_semantics.cells[cell_index].blocks.drain(..count);
        }
    }
    if !placed_any || !remains_any || first_height > space {
        return None;
    }
    first.height = first_height;
    rest.height = rest_height.max(row.height - first_height);
    rest.min_height = 0.0;
    for cell in &mut first.cells {
        cell.height = first.height;
        cell.merged_height = first.height;
    }
    for cell in &mut rest.cells {
        cell.height = rest.height;
        cell.merged_height = rest.height;
    }
    Some((first, rest, first_semantics, rest_semantics))
}

fn paint_flowed_table_row(
    pager: &mut Pager<'_>,
    table: &TableView<'_>,
    row: &TableRow,
    semantics: Option<&RowSemantics>,
    body_index: Option<usize>,
    draw_top_border: bool,
    draw_bottom_border: bool,
    repeat_scope: Option<u64>,
) -> bool {
    let table_x = pager.geometry.margin_left + table.table_indent;
    let row_y = pager.geometry.margin_top + pager.cursor_y;
    if let Some(body_index) = body_index {
        pager.record_body_fragment(body_index, table_x, row_y, table.table_width, row.height);
    }
    let mut painted = render_table_row(
        row,
        semantics,
        &table.col_widths,
        table_x,
        row_y,
        &pager.geometry,
        &pager.furniture_geometry,
        pager.page_number,
        table.borders.as_ref(),
        table.bidi_visual,
        pager.media,
        draw_top_border,
        draw_bottom_border,
    );
    let scoped_forms = repeat_scope.is_some_and(|scope| {
        painted
            .as_mut()
            .is_ok_and(|layers| layers.scope_repeated_forms(scope))
    });
    pager.accept_layers(painted);
    pager.record_table_row_comment_anchors(
        row,
        &table.col_widths,
        table_x,
        row_y,
        table.bidi_visual,
    );
    pager.cursor_y += row.height;
    pager.previous_space_after = 0.0;
    pager.mark_content();
    scoped_forms
}

fn repeat_table_headers(
    pager: &mut Pager<'_>,
    table: &TableView<'_>,
    before_row: usize,
    body_index: Option<usize>,
) {
    // One replay can paint several heading rows of the same control.
    let form_scope = pager.next_repetition_scope;
    for &header_index in &table.header_row_indices {
        if header_index < before_row {
            let row = &table.rows[header_index];
            let semantics = table
                .semantics
                .and_then(|semantics| semantics.rows.get(header_index));
            let scoped = semantics
                .map(|semantics| semantics.with_repetition_scope(pager.next_repetition_scope))
                .transpose();
            let scoped = match scoped {
                Ok(value) => value.flatten(),
                Err(error) => {
                    pager
                        .pending_furniture_failure
                        .get_or_insert(error.to_string());
                    return;
                }
            };
            let scoped_forms = paint_flowed_table_row(
                pager,
                table,
                row,
                scoped.as_ref().or(semantics),
                body_index,
                true,
                true,
                Some(form_scope),
            );
            if scoped.is_some() || scoped_forms {
                let Some(next) = pager.next_repetition_scope.checked_add(1) else {
                    pager
                        .pending_furniture_failure
                        .get_or_insert("repeated field paint scope overflow".into());
                    return;
                };
                pager.next_repetition_scope = next;
            }
        }
    }
}

/// One body line the page has placed, waiting to be numbered in the margin.
#[derive(Debug, Clone, Copy)]
struct NumberedLine {
    /// Baseline, measured from the top of the content area.
    baseline: f64,
    /// Left edge of the column track the line sits in.
    track_x: f64,
}

/// Point size the margin line numbers are drawn at.
///
/// Word takes this from the document default. A fixed size keeps the numbers
/// deterministic, which a rendering baseline needs.
const LINE_NUMBER_FONT_SIZE: f64 = 9.0;

/// Helper struct to track page state during pagination.
pub(crate) struct Pager<'a> {
    next_repetition_scope: u64,
    element_policies: PaintPolicies,
    behind_policies: PaintPolicies,
    front_elements: Vec<PositionedElement>,
    front_policies: PaintPolicies,
    page_policies: Vec<PaintPolicies>,
    page_boundaries: Vec<PagePaintBoundary>,
    line_number_style: Option<WordLineNumberStyle>,
    written_tb_rl_band: bool,
    pages: Vec<PageFrame>,
    elements: Vec<PositionedElement>,
    /// Anchored drawings marked behindDoc. Held apart from the normal element
    /// list so they can be emitted before everything else on the page, which
    /// is what puts them underneath the text.
    behind_elements: Vec<PositionedElement>,
    cursor_y: f64,
    page_number: usize,
    header_page_number: usize,
    content_height: f64,
    /// Geometry of the body band, narrowed to the active column track.
    geometry: PageGeometry,
    /// The section as authored, before a page mirrors it or a track narrows it.
    section_geometry: PageGeometry,
    /// The page being built, mirrored for its displayed number, at full text
    /// measure. Its top and bottom margins are moved clear of the header and
    /// footer the page draws, so the body band and whatever is placed
    /// against the text margins start from these.
    page_geometry: PageGeometry,
    /// The same page with the section's own margins. Headers, footers and
    /// page borders are drawn against this.
    furniture_geometry: PageGeometry,
    prepared_header: Option<PreparedFurniture>,
    prepared_footer: Option<PreparedFurniture>,
    pending_furniture_failure: Option<String>,
    furniture_failure: Option<FurnitureFailure>,
    /// Column tracks of the page being built, left to right. Empty for a
    /// single-column section, which never leaves the untouched path.
    tracks: Vec<ColumnTrack>,
    /// Which track the body is filling.
    track_index: usize,
    /// Body lines placed on this page, in placement order, for line numbering.
    numbered_lines: Vec<NumberedLine>,
    /// The number the next body line of this section receives.
    next_line_number: u64,
    continuous_sections: Option<&'a [SharedSection]>,
    active_member: usize,
    pending_continuous_footnote_break: bool,
    page_member: Option<usize>,
    member_first_pages: HashMap<usize, usize>,
    header_footer: Option<&'a HeaderFooterContent>,
    header_footer_semantics: Option<&'a HeaderFooterSemantics>,
    has_content_flag: bool,
    outlines: Vec<OutlineEntry>,
    /// Whether the current page is the first page of the section.
    is_first_page: bool,
    /// Whether this section uses different first page header/footer.
    title_pg: bool,
    footnotes_beneath_text: bool,
    media: &'a HashMap<MediaId, ImageData>,
    /// Every note the document defines, laid out once before pagination.
    notes: &'a NoteRegistry,
    /// Notes first referenced by a line placed on the page being built, in
    /// reference order. Line counts are decided when the page is finished,
    /// since that is when the leftover height is known.
    page_note_ids: Vec<NoteRef>,
    /// Note content that did not fit on the previous page, as (id, next line).
    /// Placed before this page's own notes, and drawn without a marker.
    pending_notes: Vec<(NoteRef, usize)>,
    /// Rectangles of the wrapping drawings already placed on this page, with
    /// the wrap mode and text distances each one asks for.
    page_wraps: Vec<PlacedWrap>,
    /// Floating tables already placed on this page, in body order, each with
    /// whether `w:tblOverlap` lets another float overlap it.
    ///
    /// Separate from `page_wraps` because `w:tblOverlap` is a rule between
    /// floating tables. A drawing is not a float in that sense, and folding the
    /// flag into `PlacedWrap` would make every drawing a party to the rule.
    page_floats: Vec<(PlacedWrap, bool)>,
    /// Where the body's last mark sits, ignoring trailing paragraph spacing.
    ///
    /// `cursor_y` includes the space after the final paragraph, and that space
    /// collapses at a page break. Measuring the note area from `cursor_y`
    /// would let it eat into the height that was reserved, which is enough to
    /// push a note off the page its own reference sits on.
    ink_bottom: f64,
    page_flow_spaces: Vec<PageFlowSpace>,
    /// Space after of the paragraph that ends the flow above the cursor, which
    /// `cursor_y` already includes. Zero after a table row, because Word
    /// collapses spacing only between two paragraphs of the same flow.
    previous_space_after: f64,
    /// Where the previous pass placed each paragraph-relative wrapping drawing.
    /// Empty on the first pass, which is what makes that pass identical to a
    /// single-pass run.
    resolved_in: &'a ResolvedWraps,
    /// Where this pass is placing them, for the pass that follows.
    resolved_out: ResolvedWraps,
    body_fragments: Vec<(usize, WordBodyLayoutFragment)>,
    comment_anchors: Vec<PlacedCommentAnchor>,
    checkpoints: Vec<PaginationCheckpoint>,
    stop_at: Option<PaginationCheckpoint>,
    stopped_at: Option<PaginationCheckpoint>,
    max_pages: Option<usize>,
    reached_max_pages: bool,
    /// The next block may share the page transition made by a run-level page
    /// break at the end of the preceding paragraph.
    trailing_run_page_break_before: Option<usize>,
    /// Whether `space_before` should be suppressed at the top of the current
    /// page or column track. Word preserves explicit `space_before` on Page 1
    /// and after explicit page/section breaks, and suppresses it only after
    /// soft overflow onto a continuation page or column.
    suppress_space_before_at_top: bool,
}

/// Output of one lazily fed section-group pagination pass.
pub(crate) struct LazySectionGroupResult {
    pub paint: PagePaintRecords,
    pub furniture_failure: Option<FurnitureFailure>,
    pub pages: Vec<PageFrame>,
    pub outlines: Vec<OutlineEntry>,
    pub body_fragments: Vec<(usize, WordBodyLayoutFragment)>,
    pub comment_anchors: Vec<PlacedCommentAnchor>,
    pub reached_max_pages: bool,
}

static EMPTY_RESOLVED_WRAPS: std::sync::OnceLock<ResolvedWraps> = std::sync::OnceLock::new();

impl<'a> Pager<'a> {
    pub(crate) fn new_for_lazy_group(
        sections: &'a [SharedSection],
        media: &'a HashMap<MediaId, ImageData>,
        notes: &'a NoteRegistry,
        fm: &FontManager,
        first_page_number: usize,
        first_header_page_number: usize,
        max_pages: usize,
    ) -> Self {
        let section = &sections[0];
        let resolved_in = EMPTY_RESOLVED_WRAPS.get_or_init(ResolvedWraps::new);
        let mut pager = Self::new(
            section.geometry.clone(),
            section.header_footer.as_ref(),
            section.header_footer_semantics.as_ref(),
            section.title_pg,
            section.footnotes_beneath_text,
            section.written_tb_rl_band,
            section.line_number_style,
            media,
            notes,
            fm,
            resolved_in,
            first_page_number,
            first_header_page_number,
            true,
            None,
            Some(max_pages),
        );
        if sections.len() > 1 {
            pager.continuous_sections = Some(sections);
        }
        pager
    }

    pub(crate) fn reached_max_pages(&self) -> bool {
        self.reached_max_pages
    }

    pub(crate) fn content_height(&self) -> f64 {
        self.content_height
    }

    pub(crate) fn do_not_use_html_paragraph_auto_spacing(&self) -> bool {
        self.geometry.do_not_use_html_paragraph_auto_spacing
    }

    pub(crate) fn finish_lazy(mut self, fm: &FontManager) -> LazySectionGroupResult {
        let reached_during_body = self.reached_max_pages;
        let (pages, outlines, _, furniture_failure) = if reached_during_body {
            (
                std::mem::take(&mut self.pages),
                std::mem::take(&mut self.outlines),
                self.page_flow_spaces.last().copied(),
                self.furniture_failure.take(),
            )
        } else {
            self.flush(fm)
        };
        let truncated_in_flush = !reached_during_body && !self.pending_notes.is_empty();
        let reached_max_pages = reached_during_body || truncated_in_flush;
        LazySectionGroupResult {
            paint: PagePaintRecords {
                policies: std::mem::take(&mut self.page_policies),
                boundaries: std::mem::take(&mut self.page_boundaries),
            },
            furniture_failure,
            pages,
            outlines,
            body_fragments: std::mem::take(&mut self.body_fragments),
            comment_anchors: std::mem::take(&mut self.comment_anchors),
            reached_max_pages,
        }
    }

    pub(crate) fn step_block<B: LayoutBlockLike>(
        &mut self,
        blocks: &[B],
        block_idx: usize,
        member: usize,
        fm: &FontManager,
    ) -> Option<usize> {
        let block = &blocks[block_idx];
        if !block.paint_owner_valid() {
            self.pending_furniture_failure
                .get_or_insert_with(|| "Word paragraph lacks its source paint companion".into());
            return None;
        }
        if let Some(sections) = self.continuous_sections {
            let previous_member = self.active_member;
            self.active_member = member;
            if self.active_member != previous_member
                && !self.page_note_ids.is_empty()
                && !sections[self.active_member].modern_footnote_layout
            {
                if sections[self.active_member].footnote_layout_like_word8 {
                    self.pending_continuous_footnote_break = true;
                } else {
                    self.finish_page_outright(fm);
                    if self.reached_max_pages {
                        return None;
                    }
                }
            }
        }
        if self.pending_continuous_footnote_break {
            let references = block
                .paragraph()
                .map(|paragraph| {
                    paragraph
                        .lines
                        .iter()
                        .flat_map(page_foot_notes_in_line)
                        .collect::<Vec<_>>()
                })
                .or_else(|| block.table().map(|table| table_note_references(&table)))
                .unwrap_or_default();
            if references.iter().any(|reference| {
                reference.stream == NoteStream::Footnote
                    && self
                        .notes
                        .get(*reference, self.geometry.content_width())
                        .is_some()
            }) {
                self.finish_page_outright(fm);
                if self.reached_max_pages {
                    return None;
                }
            }
        }
        let follows_trailing_run_page_break =
            self.consume_trailing_run_page_break_before(block_idx);
        // Check for page break before
        if block.page_break_before() && self.has_content() && !follows_trailing_run_page_break {
            self.finish_page_before(block_idx, fm);
            self.suppress_space_before_at_top = false;
            if self.stopped_at.is_some() || self.reached_max_pages {
                return None;
            }
        }

        self.select_empty_page_member(fm);
        if let Some(para) = block.paragraph() {
            if let Some(frame_pr) = para.frame.as_deref() {
                let mut end_idx = block_idx + 1;
                while end_idx < blocks.len() {
                    if blocks[end_idx].page_break_before() {
                        break;
                    }
                    if blocks[end_idx]
                        .paragraph()
                        .is_some_and(|next| next.frame.as_deref() == Some(frame_pr))
                    {
                        end_idx += 1;
                    } else {
                        break;
                    }
                }
                self.place_body_frame(frame_pr, &blocks[block_idx..end_idx], block_idx);
                return Some(end_idx);
            }
            // Record heading outline entry before rendering
            if let (Some(level), Some(title)) = (para.heading_level, &para.heading_text) {
                self.outlines.push(OutlineEntry {
                    title: title.clone(),
                    level,
                    page_index: self.page_number - 1,
                    y_position: self.geometry.margin_top + self.cursor_y,
                });
            }
            paginate_paragraph(para, block.body_index(), block_idx, blocks, self, fm);
            if self.stopped_at.is_some() || self.reached_max_pages {
                return None;
            }
        } else if let Some(table) = block.table() {
            let body_index = block.body_index();

            // A floating table is positioned rather than flowed, so it never
            // reaches the row loop below and never advances the cursor.
            if let Some(floating) = table.floating.as_deref() {
                let para_top = self.cursor_y;
                self.place_floating_table(&table, floating, body_index, block_idx, para_top, fm);
                if self.reached_max_pages {
                    return None;
                }
                return Some(block_idx + 1);
            }

            for (row_idx, row) in table.rows.iter().enumerate() {
                // Read per row, because finishing a page may have moved the
                // body into the next column track.
                let row_semantics = table
                    .semantics
                    .and_then(|semantics| semantics.rows.get(row_idx));
                let mut pending = row.clone();
                let mut pending_semantics = row_semantics.cloned();
                let mut moved_whole = false;
                let mut first_fragment = true;
                loop {
                    let space = self.available_height() - self.cursor_y;
                    // Word splits a row with a minimum height only when the
                    // part that stays on this page reaches that minimum, and
                    // otherwise moves the row whole.
                    let split = split_simple_table_row(&pending, pending_semantics.as_ref(), space)
                        .filter(|(fragment, ..)| {
                            fragment.height >= pending.min_height || !self.has_content()
                        });
                    if let Some((fragment, rest, fragment_semantics, rest_semantics)) = split {
                        paint_flowed_table_row(
                            self,
                            &table,
                            &fragment,
                            fragment_semantics.as_ref(),
                            body_index,
                            first_fragment,
                            false,
                            None,
                        );
                        pending = rest;
                        pending_semantics = rest_semantics;
                        first_fragment = false;
                        moved_whole = false;
                        self.finish_page(fm);
                        if self.reached_max_pages {
                            return None;
                        }
                        repeat_table_headers(self, &table, row_idx, body_index);
                        continue;
                    }
                    if pending.height > space && self.has_content() && !moved_whole {
                        moved_whole = true;
                        self.finish_page(fm);
                        if self.reached_max_pages {
                            return None;
                        }
                        repeat_table_headers(self, &table, row_idx, body_index);
                        continue;
                    }
                    paint_flowed_table_row(
                        self,
                        &table,
                        &pending,
                        pending_semantics.as_ref(),
                        body_index,
                        first_fragment,
                        true,
                        None,
                    );
                    break;
                }
            }
        }
        Some(block_idx + 1)
    }

    fn new(
        geometry: PageGeometry,
        header_footer: Option<&'a HeaderFooterContent>,
        header_footer_semantics: Option<&'a HeaderFooterSemantics>,
        title_pg: bool,
        footnotes_beneath_text: bool,
        written_tb_rl_band: bool,
        line_number_style: Option<WordLineNumberStyle>,
        media: &'a HashMap<MediaId, ImageData>,
        notes: &'a NoteRegistry,
        fm: &FontManager,
        resolved_in: &'a ResolvedWraps,
        first_page_number: usize,
        first_header_page_number: usize,
        is_first_page: bool,
        stop_at: Option<PaginationCheckpoint>,
        max_pages: Option<usize>,
    ) -> Self {
        let next_line_number = geometry.line_numbers.as_ref().map_or(1, |numbering| {
            u64::from(numbering.start) + u64::from(line_number_style.is_some())
        });
        let mut pager = Pager {
            line_number_style,
            written_tb_rl_band,
            pages: Vec::new(),
            elements: Vec::new(),
            behind_elements: Vec::new(),
            front_elements: Vec::new(),
            next_repetition_scope: 1,
            element_policies: PaintPolicies::default(),
            behind_policies: PaintPolicies::default(),
            front_policies: PaintPolicies::default(),
            page_policies: Vec::new(),
            page_boundaries: Vec::new(),
            cursor_y: 0.0,
            page_number: first_page_number,
            header_page_number: first_header_page_number,
            content_height: geometry.content_height(),
            section_geometry: geometry.clone(),
            page_geometry: geometry.clone(),
            furniture_geometry: geometry.clone(),
            prepared_header: None,
            prepared_footer: None,
            pending_furniture_failure: None,
            furniture_failure: None,
            tracks: Vec::new(),
            track_index: 0,
            numbered_lines: Vec::new(),
            next_line_number,
            geometry,
            header_footer,
            header_footer_semantics,
            continuous_sections: None,
            active_member: 0,
            pending_continuous_footnote_break: false,
            page_member: None,
            member_first_pages: HashMap::new(),
            has_content_flag: false,
            outlines: Vec::new(),
            is_first_page,
            title_pg,
            footnotes_beneath_text,
            media,
            notes,
            page_note_ids: Vec::new(),
            pending_notes: Vec::new(),
            page_wraps: Vec::new(),
            page_floats: Vec::new(),
            ink_bottom: 0.0,
            page_flow_spaces: Vec::new(),
            previous_space_after: 0.0,
            resolved_in,
            resolved_out: ResolvedWraps::new(),
            body_fragments: Vec::new(),
            comment_anchors: Vec::new(),
            checkpoints: Vec::new(),
            stop_at,
            stopped_at: None,
            max_pages,
            reached_max_pages: false,
            trailing_run_page_break_before: None,
            suppress_space_before_at_top: false,
        };
        pager.begin_page(fm);
        pager
    }

    /// Resolve the geometry of the page now being built.
    ///
    /// A section that neither mirrors its margins nor declares column tracks,
    /// and whose header and footer stay within its margins, gets its own
    /// geometry back unchanged, which is the path most documents take.
    fn begin_page(&mut self, fm: &FontManager) {
        self.next_repetition_scope = 1;
        self.track_index = 0;
        let mut page = self.section_geometry.without_columns();
        if self.section_geometry.mirror_margins && self.header_page_number.is_multiple_of(2) {
            std::mem::swap(&mut page.margin_left, &mut page.margin_right);
        }
        // A negative top or bottom margin is laid out at its absolute value.
        page.margin_top = page.margin_top.abs();
        page.margin_bottom = page.margin_bottom.abs();
        self.furniture_geometry = page.clone();
        self.prepared_header = None;
        self.prepared_footer = None;
        self.pending_furniture_failure = None;
        if let Some(hf) = self.header_footer {
            let variant = self.story_variant(hf);
            for footer in [false, true] {
                let blocks = if footer {
                    hf.footer(variant)
                } else {
                    hf.header(variant)
                };
                let facts = self.header_footer_semantics.map(|facts| {
                    if footer {
                        facts.footer(variant)
                    } else {
                        facts.header(variant)
                    }
                });
                let story = if footer {
                    FurnitureStory::Footer {
                        skip_exact_own_wrap: self
                            .header_footer_semantics
                            .is_some_and(|facts| facts.skip_exact_footer_own_wrap),
                    }
                } else {
                    FurnitureStory::Header
                };
                match prepare_furniture(blocks, facts, &self.furniture_geometry, story, fm) {
                    Ok(prepared) => {
                        self.page_wraps
                            .extend_from_slice(&prepared.body_frame_wraps);
                        if footer {
                            self.prepared_footer = Some(prepared);
                        } else {
                            self.prepared_header = Some(prepared);
                        }
                    }
                    Err(reason) => {
                        self.pending_furniture_failure = Some(format!(
                            "{}: {reason}",
                            if footer { "footer" } else { "header" }
                        ));
                    }
                }
            }
        }
        self.clear_header_and_footer(&mut page);
        self.content_height = page.content_height();
        let shift = page.margin_left - self.section_geometry.margin_left;
        self.tracks = self
            .section_geometry
            .columns
            .iter()
            .map(|track| ColumnTrack {
                x: track.x + shift,
                width: track.width,
            })
            .collect();
        self.page_geometry = page;
        if let Some(numbering) = self.section_geometry.line_numbers.as_ref()
            && numbering.restart == ST_LineNumberRestart::NewPage
        {
            self.next_line_number =
                u64::from(numbering.start) + u64::from(self.line_number_style.is_some());
        }
        self.apply_active_track();
    }

    /// Move the body band of `page` clear of its header and footer.
    ///
    /// Word starts the body below a header that reaches past the top margin,
    /// and ends it above a footer that reaches past the bottom margin. Only
    /// the stories' flow counts, so an anchored drawing pushes nothing. A
    /// negative `w:top` or `w:bottom` asks for that margin exactly, and the
    /// header or footer may then overlap the body.
    fn clear_header_and_footer(&self, page: &mut PageGeometry) {
        if self.written_tb_rl_band {
            return;
        }
        if self.section_geometry.margin_top >= 0.0
            && let Some(prepared) = &self.prepared_header
            && prepared.height > 0.0
        {
            page.margin_top = page.margin_top.max(prepared.origin + prepared.height);
        }
        if self.section_geometry.margin_bottom >= 0.0
            && let Some(prepared) = &self.prepared_footer
            && prepared.height > 0.0
        {
            page.margin_bottom = page.margin_bottom.max(page.page_height - prepared.origin);
        }
    }

    /// Narrow the body geometry to the active column track.
    fn apply_active_track(&mut self) {
        let Some(track) = self.tracks.get(self.track_index).copied() else {
            self.geometry = self.page_geometry.clone();
            self.transpose_body_band();
            return;
        };
        self.geometry = PageGeometry {
            margin_left: track.x,
            margin_right: self.page_geometry.page_width - track.x - track.width,
            columns: vec![track],
            ..self.page_geometry.clone()
        };
        self.transpose_body_band();
    }

    /// Swap the body band about its own centre for a vertical section.
    ///
    /// The band is the box the flow fills, so transposing it here is what
    /// makes the paginator break lines down the page. Painting rotates the
    /// result back about the same centre. A horizontal section returns before
    /// touching anything.
    fn transpose_body_band(&mut self) {
        if self.geometry.body_rotation.is_none() {
            return;
        }
        let (x, y, width, height) = crate::table::transposed_box(
            self.geometry.margin_left,
            self.geometry.margin_top,
            self.geometry.text_measure(),
            self.geometry.content_height(),
        );
        self.geometry.margin_left = x;
        self.geometry.margin_right = self.geometry.page_width - x - width;
        self.geometry.margin_top = y;
        self.geometry.margin_bottom = self.geometry.page_height - y - height;
        // The transposed band is one track. A column track of the untransposed
        // band no longer describes it.
        self.geometry.columns = Vec::new();
        self.content_height = height;
    }

    /// Move the body into the next column track of this page.
    ///
    /// False when the section has no tracks, or the last one just filled, and
    /// then the caller finishes the page instead.
    fn advance_column_track(&mut self) -> bool {
        if self.track_index + 1 >= self.tracks.len() {
            return false;
        }
        self.track_index += 1;
        self.apply_active_track();
        self.cursor_y = 0.0;
        self.has_content_flag = false;
        self.suppress_space_before_at_top = true;
        true
    }

    /// End the page outright, whichever column track the body is filling.
    ///
    /// An explicit page break leaves the remaining columns empty, which is
    /// what Word does. A column break is a different element and F-269 does
    /// not model it.
    fn finish_page_outright(&mut self, fm: &FontManager) {
        self.track_index = self.tracks.len().saturating_sub(1);
        self.finish_page(fm);
    }

    pub(crate) fn has_content(&self) -> bool {
        self.has_content_flag
    }

    /// The space a paragraph adds above itself at the cursor.
    ///
    /// At the top of a page or column track, Word preserves explicit
    /// `space_before` on Page 1 and after explicit page/section breaks, while
    /// suppressing it on soft-wrapped continuation pages (and always
    /// suppressing HTML `beforeAutospacing` at the top of a page). Otherwise
    /// Word keeps the larger of the previous paragraph's space after and this
    /// space before, unless the document asks for the two to be summed.
    fn space_before(&self, before: f64, before_autospacing: bool) -> f64 {
        if self.cursor_y == 0.0 && !self.has_content_flag {
            if self.suppress_space_before_at_top
                || (before_autospacing && !self.geometry.do_not_use_html_paragraph_auto_spacing)
            {
                0.0
            } else {
                before
            }
        } else if self.geometry.do_not_use_html_paragraph_auto_spacing {
            before
        } else {
            (before - self.previous_space_after).max(0.0)
        }
    }

    fn consume_trailing_run_page_break_before(&mut self, block_index: usize) -> bool {
        let matches = self.trailing_run_page_break_before == Some(block_index);
        self.trailing_run_page_break_before = None;
        matches
    }

    /// Height the note area needs for a given set of notes, in full.
    ///
    /// Zero when there are none, so a page without notes keeps every point of
    /// its content height.
    /// One ordered plan owns both reference admission and committed splitting.
    /// Short fresh notes retain whole-note movement. Intrinsically long notes
    /// can start with a nonempty fragment beside their actual reference.
    fn note_fragments(
        &self,
        carried: &[(NoteRef, usize)],
        fresh: &[NoteRef],
        body_height: f64,
    ) -> NoteFragmentPlan {
        let mut plan = NoteFragmentPlan::default();
        if carried.is_empty() && fresh.is_empty() {
            return plan;
        }
        let record = if carried.is_empty() {
            NoteType::Separator
        } else {
            NoteType::ContinuationSeparator
        };
        let width = self.geometry.content_width();
        let separator = self
            .notes
            .get_special(NoteStream::Footnote, record, width)
            .map_or(0.0, |(note, _)| note.height());
        let notice = self
            .notes
            .get_special(NoteStream::Footnote, NoteType::ContinuationNotice, width)
            .map_or(0.0, |(note, _)| note.height());
        let overhead = NOTE_SEPARATOR_OFFSET + separator;
        let fresh_capacity = (self.content_height - overhead).max(0.0);
        let mut capacity = (fresh_capacity - body_height).max(0.0);
        let queue = carried
            .iter()
            .map(|(id, first)| (*id, *first, true))
            .chain(fresh.iter().map(|id| (*id, 0, false)))
            .collect::<Vec<_>>();
        let remaining = queue
            .iter()
            .filter_map(|(id, first, _)| {
                self.notes
                    .get(*id, width)
                    .map(|note| note.height_from(*first))
            })
            .sum::<f64>();
        let will_continue = remaining > capacity + 0.01;
        if will_continue {
            capacity = (capacity - notice).max(0.0);
        }
        let mut used = 0.0;
        for (id, first, continued) in queue {
            let Some(note) = self.notes.get(id, width) else {
                continue;
            };
            let mut count = 0;
            let short = !continued && note.height() <= fresh_capacity + 0.01;
            if plan.carried.is_empty() && (!short || used + note.height() <= capacity + 0.01) {
                for line in note.lines.iter().skip(first) {
                    if used + line.height > capacity + 0.01 {
                        // The usable area includes any continuation notice.
                        // A line taller than that area overflows once on a
                        // note-only page, never spins or drops the source line.
                        if body_height == 0.0
                            && count == 0
                            && used == 0.0
                            && line.height > capacity + 0.01
                        {
                            used += line.height;
                            count = 1;
                        }
                        break;
                    }
                    used += line.height;
                    count += 1;
                }
            }
            if count > 0 {
                plan.placed.push((id, first, count, continued));
            }
            if !continued && count == 0 && !note.lines.is_empty() {
                plan.accepts_fresh = false;
            }
            if first + count < note.lines.len() {
                plan.carried.push((id, first + count));
            }
        }
        if !plan.placed.is_empty() {
            plan.height = overhead + used + if plan.carried.is_empty() { 0.0 } else { notice };
        }
        plan
    }

    fn reserve_for(&self, carried: &[(NoteRef, usize)], fresh: &[NoteRef]) -> f64 {
        self.note_fragments(carried, fresh, self.ink_bottom).height
    }

    /// The note area currently committed for the page being built.
    fn reserved_height(&self) -> f64 {
        self.reserve_for(&self.pending_notes, &self.page_note_ids)
    }

    /// Content height still usable by body text on this page.
    fn available_height(&self) -> f64 {
        (self.content_height - self.reserved_height()).max(0.0)
    }

    /// What the note area would cost if `lines` were placed on this page,
    /// without committing to placing them.
    ///
    /// A paragraph is measured before anyone knows which page it lands on, so
    /// its notes must be priced without being claimed. Claiming first and
    /// moving the paragraph afterwards leaves the note stranded on the page
    /// before its own reference.
    fn available_height_for(&self, lines: &[LayoutLine]) -> f64 {
        let mut fresh = self.page_note_ids.clone();
        for line in lines {
            for id in page_foot_notes_in_line(line) {
                if self.notes.get(id, self.geometry.content_width()).is_some()
                    && !fresh.contains(&id)
                    && !self.pending_notes.iter().any(|(pending, _)| *pending == id)
                {
                    fresh.push(id);
                }
            }
        }
        let body_height = self.cursor_y + lines.iter().map(|line| line.height).sum::<f64>();
        let plan = self.note_fragments(&self.pending_notes, &fresh, body_height);
        if plan.accepts_fresh {
            (self.content_height - plan.height).max(0.0)
        } else {
            0.0
        }
    }

    /// Record the footnotes referenced by lines about to be placed.
    ///
    /// Endnotes are ignored here. They are emitted at the document end, so
    /// they cost the page carrying their reference nothing.
    fn claim_notes(&mut self, lines: &[LayoutLine]) {
        for id in lines.iter().flat_map(page_foot_notes_in_line) {
            {
                if self.notes.get(id, self.geometry.content_width()).is_some()
                    && !self.page_note_ids.contains(&id)
                    && !self.pending_notes.iter().any(|(pending, _)| *pending == id)
                {
                    self.page_note_ids.push(id);
                }
            }
        }
    }

    /// How many of `lines` fit, once the note area their references demand is
    /// taken out of the page.
    ///
    /// A line is admitted only if the whole note area still fits after it, so
    /// a note is not split merely because body text was greedy. The one
    /// exception is a page that has placed nothing yet: there the line goes
    /// down regardless and the note splits, because a page that admits neither
    /// body nor note makes no progress and pagination would not terminate.
    fn count_lines_that_fit_with_notes(
        &self,
        lines: &[LayoutLine],
        start_y: f64,
        multiple_line_spacing: bool,
    ) -> usize {
        let mut fresh = self.page_note_ids.clone();
        let mut used = 0.0;

        for (index, line) in lines.iter().enumerate() {
            for id in page_foot_notes_in_line(line) {
                if self.notes.get(id, self.geometry.content_width()).is_some()
                    && !fresh.contains(&id)
                    && !self.pending_notes.iter().any(|(pending, _)| *pending == id)
                {
                    fresh.push(id);
                }
            }

            let fit_line_height = line_page_fit_height(line, multiple_line_spacing);
            let body_height = start_y + used + fit_line_height;
            let plan = self.note_fragments(&self.pending_notes, &fresh, body_height);
            if !plan.accepts_fresh || body_height > self.content_height - plan.height + 0.01 {
                let page_is_empty = !self.has_content() && used == 0.0 && index == 0;
                if !page_is_empty {
                    return index;
                }
            }
            used += line.height;
        }

        lines.len()
    }

    fn select_empty_page_member(&mut self, fm: &FontManager) {
        if self.page_member.is_some() {
            return;
        }
        let Some(sections) = self.continuous_sections else {
            return;
        };
        let member = &sections[self.active_member];
        let first = self
            .member_first_pages
            .get(&self.active_member)
            .copied()
            .unwrap_or(self.page_number);
        if let Some(start) = member.page_number_start {
            self.header_page_number = start.saturating_add(self.page_number - first);
        }
        self.header_footer = member.header_footer.as_ref();
        self.header_footer_semantics = member.header_footer_semantics.as_ref();
        self.title_pg = member.title_pg;
        self.is_first_page = self.page_number == first;
        self.footnotes_beneath_text = member.footnotes_beneath_text;
        self.section_geometry = member.geometry.clone();
        self.line_number_style = member.line_number_style;
        self.written_tb_rl_band = member.written_tb_rl_band;
        let track = self.track_index;
        self.begin_page(fm);
        self.track_index = track.min(self.tracks.len().saturating_sub(1));
        self.apply_active_track();
    }

    fn mark_content(&mut self) {
        if self.continuous_sections.is_some() {
            self.member_first_pages
                .entry(self.active_member)
                .or_insert(self.page_number);
            if self.page_member.is_none() {
                self.page_member = Some(self.active_member);
            }
        }
        self.has_content_flag = true;
    }

    fn record_comment_anchors(
        &mut self,
        para: &ParagraphBlock,
        line_range: std::ops::Range<usize>,
        origin_x: f64,
        origin_y: f64,
    ) {
        if para.comment_anchors.is_empty() {
            return;
        }
        let page_index = self.page_number.saturating_sub(1);
        for anchor in &para.comment_anchors {
            if !para.lines.is_empty() && !line_range.contains(&anchor.line_index) {
                continue;
            }
            let mut line_y = origin_y;
            let mut line_h = 12.0;
            if let Some(lines) = para.lines.get(line_range.clone()) {
                let rel = anchor.line_index.saturating_sub(line_range.start);
                for line in lines.iter().take(rel) {
                    line_y += line.height;
                }
                if let Some(line) = lines.get(rel) {
                    line_h = (line.ascent + line.descent).max(line.height).max(8.0);
                }
            }
            let x0 = origin_x + anchor.start_x;
            let x1 = origin_x + anchor.end_x.max(anchor.start_x);
            self.comment_anchors.push(PlacedCommentAnchor {
                page_index,
                id: anchor.id,
                x0,
                y0: line_y,
                x1,
                y1: line_y + line_h,
            });
        }
    }

    fn record_table_row_comment_anchors(
        &mut self,
        row: &TableRow,
        col_widths: &[f64],
        table_x: f64,
        row_y: f64,
        bidi_visual: bool,
    ) {
        let table_width: f64 = col_widths.iter().sum();
        let mut col_x = 0.0;
        let mut col_idx = 0usize;
        for cell in &row.cells {
            let span = cell.grid_span.max(1) as usize;
            let cell_width: f64 = col_idx
                .checked_add(span)
                .and_then(|end| col_widths.get(col_idx..end))
                .map_or(cell.width, |slice| slice.iter().sum());
            let cell_x = if bidi_visual {
                table_x + (table_width - col_x - cell_width)
            } else {
                table_x + col_x
            };
            col_x += cell_width;
            col_idx = col_idx.saturating_add(span);
            if cell.is_vmerge_continue {
                continue;
            }
            let mut cy = row_y + cell.border_band_top + cell.margin_top;
            let mut prev_after = 0.0f64;
            for (bidx, block) in cell.blocks.iter().enumerate() {
                match block {
                    crate::table::CellBlock::Paragraph(para) => {
                        let before = if bidx == 0 {
                            if para.spacing_context.before_autospacing {
                                0.0
                            } else {
                                para.space_before
                            }
                        } else {
                            (para.space_before - prev_after).max(0.0)
                        };
                        cy += before;
                        self.record_comment_anchors(
                            para,
                            0..para.lines.len(),
                            cell_x + cell.margin_left,
                            cy + para.content_offset_top,
                        );
                        cy += para.content_height() + para.space_after;
                        prev_after = para.space_after;
                    }
                    crate::table::CellBlock::Table(nested) => {
                        let nested_x = cell_x + cell.margin_left + nested.table_indent;
                        let mut ny = cy;
                        for nrow in &nested.rows {
                            self.record_table_row_comment_anchors(
                                nrow,
                                &nested.col_widths,
                                nested_x,
                                ny,
                                nested.bidi_visual,
                            );
                            ny += nrow.height;
                        }
                        cy = ny;
                        prev_after = 0.0;
                    }
                }
            }
        }
    }

    fn record_body_fragment(&mut self, body_index: usize, x: f64, y: f64, width: f64, height: f64) {
        if width <= 0.0 || height <= 0.0 {
            return;
        }
        // A fragment is a page-space rectangle that comment anchors and float
        // keep-out bands are resolved against outside layout. A vertical
        // section places blocks in the transposed band, so the rectangle is
        // mapped through the same rotation the painted band takes and
        // recorded as the axis-aligned box it covers on the page.
        let (x, y, width, height) = match self.body_rotation_transform() {
            Some(transform) => {
                let rect = transform.transform_rect_bbox(Rect {
                    x,
                    y,
                    width,
                    height,
                });
                (rect.x, rect.y, rect.width, rect.height)
            }
            None => (x, y, width, height),
        };
        if let Some((previous_body, previous)) = self.body_fragments.last_mut()
            && *previous_body == body_index
            && previous.physical_page == self.page_number
        {
            let right = (previous.x + previous.width).max(x + width);
            let bottom = (previous.y + previous.height).max(y + height);
            previous.x = previous.x.min(x);
            previous.y = previous.y.min(y);
            previous.width = right - previous.x;
            previous.height = bottom - previous.y;
            return;
        }
        self.body_fragments.push((
            body_index,
            WordBodyLayoutFragment {
                physical_page: self.page_number,
                displayed_page: self.header_page_number,
                x,
                y,
                width,
                height,
            },
        ));
    }

    /// Resolve the wrapping drawings a paragraph carries, without placing
    /// them. Measuring a paragraph needs to know what it must flow around
    /// before anything is committed to the page.
    fn wrap_rects_for(
        &self,
        anchored: &[AnchoredDrawing],
        para_top: f64,
        indent_left: f64,
    ) -> Vec<PlacedWrap> {
        anchored
            .iter()
            .filter(|a| a.wrap != WrapType::None)
            .map(|a| PlacedWrap {
                rect: anchored_rect(
                    a,
                    &self.furniture_geometry,
                    &self.geometry,
                    para_top,
                    indent_left,
                ),
                wrap: a.wrap,
                dist_top: a.dist_top,
                dist_bottom: a.dist_bottom,
                dist_left: a.dist_left,
                dist_right: a.dist_right,
            })
            .collect()
    }

    /// Wrapping drawings anchored to blocks after `block_idx`, positioned well
    /// enough to flow this block's text around them.
    ///
    /// A drawing anchored to a later paragraph still pushes earlier text aside,
    /// and Word documents do this routinely: the arrow beside a paragraph is
    /// often anchored to the paragraph after it. Where its position comes from
    /// depends on the frame it is measured against.
    ///
    /// A drawing framed by the page or a margin is positioned here, because
    /// that needs nothing from the block that owns it. A drawing framed by its
    /// own paragraph has no position until that paragraph is placed, so the
    /// first pass offers nothing for it and the second offers what the first
    /// recorded, for the drawings the first put on the page being built now.
    fn lookahead_wraps<B: LayoutBlockLike>(
        &self,
        block_idx: usize,
        blocks: &[B],
    ) -> Vec<PlacedWrap> {
        let mut out = Vec::new();
        let mut height = self.cursor_y;
        // Seeded with the floats already on this page, so a float the flow has
        // not reached yet is offered at the place it will actually settle on
        // rather than at its unresolved anchor.
        let mut floats = self.page_floats.clone();

        for (offset, block) in blocks.iter().enumerate().skip(block_idx + 1) {
            if block.page_break_before() || height > self.content_height {
                break;
            }
            let is_framed_para = block.paragraph().is_some_and(|para| para.frame.is_some());
            if !is_framed_para {
                height += block.space_before() + block.content_height() + block.space_after();
            }

            if let Some(table) = block.table() {
                if let Some(floating) = table.floating.as_deref() {
                    // A floating table is the same obstacle as a drawing, and
                    // the same rule decides whether this pass can position it.
                    // Anchor index 0 cannot collide, because a table block
                    // carries no `anchored` vector.
                    //
                    // Only a block-measured float is re-offered from the
                    // previous pass, so a float that moved to the next page for
                    // any other reason is still offered here. That is the
                    // recorded boundary in `08-rendering-spec.md`.
                    let placed = if is_paragraph_relative_float(floating) {
                        // Already settled by the previous pass, or not at all.
                        self.resolved_in
                            .get(&(offset, 0))
                            .filter(|(page, _)| *page == self.page_number)
                            .map(|(_, placed)| *placed)
                    } else {
                        let mut candidate = floating_wrap(
                            floating,
                            table.table_width,
                            table.content_height(),
                            &self.geometry,
                            &self.furniture_geometry,
                            0.0,
                        );
                        settle_float(&mut candidate, floating.overlap_allowed, &floats);
                        Some(candidate)
                    };
                    if let Some(placed) = placed {
                        floats.push((placed, floating.overlap_allowed));
                        out.push(placed);
                    }
                }
                continue;
            }

            let Some(para) = block.paragraph() else {
                continue;
            };
            if let Some(frame_pr) = para.frame.as_deref() {
                if frame_pr.wrap.as_deref() != Some("none") {
                    let placed = if frame_pr.v_anchor.as_deref() == Some("text") {
                        self.resolved_in
                            .get(&(offset, 0))
                            .filter(|(page, _)| *page == self.page_number)
                            .map(|(_, placed)| *placed)
                    } else {
                        let mut end = offset + 1;
                        while end < blocks.len()
                            && !blocks[end].page_break_before()
                            && blocks[end]
                                .paragraph()
                                .is_some_and(|next| next.frame.as_deref() == Some(frame_pr))
                        {
                            end += 1;
                        }
                        let is_first = offset == 0
                            || blocks[offset - 1].page_break_before()
                            || !blocks[offset - 1]
                                .paragraph()
                                .is_some_and(|prev| prev.frame.as_deref() == Some(frame_pr));
                        is_first.then(|| {
                            body_frame_placed_wrap(
                                frame_pr,
                                &blocks[offset..end],
                                &self.geometry,
                                0.0,
                            )
                        })
                    };
                    if let Some(placed) = placed {
                        out.push(placed);
                    }
                }
                continue;
            }
            for (anchor_idx, a) in para.anchored.iter().enumerate() {
                if a.wrap == WrapType::None {
                    continue;
                }
                if is_paragraph_relative_wrap(a) {
                    // Resolved by the previous pass, or not at all. The page
                    // check is what stops a drawing that landed overleaf from
                    // pushing this page's text aside.
                    if let Some((page, placed)) = self.resolved_in.get(&(offset, anchor_idx))
                        && *page == self.page_number
                    {
                        out.push(*placed);
                    }
                    continue;
                }
                out.extend(self.wrap_rects_for(std::slice::from_ref(a), 0.0, para.indent_left));
            }
        }

        out
    }

    /// Place the drawings anchored to a paragraph whose top sits at `para_top`,
    /// measured from the top of the content area.
    ///
    /// `block_idx` identifies the owning block, so a paragraph-relative
    /// wrapping drawing can be recorded for the pass that follows this one.
    fn place_anchored(
        &mut self,
        anchored: &[AnchoredDrawing],
        paint: Option<&WordParagraphPaint>,
        para_top: f64,
        indent_left: f64,
        block_idx: usize,
    ) {
        if paint.is_some_and(|paint| paint.anchors.len() != anchored.len()) {
            self.pending_furniture_failure
                .get_or_insert("Word anchor producer count mismatch".into());
            return;
        }
        for (anchor_idx, a) in anchored.iter().enumerate() {
            let rect = anchored_rect(
                a,
                &self.furniture_geometry,
                &self.geometry,
                para_top,
                indent_left,
            );

            if a.wrap != WrapType::None {
                let placed = PlacedWrap {
                    rect,
                    wrap: a.wrap,
                    dist_top: a.dist_top,
                    dist_bottom: a.dist_bottom,
                    dist_left: a.dist_left,
                    dist_right: a.dist_right,
                };
                if is_paragraph_relative_wrap(a) {
                    self.resolved_out
                        .insert((block_idx, anchor_idx), (self.page_number, placed));
                }
                self.page_wraps.push(placed);
            }

            let owner = paint.map_or(AnchorPaintOwner::Neutral, |paint| {
                AnchorPaintOwner::Word(&paint.anchors[anchor_idx])
            });
            let result =
                anchored_elements(a, owner, rect, &self.geometry, self.media).map(|produced| {
                    let mut layers = PaintLayers::default();
                    if a.behind_doc {
                        layers.behind = produced;
                    } else {
                        layers.front = produced;
                    }
                    layers
                });
            self.accept_layers(result);
        }
    }

    fn accept_note(&mut self, result: oxml_layout::Result<(f64, PaintLayers)>) -> f64 {
        match result {
            Ok((height, layers)) => {
                self.accept_layers(Ok(layers));
                height
            }
            Err(error) => {
                self.pending_furniture_failure
                    .get_or_insert(error.to_string());
                0.0
            }
        }
    }

    fn accept_layers(&mut self, result: oxml_layout::Result<PaintLayers>) {
        let result = result.and_then(|layers| {
            self.element_policies
                .append(&mut self.elements, layers.regular)?;
            self.behind_policies
                .append(&mut self.behind_elements, layers.behind)?;
            self.front_policies
                .append(&mut self.front_elements, layers.front)
        });
        if let Err(error) = result {
            self.pending_furniture_failure
                .get_or_insert(error.to_string());
        }
    }

    /// Place a floating table at its resolved anchor, leaving the flow alone.
    ///
    /// A float is positioned, not flowed, so `cursor_y` is untouched and every
    /// block after it sits where it would have without it. What changes is the
    /// text, which flows around the keep-out band this pushes onto the page.
    ///
    /// `para_top` is the top of the floating block, measured from the top of
    /// the content area, which is what a `w:vertAnchor="text"` float resolves
    /// against.
    fn place_floating_table(
        &mut self,
        table: &TableView<'_>,
        floating: &FloatingTable,
        body_index: Option<usize>,
        block_idx: usize,
        para_top: f64,
        fm: &FontManager,
    ) {
        let width = table.table_width;
        let height = table.content_height();
        let mut placed = floating_wrap(
            floating,
            width,
            height,
            &self.geometry,
            &self.furniture_geometry,
            para_top,
        );
        settle_float(&mut placed, floating.overlap_allowed, &self.page_floats);

        // A float that runs past the bottom of the body moves whole to the next
        // page, which is what Word does and what a row loop cannot express.
        //
        // Moving helps only when the rect depends on this page. That is a float
        // measured from its own block, and a float that had to drop below one
        // already on the page. A page or margin frame on an empty page resolves
        // to the same place overleaf, so moving it changes nothing and retrying
        // it would not terminate. One attempt either way.
        let depends_on_this_page =
            is_paragraph_relative_float(floating) || !self.page_floats.is_empty();
        if depends_on_this_page
            && self.has_content()
            && placed.rect.y + height > self.geometry.margin_top + self.available_height() + 0.01
        {
            self.finish_page(fm);
            if self.reached_max_pages {
                return;
            }
            placed = floating_wrap(
                floating,
                width,
                height,
                &self.geometry,
                &self.furniture_geometry,
                self.cursor_y,
            );
            settle_float(&mut placed, floating.overlap_allowed, &self.page_floats);
        }

        // Render rows starting at the resolved origin. If a floating table is
        // taller than the page, split its rows across pages and repeat any
        // header rows on continuation pages, matching Word.
        let mut row_y = placed.rect.y;
        let mut page_start_y = row_y;
        let mut page_rows_painted = false;
        for (row_idx, row) in table.rows.iter().enumerate() {
            let page_bottom = self.geometry.margin_top + self.available_height() + 0.01;
            if page_rows_painted && row_y + row.height > page_bottom {
                let page_placed = PlacedWrap {
                    rect: Rect {
                        x: placed.rect.x,
                        y: page_start_y,
                        width,
                        height: (row_y - page_start_y).max(0.0),
                    },
                    ..placed
                };
                if is_paragraph_relative_float(floating) && self.pages.is_empty() {
                    self.resolved_out
                        .insert((block_idx, 0), (self.page_number, page_placed));
                }
                self.page_wraps.push(page_placed);
                self.page_floats
                    .push((page_placed, floating.overlap_allowed));
                self.mark_content();
                self.finish_page(fm);
                if self.reached_max_pages {
                    return;
                }
                row_y = self.geometry.margin_top;
                page_start_y = row_y;
                for (hdr_idx, hdr_row) in table.rows.iter().take(row_idx).enumerate() {
                    if !hdr_row.is_header {
                        break;
                    }
                    if row_y + hdr_row.height
                        > self.geometry.margin_top + self.available_height() + 0.01
                    {
                        break;
                    }
                    if let Some(body_index) = body_index {
                        self.record_body_fragment(
                            body_index,
                            placed.rect.x,
                            row_y,
                            width,
                            hdr_row.height,
                        );
                    }
                    self.accept_layers(render_table_row(
                        hdr_row,
                        table
                            .semantics
                            .and_then(|semantics| semantics.rows.get(hdr_idx)),
                        &table.col_widths,
                        placed.rect.x,
                        row_y,
                        &self.geometry,
                        &self.furniture_geometry,
                        self.page_number,
                        table.borders.as_ref(),
                        table.bidi_visual,
                        self.media,
                        true,
                        true,
                    ));
                    row_y += hdr_row.height;
                }
            }
            if let Some(body_index) = body_index {
                self.record_body_fragment(body_index, placed.rect.x, row_y, width, row.height);
            }
            self.accept_layers(render_table_row(
                row,
                table
                    .semantics
                    .and_then(|semantics| semantics.rows.get(row_idx)),
                &table.col_widths,
                placed.rect.x,
                row_y,
                &self.geometry,
                &self.furniture_geometry,
                self.page_number,
                table.borders.as_ref(),
                table.bidi_visual,
                self.media,
                true,
                true,
            ));
            self.record_table_row_comment_anchors(
                row,
                &table.col_widths,
                placed.rect.x,
                row_y,
                table.bidi_visual,
            );
            row_y += row.height;
            page_rows_painted = true;
        }

        let final_placed = PlacedWrap {
            rect: Rect {
                x: placed.rect.x,
                y: page_start_y,
                width,
                height: (row_y - page_start_y).max(0.0),
            },
            ..placed
        };
        if is_paragraph_relative_float(floating) {
            self.resolved_out
                .entry((block_idx, 0))
                .or_insert((self.page_number, final_placed));
        }
        self.page_wraps.push(final_placed);
        self.page_floats
            .push((final_placed, floating.overlap_allowed));
        self.mark_content();
    }

    fn place_body_frame<B: LayoutBlockLike>(
        &mut self,
        properties: &rdocx_oxml::CT_FramePr,
        group: &[B],
        first_block_idx: usize,
    ) {
        let rect = body_frame_rect(properties, group, &self.geometry, self.cursor_y);
        let frame_geometry = PageGeometry {
            margin_left: rect.x,
            margin_right: self.geometry.page_width - rect.x - rect.width,
            margin_top: rect.y,
            ..self.geometry.clone()
        };
        let mut local_y = 0.0;
        let mut prev_space_after: f64 = 0.0;
        for (idx, block) in group.iter().enumerate() {
            let Some(para) = block.paragraph() else {
                continue;
            };
            if idx > 0 {
                local_y += prev_space_after.max(para.space_before);
            }
            if let (Some(level), Some(title)) = (para.heading_level, &para.heading_text) {
                self.outlines.push(OutlineEntry {
                    title: title.clone(),
                    level,
                    page_index: self.page_number - 1,
                    y_position: rect.y + local_y,
                });
            }
            if let Some(body_index) = block.body_index() {
                self.record_body_fragment(
                    body_index,
                    rect.x,
                    rect.y + local_y,
                    rect.width,
                    para.content_height(),
                );
            }
            self.place_anchored(
                &para.anchored,
                para.paint,
                rect.y + local_y - self.geometry.margin_top,
                para.indent_left,
                first_block_idx + idx,
            );
            let painted = render_paragraph_lines(
                &para.lines,
                ParagraphView {
                    line_start: 0,
                    paint: para.paint,
                    baseline_policy: None,
                    line_gaps: &[],
                    border_group_before: false,
                    block: &para,
                    semantics: para.semantics,
                    reflow_direction: para.reflow_direction,
                    reflow_allowed: false,
                },
                &frame_geometry,
                local_y,
                (true, true, 0.0),
                self.media,
            );
            self.accept_layers(painted);
            let mut bars = Vec::new();
            render_change_bar(
                &para,
                rect.y + local_y - self.geometry.margin_top,
                para.content_height(),
                &self.geometry,
                self.page_number,
                &mut bars,
            );
            if !bars.is_empty() {
                let mut layers = PaintLayers::default();
                if let Ok(elements) = PaintedElements::non_field(bars) {
                    layers.regular = elements;
                    self.accept_layers(Ok(layers));
                }
            }
            local_y += para.content_height();
            prev_space_after = para.space_after;
        }
        if properties.wrap.as_deref() != Some("none") {
            let placed = body_frame_wrap_from_rect(properties, rect);
            if properties.v_anchor.as_deref() == Some("text") {
                self.resolved_out
                    .entry((first_block_idx, 0))
                    .or_insert((self.page_number, placed));
            }
            self.page_wraps.push(placed);
        }
        self.mark_content();
    }

    /// Draw the note area for the page being built, and carry what did not
    /// fit onto the next one.
    ///
    /// Notes sit above the bottom margin and grow upward, so the body text
    /// above them was already kept clear by `available_height`.
    fn place_page_notes(&mut self) {
        let plan = self.note_fragments(&self.pending_notes, &self.page_note_ids, self.ink_bottom);
        let opens_with_continuation = !self.pending_notes.is_empty();
        self.pending_notes = plan.carried;
        self.page_note_ids.clear();
        let placed = plan.placed;
        if placed.is_empty() {
            return;
        }
        let special_record = if opens_with_continuation {
            NoteType::ContinuationSeparator
        } else {
            NoteType::Separator
        };
        let authored_separator = self.notes.get_special(
            NoteStream::Footnote,
            special_record,
            self.geometry.content_width(),
        );
        let separator_height = authored_separator.map_or(0.0, |(note, _)| note.height());
        let continuation_notice = self.notes.get_special(
            NoteStream::Footnote,
            NoteType::ContinuationNotice,
            self.geometry.content_width(),
        );
        let total = placed
            .iter()
            .filter_map(|(id, first, count, _)| {
                self.notes
                    .get(*id, self.geometry.content_width())
                    .map(|note| note.height_of(*first, *count))
            })
            .sum::<f64>();

        let separator_y = if self.footnotes_beneath_text {
            self.geometry.margin_top + self.ink_bottom
        } else {
            self.geometry.page_height
                - self.geometry.margin_bottom
                - total
                - NOTE_SEPARATOR_OFFSET
                - separator_height
                - if self.pending_notes.is_empty() {
                    0.0
                } else {
                    continuation_notice.map_or(0.0, |(note, _)| note.height())
                }
        };

        // A page opening with carried content gets the full-width rule, which
        // is how Word says "this continues from the previous page". A document
        // that never defined one keeps the short rule.
        let separator_width = if opens_with_continuation
            && self.notes.has_continuation_separator(NoteStream::Footnote)
        {
            self.geometry.content_width()
        } else {
            self.geometry.content_width() * SEPARATOR_WIDTH_FRACTION
        };

        if let Some((note, render)) = authored_separator {
            self.accept_note(draw_note(
                &self.geometry,
                note,
                render,
                0,
                note.lines.len(),
                false,
                separator_y,
                self.page_number,
            ));
        } else {
            self.elements.push(PositionedElement::Line {
                start: Point {
                    x: self.geometry.margin_left,
                    y: separator_y,
                },
                end: Point {
                    x: self.geometry.margin_left + separator_width,
                    y: separator_y,
                },
                width: 0.5,
                color: Color::BLACK,
                dash_pattern: None,
            });
        }

        let mut cursor_y = separator_y + separator_height + NOTE_SEPARATOR_OFFSET;
        for (id, first, count, continued) in placed {
            let Some((note, render)) = self.notes.get_render(id, self.geometry.content_width())
            else {
                continue;
            };
            cursor_y += self.accept_note(draw_note(
                &self.geometry,
                note,
                render,
                first,
                count,
                continued,
                cursor_y,
                self.page_number,
            ));
        }
        if !self.pending_notes.is_empty()
            && let Some((note, render)) = continuation_notice
        {
            self.accept_note(draw_note(
                &self.geometry,
                note,
                render,
                0,
                note.lines.len(),
                false,
                cursor_y,
                self.page_number,
            ));
        }
    }

    /// Number the body lines this page placed, in the margin beside them.
    ///
    /// The numbers are page furniture, so they are wrapped in marked content
    /// with no structure and never enter the PDF reading order.
    fn draw_line_numbers(&mut self, fm: &FontManager) {
        let placed = std::mem::take(&mut self.numbered_lines);
        let Some(numbering) = self.section_geometry.line_numbers.clone() else {
            return;
        };
        let mut children = Vec::new();
        for line in placed {
            let value = self.next_line_number;
            self.next_line_number = if self.line_number_style.is_some() {
                self.next_line_number.saturating_add(1)
            } else {
                self.next_line_number
                    .saturating_add(1)
                    .min(u64::from(u32::MAX))
            };
            if !value.is_multiple_of(u64::from(numbering.count_by)) {
                continue;
            }
            let (font_id, font_size, bold, italic, kerning) = match self.line_number_style {
                Some(style) => (
                    style.font_id,
                    style.size,
                    style.bold,
                    style.italic,
                    Some(style.kerning),
                ),
                None => (numbering.font_id, LINE_NUMBER_FONT_SIZE, false, false, None),
            };
            let Some(font_id) = font_id else {
                continue;
            };
            if !font_size.is_finite() || font_size <= 0.0 {
                continue;
            }
            let text = value.to_string();
            let shaped = match kerning {
                Some(enabled) => fm.shape_text_with_kerning(font_id, &text, font_size, enabled),
                None => fm.shape_text(font_id, &text, font_size),
            };
            let Ok(shaped) = shaped else {
                continue;
            };
            children.push(PositionedElement::Text(GlyphRun {
                origin: Point {
                    x: line.track_x - numbering.distance - shaped.width,
                    // The baseline and the track were both recorded against
                    // the body band, so the top margin comes from the band
                    // too. For every section but a vertical one the band's
                    // top margin is the page's, so nothing moves.
                    y: self.geometry.margin_top + line.baseline,
                },
                font_id,
                font_size,
                glyph_ids: shaped.glyph_ids,
                advances: shaped.advances,
                text,
                source: None,
                color: Color::BLACK,
                bold,
                italic,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
                tab_aligned: None,
            }));
        }
        if !children.is_empty() {
            self.elements.push(PositionedElement::MarkedContent {
                structure: None,
                children,
            });
        }
    }

    /// Record the body lines placed at `top`, so the page can number them.
    ///
    /// A section without line numbering records nothing, so nothing else in
    /// the workspace pays for this.
    fn record_numbered_lines(
        &mut self,
        lines: &[LayoutLine],
        paragraph: ParagraphView<'_>,
        top: f64,
        first_fragment: bool,
    ) {
        if self.section_geometry.line_numbers.is_none() {
            return;
        }
        let track_x = self.geometry.margin_left;
        let mut y = top;
        let top_padding = if first_fragment {
            paragraph.borders.as_ref().map_or(0.0, |borders| {
                crate::block::paragraph_border_padding(borders.top.as_ref())
            })
        } else {
            0.0
        };
        for (index, line) in lines.iter().enumerate() {
            y += paragraph.line_gaps.get(index).copied().unwrap_or(0.0);
            let baseline =
                if let Some(baseline) = paragraph_line_baseline(line, paragraph.baseline_policy) {
                    // The painter removes framing from the content line before
                    // applying the private baseline, then adds top padding once.
                    y + if index == 0 { top_padding } else { 0.0 } + baseline
                } else {
                    y + line.ascent
                };
            self.numbered_lines.push(NumberedLine { baseline, track_x });
            y += line.height;
        }
    }

    /// Shift the body band down for a centred or bottom vertical alignment.
    ///
    /// `None`, `Top` and `Both` return before touching anything, which is the
    /// untouched code path. `Both` keeps its source value and lays out as
    /// `Top`, and true vertical distribution is a named follow-up.
    fn apply_vertical_alignment(&mut self) {
        // The note area is reserved out of the content height before the band
        // moves, or a bottom-aligned page would push its body into the notes
        // it already made room for.
        let unused = (self.content_height - self.reserved_height() - self.ink_bottom).max(0.0);
        let dy = match self.page_geometry.vertical_alignment {
            Some(ST_VerticalJc::Center) => unused / 2.0,
            Some(ST_VerticalJc::Bottom) => unused,
            _ => return,
        };
        if dy <= 0.0 {
            return;
        }
        let translated = (|| {
            self.element_policies
                .translate_annotation_roots(&self.elements, 0.0, dy)?;
            self.behind_policies
                .translate_annotation_roots(&self.behind_elements, 0.0, dy)?;
            self.front_policies
                .translate_annotation_roots(&self.front_elements, 0.0, dy)
        })();
        if let Err(error) = translated {
            self.pending_furniture_failure
                .get_or_insert(error.to_string());
            return;
        }
        for element in self
            .elements
            .iter_mut()
            .chain(self.behind_elements.iter_mut())
            .chain(self.front_elements.iter_mut())
        {
            translate_element_tree(element, 0.0, dy);
        }
        // Fragments were captured during placement, including the section's
        // final rotation. Publish the same aligned origin as painted content.
        let (dx, dy) = self
            .body_rotation_transform()
            .map_or((0.0, dy), |transform| (transform.c * dy, transform.d * dy));
        for (_, fragment) in &mut self.body_fragments {
            if fragment.physical_page == self.page_number {
                fragment.x += dx;
                fragment.y += dy;
            }
        }
    }

    /// The transform a vertical section's body band is painted through.
    ///
    /// The band was laid out transposed about its own centre, so rotating
    /// about that same centre lands it back on the page. `None` is the
    /// horizontal section, which is painted where it was laid out.
    fn body_rotation_transform(&self) -> Option<Transform> {
        let degrees = self.page_geometry.body_rotation?;
        Some(Transform::rotate_about(
            degrees,
            self.page_geometry.margin_left + self.page_geometry.text_measure() / 2.0,
            self.page_geometry.margin_top + self.page_geometry.content_height() / 2.0,
        ))
    }

    /// Rotate the painted body band for a vertical section.
    ///
    /// Notes, headers, footers and page borders are placed after this and stay
    /// upright, and so do a cell's change bars and anchored drawings.
    fn apply_body_rotation(&mut self) {
        let Some(transform) = self.body_rotation_transform() else {
            return;
        };
        let result = (|| {
            wrap_paint_suffix(
                &mut self.elements,
                &mut self.element_policies,
                0,
                transform,
                None,
                false,
            )?;
            wrap_paint_suffix(
                &mut self.behind_elements,
                &mut self.behind_policies,
                0,
                transform,
                None,
                false,
            )?;
            wrap_paint_suffix(
                &mut self.front_elements,
                &mut self.front_policies,
                0,
                transform,
                None,
                false,
            )
        })();
        if let Err(error) = result {
            self.pending_furniture_failure
                .get_or_insert(error.to_string());
        }
    }

    /// Draw the rule between column tracks, when `w:sep` asked for one.
    fn draw_column_separators(&self, elements: &mut Vec<PositionedElement>) {
        if !self.section_geometry.column_separator || self.tracks.len() < 2 {
            return;
        }
        let top = self.page_geometry.margin_top;
        let bottom = top + self.content_height;
        for pair in self.tracks.windows(2) {
            let x = (pair[0].x + pair[0].width + pair[1].x) / 2.0;
            elements.push(PositionedElement::Line {
                start: Point { x, y: top },
                end: Point { x, y: bottom },
                width: 0.5,
                color: Color::BLACK,
                dash_pattern: None,
            });
        }
    }

    /// The section's page border frame, for the page being built.
    fn page_border_elements(&self) -> Vec<PositionedElement> {
        let Some(frame) = self.furniture_geometry.page_borders.as_ref() else {
            return Vec::new();
        };
        let draws = match frame.display {
            ST_PageBorderDisplay::AllPages => true,
            ST_PageBorderDisplay::FirstPage => self.is_first_page,
            ST_PageBorderDisplay::NotFirstPage => !self.is_first_page,
        };
        if !draws {
            return Vec::new();
        }
        let geometry = &self.furniture_geometry;
        let mut elements = Vec::new();
        match frame.offset_from {
            ST_PageBorderOffset::Text => {
                // Each edge's `w:space` is measured outward from the text,
                // which is exactly what the shared border renderer applies.
                render_border_edges(
                    &frame.edges,
                    geometry.margin_left,
                    geometry.margin_top,
                    geometry.text_measure(),
                    geometry.content_height(),
                    &mut elements,
                );
            }
            ST_PageBorderOffset::Page => {
                // Here `w:space` is measured inward from the page edge, so the
                // rectangle is inset here and the edges carry no offset.
                let inset = |edge: &Option<CT_BorderEdge>| {
                    edge.as_ref().and_then(|edge| edge.space).unwrap_or(0) as f64
                };
                let left = inset(&frame.edges.left);
                let right = inset(&frame.edges.right);
                let top = inset(&frame.edges.top);
                let bottom = inset(&frame.edges.bottom);
                let strip = |edge: &Option<CT_BorderEdge>| {
                    edge.as_ref().map(|edge| CT_BorderEdge {
                        space: None,
                        ..edge.clone()
                    })
                };
                let edges = CT_PBdr {
                    top: strip(&frame.edges.top),
                    left: strip(&frame.edges.left),
                    bottom: strip(&frame.edges.bottom),
                    right: strip(&frame.edges.right),
                    between: None,
                    bar: None,
                };
                render_border_edges(
                    &edges,
                    left,
                    top,
                    geometry.page_width - left - right,
                    geometry.page_height - top - bottom,
                    &mut elements,
                );
            }
        }
        elements
    }

    /// The header and footer variant Word selects for the page being built.
    ///
    /// A title page takes its first variant and, when the document turns
    /// even and odd headers on, an even displayed page takes its even
    /// variant. A selected variant stays selected when it is blank.
    fn story_variant(&self, hf: &HeaderFooterContent) -> StoryVariant {
        if self.is_first_page && self.title_pg {
            StoryVariant::First
        } else if hf.even_headers_active && self.header_page_number.is_multiple_of(2) {
            StoryVariant::Even
        } else {
            StoryVariant::Default
        }
    }

    fn finish_page(&mut self, fm: &FontManager) {
        if let Some(reason) = self.pending_furniture_failure.take() {
            self.furniture_failure.get_or_insert(FurnitureFailure {
                section: self.page_member.unwrap_or(self.active_member),
                page: self.page_number,
                reason,
            });
        }
        if self.advance_column_track() {
            return;
        }
        // Numbers label body lines, so they are drawn before the band moves.
        // Notes are anchored to the bottom margin and must not move with it,
        // so they are placed after.
        self.draw_line_numbers(fm);
        self.apply_vertical_alignment();
        self.apply_body_rotation();
        // Endnotes that follow the body on this page are placed from the
        // section's top margin, so the band's offset from it is added back.
        let band_offset = self.page_geometry.margin_top - self.section_geometry.margin_top;
        self.page_flow_spaces.push(PageFlowSpace {
            body_bottom: self.ink_bottom + band_offset,
            note_top: self.content_height - self.reserved_height() + band_offset,
        });
        self.place_page_notes();
        let composed =
            (|| -> oxml_layout::Result<(PageFrame, PaintPolicies, PagePaintBoundary)> {
                if let Some(reason) = self.pending_furniture_failure.take() {
                    return Err(oxml_layout::LayoutError::Layout(reason));
                }
                let mut header = if let (Some(hf), Some(prepared)) =
                    (self.header_footer, &self.prepared_header)
                {
                    let variant = self.story_variant(hf);
                    render_hf_blocks(
                        prepared,
                        self.header_footer_semantics
                            .map(|facts| facts.header(variant)),
                        &self.furniture_geometry,
                        self.page_number,
                        self.media,
                    )?
                } else {
                    PaintLayers::default()
                };
                let mut footer = if let (Some(hf), Some(prepared)) =
                    (self.header_footer, &self.prepared_footer)
                {
                    let variant = self.story_variant(hf);
                    render_hf_blocks(
                        prepared,
                        self.header_footer_semantics
                            .map(|facts| facts.footer(variant)),
                        &self.furniture_geometry,
                        self.page_number,
                        self.media,
                    )?
                } else {
                    PaintLayers::default()
                };
                let mut all = PaintedElements::default();
                let mut page_borders = PaintedElements::non_field(self.page_border_elements())?;
                if !self
                    .page_geometry
                    .page_borders
                    .as_ref()
                    .is_some_and(|frame| frame.in_front)
                {
                    all.append(&mut page_borders)?;
                }
                if let Some(hf) = self.header_footer
                    && let Some(watermark) = hf.watermark(self.story_variant(hf))
                {
                    all.push_non_field(PositionedElement::Group(watermark.clone()))?;
                }
                all.append(&mut PaintedElements::from_parts(
                    std::mem::take(&mut self.behind_elements),
                    std::mem::take(&mut self.behind_policies),
                )?)?;
                all.append(&mut header.behind)?;
                all.append(&mut footer.behind)?;
                let behind_end = all.len();
                all.append(&mut header.regular)?;
                let mut separators = Vec::new();
                self.draw_column_separators(&mut separators);
                all.append(&mut PaintedElements::non_field(separators)?)?;
                all.append(&mut PaintedElements::from_parts(
                    std::mem::take(&mut self.elements),
                    std::mem::take(&mut self.element_policies),
                )?)?;
                all.append(&mut footer.regular)?;
                let regular_end = all.len();
                all.append(&mut PaintedElements::from_parts(
                    std::mem::take(&mut self.front_elements),
                    std::mem::take(&mut self.front_policies),
                )?)?;
                let body_front_end = all.len();
                all.append(&mut header.front)?;
                all.append(&mut footer.front)?;
                let furniture_front_end = all.len();
                all.append(&mut page_borders)?;
                let elements_len = all.len();
                let boundary = PagePaintBoundary {
                    behind_end,
                    regular_end,
                    body_front_end,
                    furniture_front_end,
                    elements_len,
                };
                boundary.validate(elements_len)?;
                let (elements, policies) = all.into_parts()?;
                let mut page = PageFrame::new(
                    self.page_number,
                    self.page_geometry.page_width,
                    self.page_geometry.page_height,
                    elements,
                );
                page.displayed_page_number = self.header_page_number;
                Ok((page, policies, boundary))
            })();
        match composed {
            Ok((page, policies, boundary)) => {
                self.pages.push(page);
                self.page_policies.push(policies);
                self.page_boundaries.push(boundary);
                if self
                    .max_pages
                    .is_some_and(|limit| self.pages.len() >= limit)
                {
                    self.reached_max_pages = true;
                    return;
                }
            }
            Err(error) => {
                self.furniture_failure.get_or_insert(FurnitureFailure {
                    section: self.page_member.unwrap_or(self.active_member),
                    page: self.page_number,
                    reason: error.to_string(),
                });
                return;
            }
        }
        self.page_number += 1;
        self.header_page_number += 1;
        self.cursor_y = 0.0;
        self.page_wraps.clear();
        self.page_floats.clear();
        self.ink_bottom = 0.0;
        self.has_content_flag = false;
        self.suppress_space_before_at_top = true;
        self.is_first_page = false;
        self.page_member = None;
        self.pending_continuous_footnote_break = false;
        self.begin_page(fm);
        self.select_empty_page_member(fm);
    }

    /// Make room for the block at `next_block_index`.
    ///
    /// Content that simply ran out of room flows into the next column track
    /// when the section has one, and ends the page only when it does not.
    fn advance_flow_before(&mut self, next_block_index: usize, fm: &FontManager) {
        if self.advance_column_track() {
            return;
        }
        self.finish_page_before(next_block_index, fm);
    }

    /// Move the flow on for a keep-with-next chain, without a restart
    /// checkpoint. The blocks after the boundary chose it, so a restart there
    /// would keep it after an edit to those blocks no longer calls for it.
    fn advance_flow_for_chain(&mut self, fm: &FontManager) {
        if !self.advance_column_track() {
            self.finish_page_outright(fm);
        }
    }

    /// End the page before `next_block_index`, whatever column the body is in.
    fn finish_page_before(&mut self, next_block_index: usize, fm: &FontManager) {
        self.finish_page_outright(fm);
        if self.reached_max_pages {
            return;
        }
        if self.pending_notes.is_empty()
            && self.page_note_ids.is_empty()
            && self.page_wraps.is_empty()
            && self.resolved_out.is_empty()
        {
            self.checkpoints.push(PaginationCheckpoint {
                next_block_index,
                page_count: self.page_number - 1,
                next_header_page_number: self.header_page_number,
            });
            if self.stop_at == self.checkpoints.last().copied() {
                self.stopped_at = self.checkpoints.last().copied();
            }
        }
    }

    fn flush(
        &mut self,
        fm: &FontManager,
    ) -> (
        Vec<PageFrame>,
        Vec<OutlineEntry>,
        Option<PageFlowSpace>,
        Option<FurnitureFailure>,
    ) {
        // Always create at least one page
        if self.has_content() || self.pages.is_empty() {
            self.finish_page_outright(fm);
        }
        // A note that ran past the last page of body text still has to land
        // somewhere, so keep making pages until the queue drains. Each page
        // places at least one note line, so this terminates.
        while !self.pending_notes.is_empty() && !self.reached_max_pages {
            let before = self.pending_notes.clone();
            self.finish_page_outright(fm);
            if self.pending_notes == before {
                // Every page places at least one note line, so this is
                // unreachable. It exists so a future change that breaks that
                // guarantee stops rather than spins, and the assertion makes
                // it loud in tests instead of silently losing note text.
                debug_assert!(
                    false,
                    "a page placed no note content, dropping {:?}",
                    self.pending_notes
                );
                break;
            }
        }
        let last_flow_space = self.page_flow_spaces.last().copied();
        (
            std::mem::take(&mut self.pages),
            std::mem::take(&mut self.outlines),
            last_flow_space,
            self.furniture_failure.take(),
        )
    }
}

#[derive(Clone, Copy)]
enum AnchorPaintOwner<'a> {
    Word(&'a WordAnchorPaint),
    Neutral,
}

fn anchored_elements(
    anchor: &AnchoredDrawing,
    owner: AnchorPaintOwner<'_>,
    rect: Rect,
    geometry: &PageGeometry,
    media: &HashMap<MediaId, ImageData>,
) -> oxml_layout::Result<PaintedElements> {
    let mut produced = PaintedElements::default();
    match (&anchor.content, owner) {
        (
            AnchoredContent::Image { media_id },
            AnchorPaintOwner::Neutral | AnchorPaintOwner::Word(WordAnchorPaint::Image),
        ) => {
            let image = media.get(media_id);
            produced.push_non_field(PositionedElement::Image {
                rect,
                data: image.map_or_else(|| Arc::from([]), |image| Arc::clone(&image.data)),
                content_type: image.map_or_else(String::new, |image| image.content_type.clone()),
                media_id: *media_id,
            })?;
        }
        (
            AnchoredContent::Group(group),
            owner @ (AnchorPaintOwner::Neutral
            | AnchorPaintOwner::Word(WordAnchorPaint::Group { .. })),
        ) => {
            let mut positioned = group.clone();
            positioned.transform = positioned.transform.then(Transform {
                e: rect.x,
                f: rect.y,
                ..Transform::IDENTITY
            });
            let elements = vec![PositionedElement::Group(positioned)];
            produced = match owner {
                AnchorPaintOwner::Neutral => PaintedElements::neutral(elements)?,
                AnchorPaintOwner::Word(WordAnchorPaint::Group { policies }) => {
                    let PositionedElement::Group(mut shell) =
                        elements.into_iter().next().expect("one group")
                    else {
                        unreachable!()
                    };
                    let child = PaintedElements::from_parts(
                        std::mem::take(&mut shell.children),
                        policies.clone(),
                    )?;
                    child.wrap(PositionedElement::Group(shell))?
                }
                _ => unreachable!(),
            };
        }
        (
            AnchoredContent::Shape {
                preset,
                fill,
                stroke,
                text,
            },
            owner @ (AnchorPaintOwner::Neutral
            | AnchorPaintOwner::Word(WordAnchorPaint::Shape { .. })),
        ) => {
            match (preset, fill) {
                (ShapePreset::Rect, Some(color)) => {
                    produced.push_non_field(PositionedElement::FilledRect {
                        rect,
                        color: *color,
                    })?
                }
                (ShapePreset::Line, Some(color)) => {
                    produced.push_non_field(PositionedElement::Line {
                        start: Point {
                            x: rect.x,
                            y: rect.y,
                        },
                        end: Point {
                            x: rect.x + anchor.width,
                            y: rect.y + anchor.height,
                        },
                        width: 1.0,
                        color: *color,
                        dash_pattern: None,
                    })?
                }
                _ => {}
            }
            if let (ShapePreset::Rect, Some((stroke_color, stroke_width))) = (preset, stroke) {
                let x0 = rect.x;
                let y0 = rect.y;
                let x1 = rect.x + rect.width;
                let y1 = rect.y + rect.height;
                for (start, end) in [
                    (Point { x: x0, y: y0 }, Point { x: x1, y: y0 }),
                    (Point { x: x1, y: y0 }, Point { x: x1, y: y1 }),
                    (Point { x: x1, y: y1 }, Point { x: x0, y: y1 }),
                    (Point { x: x0, y: y1 }, Point { x: x0, y: y0 }),
                ] {
                    produced.push_non_field(PositionedElement::Line {
                        start,
                        end,
                        width: *stroke_width,
                        color: *stroke_color,
                        dash_pattern: None,
                    })?;
                }
            }
            let paragraphs = match owner {
                AnchorPaintOwner::Word(WordAnchorPaint::Shape { paragraphs }) => {
                    Some(paragraphs.as_slice())
                }
                _ => None,
            };
            produced.append(&mut render_shape_text(
                text, paragraphs, geometry, rect, media,
            )?)?;
        }
        _ => {
            return Err(oxml_layout::LayoutError::Layout(
                "Word anchor paint variant mismatch".into(),
            ));
        }
    }
    if anchor.rotation_degrees != 0.0 {
        produced = produced.wrap(PositionedElement::Group(GroupElement {
            transform: Transform::rotate_about(
                anchor.rotation_degrees,
                rect.x + rect.width / 2.0,
                rect.y + rect.height / 2.0,
            ),
            clip: None,
            opacity: 1.0,
            effects: Vec::new(),
            children: Vec::new(),
        }))?;
    }
    let mut result = PaintedElements::default();
    while produced.len() > 0 {
        let child = produced.splice_at(&[], 0..1, &mut PaintedElements::default())?;
        result.append(&mut child.wrap(PositionedElement::MarkedContent {
            structure: anchor.structure_id,
            children: Vec::new(),
        })?)?;
    }
    Ok(result)
}

fn push_multilingual_text(
    elements: &mut Vec<PositionedElement>,
    policies: &mut PaintPolicies,
    owner: FieldPaintOwner,
    segment: &oxml_layout::MultilingualTextSegment,
    x: f64,
    baseline: f64,
    line_top: f64,
    line_height: f64,
    source_node: Option<Option<oxml_layout::SourceNodeId>>,
    justify_extra: f64,
) -> oxml_layout::Result<f64> {
    let base = segment.base();
    let segment_spaces = if justify_extra > 0.0 {
        segment
            .text()
            .chars()
            .filter(|character| *character == ' ')
            .count()
    } else {
        0
    };
    let segment_extra = segment_spaces as f64 * justify_extra;
    let effective_width = segment.width() + segment_extra;
    let mut x_advances = segment.x_advances().to_vec();
    if segment_extra > 0.0 {
        let characters = segment.text().chars().collect::<Vec<_>>();
        for cluster in segment.clusters() {
            let spaces = characters[cluster.char_start as usize..cluster.char_end as usize]
                .iter()
                .filter(|character| **character == ' ')
                .count();
            if spaces > 0 {
                let glyph = cluster.glyph_end as usize - 1;
                x_advances[glyph] += spaces as f64 * justify_extra;
            }
        }
    }
    let adjusted_baseline = baseline - base.baseline_offset;
    if let Some(color) = base.highlight {
        elements.push(PositionedElement::FilledRect {
            rect: Rect {
                x,
                y: line_top,
                width: effective_width,
                height: line_height,
            },
            color,
        });
    }
    let source = match source_node {
        Some(source_node) => base.source.and_then(|mut source| {
            source.node = source_node?;
            Some(source)
        }),
        None => base.source,
    };
    policies.emit(
        elements,
        PositionedElement::MultilingualText(MultilingualGlyphRun {
            origin: Point {
                x,
                y: adjusted_baseline,
            },
            font_id: segment.font_id(),
            font_size: base.font_size,
            glyph_ids: segment.glyph_ids().to_vec(),
            x_advances,
            y_advances: segment.y_advances().to_vec(),
            x_offsets: segment.x_offsets().to_vec(),
            y_offsets: segment.y_offsets().to_vec(),
            clusters: segment.clusters().to_vec(),
            logical_text: segment.text().to_owned(),
            logical_index: segment.logical_index(),
            source,
            script: segment.script(),
            language: segment.language().map(str::to_owned),
            direction: segment.direction(),
            bidi_level: segment.bidi_level(),
            color: base.color,
            bold: base.bold,
            italic: base.italic,
            field_kind: base.field_kind,
            field_source: match source_node {
                Some(source_node) => base.field_source.and_then(|mut field_source| {
                    field_source.node = source_node?;
                    Some(field_source)
                }),
                None => base.field_source,
            },
            note: base.note,
            note_reference_source: match source_node {
                Some(source_node) => base.note_reference_source.and_then(|mut source| {
                    source.node = source_node?;
                    Some(source)
                }),
                None => base.note_reference_source,
            },
        }),
        owner,
    )?;
    if let Some(underline) = base.underline {
        let underline_y = adjusted_baseline + base.descent * 0.3;
        let (thickness, second) = crate::convert::underline_strokes(underline, base.font_size);
        elements.push(PositionedElement::Line {
            start: Point { x, y: underline_y },
            end: Point {
                x: x + effective_width,
                y: underline_y,
            },
            width: thickness,
            color: base.color,
            dash_pattern: None,
        });
        if let Some(offset) = second {
            let second_y = underline_y + offset;
            elements.push(PositionedElement::Line {
                start: Point { x, y: second_y },
                end: Point {
                    x: x + effective_width,
                    y: second_y,
                },
                width: thickness,
                color: base.color,
                dash_pattern: None,
            });
        }
    }
    if base.strike || base.dstrike {
        let strike_y = adjusted_baseline - base.ascent * 0.3;
        let thickness = base.font_size / 24.0;
        let positions = if base.dstrike {
            let gap = thickness * 2.0;
            vec![strike_y - gap / 2.0, strike_y + gap / 2.0]
        } else {
            vec![strike_y]
        };
        for y in positions {
            elements.push(PositionedElement::Line {
                start: Point { x, y },
                end: Point {
                    x: x + effective_width,
                    y,
                },
                width: thickness,
                color: base.color,
                dash_pattern: None,
            });
        }
    }
    if let Some(url) = &base.hyperlink_url {
        elements.push(PositionedElement::LinkAnnotation {
            rect: Rect {
                x,
                y: line_top,
                width: effective_width,
                height: line_height,
            },
            url: url.clone(),
        });
    }
    Ok(effective_width)
}

/// Draw one note, or one slice of one, with its top edge at `top`.
///
/// Returns the height consumed. Shared by the page foot and the document end
/// so the two regions cannot drift apart in how a note looks.
fn draw_note(
    geometry: &PageGeometry,
    note: &NoteLayout,
    render: &[NoteRenderParagraph],
    first: usize,
    count: usize,
    continued: bool,
    top: f64,
    page_number: usize,
) -> oxml_layout::Result<(f64, PaintLayers)> {
    let mut elements = Vec::new();
    let mut layers = PaintLayers::default();
    let baseline = top + note.lines.get(first).map_or(0.0, |line| line.ascent);

    // A continuation does not repeat the marker.
    if !continued && note.draw_marker {
        elements.push(PositionedElement::Text(GlyphRun {
            origin: Point {
                x: geometry.margin_left,
                y: baseline - note.marker_rise,
            },
            font_id: note.marker.font_id,
            font_size: note.marker.font_size,
            glyph_ids: note.marker.glyph_ids.clone(),
            advances: note.marker.advances.clone(),
            text: note.marker.text.clone(),
            source: None,
            color: note.marker.color,
            bold: note.marker.bold,
            italic: note.marker.italic,
            field_kind: None,
            field_source: None,
            note: None,
            note_reference_source: None,
            tab_aligned: None,
        }));
    }

    layers
        .regular
        .append(&mut PaintedElements::non_field(std::mem::take(
            &mut elements,
        ))?)?;
    let mut cursor_y = top;
    let selected = first..first.saturating_add(count);
    let note_geometry = PageGeometry {
        margin_top: 0.0,
        margin_left: geometry.margin_left,
        ..geometry.without_columns()
    };
    let empty_media = HashMap::new();
    for paragraph in render {
        let start = paragraph.lines.start.max(selected.start);
        let end = paragraph.lines.end.min(selected.end);
        if start >= end {
            continue;
        }
        let local_start = start - paragraph.lines.start;
        let local_end = end - paragraph.lines.start;
        let lines = &paragraph.block.lines[local_start..local_end];
        let gap = if local_start == 0 {
            paragraph.border_gap_before
        } else {
            0.0
        };
        let mut content_lines;
        let painted_lines = if gap > 0.0 {
            content_lines = lines.to_vec();
            content_lines[0].height -= gap;
            content_lines[0].ascent -= gap;
            &content_lines
        } else {
            lines
        };
        layers.append(&mut render_paragraph_lines(
            painted_lines,
            ParagraphView {
                line_start: local_start,
                paint: Some(&paragraph.paint),
                baseline_policy: None,
                line_gaps: &[],
                border_group_before: false,
                block: &paragraph.block,
                semantics: None,
                reflow_direction: paragraph.direction,
                reflow_allowed: false,
            },
            &note_geometry,
            cursor_y + gap,
            (
                local_start == 0,
                local_end == paragraph.block.lines.len(),
                if start > selected.start { gap } else { 0.0 },
            ),
            &empty_media,
        )?)?;
        cursor_y += lines.iter().map(|line| line.height).sum::<f64>();
    }

    for (range, color) in &note.revision_ranges {
        let visible_start = range.start.max(first);
        let visible_end = range.end.min(first + count);
        if visible_start >= visible_end {
            continue;
        }
        let offset = note
            .lines
            .iter()
            .skip(first)
            .take(visible_start - first)
            .map(|line| line.height)
            .sum::<f64>();
        let height = note
            .lines
            .iter()
            .skip(visible_start)
            .take(visible_end - visible_start)
            .map(|line| line.height)
            .sum::<f64>();
        render_change_bar_at(
            top + offset,
            height,
            *color,
            geometry,
            page_number,
            &mut elements,
        );
    }

    layers
        .regular
        .append(&mut PaintedElements::non_field(elements)?)?;
    Ok((cursor_y - top, layers))
}

/// Append the document's endnotes as pages after the last body page.
///
/// Final section source for fresh endnote pages. Reused body pages already own
/// their prepared furniture. Continuations use the same Pager preparation and
/// paint authority as body/footnote pages, with continued physical/display ids.
pub(crate) struct EndnoteFurniture<'a> {
    pub section: &'a SharedSection,
    pub section_index: usize,
    pub fm: &'a FontManager,
    pub media: &'a HashMap<MediaId, ImageData>,
}

impl<'a> EndnoteFurniture<'a> {
    fn page(
        &self,
        page: usize,
        displayed: usize,
        notes: &'a NoteRegistry,
        resolved: &'a ResolvedWraps,
    ) -> Result<Pager<'a>, FurnitureFailure> {
        // Endnotes retain single-column upright top flow. Establish that
        // context before Pager derives its effective band and transforms.
        let mut geometry = self.section.geometry.without_columns();
        geometry.vertical_alignment = None;
        geometry.body_rotation = None;
        let mut pager = Pager::new(
            geometry,
            self.section.header_footer.as_ref(),
            self.section.header_footer_semantics.as_ref(),
            self.section.title_pg,
            self.section.footnotes_beneath_text,
            false,
            self.section.line_number_style,
            self.media,
            notes,
            self.fm,
            resolved,
            page,
            displayed,
            false,
            None,
            None,
        );
        if let Some(reason) = pager.pending_furniture_failure.take() {
            return Err(FurnitureFailure {
                section: self.section_index,
                page,
                reason,
            });
        }
        Ok(pager)
    }
}

/// Endnotes are flow content read at the end, not marginalia, so they start at
/// the top of a fresh page and carry no separator rule. There is no body text
/// on these pages for a rule to divide them from.
pub fn append_endnote_pages(
    pages: &mut Vec<PageFrame>,
    notes: &NoteRegistry,
    geometry: PageGeometry,
) {
    // First-reference order across the document, which is the order a reader
    // met them in.
    let mut ordered: Vec<NoteRef> = Vec::new();
    for page in pages.iter() {
        oxml_layout::walk(&page.elements, &mut |element, _| {
            let note = match element {
                PositionedElement::Text(run) => run.note,
                PositionedElement::MultilingualText(run) => run.note,
                _ => None,
            };
            if let Some(note) = note
                && note.stream == NoteStream::Endnote
                && notes.get(note, geometry.content_width()).is_some()
                && !ordered.contains(&note)
            {
                ordered.push(note);
            }
        });
    }

    if let Ok(mut paint) = PagePaintRecords::neutral(pages) {
        let _ = append_ordered_endnote_pages(
            pages, &mut paint, &ordered, notes, geometry, 0, 1, None, None,
        );
    }
}

/// Flow document-end endnotes into the measured free band of the final body page.
pub(crate) fn append_endnote_pages_at_document_end(
    pages: &mut Vec<PageFrame>,
    paint: &mut PagePaintRecords,
    notes: &NoteRegistry,
    geometry: PageGeometry,
    flow_space: Option<PageFlowSpace>,
    excluded: &[NoteRef],
    furniture: Option<&EndnoteFurniture<'_>>,
) -> Result<(), FurnitureFailure> {
    let ordered = collect_endnote_refs(pages, notes, geometry.content_width())
        .into_iter()
        .filter(|reference| !excluded.contains(reference))
        .collect::<Vec<_>>();
    append_ordered_endnote_pages(
        pages, paint, &ordered, notes, geometry, 0, 1, flow_space, furniture,
    )?;
    Ok(())
}

fn collect_endnote_refs(pages: &[PageFrame], notes: &NoteRegistry, width: f64) -> Vec<NoteRef> {
    let mut ordered = Vec::new();
    for page in pages {
        oxml_layout::walk(&page.elements, &mut |element, _| {
            let note = match element {
                PositionedElement::Text(run) => run.note,
                PositionedElement::MultilingualText(run) => run.note,
                _ => None,
            };
            if let Some(note) = note
                && note.stream == NoteStream::Endnote
                && notes.get(note, width).is_some()
                && !ordered.contains(&note)
            {
                ordered.push(note);
            }
        });
    }
    ordered
}

pub(crate) fn append_endnote_pages_for_references(
    pages: &mut Vec<PageFrame>,
    paint: &mut PagePaintRecords,
    references: &[NoteRef],
    notes: &NoteRegistry,
    geometry: PageGeometry,
    preceding_page_count: usize,
    next_displayed_page_number: usize,
    flow_space: Option<PageFlowSpace>,
    furniture: Option<&EndnoteFurniture<'_>>,
) -> Result<(), FurnitureFailure> {
    let mut ordered = Vec::new();
    for &note in references {
        if note.stream == NoteStream::Endnote
            && notes.get(note, geometry.content_width()).is_some()
            && !ordered.contains(&note)
        {
            ordered.push(note);
        }
    }

    append_ordered_endnote_pages(
        pages,
        paint,
        &ordered,
        notes,
        geometry,
        preceding_page_count,
        next_displayed_page_number,
        flow_space,
        furniture,
    )?;
    Ok(())
}

fn endnote_paint_failure(
    error: oxml_layout::LayoutError,
    furniture: Option<&EndnoteFurniture<'_>>,
    page: usize,
) -> FurnitureFailure {
    FurnitureFailure {
        section: furniture.map_or(0, |owner| owner.section_index),
        page,
        reason: error.to_string(),
    }
}

fn append_ordered_endnote_pages(
    pages: &mut Vec<PageFrame>,
    paint: &mut PagePaintRecords,
    ordered: &[NoteRef],
    notes: &NoteRegistry,
    mut geometry: PageGeometry,
    preceding_page_count: usize,
    next_displayed_page_number: usize,
    flow_space: Option<PageFlowSpace>,
    furniture: Option<&EndnoteFurniture<'_>>,
) -> Result<Option<PageFlowSpace>, FurnitureFailure> {
    paint
        .validate(pages)
        .map_err(|error| endnote_paint_failure(error, furniture, preceding_page_count + 1))?;
    if ordered.is_empty() {
        return Ok(flow_space);
    }

    let authored_separator = notes.get_special(
        NoteStream::Endnote,
        NoteType::Separator,
        geometry.content_width(),
    );
    let separator_height = authored_separator.map_or(0.0, |(note, _)| note.height());

    let reuse_last = flow_space.is_some_and(|space| {
        pages.last().is_some()
            && matches!(geometry.vertical_alignment, None | Some(ST_VerticalJc::Top))
            && geometry.body_rotation.is_none()
            && geometry.columns.is_empty()
            && ordered
                .first()
                .and_then(|note| notes.get(*note, geometry.content_width()))
                .and_then(|note| note.lines.first())
                .is_some_and(|line| {
                    space.body_bottom + NOTE_SEPARATOR_OFFSET * 2.0 + separator_height + line.height
                        <= space.note_top
                })
    });
    let mut page_number = pages.last().map_or(preceding_page_count + 1, |page| {
        page.page_number + usize::from(!reuse_last)
    });
    let mut displayed_page_number = pages.last().map_or(next_displayed_page_number, |page| {
        page.displayed_page_number
            .saturating_add(usize::from(!reuse_last))
    });
    let authored_margin_top = geometry.margin_top;
    let resolved = ResolvedWraps::new();
    let mut current_pager = if reuse_last {
        None
    } else {
        furniture
            .map(|context| context.page(page_number, displayed_page_number, notes, &resolved))
            .transpose()?
    };
    if let Some(pager) = &current_pager {
        geometry = pager.geometry.clone();
    }
    let mut content_height = if reuse_last {
        flow_space.map_or(geometry.content_height(), |space| space.note_top)
    } else {
        geometry.content_height()
    };
    let mut painted_notes = PaintLayers::default();
    let mut cursor_y = if reuse_last {
        flow_space.map_or(0.0, |space| space.body_bottom + NOTE_SEPARATOR_OFFSET * 2.0)
    } else {
        0.0
    };
    if reuse_last {
        if let Some((note, render)) = authored_separator {
            painted_notes
                .accept_note(draw_note(
                    &geometry,
                    note,
                    render,
                    0,
                    note.lines.len(),
                    false,
                    geometry.margin_top + cursor_y - NOTE_SEPARATOR_OFFSET,
                    pages
                        .last()
                        .map_or(preceding_page_count + 1, |page| page.page_number),
                ))
                .map_err(|error| endnote_paint_failure(error, furniture, page_number))?;
            cursor_y += separator_height;
        } else {
            painted_notes
                .regular
                .push_non_field(PositionedElement::Line {
                    start: Point {
                        x: geometry.margin_left,
                        y: geometry.margin_top + cursor_y - NOTE_SEPARATOR_OFFSET,
                    },
                    end: Point {
                        x: geometry.margin_left + geometry.content_width() * 0.33,
                        y: geometry.margin_top + cursor_y - NOTE_SEPARATOR_OFFSET,
                    },
                    width: 0.5,
                    color: Color::BLACK,
                    dash_pattern: None,
                })
                .map_err(|error| endnote_paint_failure(error, furniture, page_number))?;
        }
    } else if let Some((note, render)) = authored_separator
        && ordered
            .first()
            .and_then(|reference| notes.get(*reference, geometry.content_width()))
            .and_then(|first| first.lines.first())
            .is_some_and(|line| {
                note.height() + NOTE_SEPARATOR_OFFSET + line.height <= content_height
            })
    {
        painted_notes
            .accept_note(draw_note(
                &geometry,
                note,
                render,
                0,
                note.lines.len(),
                false,
                geometry.margin_top,
                pages
                    .last()
                    .map_or(preceding_page_count + 1, |page| page.page_number + 1),
            ))
            .map_err(|error| endnote_paint_failure(error, furniture, page_number))?;
        cursor_y += separator_height + NOTE_SEPARATOR_OFFSET;
    }
    let mut reuse_pending = reuse_last;

    let page_width = geometry.page_width;
    let page_height = geometry.page_height;
    let mut flush = |layers: &mut PaintLayers,
                     page_number: &mut usize,
                     displayed_page_number: &mut usize,
                     current_pager: &mut Option<Pager<'_>>|
     -> Result<(), FurnitureFailure> {
        let fail = |error| endnote_paint_failure(error, furniture, *page_number);
        if reuse_pending {
            paint
                .append_late(pages, std::mem::take(layers))
                .map_err(fail)?;
            reuse_pending = false;
        } else if let Some(mut pager) = current_pager.take() {
            pager.accept_layers(Ok(std::mem::take(layers)));
            pager.has_content_flag = true;
            pager.finish_page_outright(furniture.expect("endnote pager requires furniture").fm);
            if let Some(failure) = pager.furniture_failure.take() {
                return Err(failure);
            }
            if pager.pages.len() != 1
                || pager.page_policies.len() != 1
                || pager.page_boundaries.len() != 1
            {
                return Err(fail(oxml_layout::LayoutError::Layout(
                    "endnote page paint owner count mismatch".into(),
                )));
            }
            pages.append(&mut pager.pages);
            paint.policies.append(&mut pager.page_policies);
            paint.boundaries.append(&mut pager.page_boundaries);
        } else {
            let layers = std::mem::take(layers);
            let behind_end = layers.behind.len();
            let regular_end = behind_end
                .checked_add(layers.regular.len())
                .ok_or_else(|| {
                    fail(oxml_layout::LayoutError::Layout(
                        "endnote paint overflow".into(),
                    ))
                })?;
            let painted = layers.flatten().map_err(fail)?;
            let len = painted.len();
            let (elements, policies) = painted.into_parts().map_err(fail)?;
            let mut page = PageFrame::new(*page_number, page_width, page_height, elements);
            page.displayed_page_number = *displayed_page_number;
            pages.push(page);
            paint.policies.push(policies);
            paint.boundaries.push(PagePaintBoundary {
                behind_end,
                regular_end,
                body_front_end: len,
                furniture_front_end: len,
                elements_len: len,
            });
        }
        *page_number += 1;
        *displayed_page_number = displayed_page_number.saturating_add(1);
        Ok(())
    };

    for &note_ref in ordered {
        let Some((note, render)) = notes.get_render(note_ref, geometry.content_width()) else {
            continue;
        };

        let mut first = 0;
        let mut continued = false;
        while first < note.lines.len() {
            let notice = notes.get_special(
                NoteStream::Endnote,
                NoteType::ContinuationNotice,
                geometry.content_width(),
            );
            let notice_height = notice.map_or(0.0, |(special, _)| special.height());
            let notice_reserve = if note.height_from(first) > content_height - cursor_y + 0.01 {
                notice_height
            } else {
                0.0
            };
            let mut count = 0;
            let mut used = cursor_y;
            for line in note.lines.iter().skip(first) {
                if used + line.height + notice_reserve > content_height + 0.01 {
                    break;
                }
                used += line.height;
                count += 1;
            }

            if count == 0 {
                // Nothing more fits on this page. Start a fresh one, unless
                // the page is already empty. An empty page that still cannot
                // take a line means the line is taller than the page, so it is
                // placed and allowed to overflow rather than looping forever.
                // Overflowing beats dropping the text, and body text on a page
                // of its own behaves the same way.
                if cursor_y == 0.0 {
                    count = 1;
                } else {
                    flush(
                        &mut painted_notes,
                        &mut page_number,
                        &mut displayed_page_number,
                        &mut current_pager,
                    )?;
                    cursor_y = 0.0;
                    current_pager = furniture
                        .map(|context| {
                            context.page(page_number, displayed_page_number, notes, &resolved)
                        })
                        .transpose()?;
                    if let Some(pager) = &current_pager {
                        geometry = pager.geometry.clone();
                    }
                    content_height = geometry.content_height();
                    if let Some((special, special_render)) = notes.get_special(
                        NoteStream::Endnote,
                        NoteType::ContinuationSeparator,
                        geometry.content_width(),
                    ) && note.lines.get(first).is_some_and(|line| {
                        let available_after_separator =
                            content_height - special.height() - NOTE_SEPARATOR_OFFSET;
                        let notice_height =
                            if note.height_from(first) > available_after_separator + 0.01 {
                                notice.map_or(0.0, |(record, _)| record.height())
                            } else {
                                0.0
                            };
                        line.height + notice_height <= available_after_separator + 0.01
                    }) {
                        painted_notes
                            .accept_note(draw_note(
                                &geometry,
                                special,
                                special_render,
                                0,
                                special.lines.len(),
                                false,
                                geometry.margin_top,
                                page_number,
                            ))
                            .map_err(|error| {
                                endnote_paint_failure(error, furniture, page_number)
                            })?;
                        cursor_y += special.height() + NOTE_SEPARATOR_OFFSET;
                    }
                    continue;
                }
            }

            cursor_y += painted_notes
                .accept_note(draw_note(
                    &geometry,
                    note,
                    render,
                    first,
                    count,
                    continued,
                    geometry.margin_top + cursor_y,
                    page_number,
                ))
                .map_err(|error| endnote_paint_failure(error, furniture, page_number))?;
            if first + count < note.lines.len()
                && let Some((special, special_render)) = notice
                && cursor_y + special.height() <= content_height + 0.01
            {
                cursor_y += painted_notes
                    .accept_note(draw_note(
                        &geometry,
                        special,
                        special_render,
                        0,
                        special.lines.len(),
                        false,
                        geometry.margin_top + cursor_y,
                        page_number,
                    ))
                    .map_err(|error| endnote_paint_failure(error, furniture, page_number))?;
            }
            first += count;
            continued = true;
        }
    }

    if painted_notes.behind.len() + painted_notes.regular.len() + painted_notes.front.len() > 0 {
        flush(
            &mut painted_notes,
            &mut page_number,
            &mut displayed_page_number,
            &mut current_pager,
        )?;
    }
    let offset = geometry.margin_top - authored_margin_top;
    Ok(Some(PageFlowSpace {
        body_bottom: cursor_y + offset,
        note_top: content_height + offset,
    }))
}

fn table_note_references(table: &crate::table::TableBlock) -> Vec<NoteRef> {
    let mut references = Vec::new();
    for row in &table.rows {
        for cell in &row.cells {
            for block in &cell.blocks {
                match block {
                    crate::table::CellBlock::Paragraph(paragraph) => {
                        references.extend(paragraph.lines.iter().flat_map(notes_in_line))
                    }
                    crate::table::CellBlock::Table(table) => {
                        references.extend(table_note_references(table))
                    }
                }
            }
        }
    }
    references
}

/// The notes referenced by the segments on one line.
fn notes_in_line(line: &LayoutLine) -> impl Iterator<Item = NoteRef> + '_ {
    line.items.iter().filter_map(|item| match item {
        LineItem::Text(seg) | LineItem::Marker(seg) => seg.note,
        LineItem::MultilingualText(seg) => seg.base().note,
        _ => None,
    })
}

/// The notes on one line that belong at the foot of its page.
///
/// Endnotes are excluded. They are emitted at the document end and take no
/// height from the page their reference sits on.
fn page_foot_notes_in_line(line: &LayoutLine) -> impl Iterator<Item = NoteRef> + '_ {
    notes_in_line(line).filter(|note| note.stream == NoteStream::Footnote)
}

/// Paginate a single paragraph, handling splitting across pages.
/// Shift a positioned element by a fixed offset.
///
/// Paragraph rendering always lays out against the page margins, so a text box
/// is rendered at the margin first and then moved to where the shape sits.
/// Move one element and everything nested inside it.
///
/// The shallow form below deliberately leaves nested elements alone, and
/// `render_shape_text` depends on that. Vertical page alignment moves the
/// whole body band, so it needs this one. The two are named apart so neither
/// can be reached for by accident.
fn translate_element_tree(element: &mut PositionedElement, dx: f64, dy: f64) {
    match element {
        PositionedElement::MarkedContent { children, .. } => {
            for child in children {
                translate_element_tree(child, dx, dy);
            }
        }
        PositionedElement::Group(group) => {
            group.transform.e += dx;
            group.transform.f += dy;
        }
        other => translate_element_shallow(other, dx, dy),
    }
}

/// Move one element, leaving anything nested inside it where it is.
fn translate_element_shallow(element: &mut PositionedElement, dx: f64, dy: f64) {
    match element {
        PositionedElement::Text(run) => {
            run.origin.x += dx;
            run.origin.y += dy;
        }
        PositionedElement::MultilingualText(run) => {
            run.origin.x += dx;
            run.origin.y += dy;
        }
        PositionedElement::Line { start, end, .. } => {
            start.x += dx;
            start.y += dy;
            end.x += dx;
            end.y += dy;
        }
        PositionedElement::FilledRect { rect, .. }
        | PositionedElement::Image { rect, .. }
        | PositionedElement::LinkAnnotation { rect, .. } => {
            rect.x += dx;
            rect.y += dy;
        }
        _ => {}
    }
}

/// Render a shape's text box inside `rect`.
///
/// The paragraphs arrive already laid out at the shape's width. They are
/// rendered as if they sat at the left margin and then translated onto the
/// shape, which keeps all the justification and indent handling in one place.
pub(crate) fn render_shape_text(
    text: &[ParagraphBlock],
    owners: Option<&[WordParagraphPaint]>,
    geometry: &PageGeometry,
    rect: Rect,
    media: &HashMap<MediaId, ImageData>,
) -> oxml_layout::Result<PaintedElements> {
    if owners.is_some_and(|owners| owners.len() != text.len()) {
        return Err(oxml_layout::LayoutError::Layout(
            "Word shape paragraph owner count mismatch".into(),
        ));
    }
    let mut local = PaintLayers::default();
    let mut y = 0.0;
    let mut prev_after: f64 = 0.0;
    for (index, para) in text.iter().enumerate() {
        let before = if index == 0 {
            if para.spacing_context.before_autospacing {
                0.0
            } else {
                para.space_before
            }
        } else {
            (para.space_before - prev_after).max(0.0)
        };
        y += before;
        local.append(&mut render_paragraph_lines(
            &para.lines,
            ParagraphView {
                line_start: 0,
                paint: owners.map(|owners| &owners[index]),
                baseline_policy: None,
                line_gaps: &[],
                border_group_before: false,
                block: para,
                semantics: None,
                reflow_direction: oxml_layout::TextDirection::Auto,
                reflow_allowed: true,
            },
            geometry,
            y,
            (true, true, 0.0),
            media,
        )?)?;
        y += para.content_height() + para.space_after;
        prev_after = para.space_after;
    }
    let dx = rect.x - geometry.margin_left;
    let dy = rect.y - geometry.margin_top;
    let mut local = local.flatten()?;
    for element in local.coordinate_elements_mut() {
        translate_element_shallow(element, dx, dy);
    }
    Ok(local)
}

fn frame_h(rel: ST_RelativeFromH, g: &PageGeometry, indent_left: f64) -> (f64, f64) {
    let text_width = g.page_width - g.margin_left - g.margin_right;
    match rel {
        ST_RelativeFromH::Page | ST_RelativeFromH::LeftMargin => (0.0, g.page_width),
        ST_RelativeFromH::RightMargin | ST_RelativeFromH::OutsideMargin => {
            (g.page_width - g.margin_right, g.margin_right)
        }
        ST_RelativeFromH::InsideMargin => (g.margin_left, g.margin_left),
        // A character-relative offset starts where the text does on the line.
        ST_RelativeFromH::Character => (g.margin_left + indent_left, text_width),
        // Margin and column both start at the left edge of the text area.
        // Multiple columns are not laid out yet, so the two coincide.
        ST_RelativeFromH::Margin | ST_RelativeFromH::Column => (g.margin_left, text_width),
    }
}

fn resolve_anchor_h(
    rel: ST_RelativeFromH,
    off: f64,
    align: Option<AnchorAlignH>,
    width: f64,
    g: &PageGeometry,
    indent_left: f64,
) -> f64 {
    let (start, size) = frame_h(rel, g, indent_left);
    match align {
        // Inside and outside mean binding-side and outer-edge, which differ on
        // facing pages. Facing pages are not modelled, so the odd-page reading
        // stands in for both.
        Some(AnchorAlignH::Left | AnchorAlignH::Inside) => start,
        Some(AnchorAlignH::Center) => start + (size - width) / 2.0,
        Some(AnchorAlignH::Right | AnchorAlignH::Outside) => start + size - width,
        None => start + off,
    }
}

/// Resolve a vertical anchor offset against the frame it is measured from.
///
/// `para_top` is the top of the anchoring paragraph, measured from the top of
/// the content area.
fn frame_v(rel: ST_RelativeFromV, g: &PageGeometry, para_top: f64) -> (f64, f64) {
    let text_height = g.page_height - g.margin_top - g.margin_bottom;
    match rel {
        ST_RelativeFromV::Page | ST_RelativeFromV::TopMargin => (0.0, g.page_height),
        ST_RelativeFromV::BottomMargin | ST_RelativeFromV::OutsideMargin => {
            (g.page_height - g.margin_bottom, g.margin_bottom)
        }
        ST_RelativeFromV::Margin | ST_RelativeFromV::InsideMargin => (g.margin_top, text_height),
        // Paragraph and line are both relative to where this paragraph landed.
        // Per-line anchoring would need the line box, which is finer than we
        // track here, so the paragraph top stands in for both.
        ST_RelativeFromV::Paragraph | ST_RelativeFromV::Line => {
            (g.margin_top + para_top, text_height)
        }
    }
}

fn resolve_anchor_v(
    rel: ST_RelativeFromV,
    off: f64,
    align: Option<AnchorAlignV>,
    height: f64,
    g: &PageGeometry,
    para_top: f64,
) -> f64 {
    let (start, size) = frame_v(rel, g, para_top);
    match align {
        Some(AnchorAlignV::Top | AnchorAlignV::Inside) => start,
        Some(AnchorAlignV::Center) => start + (size - height) / 2.0,
        Some(AnchorAlignV::Bottom | AnchorAlignV::Outside) => start + size - height,
        None => start + off,
    }
}

/// Body pagination retains its established two-pass approximation. Selected
/// furniture must prove reservations against its final line bands before paint.
#[derive(Clone, Copy, PartialEq, Eq)]
enum WrapReflowPolicy {
    Body,
    Furniture,
}

#[derive(Debug, PartialEq)]
struct LineReservations {
    offset_top: f64,
    prefix: Vec<f64>,
    suffix: Vec<f64>,
    before_lines: Vec<f64>,
}

#[allow(clippy::too_many_arguments)]
fn line_reservations(
    para: &ParagraphBlock,
    lines: &[LayoutLine],
    wraps: &[PlacedWrap],
    paragraph_top: f64,
    top_band: f64,
    geometry: &PageGeometry,
    policy: WrapReflowPolicy,
) -> LineReservations {
    let mut offset_top: f64 = 0.0;
    if policy == WrapReflowPolicy::Body {
        for wrap in wraps
            .iter()
            .filter(|wrap| wrap.wrap == WrapType::TopAndBottom)
        {
            if wrap.keep_out_top() <= paragraph_top + 1.0 && wrap.keep_out_bottom() > paragraph_top
            {
                offset_top = offset_top.max(wrap.keep_out_bottom() - paragraph_top);
            }
        }
    }
    let text_left = geometry.margin_left + para.indent_left;
    let text_right = geometry.page_width - geometry.margin_right - para.indent_right;
    let mut prefix = Vec::new();
    let mut suffix = Vec::new();
    let mut before_lines = Vec::new();
    let mut line_top = paragraph_top + offset_top + top_band;
    // These are the owning line breaker's restored Word-height lines, without
    // synthetic gaps. Earlier lines stay above a later object. Only a content
    // band that intersects it advances to the next clear line position.
    for (index, line) in lines.iter().enumerate() {
        if policy == WrapReflowPolicy::Furniture {
            let before = line_top;
            // Every sweep moves below at least one newly reached obstacle.
            // Reversed order and touching chains need at most this many sweeps.
            for _ in 0..wraps.len() {
                let previous = line_top;
                for wrap in wraps
                    .iter()
                    .filter(|wrap| wrap.wrap == WrapType::TopAndBottom)
                {
                    if wrap.keep_out_top() < line_top + line.height
                        && wrap.keep_out_bottom() > line_top
                    {
                        line_top = line_top.max(wrap.keep_out_bottom());
                    }
                }
                if line_top == previous {
                    break;
                }
            }
            let gap = line_top - before;
            if index == 0 {
                offset_top = gap;
            } else if gap > 0.0 {
                before_lines.resize(index + 1, 0.0);
                before_lines[index] = gap;
            }
        }
        for wrap in wraps
            .iter()
            .filter(|wrap| wrap.wrap != WrapType::TopAndBottom)
        {
            if line_top + line.height <= wrap.keep_out_top() || line_top >= wrap.keep_out_bottom() {
                continue;
            }
            let on_the_left = wrap.rect.x + wrap.rect.width / 2.0 < (text_left + text_right) / 2.0;
            let reserve = if on_the_left {
                (wrap.rect.x + wrap.rect.width + wrap.dist_right - text_left).max(0.0)
            } else {
                (text_right - (wrap.rect.x - wrap.dist_left)).max(0.0)
            };
            if reserve <= 0.0 {
                continue;
            }
            let target = if on_the_left {
                &mut prefix
            } else {
                &mut suffix
            };
            if target.len() <= index {
                target.resize(index + 1, 0.0);
            }
            if policy == WrapReflowPolicy::Furniture {
                // One side's keep-out envelope is a union, including tables
                // whose existing policy explicitly permits overlap.
                target[index] = f64::max(target[index], reserve);
            } else {
                target[index] += reserve;
            }
        }
        line_top += line.height;
    }
    LineReservations {
        offset_top,
        prefix,
        suffix,
        before_lines,
    }
}

struct WrapReflow {
    paint: Option<WordParagraphPaint>,
    paragraph: ParagraphBlock,
    before_lines: Vec<f64>,
}

/// Re-break a paragraph so its text flows around the wrapping drawings that
/// share its band of the page.
///
/// `para_top` is where the paragraph's content starts, measured from the top of
/// the content area. Returns `None` when nothing applies, so the caller keeps
/// the paragraph it already has.
fn reflow_around_wraps(
    para: &ParagraphBlock,
    context: (oxml_layout::TextDirection, Option<&WordParagraphPaint>),
    wraps: &[PlacedWrap],
    para_top: f64,
    geometry: &PageGeometry,
    fm: &FontManager,
    policy: WrapReflowPolicy,
) -> Result<Option<WrapReflow>, String> {
    let (reflow_direction, word_paint) = context;
    let mut paint = word_paint.cloned();
    if wraps.is_empty() {
        return Ok(None);
    }
    let top = geometry.margin_top + para_top;
    if !wraps.iter().any(|wrap| {
        wrap.keep_out_bottom() > top && wrap.keep_out_top() < top + para.content_height()
    }) {
        return Ok(None);
    }
    let Some(reflow) = para.reflow.as_ref() else {
        // Public neutral pre-laid blocks have no Word producer companion.
        // Keep their established placement when no rebreak recipe was supplied.
        if word_paint.is_none() && policy == WrapReflowPolicy::Body {
            return Ok(None);
        }
        return Err("intersecting furniture flow has no retained line-break input".to_owned());
    };
    let reflow_items = reflow.items.as_slice();

    let mut lines = para.lines.clone();
    let (top_band, bottom_band) = para.borders.as_ref().map_or((0.0, 0.0), |borders| {
        (
            crate::block::paragraph_border_padding(borders.top.as_ref()),
            crate::block::paragraph_border_padding(borders.bottom.as_ref()),
        )
    });
    // Every reservation pass sees content lines at the same painted origin.
    // Fresh line-breaker output has no border bands. Strip the original bands
    // before the first pass and restore them once after the final re-break.
    if let Some(first) = lines.first_mut() {
        first.height -= top_band;
        first.ascent -= top_band;
    }
    if let Some(last) = lines.last_mut() {
        last.height -= bottom_band;
    }
    let mut offset_top = 0.0;
    let mut line_gaps = Vec::new();

    // Furniture has a separate per-paragraph32-rebreak work guard. It is
    // distinct from the outer page's32 candidate preparations and does not
    // claim a native or performance budget. Every rebreak uses original items.
    let passes = if policy == WrapReflowPolicy::Furniture {
        32
    } else {
        2
    };
    let mut seen = Vec::new();
    let mut consistent = policy == WrapReflowPolicy::Body;
    for pass in 0..passes {
        let required = line_reservations(para, &lines, wraps, top, top_band, geometry, policy);
        if required.prefix.is_empty()
            && required.suffix.is_empty()
            && required.offset_top == 0.0
            && required.before_lines.is_empty()
            && (policy == WrapReflowPolicy::Body || pass == 0)
        {
            return Ok(None);
        }
        let mut params = reflow.params.clone();
        params.line_prefix_widths = required.prefix.clone();
        params.line_suffix_widths = required.suffix.clone();

        let rich = word_paint.map_or_else(
            || {
                reflow_direction != oxml_layout::TextDirection::Auto
                    || reflow_items.iter().any(|item| {
                        matches!(item, oxml_layout::InlineItem::MultilingualText(_))
                            || matches!(
                                item,
                                oxml_layout::InlineItem::Text(segment)
                                    | oxml_layout::InlineItem::HyphenatedText { segment, .. }
                                    | oxml_layout::InlineItem::Marker(segment)
                                    if segment.direction != oxml_layout::TextDirection::Auto
                            )
                    })
            },
            |paint| paint.rich_layout,
        );
        let (mut reflowed, origins) = oxml_layout::line::break_into_lines_with_opaque_origins(
            reflow_items,
            &params,
            fm,
            rich.then_some(reflow_direction),
        )
        .map_err(|error| format!("furniture line reflow failed: {error}"))?;
        if let Some(paint) = &mut paint {
            paint
                .bind_annotation_origins(&reflowed, &origins)
                .map_err(|error| error.to_string())?;
        }
        // The re-break went through the generic line breaker, which knows
        // nothing about Word's line measure or the section grid, so both are
        // applied again over its result, as they were to the first break. It
        // runs inside the loop, so the second pass reserves against the
        // heights the first will actually paint. A paragraph off the grid
        // carries no pitch.
        crate::convert::restore_word_line_heights(
            &mut reflowed,
            reflow.params.line_spacing,
            reflow.grid_line_pitch_pt,
            fm,
            reflow.paragraph_mark,
        );
        if policy == WrapReflowPolicy::Furniture {
            let actual = line_reservations(para, &reflowed, wraps, top, top_band, geometry, policy);
            // Positive final-band validation: exactly these reservations were
            // supplied to the owning line breaker. Equal repeated output alone
            // cannot certify a newly reached obstacle or transitive clearance.
            if actual == required {
                lines = reflowed;
                offset_top = required.offset_top;
                line_gaps = required.before_lines;
                consistent = true;
                break;
            }
            let state = format!("{reflowed:?}{actual:?}");
            if seen.contains(&state) {
                return Err("furniture line reservations repeat a non-stable state".into());
            }
            seen.push(state);
        }
        lines = reflowed;
        offset_top = required.offset_top;
    }
    if !consistent {
        return Err("furniture line reservations did not stabilize within32 rebreaks".into());
    }

    let mut adjusted = para.clone();
    adjusted.lines = lines;
    adjusted.content_offset_top = offset_top;
    // Raw Word metrics stay unchanged. The prepared furniture owner carries
    // proved later gaps separately to both occupied-band paint and pricing.
    adjusted.add_border_padding();
    Ok(Some(WrapReflow {
        paint,
        paragraph: adjusted,
        before_lines: line_gaps,
    }))
}

fn paginate_paragraph<'a, B: LayoutBlockLike>(
    para: ParagraphView<'a>,
    body_index: Option<usize>,
    block_idx: usize,
    blocks: &[B],
    pager: &mut Pager,
    fm: &'a FontManager,
) {
    let para = ParagraphView {
        line_start: 0,
        paint: para.paint,
        baseline_policy: para
            .semantics
            .and_then(|semantics| semantics.tb_rl_exact_baseline)
            .map(|(height, central)| ParagraphPaintBaseline::RotatedExact {
                height,
                central,
                fm,
            }),
        ..para
    };
    let space_before =
        pager.space_before(para.space_before, para.spacing_context.before_autospacing);

    // Flow the paragraph around anything floating in its band of the page,
    // before anything is measured. A reflow changes the paragraph's height, so
    // doing it after the fitting decision would measure the wrong thing.
    let reflowed = {
        let para_top = pager.cursor_y + space_before;
        let mut wraps = pager.page_wraps.clone();
        wraps.extend(pager.wrap_rects_for(&para.anchored, para_top, para.indent_left));
        wraps.extend(pager.lookahead_wraps(block_idx, blocks));
        para.reflow_allowed
            .then(|| {
                reflow_around_wraps(
                    para.block,
                    (
                        para.reflow_direction,
                        para.paint
                            .or_else(|| para.semantics.map(|semantics| semantics.paint.as_ref())),
                    ),
                    &wraps,
                    para_top,
                    &pager.geometry,
                    fm,
                    WrapReflowPolicy::Body,
                )
                .map_err(|reason| {
                    pager.pending_furniture_failure.get_or_insert(reason);
                })
            })
            .transpose()
    };
    let reflowed = match reflowed {
        Ok(value) => value.flatten(),
        Err(()) => return,
    };
    let para = reflowed.as_ref().map_or(para, |reflowed| ParagraphView {
        line_start: 0,
        paint: reflowed.paint.as_ref().or(para.paint),
        baseline_policy: para.baseline_policy,
        line_gaps: &reflowed.before_lines,
        border_group_before: para.border_group_before,
        block: &reflowed.paragraph,
        semantics: para.semantics,
        reflow_direction: para.reflow_direction,
        reflow_allowed: false,
    });

    // A page break inside the paragraph ends the page after its line, whatever
    // widow control or keep-lines would decide. When the lines up to the break
    // do not fit, the checks below split or move the paragraph first, and the
    // continuation meets the break again.
    let multiple_line_spacing = para.spacing_context.multiple_line_spacing;
    if let Some(split_at) = forced_page_split(&para.lines)
        && pager.count_lines_that_fit_with_notes(
            &para.lines[..split_at],
            pager.cursor_y + space_before + para.content_offset_top,
            multiple_line_spacing,
        ) == split_at
    {
        render_para_split(
            para,
            body_index,
            split_at,
            space_before,
            pager,
            block_idx,
            fm,
        );
        return;
    }

    // Check if paragraph fits on current page. The note area its references
    // will demand is priced in, but not claimed: the paragraph may yet move to
    // the next page, and its notes must move with it. On `Multiple(>1.0)`
    // spacing, trailing inter-line leading below the last line does not push
    // that line onto the next page.
    let trailing_leading = para.lines.last().map_or(0.0, |last| {
        (last.height - line_page_fit_height(last, multiple_line_spacing)).max(0.0)
    });
    let total_needed = space_before + (para.content_height() - trailing_leading).max(0.0);
    let remaining = pager.available_height_for(&para.lines) - pager.cursor_y;

    if total_needed > remaining + 0.01 && pager.has_content() {
        // Paragraph doesn't fit. Decide: move whole or split.
        if para.keep_lines || para.lines.len() <= 2 {
            pager.advance_flow_before(block_idx, fm);
            if pager.stopped_at.is_some() || pager.reached_max_pages {
                return;
            }
            // Re-call with fresh page
            paginate_paragraph(para, body_index, block_idx, blocks, pager, fm);
            return;
        }

        // The lines start below any drawing the paragraph must clear, so the
        // counter has to be told where they actually begin.
        let lines_that_fit = pager.count_lines_that_fit_with_notes(
            &para.lines,
            pager.cursor_y + space_before + para.content_offset_top,
            multiple_line_spacing,
        );

        if para.widow_control && lines_that_fit < 2 {
            // Can't fit enough lines — move whole paragraph
            pager.advance_flow_before(block_idx, fm);
            if pager.stopped_at.is_some() || pager.reached_max_pages {
                return;
            }
            paginate_paragraph(para, body_index, block_idx, blocks, pager, fm);
            return;
        }

        let lines_remaining = para.lines.len() - lines_that_fit;
        if para.widow_control && lines_remaining < 2 && lines_that_fit >= 3 {
            // Would leave orphan — move one line to next page
            let split_at = lines_that_fit - 1;
            render_para_split(
                para,
                body_index,
                split_at,
                space_before,
                pager,
                block_idx,
                fm,
            );
            return;
        }

        if lines_that_fit > 0 {
            render_para_split(
                para,
                body_index,
                lines_that_fit,
                space_before,
                pager,
                block_idx,
                fm,
            );
            return;
        }

        // No lines fit (shouldn't happen since we checked has_content above)
        pager.advance_flow_before(block_idx, fm);
        if pager.stopped_at.is_some() || pager.reached_max_pages {
            return;
        }
        paginate_paragraph(para, body_index, block_idx, blocks, pager, fm);
        return;
    }

    // Paragraph fits OR we're at the top of a page
    // If it doesn't fit and we're at the top, we must split line by line
    if total_needed > pager.available_height_for(&para.lines) + 0.01 && pager.cursor_y == 0.0 {
        // Paragraph is taller than a page; split line by line
        let lines_that_fit = pager.count_lines_that_fit_with_notes(
            &para.lines,
            space_before + para.content_offset_top,
            multiple_line_spacing,
        );
        if lines_that_fit > 0 && lines_that_fit < para.lines.len() {
            render_para_split(
                para,
                body_index,
                lines_that_fit,
                space_before,
                pager,
                block_idx,
                fm,
            );
            return;
        }
    }

    // Keep with next: the first paragraph of a keep-with-next chain moves to
    // the next page unless the whole chain fits below it, as in Word. The
    // paragraphs after it follow it, so a chain no page could hold breaks
    // where the page ends.
    let first_of_chain = !block_idx
        .checked_sub(1)
        .and_then(|previous| blocks[previous].paragraph())
        .is_some_and(|previous| previous.keep_next);
    if para.keep_next && first_of_chain && pager.has_content() {
        let chain = keep_next_chain_height(para.block, block_idx, blocks, pager);
        if pager.cursor_y + space_before + chain > pager.available_height_for(&para.lines) {
            pager.advance_flow_for_chain(fm);
            if pager.reached_max_pages {
                return;
            }
        }
    }

    // Render the paragraph. The ordinary collapsed spacing remains outside
    // line metrics, but the grouped sides must bridge that priced gap.
    let applied_space_before =
        pager.space_before(para.space_before, para.spacing_context.before_autospacing);
    let border_gap = if para.border_group_before && pager.cursor_y > 0.0 {
        pager.previous_space_after + applied_space_before
    } else {
        0.0
    };
    pager.cursor_y += applied_space_before;

    if let Some(body_index) = body_index {
        let mut fragment_height = para.content_height();
        if multiple_line_spacing {
            let remaining = (pager.available_height_for(&para.lines) - pager.cursor_y).max(0.0);
            if fragment_height > remaining {
                let trailing_leading = para.lines.last().map_or(0.0, |last| {
                    (last.height - line_page_fit_height(last, true)).max(0.0)
                });
                if fragment_height - trailing_leading <= remaining + 0.01 {
                    fragment_height = remaining;
                }
            }
        }
        pager.record_body_fragment(
            body_index,
            pager.geometry.margin_left + para.indent_left,
            pager.geometry.margin_top + pager.cursor_y,
            pager.geometry.content_width() - para.indent_left - para.indent_right,
            fragment_height,
        );
    }

    if let Some(shading) = para.shading {
        pager.elements.push(PositionedElement::FilledRect {
            rect: Rect {
                x: pager.geometry.margin_left + para.indent_left,
                y: pager.geometry.margin_top + pager.cursor_y,
                width: pager.geometry.content_width() - para.indent_left - para.indent_right,
                height: para.content_height(),
            },
            color: shading,
        });
    }

    // Anchored drawings resolve against the paragraph's position, so place
    // them now that the page and the cursor are settled.
    pager.place_anchored(
        &para.anchored,
        para.paint
            .or_else(|| para.semantics.map(|semantics| semantics.paint.as_ref())),
        pager.cursor_y,
        para.indent_left,
        block_idx,
    );

    pager.accept_layers(render_paragraph_lines(
        &para.lines,
        para,
        &pager.geometry,
        pager.cursor_y,
        (true, true, border_gap),
        pager.media,
    ));
    pager.record_numbered_lines(
        &para.lines,
        para,
        pager.cursor_y + para.content_offset_top,
        true,
    );
    render_change_bar(
        para.block,
        pager.cursor_y,
        para.content_height(),
        &pager.geometry,
        pager.page_number,
        &mut pager.elements,
    );
    pager.record_comment_anchors(
        para.block,
        0..para.lines.len(),
        pager.geometry.margin_left,
        pager.geometry.margin_top + pager.cursor_y + para.content_offset_top,
    );
    pager.claim_notes(&para.lines);
    pager.cursor_y += para.content_height();
    pager.ink_bottom = pager.cursor_y;
    pager.cursor_y += para.space_after;
    pager.previous_space_after = para.space_after;
    pager.mark_content();
}

/// Height a keep-with-next chain needs below the space before its first
/// paragraph, as Word keeps it on one page: that paragraph, every following
/// paragraph that also keeps with its next, the spacing between them, and then
/// the opening of the block that ends the chain. That opening is a table's
/// first row, or the lines a paragraph's own pagination cannot leave alone at
/// the foot of a page: all of them under keep-lines or when there are two or
/// fewer, two under widow control, else one, and never past a page break
/// inside it. A page break before a block ends the chain without it, and the
/// walk stops once the chain is taller than a page.
fn keep_next_chain_height<B: LayoutBlockLike>(
    para: &ParagraphBlock,
    block_idx: usize,
    blocks: &[B],
    pager: &Pager,
) -> f64 {
    let mut height = para.content_height();
    let mut space_after = para.space_after;
    for next in &blocks[block_idx + 1..] {
        if next.page_break_before() || height > pager.content_height {
            break;
        }
        let Some(paragraph) = next.paragraph() else {
            if let Some(table) = next.table() {
                height += space_after + table.rows.first().map_or(0.0, |row| row.height);
            }
            break;
        };
        height += if pager.geometry.do_not_use_html_paragraph_auto_spacing {
            space_after + paragraph.space_before
        } else {
            space_after.max(paragraph.space_before)
        };
        let page_break = forced_page_split(&paragraph.lines);
        if paragraph.keep_next && page_break.is_none() {
            height += paragraph.content_height();
            space_after = paragraph.space_after;
            continue;
        }
        let opening = if paragraph.keep_lines || paragraph.lines.len() <= 2 {
            paragraph.lines.len()
        } else if paragraph.widow_control {
            2
        } else {
            1
        };
        let opening = page_break.map_or(opening, |split_at| opening.min(split_at));
        height += paragraph.content_offset_top
            + paragraph.lines[..opening]
                .iter()
                .map(|line| line.height)
                .sum::<f64>();
        break;
    }
    height
}

/// Return the line boundary immediately after the first page break that has a
/// continuation. A trailing page break has no following content to move.
pub(crate) fn forced_page_split(lines: &[LayoutLine]) -> Option<usize> {
    lines
        .iter()
        .position(|line| line.forced_break_after == Some(ForcedBreakKind::Page))
        .map(|index| index + 1)
        .filter(|&split_at| split_at < lines.len())
}

/// Split a paragraph at the given line index, rendering first part on current page
/// and continuing the rest on a new page (recursively if needed).
fn render_para_split(
    para: ParagraphView<'_>,
    body_index: Option<usize>,
    split_at: usize,
    space_before: f64,
    pager: &mut Pager,
    block_idx: usize,
    fm: &FontManager,
) {
    // Render lines before split on current page.
    let border_gap = if para.border_group_before && pager.cursor_y > 0.0 {
        pager.previous_space_after + space_before
    } else {
        0.0
    };
    pager.cursor_y += space_before;
    // A split paragraph anchors its drawings to where it starts.
    pager.place_anchored(
        &para.anchored,
        para.paint
            .or_else(|| para.semantics.map(|semantics| semantics.paint.as_ref())),
        pager.cursor_y,
        para.indent_left,
        block_idx,
    );
    pager.accept_layers(render_paragraph_lines(
        &para.lines[..split_at],
        para,
        &pager.geometry,
        pager.cursor_y,
        (true, false, border_gap),
        pager.media,
    ));
    pager.record_numbered_lines(
        &para.lines[..split_at],
        para,
        pager.cursor_y + para.content_offset_top,
        true,
    );
    let first_height = para.content_offset_top
        + para.lines[..split_at]
            .iter()
            .map(|line| line.height)
            .sum::<f64>();
    if let Some(body_index) = body_index {
        let mut fragment_height = first_height;
        if para.spacing_context.multiple_line_spacing {
            let remaining =
                (pager.available_height_for(&para.lines[..split_at]) - pager.cursor_y).max(0.0);
            if fragment_height > remaining {
                let trailing_leading = para.lines[..split_at].last().map_or(0.0, |last| {
                    (last.height - line_page_fit_height(last, true)).max(0.0)
                });
                if fragment_height - trailing_leading <= remaining + 0.01 {
                    fragment_height = remaining;
                }
            }
        }
        pager.record_body_fragment(
            body_index,
            pager.geometry.margin_left + para.indent_left,
            pager.geometry.margin_top + pager.cursor_y,
            pager.geometry.content_width() - para.indent_left - para.indent_right,
            fragment_height,
        );
    }
    render_change_bar(
        para.block,
        pager.cursor_y,
        first_height,
        &pager.geometry,
        pager.page_number,
        &mut pager.elements,
    );
    pager.record_comment_anchors(
        para.block,
        0..split_at,
        pager.geometry.margin_left,
        pager.geometry.margin_top + pager.cursor_y + para.content_offset_top,
    );
    // Only the lines placed on this page count toward its notes. The rest of
    // the paragraph, and any note it references, belong to the next page.
    pager.claim_notes(&para.lines[..split_at]);
    pager.ink_bottom = pager.cursor_y
        + para.content_offset_top
        + para.lines[..split_at].iter().map(|l| l.height).sum::<f64>();
    pager.mark_content();
    let explicit_page_break =
        para.lines[split_at - 1].forced_break_after == Some(ForcedBreakKind::Page);
    pager.finish_page(fm);
    if pager.reached_max_pages {
        return;
    }
    if explicit_page_break {
        pager.suppress_space_before_at_top = false;
    }

    // Handle remaining lines, which may themselves need splitting
    let remaining_lines = &para.lines[split_at..];
    let remaining_height: f64 = remaining_lines.iter().map(|l| l.height).sum();
    let ends_with_run_page_break = para.shading.is_none()
        && para.borders.is_none()
        && para.change_bar.is_none()
        && para.content_offset_top == 0.0
        && para.lines[split_at - 1].forced_break_after == Some(ForcedBreakKind::Page)
        && remaining_lines.iter().all(|line| {
            line.forced_break_after.is_none()
                && line.items.iter().all(|item| match item {
                    LineItem::Text(segment) | LineItem::Marker(segment) => segment.text.is_empty(),
                    _ => false,
                })
        });

    // Split again where the remaining lines are still too tall, or at a page
    // break among them, whichever comes first.
    let multiple_line_spacing = para.spacing_context.multiple_line_spacing;
    let remaining_trailing_leading = remaining_lines.last().map_or(0.0, |last| {
        (last.height - line_page_fit_height(last, multiple_line_spacing)).max(0.0)
    });
    let overflow_split = ((remaining_height - remaining_trailing_leading).max(0.0)
        > pager.available_height_for(remaining_lines) + 0.01)
        .then(|| pager.count_lines_that_fit_with_notes(remaining_lines, 0.0, multiple_line_spacing))
        .filter(|&fit| fit > 0 && fit < remaining_lines.len());
    let next_split = match (overflow_split, forced_page_split(remaining_lines)) {
        (Some(fit), Some(forced)) => Some(fit.min(forced)),
        (fit, forced) => fit.or(forced),
    };
    if let Some(lines_that_fit) = next_split {
        // Build a temporary paragraph with the remaining lines.
        let temp_para = ParagraphBlock {
            // The anchors were placed with the first part of the paragraph, so
            // the continuation must not place them again.
            anchored: Vec::new(),
            change_bar: para.change_bar,
            lines: remaining_lines.to_vec(),
            space_before: 0.0,
            space_after: para.space_after,
            borders: para.borders.clone().map(|mut borders| {
                borders.top = None;
                borders
            }),
            shading: para.shading,
            indent_left: para.indent_left,
            indent_right: para.indent_right,
            jc: para.jc,
            keep_next: para.keep_next,
            keep_lines: false,
            page_break_before: false,
            widow_control: para.widow_control,
            heading_level: None,
            heading_text: None,
            list: para.list,
            structure_id: para.structure_id(),
            // The continuation keeps the logical input sequence for text
            // extraction. `reflow_allowed` below prevents a second break.
            reflow: para.reflow.clone(),
            content_offset_top: 0.0,
            spacing_context: crate::block::ParagraphSpacingContext::default(),
            comment_anchors: para
                .comment_anchors
                .iter()
                .filter(|anchor| anchor.line_index >= split_at)
                .map(|anchor| crate::block::CommentAnchor {
                    line_index: anchor.line_index - split_at,
                    ..*anchor
                })
                .collect(),
            frame: None,
        };
        let continuation_paint = para
            .paint
            .or_else(|| para.semantics.map(|semantics| semantics.paint.as_ref()))
            .map(|paint| {
                let mut selected = paint.for_line_range(&para.lines, split_at..para.lines.len())?;
                selected.anchors.clear();
                Ok::<_, oxml_layout::LayoutError>(selected)
            })
            .transpose();
        let continuation_paint = match continuation_paint {
            Ok(paint) => paint,
            Err(error) => {
                pager
                    .pending_furniture_failure
                    .get_or_insert(error.to_string());
                return;
            }
        };
        render_para_split(
            ParagraphView {
                line_start: 0,
                paint: continuation_paint.as_ref(),
                baseline_policy: para.baseline_policy,
                line_gaps: &[],
                border_group_before: para.border_group_before,
                block: &temp_para,
                semantics: para.semantics,
                reflow_direction: para.reflow_direction,
                reflow_allowed: false,
            },
            body_index,
            lines_that_fit,
            0.0,
            pager,
            block_idx,
            fm,
        );
        return;
    }

    // Remaining fits on the new page
    if let Some(body_index) = body_index {
        let mut fragment_height = remaining_height;
        if multiple_line_spacing {
            let remaining = pager.available_height_for(remaining_lines).max(0.0);
            if fragment_height > remaining
                && fragment_height - remaining_trailing_leading <= remaining + 0.01
            {
                fragment_height = remaining;
            }
        }
        pager.record_body_fragment(
            body_index,
            pager.geometry.margin_left + para.indent_left,
            pager.geometry.margin_top,
            pager.geometry.content_width() - para.indent_left - para.indent_right,
            fragment_height,
        );
    }
    pager.accept_layers(render_paragraph_lines(
        remaining_lines,
        ParagraphView {
            line_start: para.line_start + split_at,
            ..para
        },
        &pager.geometry,
        0.0,
        (false, true, 0.0),
        pager.media,
    ));
    pager.record_numbered_lines(remaining_lines, para, 0.0, false);
    render_change_bar(
        para.block,
        0.0,
        remaining_height,
        &pager.geometry,
        pager.page_number,
        &mut pager.elements,
    );
    pager.record_comment_anchors(
        para.block,
        split_at..para.lines.len(),
        pager.geometry.margin_left,
        pager.geometry.margin_top,
    );
    pager.claim_notes(remaining_lines);
    pager.ink_bottom = remaining_height;
    pager.cursor_y = remaining_height + para.space_after;
    pager.previous_space_after = para.space_after;
    pager.mark_content();
    if ends_with_run_page_break {
        pager.trailing_run_page_break_before = Some(block_idx + 1);
    }
}

/// Effective page-fit height of the final line on a page.
///
/// For Word `lineRule="auto"` (`Multiple(> 1.0)`), trailing inter-line leading
/// sits below the line box and does not force the last line of a page onto the
/// next page.
fn line_page_fit_height(line: &LayoutLine, multiple_line_spacing: bool) -> f64 {
    if multiple_line_spacing {
        let natural = line.ascent + line.descent;
        if natural >= 1.0 {
            return natural.min(line.height);
        }
    }
    line.height
}

/// Exact paint authorities leave raw advances and line/font metrics unchanged.
/// Ordinary frame height and rotated text-face metrics remain separate policies.
/// Decorations and occupied container bands still use the restored line box.
fn paragraph_line_baseline(
    line: &LayoutLine,
    policy: Option<ParagraphPaintBaseline<'_>>,
) -> Option<f64> {
    let (height, central, fm) = match policy? {
        ParagraphPaintBaseline::OrdinaryFrameExact { height } => {
            return (height.is_finite() && height > 0.0).then_some(0.8 * height);
        }
        ParagraphPaintBaseline::RotatedExact {
            height,
            central,
            fm,
        } => (height, central, fm),
    };
    if !height.is_finite() || height <= 0.0 {
        return None;
    }
    fn collect(item: &LineItem, fm: &FontManager, central: &mut Option<f64>, failed: &mut bool) {
        let mut face = |font, size| match fm.metrics(font, size) {
            Ok(metrics) => {
                let value = (metrics.ascent - metrics.descent) / 2.0;
                if value.is_finite() {
                    *central = Some((*central).map_or(value, |prior| prior.max(value)));
                } else {
                    *failed = true;
                }
            }
            Err(_) => *failed = true,
        };
        match item {
            LineItem::Text(segment) | LineItem::Marker(segment) => {
                face(segment.font_id, segment.font_size)
            }
            LineItem::MultilingualText(segment) => {
                face(segment.base().font_id, segment.base().font_size)
            }
            LineItem::Tab {
                leader: Some(segment),
                ..
            } => face(segment.font_id, segment.font_size),
            LineItem::Group { group, .. } => {
                oxml_layout::walk(&group.children, &mut |element, _| match element {
                    PositionedElement::Text(run) => face(run.font_id, run.font_size),
                    PositionedElement::MultilingualText(run) => face(run.font_id, run.font_size),
                    _ => {}
                })
            }
            LineItem::Figure { item, .. } => collect(item, fm, central, failed),
            _ => {}
        }
    }
    let mut central_metric = None;
    let mut failed = false;
    for item in &line.items {
        collect(item, fm, &mut central_metric, &mut failed);
    }
    if failed {
        return None;
    }
    let central_metric = central_metric?;
    Some(0.8 * height + if central { central_metric } else { 0.0 })
}

/// Render paragraph lines as positioned elements.
#[derive(Clone, Copy, PartialEq, Eq)]
enum ReflowTextProvenanceKind {
    Text,
    Marker,
    Multilingual,
    ConditionalHyphen,
    TabLeader,
}

#[derive(Clone, Copy)]
struct ReflowTextProvenance {
    element_position: usize,
    visual_item: usize,
    kind: ReflowTextProvenanceKind,
}

#[derive(Clone, Copy)]
struct ReflowTabProvenance {
    visual_item: usize,
}

/// For each item of a line, where a field placeholder sits in the text after
/// a right, centre or decimal tab, measured from the start of the line.
fn tab_aligned_fields(items: &[LineItem]) -> Vec<Option<TabAlignedField>> {
    let mut fields = vec![None; items.len()];
    let mut x = 0.0;
    let mut index = 0;
    while index < items.len() {
        x += items[index].width();
        let LineItem::Tab { align, gap, .. } = items[index] else {
            index += 1;
            continue;
        };
        index += 1;
        if !matches!(
            align,
            TabAlign::Right | TabAlign::Center | TabAlign::Decimal
        ) {
            continue;
        }
        let end_index = items[index..]
            .iter()
            .position(|item| matches!(item, LineItem::Tab { .. }))
            .map_or(items.len(), |offset| index + offset);
        let segment = &items[index..end_index];
        let start = x;
        let end = start + segment.iter().map(LineItem::width).sum::<f64>();
        // A decimal stop aligns the first full stop, or else the end of the
        // first number. A page field is a number.
        let mut past_point = false;
        let mut in_number = false;
        for (offset, item) in segment.iter().enumerate() {
            let text = match item {
                LineItem::Text(text) => text,
                LineItem::MultilingualText(text) if text.uses_legacy_shaping() => text.base(),
                _ => continue,
            };
            if text.field_kind.is_some() || text.field_source.is_some() {
                fields[index + offset] = Some(TabAlignedField {
                    start,
                    end,
                    shift: match align {
                        TabAlign::Center => 0.5,
                        TabAlign::Decimal if past_point => 0.0,
                        _ => 1.0,
                    },
                    gap,
                });
                in_number = true;
                continue;
            }
            for ch in text.text.chars() {
                if ch == '.' || (in_number && !ch.is_ascii_digit() && ch != ',') {
                    past_point = true;
                }
                in_number |= ch.is_ascii_digit();
            }
        }
    }
    fields
}

fn render_paragraph_lines(
    lines: &[LayoutLine],
    para: ParagraphView<'_>,
    geometry: &PageGeometry,
    start_y: f64,
    fragment: (bool, bool, f64),
    media: &HashMap<MediaId, ImageData>,
) -> oxml_layout::Result<PaintLayers> {
    let mut elements = Vec::new();
    let mut policies = PaintPolicies::default();
    let mut layers = PaintLayers::default();
    let first_element = 0;
    let word_paint = para
        .paint
        .or_else(|| para.semantics.map(|semantics| semantics.paint.as_ref()));
    if word_paint.is_some_and(|paint| !paint.rows.is_empty())
        && lines.len() != para.block.lines.len()
    {
        return Err(oxml_layout::LayoutError::Layout(
            "prepainted Word rows cannot be structurally reflowed".into(),
        ));
    }
    let mut structural_count = 0usize;
    // A drawing this paragraph must clear rather than flow beside pushes its
    // first line down. `content_height` already counts the same offset.
    let mut y = start_y + para.content_offset_top;
    let (top_padding, bottom_padding) = para.borders.as_ref().map_or((0.0, 0.0), |borders| {
        (
            if fragment.0 {
                crate::block::paragraph_border_padding(borders.top.as_ref())
            } else {
                0.0
            },
            if fragment.1 {
                crate::block::paragraph_border_padding(borders.bottom.as_ref())
            } else {
                0.0
            },
        )
    });
    if let Some(borders) = &para.borders {
        render_paragraph_border_edges(
            borders,
            Rect {
                x: geometry.margin_left + para.indent_left,
                y: geometry.margin_top + y + top_padding,
                width: geometry.content_width() - para.indent_left - para.indent_right,
                height: lines.iter().map(|line| line.height).sum::<f64>()
                    + para.line_gaps.iter().take(lines.len()).sum::<f64>()
                    - top_padding
                    - bottom_padding,
            },
            fragment,
            &mut elements,
        );
    }
    for (index, framed_line) in lines.iter().enumerate() {
        let owner_line = para.line_start.checked_add(index).ok_or_else(|| {
            oxml_layout::LayoutError::Layout("paragraph paint line overflow".into())
        })?;
        y += para.line_gaps.get(index).copied().unwrap_or(0.0);
        let top = if index == 0 { top_padding } else { 0.0 };
        let bottom = if index + 1 == lines.len() {
            bottom_padding
        } else {
            0.0
        };
        let mut content_line;
        let line = if top != 0.0 || bottom != 0.0 {
            content_line = framed_line.clone();
            content_line.height -= top + bottom;
            content_line.ascent -= top;
            &content_line
        } else {
            framed_line
        };
        y += top;
        let mut text_provenance = Vec::new();
        let mut form_ranges = Vec::new();
        let project_forms = word_paint
            .is_some_and(|paint| !paint.inline_forms.is_empty() || !paint.block_forms.is_empty());
        let mut tab_provenance = Vec::new();
        let conditional_hyphens = para
            .reflow
            .as_deref()
            .map(|reflow| {
                conditional_hyphen_visual_items(&line.items, &reflow.items, para.reflow_direction)
            })
            .unwrap_or_default();
        let baseline_y = geometry.margin_top
            + y
            + paragraph_line_baseline(line, para.baseline_policy).unwrap_or(line.ascent);

        // Compute x offset based on justification. Spaces that end the line
        // hang off its visual side, outside the aligned width.
        let (hang_start, hang_end) = line.hanging_space_counts();
        let ink = hang_start..line.items.len() - hang_end;
        let hanging_left: f64 = line.items[..ink.start]
            .iter()
            .map(|item| item.width())
            .sum();
        let text_width: f64 = line.items[ink.clone()]
            .iter()
            .map(|item| item.width())
            .sum();
        let remaining_width = line.available_width - text_width;

        // For justified text (Both), compute extra space per gap
        let justify_extra =
            if para.jc == Some(Align::Justify) && !line.is_last && remaining_width > 0.0 {
                // Count inter-word gaps: spaces between items + spaces within text segments
                let gap_count = count_word_gaps(&line.items[ink.clone()]);
                if gap_count > 0 {
                    remaining_width / gap_count as f64
                } else {
                    0.0
                }
            } else {
                0.0
            };

        let x_offset = match para.jc {
            Some(Align::Center) => geometry.margin_left + line.indent_left + remaining_width / 2.0,
            Some(Align::End) => geometry.margin_left + line.indent_left + remaining_width,
            Some(Align::Justify) if !line.is_last && justify_extra > 0.0 => {
                // Justified: start from left margin (extra space distributed in gaps)
                geometry.margin_left + line.indent_left
            }
            _ => geometry.margin_left + line.indent_left,
        };

        let mut x = x_offset - hanging_left;
        let mut _accumulated_extra = 0.0;
        let tab_aligned = tab_aligned_fields(&line.items);

        for (visual_item, item) in line.items.iter().enumerate() {
            match item {
                LineItem::MultilingualText(segment) if !segment.uses_legacy_shaping() => {
                    let first = elements.len();
                    x += push_multilingual_text(
                        &mut elements,
                        &mut policies,
                        word_field_owner(word_paint, Some(segment), None)?,
                        segment,
                        x,
                        baseline_y,
                        geometry.margin_top + y,
                        line.height,
                        para.source_node(),
                        if ink.contains(&visual_item) {
                            justify_extra
                        } else {
                            0.0
                        },
                    )?;
                    let element_position = (first..elements.len())
                        .find(|position| {
                            matches!(elements[*position], PositionedElement::MultilingualText(_))
                        })
                        .expect("rich text rendering emits its positioned text");
                    if project_forms {
                        form_ranges.push((element_position, first..elements.len()));
                    }
                    text_provenance.push(ReflowTextProvenance {
                        element_position,
                        visual_item,
                        kind: ReflowTextProvenanceKind::Multilingual,
                    });
                }
                LineItem::Text(_) | LineItem::Marker(_) | LineItem::MultilingualText(_) => {
                    let seg = match item {
                        LineItem::Text(segment) | LineItem::Marker(segment) => segment,
                        LineItem::MultilingualText(segment) => segment.base(),
                        _ => unreachable!("matched a text paint owner"),
                    };
                    let adjusted_baseline = baseline_y - seg.baseline_offset;
                    // Word does not widen, underline, strike or highlight the
                    // spaces hanging past the end of a line.
                    let hanging = !ink.contains(&visual_item);

                    // For justified text, compute the extra width from spaces in this segment
                    let segment_spaces = if justify_extra > 0.0 && !hanging {
                        seg.text.chars().filter(|c| *c == ' ').count()
                    } else {
                        0
                    };
                    let segment_extra = segment_spaces as f64 * justify_extra;
                    let effective_width = seg.width + segment_extra;

                    let first_value_paint = elements.len();
                    // Render highlight background
                    if let Some(hl_color) = seg.highlight.filter(|_| !hanging) {
                        elements.push(PositionedElement::FilledRect {
                            rect: Rect {
                                x,
                                y: geometry.margin_top + y,
                                width: effective_width,
                                height: line.height,
                            },
                            color: hl_color,
                        });
                    }

                    // Render text, adjusting advances for justified text
                    let advances = if justify_extra > 0.0 && segment_spaces > 0 {
                        // Widen advances for space glyphs
                        distribute_justify_advances(&seg.text, &seg.advances, justify_extra)
                    } else {
                        seg.advances.clone()
                    };

                    let owner = match item {
                        LineItem::MultilingualText(segment) => {
                            word_field_owner(word_paint, Some(segment), None)?
                        }
                        _ => {
                            if seg.field_kind.is_some() || seg.field_source.is_some() {
                                structural_count += 1;
                            }
                            word_field_owner(word_paint, None, Some(seg))?
                        }
                    };
                    policies.emit(
                        &mut elements,
                        PositionedElement::Text(GlyphRun {
                            origin: Point {
                                x,
                                y: adjusted_baseline,
                            },
                            font_id: seg.font_id,
                            font_size: seg.font_size,
                            glyph_ids: seg.glyph_ids.clone(),
                            advances,
                            text: seg.text.clone(),
                            source: match para.source_node() {
                                Some(source_node) => seg.source.and_then(|mut source| {
                                    source.node = source_node?;
                                    Some(source)
                                }),
                                None => seg.source,
                            },
                            color: seg.color,
                            bold: seg.bold,
                            italic: seg.italic,
                            field_kind: seg.field_kind,
                            field_source: match para.source_node() {
                                Some(source_node) => {
                                    seg.field_source.and_then(|mut field_source| {
                                        field_source.node = source_node?;
                                        Some(field_source)
                                    })
                                }
                                None => seg.field_source,
                            },
                            note: seg.note,
                            note_reference_source: match para.source_node() {
                                Some(source_node) => {
                                    seg.note_reference_source.and_then(|mut source| {
                                        source.node = source_node?;
                                        Some(source)
                                    })
                                }
                                None => seg.note_reference_source,
                            },
                            tab_aligned: tab_aligned[visual_item].map(|mut field| {
                                field.start += x_offset;
                                field.end += x_offset;
                                field
                            }),
                        }),
                        owner,
                    )?;
                    text_provenance.push(ReflowTextProvenance {
                        element_position: elements.len() - 1,
                        visual_item,
                        kind: if matches!(item, LineItem::Marker(_)) {
                            ReflowTextProvenanceKind::Marker
                        } else if conditional_hyphens.contains(&visual_item) {
                            ReflowTextProvenanceKind::ConditionalHyphen
                        } else {
                            ReflowTextProvenanceKind::Text
                        },
                    });

                    // Render underline
                    if let Some(ul_style) = seg.underline.filter(|_| !hanging) {
                        let ul_y = adjusted_baseline + seg.descent * 0.3;
                        let (ul_thickness, second) =
                            crate::convert::underline_strokes(ul_style, seg.font_size);
                        elements.push(PositionedElement::Line {
                            start: Point { x, y: ul_y },
                            end: Point {
                                x: x + effective_width,
                                y: ul_y,
                            },
                            width: ul_thickness,
                            color: seg.color,
                            dash_pattern: None,
                        });
                        // Second line for double underline
                        if let Some(offset) = second {
                            let ul_y2 = ul_y + offset;
                            elements.push(PositionedElement::Line {
                                start: Point { x, y: ul_y2 },
                                end: Point {
                                    x: x + effective_width,
                                    y: ul_y2,
                                },
                                width: ul_thickness,
                                color: seg.color,
                                dash_pattern: None,
                            });
                        }
                    }

                    // Render strikethrough
                    if seg.strike && !hanging {
                        let strike_y = adjusted_baseline - seg.ascent * 0.3;
                        let strike_thickness = seg.font_size / 24.0;
                        elements.push(PositionedElement::Line {
                            start: Point { x, y: strike_y },
                            end: Point {
                                x: x + effective_width,
                                y: strike_y,
                            },
                            width: strike_thickness,
                            color: seg.color,
                            dash_pattern: None,
                        });
                    }

                    // Render double strikethrough
                    if seg.dstrike && !hanging {
                        let strike_y = adjusted_baseline - seg.ascent * 0.3;
                        let strike_thickness = seg.font_size / 24.0;
                        let gap = strike_thickness * 2.0;
                        elements.push(PositionedElement::Line {
                            start: Point {
                                x,
                                y: strike_y - gap / 2.0,
                            },
                            end: Point {
                                x: x + effective_width,
                                y: strike_y - gap / 2.0,
                            },
                            width: strike_thickness,
                            color: seg.color,
                            dash_pattern: None,
                        });
                        elements.push(PositionedElement::Line {
                            start: Point {
                                x,
                                y: strike_y + gap / 2.0,
                            },
                            end: Point {
                                x: x + effective_width,
                                y: strike_y + gap / 2.0,
                            },
                            width: strike_thickness,
                            color: seg.color,
                            dash_pattern: None,
                        });
                    }

                    if project_forms {
                        form_ranges.push((
                            text_provenance
                                .last()
                                .expect("emitted text")
                                .element_position,
                            first_value_paint..elements.len(),
                        ));
                    }

                    // Render hyperlink annotation
                    if let Some(ref url) = seg.hyperlink_url {
                        elements.push(PositionedElement::LinkAnnotation {
                            rect: Rect {
                                x,
                                y: geometry.margin_top + y,
                                width: effective_width,
                                height: line.height,
                            },
                            url: url.clone(),
                        });
                    }

                    _accumulated_extra += segment_extra;
                    x += effective_width;
                }
                LineItem::Tab { width, leader, .. } => {
                    if let Some(leader_seg) = leader {
                        // Render the pre-shaped leader text
                        elements.push(PositionedElement::Text(GlyphRun {
                            origin: Point { x, y: baseline_y },
                            font_id: leader_seg.font_id,
                            font_size: leader_seg.font_size,
                            glyph_ids: leader_seg.glyph_ids.clone(),
                            advances: leader_seg.advances.clone(),
                            text: leader_seg.text.clone(),
                            source: None,
                            color: leader_seg.color,
                            bold: leader_seg.bold,
                            italic: leader_seg.italic,
                            field_kind: None,
                            field_source: None,
                            note: None,
                            note_reference_source: None,
                            tab_aligned: None,
                        }));
                        text_provenance.push(ReflowTextProvenance {
                            element_position: elements.len() - 1,
                            visual_item,
                            kind: ReflowTextProvenanceKind::TabLeader,
                        });
                    }
                    tab_provenance.push(ReflowTabProvenance { visual_item });
                    x += width;
                }
                LineItem::Image {
                    width,
                    height,
                    media_id,
                } => {
                    let image = media.get(media_id);
                    // An inline picture stands on the baseline, as in Word.
                    let image = PositionedElement::Image {
                        rect: Rect {
                            x,
                            y: baseline_y - height,
                            width: *width,
                            height: *height,
                        },
                        data: image.map_or_else(|| Arc::from([]), |image| Arc::clone(&image.data)),
                        content_type: image
                            .map_or_else(String::new, |image| image.content_type.clone()),
                        media_id: *media_id,
                    };
                    elements.push(image);
                    x += width;
                }
                LineItem::Group {
                    width,
                    baseline,
                    group,
                    ..
                } => {
                    let mut positioned = group.clone();
                    let group_y =
                        baseline.map_or(geometry.margin_top + y, |baseline| baseline_y - baseline);
                    positioned.transform = positioned.transform.then(oxml_layout::Transform {
                        e: x,
                        f: group_y,
                        ..oxml_layout::Transform::IDENTITY
                    });
                    if let Some(annotation) = word_paint
                        .map(|paint| paint.annotation_at(owner_line, visual_item))
                        .transpose()?
                        .flatten()
                    {
                        let base_count = annotation.policies.field_count();
                        let child = PaintedElements::from_parts(
                            std::mem::take(&mut positioned.children),
                            annotation.policies.clone(),
                        )?;
                        let (roots, mut root_policies) = child
                            .wrap(PositionedElement::Group(positioned))?
                            .into_parts()?;
                        root_policies.attach_annotation(
                            &roots,
                            &[0],
                            Arc::clone(&annotation.recipe),
                            annotation.kind,
                            base_count,
                            [
                                x.to_bits(),
                                baseline_y.to_bits(),
                                (geometry.margin_top + y).to_bits(),
                                line.height.to_bits(),
                            ],
                        )?;
                        policies.append(
                            &mut elements,
                            PaintedElements::from_parts(roots, root_policies)?,
                        )?;
                    } else if let Some(row) = word_paint.and_then(|paint| {
                        paint
                            .rows
                            .iter()
                            .find(|row| row.line == owner_line && row.item == visual_item)
                    }) {
                        if row.children_len != positioned.children.len()
                            || row.behind_end > row.flow_end
                            || row.flow_end > row.children_len
                            || positioned.opacity != 1.0
                            || !positioned.effects.is_empty()
                        {
                            return Err(oxml_layout::LayoutError::Layout(
                                "invalid prepainted Word row owner".into(),
                            ));
                        }
                        let mut child = PaintedElements::from_parts(
                            std::mem::take(&mut positioned.children),
                            row.policies.clone(),
                        )?;
                        let front = child.split_off(row.flow_end)?;
                        let regular = child.split_off(row.behind_end)?;
                        let shell = PositionedElement::Group(positioned);
                        layers.behind.append(&mut child.wrap(shell.clone())?)?;
                        layers.front.append(&mut front.wrap(shell.clone())?)?;
                        policies.append(&mut elements, regular.wrap(shell)?)?;
                    } else {
                        policies.append(
                            &mut elements,
                            if word_paint.is_some() {
                                PaintedElements::non_field(vec![PositionedElement::Group(
                                    positioned,
                                )])?
                            } else {
                                PaintedElements::neutral(vec![PositionedElement::Group(
                                    positioned,
                                )])?
                            },
                        )?;
                    }
                    x += width;
                }
                LineItem::Figure {
                    item, structure_id, ..
                } => {
                    let figure = match item.as_ref() {
                        LineItem::Image {
                            width,
                            height,
                            media_id,
                        } => {
                            let image = media.get(media_id);
                            PositionedElement::Image {
                                rect: Rect {
                                    x,
                                    y: baseline_y - height,
                                    width: *width,
                                    height: *height,
                                },
                                data: image
                                    .map_or_else(|| Arc::from([]), |image| Arc::clone(&image.data)),
                                content_type: image
                                    .map_or_else(String::new, |image| image.content_type.clone()),
                                media_id: *media_id,
                            }
                        }
                        LineItem::Group {
                            baseline, group, ..
                        } => {
                            let mut positioned = group.clone();
                            let group_y = baseline
                                .map_or(geometry.margin_top + y, |baseline| baseline_y - baseline);
                            positioned.transform =
                                positioned.transform.then(oxml_layout::Transform {
                                    e: x,
                                    f: group_y,
                                    ..oxml_layout::Transform::IDENTITY
                                });
                            PositionedElement::Group(positioned)
                        }
                        _ => {
                            x += item.width();
                            continue;
                        }
                    };
                    let marked = vec![PositionedElement::MarkedContent {
                        structure: *structure_id,
                        children: vec![figure],
                    }];
                    policies.append(
                        &mut elements,
                        if word_paint.is_some() {
                            PaintedElements::non_field(marked)?
                        } else {
                            PaintedElements::neutral(marked)?
                        },
                    )?;
                    x += item.width();
                }
                _ => x += item.width(),
            }
        }

        if let Some(paint) = word_paint
            .filter(|paint| !paint.inline_forms.is_empty() || !paint.block_forms.is_empty())
        {
            for provenance in &text_provenance {
                let leaf = &elements[provenance.element_position];
                let (source, field_source, origin, advance, size, rtl) = match leaf {
                    PositionedElement::Text(run) => (
                        run.source,
                        run.field_source,
                        run.origin,
                        run.advances.iter().sum::<f64>(),
                        run.font_size,
                        false,
                    ),
                    PositionedElement::MultilingualText(run) => (
                        run.source,
                        run.field_source,
                        run.origin,
                        run.x_advances.iter().sum::<f64>(),
                        run.font_size,
                        run.direction == oxml_layout::TextDirection::RightToLeft,
                    ),
                    _ => continue,
                };
                let top = geometry.margin_top + y - origin.y;
                let left = geometry.margin_left + line.indent_left;
                let right = left + line.available_width;
                let caret_geometry = |offset: f64| {
                    let x = origin.x + offset;
                    let width = size.min((right - x).max(0.0));
                    (x >= left && width > 0.0).then_some((offset, width))
                };
                let owner = paint
                    .inline_forms
                    .iter()
                    .find(|owner| {
                        owner
                            .legacy_source
                            .is_some_and(|legacy| Some(legacy) == field_source)
                    })
                    .or_else(|| {
                        let LineItem::MultilingualText(segment) =
                            &line.items[provenance.visual_item]
                        else {
                            return None;
                        };
                        paint
                            .logical_forms
                            .binary_search_by_key(&segment.logical_index(), |(index, _)| *index)
                            .ok()
                            .map(|index| &paint.logical_forms[index].1)
                    })
                    .or_else(|| {
                        paint.inline_forms.iter().find(|owner| {
                            source.is_some_and(|source| {
                                owner.node == source.node
                                    && owner.spans.iter().any(|span| {
                                        span.start <= source.char_start
                                            && source.char_end <= span.end
                                    })
                            })
                        })
                    })
                    .or_else(|| {
                        let node = source
                            .map(|span| span.node)
                            .or(field_source.map(|field| field.node))?;
                        paint
                            .block_forms
                            .iter()
                            .find_map(|(owner, form)| (*owner == node).then_some(form))
                    });
                if let Some(owner) = owner {
                    let caret = (advance == 0.0).then(|| caret_geometry(0.0)).flatten().map(
                        |(offset, width)| {
                            (
                                offset,
                                width,
                                owner.caret.is_some_and(|(_, before)| !before),
                            )
                        },
                    );
                    if advance != 0.0 || caret.is_some() {
                        policies.attach_form_line(
                            provenance.element_position,
                            top,
                            line.height,
                            Arc::clone(owner),
                            caret,
                        )?;
                    }
                }
                if let Some(owner) = owner
                    && let Ok(index) = form_ranges
                        .binary_search_by_key(&provenance.element_position, |(position, _)| {
                            *position
                        })
                {
                    for position in form_ranges[index].1.clone() {
                        if matches!(
                            elements[position],
                            PositionedElement::FilledRect { .. } | PositionedElement::Line { .. }
                        ) {
                            policies.attach_form_decoration(position, Arc::clone(owner))?;
                        }
                    }
                }
                if let Some(source) = source {
                    for owner in &paint.inline_forms {
                        if let Some((at, before)) = owner.caret
                            && owner.node == source.node
                            && at
                                == if before {
                                    source.char_start
                                } else {
                                    source.char_end
                                }
                        {
                            let offset = if before == rtl { advance } else { 0.0 };
                            if let Some(caret) = caret_geometry(offset) {
                                policies.attach_form_line(
                                    provenance.element_position,
                                    top,
                                    line.height,
                                    Arc::clone(owner),
                                    Some((caret.0, caret.1, !before)),
                                )?;
                            }
                        }
                    }
                }
            }
        }
        if project_forms {
            policies.sort_form_lines();
        }

        let text_positions = text_provenance
            .iter()
            .map(|provenance| provenance.element_position)
            .collect::<Vec<_>>();
        if let Some(logical_elements) = para.reflow.as_deref().and_then(|reflow| {
            logical_reflow_elements(
                &elements,
                &text_provenance,
                &tab_provenance,
                &reflow.items,
                para.reflow_direction,
                para.source_node(),
            )
        }) {
            let permutation = logical_elements
                .iter()
                .map(|position| {
                    text_positions.binary_search(position).map_err(|_| {
                        oxml_layout::LayoutError::Layout("invalid logical glyph permutation".into())
                    })
                })
                .collect::<oxml_layout::Result<Vec<_>>>()?;
            policies.permute(&mut elements, &text_positions, &permutation)?;
            y += line.height + bottom;
            continue;
        }
        let mut leading = Vec::new();
        let mut logical_groups = Vec::<((u32, u32, u32), Vec<usize>)>::new();
        for position in &text_positions {
            let element = &elements[*position];
            let source = match &element {
                PositionedElement::Text(run) => run.source,
                PositionedElement::MultilingualText(run) => run.source,
                _ => None,
            };
            if let Some(source) = source {
                logical_groups.push((
                    (source.node.get(), source.char_start, source.char_end),
                    vec![*position],
                ));
            } else if let Some((_, group)) = logical_groups.last_mut() {
                group.push(*position);
            } else {
                leading.push(*position);
            }
        }
        if logical_groups.is_empty() {
            let rich_positions = text_positions
                .into_iter()
                .filter(|index| matches!(elements[*index], PositionedElement::MultilingualText(_)))
                .collect::<Vec<_>>();
            let mut logical_runs = rich_positions.to_vec();
            logical_runs.sort_by_key(|position| match &elements[*position] {
                PositionedElement::MultilingualText(run) => run.logical_index,
                _ => unreachable!("rich positions contain only multilingual text"),
            });
            let permutation = logical_runs
                .iter()
                .map(|position| {
                    rich_positions
                        .binary_search(position)
                        .expect("selected rich slot")
                })
                .collect::<Vec<_>>();
            policies.permute(&mut elements, &rich_positions, &permutation)?;
        } else {
            logical_groups.sort_by_key(|(key, _)| *key);
            let logical_elements = leading
                .into_iter()
                .chain(
                    logical_groups
                        .into_iter()
                        .flat_map(|(_, elements)| elements),
                )
                .collect::<Vec<_>>();
            let permutation = logical_elements
                .iter()
                .map(|position| {
                    text_positions
                        .binary_search(position)
                        .expect("selected logical slot")
                })
                .collect::<Vec<_>>();
            policies.permute(&mut elements, &text_positions, &permutation)?;
        }

        y += line.height;
    }

    if word_paint.is_some_and(|paint| structural_count > paint.structural_count) {
        return Err(oxml_layout::LayoutError::Layout(
            "Word structural producer count mismatch".into(),
        ));
    }
    let mut regular = PaintedElements::from_parts(elements, policies)?;
    if let Some(structure_id) = para.structure_id() {
        for position in first_element..regular.len() {
            let structure = match &regular.elements()[position] {
                PositionedElement::Text(run) if run.text.is_empty() && run.glyph_ids.is_empty() => {
                    continue;
                }
                PositionedElement::Text(_) | PositionedElement::MultilingualText(_) => {
                    Some(structure_id)
                }
                PositionedElement::MarkedContent { .. }
                | PositionedElement::LinkAnnotation { .. } => continue,
                _ => None,
            };
            let detached =
                regular.splice_at(&[], position..position + 1, &mut PaintedElements::default())?;
            let mut wrapped = detached.wrap(PositionedElement::MarkedContent {
                structure,
                children: Vec::new(),
            })?;
            regular.splice_at(&[], position..position, &mut wrapped)?;
        }
    }
    layers.regular.append(&mut regular)?;
    Ok(layers)
}

fn word_field_owner(
    paint: Option<&WordParagraphPaint>,
    segment: Option<&oxml_layout::MultilingualTextSegment>,
    plain: Option<&oxml_layout::TextSegment>,
) -> oxml_layout::Result<FieldPaintOwner> {
    let Some(paint) = paint else {
        return Ok(FieldPaintOwner::Neutral);
    };
    if paint.plain_field_policy.is_none() {
        if plain
            .is_some_and(|segment| segment.field_kind.is_some() || segment.field_source.is_some())
            || segment.is_some_and(|segment| {
                segment.base().field_kind.is_some() || segment.base().field_source.is_some()
            })
        {
            return Err(oxml_layout::LayoutError::Layout(
                "Word field lacks known producer context".into(),
            ));
        }
        return Ok(FieldPaintOwner::Word {
            kern: false,
            legacy: true,
            occurrence: None,
        });
    }
    let (kern, legacy) = if let Some(segment) = segment {
        (
            segment.kerning_override().ok_or_else(|| {
                oxml_layout::LayoutError::Layout("Word span lacks explicit shaping context".into())
            })?,
            segment.uses_legacy_shaping(),
        )
    } else {
        paint.plain_field_policy.ok_or_else(|| {
            oxml_layout::LayoutError::Layout(
                "Word plain field lacks structural producer context".into(),
            )
        })?
    };
    let occurrence = segment.and_then(|segment| {
        paint
            .field_occurrences
            .iter()
            .find_map(|(index, occurrence)| {
                (*index == segment.logical_index()).then_some(*occurrence)
            })
    });
    Ok(FieldPaintOwner::Word {
        kern,
        legacy,
        occurrence,
    })
}

fn logical_reflow_elements(
    elements: &[PositionedElement],
    provenance: &[ReflowTextProvenance],
    tabs: &[ReflowTabProvenance],
    logical_items: &[oxml_layout::InlineItem],
    base_direction: oxml_layout::TextDirection,
    source_node: Option<Option<oxml_layout::SourceNodeId>>,
) -> Option<Vec<usize>> {
    let has_source_less_text =
        provenance
            .iter()
            .any(|provenance| match &elements[provenance.element_position] {
                PositionedElement::Text(run) => run.source.is_none(),
                PositionedElement::MultilingualText(run) => run.source.is_none(),
                _ => false,
            });
    if !has_source_less_text {
        return None;
    }

    let mut used_source_less = vec![false; logical_items.len()];
    let mut ranked = Vec::with_capacity(provenance.len());
    let mut known_visual_ranks = Vec::new();
    for (visual_order, item_provenance) in provenance.iter().copied().enumerate() {
        if item_provenance.kind == ReflowTextProvenanceKind::TabLeader {
            continue;
        }
        let element = elements[item_provenance.element_position].clone();
        let (source, field_kind, note, text, rich_logical_index) = match &element {
            PositionedElement::Text(run) => (
                run.source,
                run.field_kind,
                run.note,
                run.text.as_str(),
                None,
            ),
            PositionedElement::MultilingualText(run) => (
                run.source,
                run.field_kind,
                run.note,
                run.logical_text.as_str(),
                Some(run.logical_index),
            ),
            _ => return None,
        };
        let key = if let Some(source) = source {
            logical_items.iter().enumerate().find_map(|(index, item)| {
                let item_source = normalize_reflow_source(inline_item_source(item)?, source_node)?;
                (item_source.node == source.node
                    && item_source.char_start <= source.char_start
                    && item_source.char_end >= source.char_end)
                    .then_some((index, source.char_start, source.char_end))
            })
        } else if let Some(field_kind) = field_kind {
            let exact = logical_items.iter().enumerate().position(|(index, item)| {
                !used_source_less[index]
                    && inline_item_field(item) == Some(field_kind)
                    && inline_item_note(item) == note
                    && inline_item_text(item) == Some(text)
            });
            let index = exact.or_else(|| {
                logical_items.iter().enumerate().position(|(index, item)| {
                    !used_source_less[index] && inline_item_field(item) == Some(field_kind)
                })
            })?;
            used_source_less[index] = true;
            Some((index, 0, 0))
        } else if let Some(logical_index) = rich_logical_index {
            logical_items
                .iter()
                .enumerate()
                .find(|(_, item)| {
                    matches!(
                        item,
                        oxml_layout::InlineItem::MultilingualText(segment)
                            if segment.logical_index() == logical_index
                    )
                })
                .map(|(index, _)| (index, 0, 0))
        } else if item_provenance.kind == ReflowTextProvenanceKind::ConditionalHyphen {
            conditional_hyphen_key(elements, provenance, logical_items, source_node)
        } else {
            let exact = logical_items.iter().enumerate().position(|(index, item)| {
                !used_source_less[index]
                    && source_less_item_matches(item, item_provenance.kind, field_kind, note, text)
            });
            if let Some(index) = exact {
                used_source_less[index] = true;
                Some((index, 0, 0))
            } else {
                None
            }
        }?;
        known_visual_ranks.push((item_provenance.visual_item, key.0));
        ranked.push((key, visual_order, item_provenance.element_position));
    }

    let tab_ranks = logical_tab_ranks(tabs, &known_visual_ranks, logical_items, base_direction)?;
    for (visual_order, item_provenance) in provenance.iter().copied().enumerate() {
        if item_provenance.kind != ReflowTextProvenanceKind::TabLeader {
            continue;
        }
        let logical_index = *tab_ranks.get(&item_provenance.visual_item)?;
        ranked.push((
            (logical_index, 0, 0),
            visual_order,
            item_provenance.element_position,
        ));
    }
    ranked.sort_by_key(|(key, visual_order, _)| (*key, *visual_order));
    Some(ranked.into_iter().map(|(_, _, element)| element).collect())
}

fn normalize_reflow_source(
    mut source: oxml_layout::SourceSpan,
    source_node: Option<Option<oxml_layout::SourceNodeId>>,
) -> Option<oxml_layout::SourceSpan> {
    if let Some(source_node) = source_node {
        source.node = source_node?;
    }
    Some(source)
}

fn conditional_hyphen_key(
    elements: &[PositionedElement],
    provenance: &[ReflowTextProvenance],
    logical_items: &[oxml_layout::InlineItem],
    source_node: Option<Option<oxml_layout::SourceNodeId>>,
) -> Option<(usize, u32, u32)> {
    logical_items
        .iter()
        .enumerate()
        .filter_map(|(index, item)| {
            let segment = match item {
                oxml_layout::InlineItem::HyphenatedText { segment, .. } => segment,
                oxml_layout::InlineItem::MultilingualText(segment)
                    if segment.uses_legacy_shaping() =>
                {
                    segment.base()
                }
                _ => return None,
            };
            let item_source = normalize_reflow_source(segment.source?, source_node)?;
            let prefix_end = provenance
                .iter()
                .filter_map(|provenance| match &elements[provenance.element_position] {
                    PositionedElement::Text(run) => run.source,
                    PositionedElement::MultilingualText(run) => run.source,
                    _ => None,
                })
                .filter(|source| {
                    source.node == item_source.node
                        && source.char_start >= item_source.char_start
                        && source.char_end < item_source.char_end
                })
                .map(|source| source.char_end)
                .max()?;
            Some((index, prefix_end, prefix_end))
        })
        .max()
}

fn conditional_hyphen_visual_items(
    line_items: &[LineItem],
    logical_items: &[oxml_layout::InlineItem],
    base_direction: oxml_layout::TextDirection,
) -> Vec<usize> {
    line_items
        .iter()
        .enumerate()
        .filter_map(|(index, item)| {
            let hyphen = match item {
                LineItem::Text(hyphen) => hyphen,
                LineItem::MultilingualText(hyphen) if hyphen.uses_legacy_shaping() => hyphen.base(),
                _ => return None,
            };
            if hyphen.text != "-"
                || hyphen.source.is_some()
                || hyphen.field_kind.is_some()
                || hyphen.note.is_some()
            {
                return None;
            }
            logical_items
                .iter()
                .filter_map(|item| match item {
                    oxml_layout::InlineItem::HyphenatedText { segment, .. } => Some(segment),
                    oxml_layout::InlineItem::MultilingualText(segment)
                        if segment.uses_legacy_shaping() =>
                    {
                        Some(segment.base())
                    }
                    _ => None,
                })
                .any(|segment| {
                    let direction = match segment.direction {
                        oxml_layout::TextDirection::Auto => {
                            inferred_text_direction(&segment.text).unwrap_or(base_direction)
                        }
                        direction => direction,
                    };
                    let prefix_index = match direction {
                        oxml_layout::TextDirection::RightToLeft => index.checked_add(1),
                        oxml_layout::TextDirection::LeftToRight => index.checked_sub(1),
                        oxml_layout::TextDirection::Auto => unreachable!("Auto was resolved"),
                    };
                    let Some(prefix_source) = prefix_index
                        .and_then(|prefix_index| line_items.get(prefix_index))
                        .and_then(line_item_source)
                    else {
                        return false;
                    };
                    segment.source.is_some_and(|source| {
                        prefix_source.node == source.node
                            && prefix_source.char_start >= source.char_start
                            && prefix_source.char_end < source.char_end
                    })
                })
                .then_some(index)
        })
        .collect()
}

fn inferred_text_direction(text: &str) -> Option<oxml_layout::TextDirection> {
    for character in text.chars() {
        if character == '\u{200e}' {
            return Some(oxml_layout::TextDirection::LeftToRight);
        }
        if character == '\u{200f}' {
            return Some(oxml_layout::TextDirection::RightToLeft);
        }
        if !character.is_alphabetic() {
            continue;
        }
        return Some(
            if matches!(
                character as u32,
                0x0590..=0x08ff | 0xfb1d..=0xfdff | 0xfe70..=0xfeff
            ) {
                oxml_layout::TextDirection::RightToLeft
            } else {
                oxml_layout::TextDirection::LeftToRight
            },
        );
    }
    None
}

fn line_item_source(item: &LineItem) -> Option<oxml_layout::SourceSpan> {
    match item {
        LineItem::Text(segment) | LineItem::Marker(segment) => segment.source,
        LineItem::MultilingualText(segment) => segment.base().source,
        _ => None,
    }
}

fn source_less_item_matches(
    item: &oxml_layout::InlineItem,
    kind: ReflowTextProvenanceKind,
    field_kind: Option<oxml_layout::FieldKind>,
    note: Option<oxml_layout::NoteRef>,
    text: &str,
) -> bool {
    let segment = match (kind, item) {
        (ReflowTextProvenanceKind::Marker, oxml_layout::InlineItem::Marker(segment))
        | (ReflowTextProvenanceKind::Text, oxml_layout::InlineItem::Text(segment)) => segment,
        _ => return false,
    };
    segment.source.is_none()
        && segment.field_kind == field_kind
        && segment.note == note
        && segment.text == text
}

fn logical_tab_ranks(
    tabs: &[ReflowTabProvenance],
    known_visual_ranks: &[(usize, usize)],
    logical_items: &[oxml_layout::InlineItem],
    base_direction: oxml_layout::TextDirection,
) -> Option<HashMap<usize, usize>> {
    if tabs.is_empty() {
        return Some(HashMap::new());
    }
    let logical_tabs = logical_items
        .iter()
        .enumerate()
        .filter_map(|(index, item)| matches!(item, oxml_layout::InlineItem::Tab).then_some(index))
        .collect::<Vec<_>>();
    if logical_tabs.len() < tabs.len() {
        return None;
    }
    let mut known = known_visual_ranks.to_vec();
    known.sort_unstable_by_key(|(visual_item, _)| *visual_item);
    let default_ascending = known
        .windows(2)
        .find_map(|pair| (pair[0].1 != pair[1].1).then_some(pair[0].1 < pair[1].1))
        .unwrap_or(base_direction != oxml_layout::TextDirection::RightToLeft);
    let mut result = HashMap::new();
    let mut used = Vec::new();
    let mut cursor = 0usize;
    while cursor < tabs.len() {
        let start = cursor;
        while cursor + 1 < tabs.len()
            && tabs[cursor + 1].visual_item == tabs[cursor].visual_item + 1
        {
            cursor += 1;
        }
        let group = &tabs[start..=cursor];
        let left = known
            .iter()
            .rev()
            .find(|(visual_item, _)| *visual_item < group[0].visual_item)
            .map(|(_, logical_index)| *logical_index);
        let right = known
            .iter()
            .find(|(visual_item, _)| *visual_item > group[group.len() - 1].visual_item)
            .map(|(_, logical_index)| *logical_index);
        let ascending = match (left, right) {
            (Some(left), Some(right)) if left != right => left < right,
            _ => default_ascending,
        };
        let mut candidates = logical_tabs
            .iter()
            .copied()
            .filter(|index| !used.contains(index))
            .filter(|index| match (left, right, ascending) {
                (Some(left), Some(right), true) => *index > left && *index < right,
                (Some(left), Some(right), false) => *index < left && *index > right,
                (Some(left), None, true) => *index > left,
                (Some(left), None, false) => *index < left,
                (None, Some(right), true) => *index < right,
                (None, Some(right), false) => *index > right,
                (None, None, _) => true,
            })
            .collect::<Vec<_>>();
        candidates.sort_unstable();
        let count = group.len();
        if candidates.len() < count {
            return None;
        }
        let mut selected = match (left, right, ascending) {
            (None, Some(_), true) | (Some(_), None, false) => {
                candidates.split_off(candidates.len() - count)
            }
            (None, Some(_), false) | (Some(_), None, true) | (None, None, _) => {
                candidates.into_iter().take(count).collect()
            }
            (Some(_), Some(_), _) => candidates.into_iter().take(count).collect(),
        };
        if !ascending {
            selected.reverse();
        }
        for (tab, logical_index) in group.iter().zip(selected) {
            used.push(logical_index);
            result.insert(tab.visual_item, logical_index);
        }
        cursor += 1;
    }
    Some(result)
}

fn inline_item_source(item: &oxml_layout::InlineItem) -> Option<oxml_layout::SourceSpan> {
    match item {
        oxml_layout::InlineItem::Text(segment)
        | oxml_layout::InlineItem::HyphenatedText { segment, .. }
        | oxml_layout::InlineItem::Marker(segment) => segment.source,
        oxml_layout::InlineItem::MultilingualText(segment) => segment.base().source,
        _ => None,
    }
}

fn inline_item_field(item: &oxml_layout::InlineItem) -> Option<oxml_layout::FieldKind> {
    match item {
        oxml_layout::InlineItem::Text(segment)
        | oxml_layout::InlineItem::HyphenatedText { segment, .. }
        | oxml_layout::InlineItem::Marker(segment) => segment.field_kind,
        oxml_layout::InlineItem::MultilingualText(segment) => segment.base().field_kind,
        _ => None,
    }
}

fn inline_item_note(item: &oxml_layout::InlineItem) -> Option<oxml_layout::NoteRef> {
    match item {
        oxml_layout::InlineItem::Text(segment)
        | oxml_layout::InlineItem::HyphenatedText { segment, .. }
        | oxml_layout::InlineItem::Marker(segment) => segment.note,
        oxml_layout::InlineItem::MultilingualText(segment) => segment.base().note,
        _ => None,
    }
}

fn inline_item_text(item: &oxml_layout::InlineItem) -> Option<&str> {
    match item {
        oxml_layout::InlineItem::Text(segment)
        | oxml_layout::InlineItem::HyphenatedText { segment, .. }
        | oxml_layout::InlineItem::Marker(segment) => Some(segment.text.as_str()),
        oxml_layout::InlineItem::MultilingualText(segment) => Some(segment.text()),
        _ => None,
    }
}

fn render_change_bar(
    para: &ParagraphBlock,
    start_y: f64,
    height: f64,
    geometry: &PageGeometry,
    page_number: usize,
    elements: &mut Vec<PositionedElement>,
) {
    let Some(color) = para.change_bar else {
        return;
    };
    if !height.is_finite() || height <= 0.0 {
        return;
    }
    render_change_bar_at(
        geometry.margin_top + start_y,
        height,
        color,
        geometry,
        page_number,
        elements,
    );
}

fn render_change_bar_at(
    start_y: f64,
    height: f64,
    color: Color,
    geometry: &PageGeometry,
    _page_number: usize,
    elements: &mut Vec<PositionedElement>,
) {
    if !height.is_finite() || height <= 0.0 {
        return;
    }
    // Word draws a 0.72 pt revision change bar in the left margin (at 36 pt on
    // standard 1-inch margins, or centered in narrower margins).
    let x = if geometry.margin_left >= 12.0 {
        (geometry.margin_left / 2.0).min(36.0)
    } else {
        geometry.margin_left / 2.0
    };
    if !x.is_finite() || !start_y.is_finite() || !(start_y + height).is_finite() {
        return;
    }
    elements.push(PositionedElement::Line {
        start: Point { x, y: start_y },
        end: Point {
            x,
            y: start_y + height,
        },
        width: 0.72,
        color,
        dash_pattern: None,
    });
}

/// The same priced group height supplies frame sizing and finite qualification.
fn frame_content_height(blocks: &[ParagraphBlock], facts: &[HeaderFooterBlockSemantics]) -> f64 {
    blocks
        .iter()
        .zip(facts)
        .map(|(block, facts)| facts.flow_gap + block.content_height())
        .sum::<f64>()
        + blocks.last().map_or(0.0, |block| block.space_after)
}

/// Complete finite admission for ordinary exact-text furniture frames. This
/// observes existing shaped values only, never granting reader/source authority.
pub(super) fn ordinary_exact_frame(
    properties: &rdocx_oxml::CT_FramePr,
    blocks: &[ParagraphBlock],
    facts: &[HeaderFooterBlockSemantics],
    geometry: &PageGeometry,
) -> bool {
    let rdocx_oxml::CT_FramePr {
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
        anchor_lock,
        extra_attributes,
    } = properties;
    let (Some(width), Some(height), Some(x), Some(y)) = (*w, *h, *x, *y) else {
        return false;
    };
    let width = width.to_pt();
    let height = height.to_pt();
    if drop_cap.as_deref().is_some_and(|value| value != "none")
        || lines.is_some()
        || anchor_lock.is_some()
        || h_rule.as_deref() != Some("exact")
        || !matches!(wrap.as_deref(), None | Some("around"))
        || !matches!(h_anchor.as_deref(), None | Some("text" | "margin" | "page"))
        || !matches!(v_anchor.as_deref(), None | Some("text" | "margin" | "page"))
        || x_align.is_some()
        || y_align.is_some()
        || x.0 < 0
        || y.0 < 0
        || v_space.is_some_and(|value| value.0 != 0)
        || h_space.is_some_and(|value| value.0 != 0)
        || extra_attributes
            .iter()
            .any(|(name, _)| name != "xmlns" && !name.starts_with("xmlns:"))
        || ![width, height, geometry.page_width, geometry.page_height]
            .into_iter()
            .all(|value| value.is_finite() && value > 0.0)
        || width > geometry.page_width
        || height > geometry.page_height
        || blocks.is_empty()
        || blocks.len() != facts.len()
    {
        return false;
    }
    for (block, facts) in blocks.iter().zip(facts) {
        let Some(exact) = facts
            .frame_exact_line_height
            .filter(|height| height.is_finite() && *height > 0.0)
        else {
            return false;
        };
        if block.lines.is_empty()
            || block.borders.is_some()
            || !block.anchored.is_empty()
            || block.content_offset_top != 0.0
            || !facts.paint.anchors.is_empty()
            || !facts.paint.rows.is_empty()
            || !facts.paint.field_occurrences.is_empty()
            || !facts.paint.input_annotations.is_empty()
            || !facts.paint.line_annotations.is_empty()
            || ![
                facts.flow_gap,
                block.space_before,
                block.space_after,
                block.content_height(),
            ]
            .into_iter()
            .all(|value| value.is_finite() && value >= 0.0)
        {
            return false;
        }
        for line in &block.lines {
            if line.height != exact
                || ![
                    line.width,
                    line.ascent,
                    line.descent,
                    line.line_gap,
                    line.indent_left,
                    line.available_width,
                ]
                .into_iter()
                .all(f64::is_finite)
            {
                return false;
            }
            let mut text = false;
            for item in &line.items {
                let segment = match item {
                    LineItem::Text(segment) | LineItem::Marker(segment) => segment,
                    LineItem::MultilingualText(segment) => {
                        if !segment
                            .x_advances()
                            .iter()
                            .chain(segment.y_advances())
                            .chain(segment.x_offsets())
                            .chain(segment.y_offsets())
                            .all(|value| value.is_finite())
                        {
                            return false;
                        }
                        segment.base()
                    }
                    _ => return false,
                };
                text |= !segment.text.is_empty();
                if !segment.font_size.is_finite()
                    || segment.font_size <= 0.0
                    || ![
                        segment.width,
                        segment.ascent,
                        segment.descent,
                        segment.line_gap,
                    ]
                    .into_iter()
                    .all(f64::is_finite)
                    || !segment.advances.iter().all(|value| value.is_finite())
                    || segment.baseline_offset != 0.0
                    || segment.field_kind.is_some()
                    || segment.field_source.is_some()
                    || segment.note.is_some()
                    || segment.note_reference_source.is_some()
                    || segment.hyperlink_url.is_some()
                {
                    return false;
                }
            }
            if !text {
                return false;
            }
        }
    }
    let content_height = frame_content_height(blocks, facts);
    content_height.is_finite() && content_height <= height
}

fn parse_frame_y_align(value: &str) -> Option<AnchorAlignV> {
    match value {
        "top" => Some(AnchorAlignV::Top),
        "center" => Some(AnchorAlignV::Center),
        "bottom" => Some(AnchorAlignV::Bottom),
        "inside" => Some(AnchorAlignV::Inside),
        "outside" => Some(AnchorAlignV::Outside),
        _ => None,
    }
}

fn body_frame_rect<B: LayoutBlockLike>(
    properties: &rdocx_oxml::CT_FramePr,
    group: &[B],
    geometry: &PageGeometry,
    para_top: f64,
) -> Rect {
    let max_line_width = group
        .iter()
        .filter_map(|block| block.paragraph())
        .map(|para| {
            para.lines
                .iter()
                .map(|line| line.width)
                .fold(0.0_f64, f64::max)
        })
        .fold(0.0_f64, f64::max);
    let width = properties
        .w
        .filter(|value| value.0 > 0)
        .map(|value| value.to_pt())
        .unwrap_or_else(|| {
            if max_line_width > 0.0 {
                max_line_width
            } else {
                geometry.content_width()
            }
        })
        .max(0.0);
    let mut content_height = 0.0;
    let mut prev_space_after: f64 = 0.0;
    for (idx, block) in group.iter().enumerate() {
        if let Some(para) = block.paragraph() {
            if idx > 0 {
                content_height += prev_space_after.max(para.space_before);
            }
            content_height += para.content_height();
            prev_space_after = para.space_after;
        }
    }
    let declared = properties.h.map_or(0.0, |value| value.to_pt());
    let height = if declared == 0.0 {
        content_height
    } else {
        match properties.h_rule.as_deref() {
            Some("exact") => declared,
            Some("atLeast") | None => declared.max(content_height),
            _ => content_height,
        }
    };
    let rel_h = match properties.h_anchor.as_deref() {
        Some("margin") => ST_RelativeFromH::Margin,
        None | Some("text" | "column") => ST_RelativeFromH::Column,
        _ => ST_RelativeFromH::Page,
    };
    let rel_v = match properties.v_anchor.as_deref() {
        None | Some("margin") => ST_RelativeFromV::Margin,
        Some("text") => ST_RelativeFromV::Paragraph,
        _ => ST_RelativeFromV::Page,
    };
    Rect {
        x: resolve_anchor_h(
            rel_h,
            properties.x.map_or(0.0, |value| value.to_pt()),
            properties.x_align.as_deref().and_then(AnchorAlignH::parse),
            width,
            geometry,
            0.0,
        ),
        y: resolve_anchor_v(
            rel_v,
            properties.y.map_or(0.0, |value| value.to_pt()),
            properties.y_align.as_deref().and_then(parse_frame_y_align),
            height,
            geometry,
            para_top,
        ),
        width,
        height,
    }
}

fn body_frame_wrap_from_rect(properties: &rdocx_oxml::CT_FramePr, rect: Rect) -> PlacedWrap {
    PlacedWrap {
        rect,
        wrap: if properties.wrap.as_deref() == Some("notBeside") {
            WrapType::TopAndBottom
        } else {
            WrapType::Square
        },
        dist_top: properties.v_space.map_or(0.0, |value| value.to_pt()),
        dist_bottom: properties.v_space.map_or(0.0, |value| value.to_pt()),
        dist_left: properties.h_space.map_or(0.0, |value| value.to_pt()),
        dist_right: properties.h_space.map_or(0.0, |value| value.to_pt()),
    }
}

fn body_frame_placed_wrap<B: LayoutBlockLike>(
    properties: &rdocx_oxml::CT_FramePr,
    group: &[B],
    geometry: &PageGeometry,
    para_top: f64,
) -> PlacedWrap {
    let rect = body_frame_rect(properties, group, geometry, para_top);
    body_frame_wrap_from_rect(properties, rect)
}

fn frame_rect(
    properties: &rdocx_oxml::CT_FramePr,
    blocks: &[ParagraphBlock],
    facts: &[HeaderFooterBlockSemantics],
    geometry: &PageGeometry,
    anchor_top: f64,
) -> Rect {
    let width = properties
        .w
        .map(|value| value.to_pt())
        .unwrap_or_else(|| {
            blocks
                .iter()
                .flat_map(|block| &block.lines)
                .map(|line| line.width)
                .fold(0.0, f64::max)
        })
        .max(0.0);
    let content_height = frame_content_height(blocks, facts);
    let declared = properties.h.map_or(0.0, |value| value.to_pt());
    // MS-OE376 2.1.48(e-h): Word's defaults differ from ECMA here.
    // Imported attributes stay untouched. Zero height always means automatic.
    let height = if declared == 0.0 {
        content_height
    } else {
        match properties.h_rule.as_deref() {
            Some("exact") => declared,
            Some("atLeast") | None => declared.max(content_height),
            _ => content_height,
        }
    };
    let rel_h = match properties.h_anchor.as_deref() {
        Some("margin") => ST_RelativeFromH::Margin,
        None | Some("text" | "column") => ST_RelativeFromH::Column,
        _ => ST_RelativeFromH::Page,
    };
    let rel_v = match properties.v_anchor.as_deref() {
        None | Some("margin") => ST_RelativeFromV::Margin,
        Some("text") => ST_RelativeFromV::Paragraph,
        _ => ST_RelativeFromV::Page,
    };
    Rect {
        x: resolve_anchor_h(
            rel_h,
            properties.x.map_or(0.0, |value| value.to_pt()),
            properties.x_align.as_deref().and_then(AnchorAlignH::parse),
            width,
            geometry,
            0.0,
        ),
        y: resolve_anchor_v(
            rel_v,
            properties.y.map_or(0.0, |value| value.to_pt()),
            properties.y_align.as_deref().and_then(|value| match value {
                "top" => Some(AnchorAlignV::Top),
                "center" => Some(AnchorAlignV::Center),
                "bottom" => Some(AnchorAlignV::Bottom),
                "inside" => Some(AnchorAlignV::Inside),
                "outside" => Some(AnchorAlignV::Outside),
                _ => None,
            }),
            height,
            geometry,
            anchor_top - geometry.margin_top,
        ),
        width,
        height,
    }
}

#[allow(clippy::too_many_arguments)]
fn render_frame_blocks(
    properties: &rdocx_oxml::CT_FramePr,
    blocks: &[ParagraphBlock],
    facts: &[HeaderFooterBlockSemantics],
    rect: Rect,
    geometry: &PageGeometry,
    page_number: usize,
    media: &HashMap<MediaId, ImageData>,
) -> oxml_layout::Result<PaintLayers> {
    let mut layers = PaintLayers::default();
    let exact_frame = ordinary_exact_frame(properties, blocks, facts, geometry);
    let frame = PageGeometry {
        margin_left: rect.x,
        margin_right: geometry.page_width - rect.x - rect.width,
        margin_top: rect.y,
        ..geometry.clone()
    };
    let mut children = PaintedElements::default();
    let mut y = 0.0;
    for (paragraph, facts) in blocks.iter().zip(facts) {
        y += facts.flow_gap;
        if facts.paint.anchors.len() != paragraph.anchored.len() {
            return Err(oxml_layout::LayoutError::Layout(
                "Word anchor producer count mismatch".into(),
            ));
        }
        for (index, anchor) in paragraph.anchored.iter().enumerate() {
            let mut positioned = anchored_rect(anchor, geometry, &frame, y, paragraph.indent_left);
            // Word uses the ordinary furniture frame as the origin for page
            // offsets inside that frame. Alignment keeps its existing basis.
            if anchor.rel_h == ST_RelativeFromH::Page && anchor.align_h.is_none() {
                positioned.x += rect.x;
            }
            if anchor.rel_v == ST_RelativeFromV::Page && anchor.align_v.is_none() {
                positioned.y += rect.y;
            }
            let mut produced = anchored_elements(
                anchor,
                AnchorPaintOwner::Word(&facts.paint.anchors[index]),
                positioned,
                geometry,
                media,
            )?;
            if anchor.behind_doc {
                layers.behind.append(&mut produced)?;
            } else {
                layers.front.append(&mut produced)?;
            }
        }
        let mut painted = render_paragraph_lines(
            &paragraph.lines,
            ParagraphView {
                line_start: 0,
                paint: Some(&facts.paint),
                baseline_policy: exact_frame
                    .then_some(facts.frame_exact_line_height)
                    .flatten()
                    .map(|height| ParagraphPaintBaseline::OrdinaryFrameExact { height }),
                line_gaps: &[],
                border_group_before: false,
                block: paragraph,
                semantics: None,
                reflow_direction: facts.direction,
                reflow_allowed: true,
            },
            &frame,
            y,
            (true, true, facts.border_gap),
            media,
        )?;
        children.append(&mut painted.regular)?;
        layers.behind.append(&mut painted.behind)?;
        layers.front.append(&mut painted.front)?;
        let mut bars = Vec::new();
        render_change_bar(
            paragraph,
            rect.y + y - geometry.margin_top,
            paragraph.content_height(),
            geometry,
            page_number,
            &mut bars,
        );
        children.append(&mut PaintedElements::non_field(bars)?)?;
        y += paragraph.content_height();
    }
    layers
        .regular
        .append(&mut children.wrap(PositionedElement::Group(GroupElement {
            transform: Transform::IDENTITY,
            clip: None,
            opacity: 1.0,
            effects: Vec::new(),
            children: Vec::new(),
        }))?)?;
    Ok(layers)
}

/// Price and paint only real furniture flow. Positioned owners retain their page context.
fn render_hf_blocks(
    prepared: &PreparedFurniture,
    directions: Option<&[HeaderFooterBlockSemantics]>,
    geometry: &PageGeometry,
    page_number: usize,
    media: &HashMap<MediaId, ImageData>,
) -> oxml_layout::Result<PaintLayers> {
    let mut layers = PaintLayers::default();
    if directions.is_some_and(|facts| facts.len() != prepared.blocks.len()) {
        return Err(oxml_layout::LayoutError::Layout(
            "Word furniture owner count mismatch".into(),
        ));
    }
    let blocks = &prepared.blocks;
    for (index, para) in blocks.iter().enumerate() {
        let facts = directions.and_then(|values| values.get(index));
        let y = prepared.starts[index];
        if let Some(facts) = facts {
            match &facts.placement {
                HeaderFooterPlacement::Frame {
                    properties,
                    paragraphs,
                } => {
                    let end = index + paragraphs;
                    let frame_facts =
                        &directions.expect("frame facts accompany blocks")[index..end];
                    layers.append(&mut render_frame_blocks(
                        properties,
                        &blocks[index..end],
                        frame_facts,
                        prepared.placements[index].expect("prepared frame"),
                        geometry,
                        page_number,
                        media,
                    )?)?;
                    continue;
                }
                HeaderFooterPlacement::FrameContinuation => continue,
                HeaderFooterPlacement::TableRow {
                    table,
                    semantics,
                    row,
                } => {
                    let rect = prepared.placements[index].expect("prepared table row");
                    layers.append(&mut render_table_row(
                        &table.rows[*row],
                        semantics.rows.get(*row),
                        &table.col_widths,
                        rect.x,
                        rect.y,
                        geometry,
                        geometry,
                        page_number,
                        table.borders.as_ref(),
                        table.bidi_visual,
                        media,
                        *row == 0,
                        *row + 1 == table.rows.len(),
                    )?)?;
                    continue;
                }
                HeaderFooterPlacement::Flow => {}
            }
        }
        let border_gap = facts.map_or(0.0, |facts| facts.border_gap);
        layers.append(&mut place_cell_anchored(
            &para.anchored,
            prepared.paints.get(index).and_then(Option::as_deref),
            geometry,
            geometry,
            y - geometry.margin_top,
            para.indent_left,
            media,
        )?)?;
        layers.append(&mut render_paragraph_lines(
            &para.lines,
            ParagraphView {
                line_start: 0,
                paint: prepared.paints.get(index).and_then(Option::as_deref),
                baseline_policy: None,
                line_gaps: &prepared.before_lines[index],
                border_group_before: false,
                block: para,
                semantics: None,
                reflow_direction: facts
                    .map_or(oxml_layout::TextDirection::Auto, |facts| facts.direction),
                reflow_allowed: true,
            },
            geometry,
            y - geometry.margin_top,
            (true, true, border_gap),
            media,
        )?)?;
        let mut bars = Vec::new();
        render_change_bar(
            para,
            y - geometry.margin_top,
            prepared.block_height(index),
            geometry,
            page_number,
            &mut bars,
        );
        layers
            .regular
            .append(&mut PaintedElements::non_field(bars)?)?;
    }
    Ok(layers)
}

/// Keep a related-story table's row geometry and cell clipping in its
/// paragraph-based furniture flow. Each row is one indivisible flow line.
pub(crate) fn story_table_rows(
    table: &crate::table::TableBlock,
    semantics: &crate::block::TableSemantics,
    geometry: &PageGeometry,
    media: &HashMap<MediaId, ImageData>,
) -> oxml_layout::Result<Vec<(ParagraphBlock, WordParagraphPaint)>> {
    let local_geometry = PageGeometry {
        margin_top: 0.0,
        margin_left: 0.0,
        margin_right: 0.0,
        margin_bottom: 0.0,
        ..geometry.without_columns()
    };
    table
        .rows
        .iter()
        .enumerate()
        .map(|(index, row)| {
            let painted = render_table_row(
                row,
                semantics.rows.get(index),
                &table.col_widths,
                table.table_indent,
                0.0,
                &local_geometry,
                &local_geometry,
                1,
                table.borders.as_ref(),
                table.bidi_visual,
                media,
                index == 0,
                index + 1 == table.rows.len(),
            )?;
            let behind_end = painted.behind.len();
            let flow_end = behind_end
                .checked_add(painted.regular.len())
                .ok_or_else(|| {
                    oxml_layout::LayoutError::Layout("Word row paint length overflow".into())
                })?;
            let (children, policies) = painted.flatten()?.into_parts()?;
            let children_len = children.len();
            let line = LayoutLine {
                items: vec![LineItem::Group {
                    width: table.table_width,
                    height: row.height,
                    baseline: Some(row.height),
                    group: GroupElement {
                        transform: Transform::IDENTITY,
                        clip: None,
                        opacity: 1.0,
                        effects: Vec::new(),
                        children,
                    },
                }],
                width: table.table_width,
                ascent: row.height,
                descent: 0.0,
                line_gap: 0.0,
                height: row.height,
                indent_left: 0.0,
                available_width: table.table_width,
                is_last: true,
                forced_break_after: None,
            };
            let paragraph = crate::block::build_paragraph_block(
                vec![line],
                0.0,
                0.0,
                None,
                None,
                0.0,
                0.0,
                None,
                false,
                true,
                false,
                false,
            );
            Ok((
                paragraph,
                WordParagraphPaint {
                    rows: vec![WordRowPaint {
                        line: 0,
                        item: 0,
                        behind_end,
                        flow_end,
                        children_len,
                        policies,
                    }],
                    ..Default::default()
                },
            ))
        })
        .collect()
}

/// Render a table row.
fn render_table_row(
    row: &crate::table::TableRow,
    row_semantics: Option<&crate::block::RowSemantics>,
    _col_widths: &[f64],
    table_x: f64,
    row_y: f64,
    geometry: &PageGeometry,
    written_geometry: &PageGeometry,
    page_number: usize,
    table_borders: Option<&rdocx_oxml::table::CT_TblBorders>,
    bidi: bool,
    media: &HashMap<MediaId, ImageData>,
    draw_top_border: bool,
    draw_bottom_border: bool,
) -> oxml_layout::Result<PaintLayers> {
    if let Some(semantics) = row_semantics
        && (semantics.cells.len() != row.cells.len()
            || row
                .cells
                .iter()
                .zip(&semantics.cells)
                .any(|(cell, semantics)| {
                    cell.blocks.len() != semantics.blocks.len()
                        || cell
                            .blocks
                            .iter()
                            .zip(&semantics.blocks)
                            .any(|(block, semantics)| {
                                !matches!(
                                    (block, semantics),
                                    (
                                        crate::table::CellBlock::Paragraph(_),
                                        CellBlockSemantics::Paragraph(_)
                                    ) | (
                                        crate::table::CellBlock::Table(_),
                                        CellBlockSemantics::Table(_)
                                    )
                                )
                            })
                }))
    {
        return Err(oxml_layout::LayoutError::Layout(
            "Word table paint companion mismatch".into(),
        ));
    }
    let mut elements = Vec::new();
    let mut policies = PaintPolicies::default();
    let mut behind_elements = Vec::new();
    let mut behind_policies = PaintPolicies::default();
    let mut front_elements = Vec::new();
    let mut front_policies = PaintPolicies::default();
    let mut cell_x = table_x + row.offset_left;
    let num_cells = row.cells.len();

    for visual_idx in 0..num_cells {
        // A bidirectional row places its logically last cell first. The row's
        // own vector, the retained semantics and the structure tree stay in
        // reading order, and a left-to-right row keeps the index and the
        // arithmetic it always had.
        let cell_idx = if bidi {
            num_cells - 1 - visual_idx
        } else {
            visual_idx
        };
        let cell = &row.cells[cell_idx];
        let cell_semantics = row_semantics.and_then(|row| row.cells.get(cell_idx));
        if cell.is_vmerge_continue {
            cell_x += cell.width;
            continue;
        }
        let paint_height = cell.merged_height;
        // Render cell shading
        if let Some(ref shading) = cell.shading {
            elements.push(PositionedElement::FilledRect {
                rect: Rect {
                    x: cell_x,
                    y: row_y,
                    width: cell.width,
                    height: paint_height,
                },
                color: *shading,
            });
        }

        // Render cell borders
        render_cell_borders(
            cell_x,
            row_y,
            cell.width,
            paint_height,
            &cell.borders,
            table_borders,
            visual_idx,
            num_cells,
            cell.is_first_row,
            cell.is_last_row,
            draw_top_border,
            draw_bottom_border,
            &mut elements,
        );

        let content_element_start = elements.len();
        let behind_element_start = behind_elements.len();
        let front_element_start = front_elements.len();
        // A change bar is drawn at the page margin and an anchored drawing
        // resolves against a page frame, so both are page furniture. They are
        // collected apart from the cell's own content and appended after the
        // rotation below, or a rotated cell would carry them off the page.
        let mut cell_furniture = Vec::new();
        let mut behind_furniture = Vec::new();
        let mut behind_furniture_policies = PaintPolicies::default();
        let mut front_furniture = Vec::new();
        let mut front_furniture_policies = PaintPolicies::default();
        let mut change_bar_drawn = false;
        // The cell's own upright band, built once for a rotated cell.
        let upright_band = cell.rotation.map(|_| PageGeometry {
            margin_left: cell_x + cell.margin_left,
            margin_right: 0.0,
            page_width: cell_x + cell.width - cell.margin_right,
            ..geometry.without_columns()
        });

        let content_height = cell
            .blocks
            .iter()
            .map(crate::table::CellBlock::total_height)
            .sum::<f64>();
        // The content sits between the horizontal border bands the row
        // height includes. A rotated cell is laid out in a same-centre
        // transposed box and the result is rotated back over the cell. A
        // horizontal cell's box is the cell itself less those bands.
        let band_y = row_y + cell.border_band_top;
        let band_height = (paint_height - cell.border_band_top - cell.border_band_bottom).max(0.0);
        let (box_x, box_y, box_width, box_height) = match cell.rotation {
            Some(_) => crate::table::transposed_box(cell_x, band_y, cell.width, band_height),
            None => (cell_x, band_y, cell.width, band_height),
        };
        let v_offset = match cell.v_align {
            Some(rdocx_oxml::table::ST_VerticalJc::Center) => {
                ((box_height - cell.margin_top - content_height) / 2.0).max(0.0)
            }
            Some(rdocx_oxml::table::ST_VerticalJc::Bottom) => {
                (box_height - cell.margin_top - content_height).max(0.0)
            }
            _ => 0.0,
        };
        let mut content_y = box_y - geometry.margin_top + cell.margin_top + v_offset;
        for (block_index, block) in cell.blocks.iter().enumerate() {
            let block_semantics = cell_semantics.and_then(|cell| cell.blocks.get(block_index));
            match block {
                crate::table::CellBlock::Paragraph(paragraph) => {
                    // The space before sits above the lines, as in the body.
                    content_y += paragraph.space_before;
                    let semantics = match block_semantics {
                        Some(CellBlockSemantics::Paragraph(semantics)) => Some(semantics),
                        _ => None,
                    };
                    let cell_geometry = PageGeometry {
                        margin_left: box_x + cell.margin_left,
                        margin_right: 0.0,
                        page_width: box_x + box_width - cell.margin_right,
                        ..geometry.without_columns()
                    };
                    let painted = render_paragraph_lines(
                        &paragraph.lines,
                        ParagraphView {
                            line_start: 0,
                            paint: None,
                            baseline_policy: None,
                            line_gaps: &[],
                            border_group_before: semantics
                                .is_some_and(|value| value.border_group_before),
                            block: paragraph,
                            semantics,
                            reflow_direction: semantics
                                .map_or(oxml_layout::TextDirection::Auto, |semantics| {
                                    semantics.reflow_direction
                                }),
                            reflow_allowed: true,
                        },
                        &cell_geometry,
                        content_y,
                        (
                            true,
                            true,
                            if block_index > 0
                                && semantics.is_some_and(|value| value.border_group_before)
                            {
                                match &cell.blocks[block_index - 1] {
                                    crate::table::CellBlock::Paragraph(previous) => {
                                        previous.space_after + paragraph.space_before
                                    }
                                    crate::table::CellBlock::Table(_) => 0.0,
                                }
                            } else {
                                0.0
                            },
                        ),
                        media,
                    )?;
                    policies.append(&mut elements, painted.regular)?;
                    behind_policies.append(&mut behind_elements, painted.behind)?;
                    front_policies.append(&mut front_elements, painted.front)?;
                    // A horizontal cell keeps the interleaved painted order
                    // and the frame it always had. A rotated cell's change bar
                    // and anchored drawings are page furniture that must not
                    // turn with the text, so they are collected apart and
                    // placed against the cell's own upright row band rather
                    // than against the transposed box the text was laid out
                    // in. That band is the only page-space statement of where
                    // the cell is.
                    let rotated = cell.rotation.is_some();
                    // The upright band is built once per rotated cell rather
                    // than per paragraph, and a horizontal cell borrows the
                    // geometry it already built instead of cloning it.
                    let (furniture_y, furniture_height) = if rotated {
                        (
                            band_y - geometry.margin_top + cell.margin_top,
                            (band_height - cell.margin_top - cell.margin_bottom).max(0.0),
                        )
                    } else {
                        (content_y, paragraph.content_height())
                    };
                    let furniture_geometry = upright_band.as_ref().unwrap_or(&cell_geometry);
                    let anchored = place_cell_anchored(
                        &paragraph.anchored,
                        semantics.map(|semantics| semantics.paint.as_ref()),
                        written_geometry,
                        furniture_geometry,
                        furniture_y,
                        paragraph.indent_left,
                        media,
                    )?;
                    if rotated {
                        front_furniture_policies.append(&mut front_furniture, anchored.front)?;
                        behind_furniture_policies.append(&mut behind_furniture, anchored.behind)?;
                    } else {
                        front_policies.append(&mut front_elements, anchored.front)?;
                        behind_policies.append(&mut behind_elements, anchored.behind)?;
                    }
                    // A rotated cell's bar spans the whole row band, so it is
                    // drawn once however many revised paragraphs the cell
                    // holds. The flag records that a bar was drawn, not that a
                    // paragraph was seen, or an unrevised first paragraph
                    // would suppress the bar of a revised second one.
                    if !rotated || !change_bar_drawn {
                        render_change_bar(
                            paragraph,
                            furniture_y,
                            furniture_height,
                            geometry,
                            page_number,
                            if rotated {
                                &mut cell_furniture
                            } else {
                                &mut elements
                            },
                        );
                        change_bar_drawn |= rotated && paragraph.change_bar.is_some();
                    }
                    content_y += paragraph.content_height() + paragraph.space_after;
                }
                crate::table::CellBlock::Table(table) => {
                    let semantics = match block_semantics {
                        Some(CellBlockSemantics::Table(semantics)) => Some(semantics),
                        _ => None,
                    };
                    let nested_x = box_x + cell.margin_left + table.table_indent;
                    let mut nested_y = geometry.margin_top + content_y;
                    for (nested_row_index, nested_row) in table.rows.iter().enumerate() {
                        let nested = render_table_row(
                            nested_row,
                            semantics.and_then(|semantics| semantics.rows.get(nested_row_index)),
                            &table.col_widths,
                            nested_x,
                            nested_y,
                            geometry,
                            written_geometry,
                            page_number,
                            table.borders.as_ref(),
                            table.bidi_visual,
                            media,
                            true,
                            true,
                        )?;
                        policies.append(&mut elements, nested.regular)?;
                        behind_policies.append(&mut behind_elements, nested.behind)?;
                        front_policies.append(&mut front_elements, nested.front)?;
                        nested_y += nested_row.height;
                    }
                    content_y += table.total_height();
                }
            }
        }
        // Rotate the cell's painted content about the box centre, which is
        // the cell centre, so the transposed layout lands back in the cell.
        if let Some(degrees) = cell.rotation {
            let transform = Transform::rotate_about(
                degrees,
                cell_x + cell.width / 2.0,
                band_y + band_height / 2.0,
            );
            wrap_paint_suffix(
                &mut elements,
                &mut policies,
                content_element_start,
                transform,
                None,
                false,
            )?;
            wrap_paint_suffix(
                &mut behind_elements,
                &mut behind_policies,
                behind_element_start,
                transform,
                None,
                false,
            )?;
            wrap_paint_suffix(
                &mut front_elements,
                &mut front_policies,
                front_element_start,
                transform,
                None,
                false,
            )?;
        }
        elements.append(&mut cell_furniture);
        behind_policies.append(
            &mut behind_elements,
            PaintedElements::from_parts(behind_furniture, behind_furniture_policies)?,
        )?;
        front_policies.append(
            &mut front_elements,
            PaintedElements::from_parts(front_furniture, front_furniture_policies)?,
        )?;
        if cell.clip_content {
            let clip = Some(Path::rect(Rect {
                x: cell_x,
                y: row_y,
                width: cell.width,
                height: paint_height,
            }));
            wrap_paint_suffix(
                &mut elements,
                &mut policies,
                content_element_start,
                Transform::IDENTITY,
                clip.clone(),
                true,
            )?;
            wrap_paint_suffix(
                &mut behind_elements,
                &mut behind_policies,
                behind_element_start,
                Transform::IDENTITY,
                clip.clone(),
                false,
            )?;
            wrap_paint_suffix(
                &mut front_elements,
                &mut front_policies,
                front_element_start,
                Transform::IDENTITY,
                clip,
                false,
            )?;
        }
        cell_x += cell.width;
    }
    Ok(PaintLayers {
        behind: PaintedElements::from_parts(behind_elements, behind_policies)?,
        regular: PaintedElements::from_parts(elements, policies)?,
        front: PaintedElements::from_parts(front_elements, front_policies)?,
    })
}

fn wrap_paint_suffix(
    elements: &mut Vec<PositionedElement>,
    policies: &mut PaintPolicies,
    start: usize,
    transform: Transform,
    clip: Option<Path>,
    keep_empty: bool,
) -> oxml_layout::Result<()> {
    policies.validate(elements)?;
    let mut painted =
        PaintedElements::from_parts(std::mem::take(elements), std::mem::take(policies))?;
    let children = painted.split_off(start)?;
    if children.len() > 0 || keep_empty {
        painted.append(&mut children.wrap(PositionedElement::Group(GroupElement {
            transform,
            clip,
            opacity: 1.0,
            effects: Vec::new(),
            children: Vec::new(),
        }))?)?;
    }
    (*elements, *policies) = painted.into_parts()?;
    Ok(())
}

fn anchored_rect(
    anchor: &AnchoredDrawing,
    page: &PageGeometry,
    paragraph: &PageGeometry,
    top: f64,
    indent: f64,
) -> Rect {
    let horizontal = match anchor.rel_h {
        ST_RelativeFromH::Column | ST_RelativeFromH::Character => paragraph,
        _ => page,
    };
    Rect {
        x: resolve_anchor_h(
            anchor.rel_h,
            anchor.off_h,
            anchor.align_h,
            anchor.width,
            horizontal,
            indent,
        ),
        y: resolve_anchor_v(
            anchor.rel_v,
            anchor.off_v,
            anchor.align_v,
            anchor.height,
            page,
            paragraph.margin_top + top - page.margin_top,
        ),
        width: anchor.width,
        height: anchor.height,
    }
}

fn place_cell_anchored(
    anchors: &[AnchoredDrawing],
    paint: Option<&WordParagraphPaint>,
    page_geometry: &PageGeometry,
    cell_geometry: &PageGeometry,
    paragraph_top: f64,
    paragraph_indent: f64,
    media: &HashMap<MediaId, ImageData>,
) -> oxml_layout::Result<PaintLayers> {
    if paint.is_some_and(|paint| paint.anchors.len() != anchors.len()) {
        return Err(oxml_layout::LayoutError::Layout(
            "Word anchor producer count mismatch".into(),
        ));
    }
    let mut layers = PaintLayers::default();
    for (index, anchor) in anchors.iter().enumerate() {
        let owner = paint.map_or(AnchorPaintOwner::Neutral, |paint| {
            AnchorPaintOwner::Word(&paint.anchors[index])
        });
        let rect = anchored_rect(
            anchor,
            page_geometry,
            cell_geometry,
            paragraph_top,
            paragraph_indent,
        );
        let mut produced = anchored_elements(anchor, owner, rect, page_geometry, media)?;
        if anchor.behind_doc {
            layers.behind.append(&mut produced)?;
        } else {
            layers.front.append(&mut produced)?;
        }
    }
    Ok(layers)
}

/// Render borders for a table cell.
fn render_cell_borders(
    x: f64,
    y: f64,
    w: f64,
    h: f64,
    cell_borders: &Option<rdocx_oxml::table::CT_TblBorders>,
    table_borders: Option<&rdocx_oxml::table::CT_TblBorders>,
    cell_idx: usize,
    num_cells: usize,
    is_first_row: bool,
    is_last_row: bool,
    draw_top_border: bool,
    draw_bottom_border: bool,
    elements: &mut Vec<PositionedElement>,
) {
    // Determine effective border for each edge (cell overrides table)
    let get_edge = |cell_edge: Option<&rdocx_oxml::borders::CT_BorderEdge>,
                    table_edge: Option<&rdocx_oxml::borders::CT_BorderEdge>|
     -> Option<BorderEdge> {
        let edge = crate::table::resolved_cell_edge(cell_edge, table_edge)?;
        let thickness = edge.sz.unwrap_or(4) as f64 / 8.0; // sz is in 1/8 pt
        let color = edge
            .color
            .as_ref()
            .filter(|c| c.as_str() != "auto")
            .map(|c| Color::from_hex(c))
            .unwrap_or(Color::BLACK);
        let dash = border_dash_pattern(edge.val, thickness);
        Some((thickness, color, dash))
    };

    // Top border: use table top for first row, table insideH otherwise
    let table_top = table_borders.and_then(|b| {
        if is_first_row {
            b.top.as_ref()
        } else {
            b.inside_h.as_ref()
        }
    });
    // A horizontal border fills the band below the row boundary it sits on,
    // which the row heights reserve, rather than straddling the boundary.
    let cell_top = cell_borders.as_ref().and_then(|b| b.top.as_ref());
    if draw_top_border && let Some((thickness, color, dash_pattern)) = get_edge(cell_top, table_top)
    {
        let line_y = y + thickness / 2.0;
        elements.push(PositionedElement::Line {
            start: Point { x, y: line_y },
            end: Point {
                x: x + w,
                y: line_y,
            },
            width: thickness,
            color,
            dash_pattern,
        });
    }

    // Bottom border: use table bottom for last row, table insideH otherwise
    let table_bottom = table_borders.and_then(|b| {
        if is_last_row {
            b.bottom.as_ref()
        } else {
            b.inside_h.as_ref()
        }
    });
    let cell_bottom = cell_borders.as_ref().and_then(|b| b.bottom.as_ref());
    if draw_bottom_border
        && let Some((thickness, color, dash_pattern)) = get_edge(cell_bottom, table_bottom)
    {
        // The table's bottom band is the last row's own, so its line sits
        // inside the row. Any other bottom edge is in the next row's band.
        let line_y = if is_last_row {
            y + h - thickness / 2.0
        } else {
            y + h + thickness / 2.0
        };
        elements.push(PositionedElement::Line {
            start: Point { x, y: line_y },
            end: Point {
                x: x + w,
                y: line_y,
            },
            width: thickness,
            color,
            dash_pattern,
        });
    }

    // Left border: use table left for first cell, table insideV otherwise
    let table_left = table_borders.and_then(|b| {
        if cell_idx == 0 {
            b.left.as_ref()
        } else {
            b.inside_v.as_ref()
        }
    });
    let cell_left = cell_borders.as_ref().and_then(|b| b.left.as_ref());
    if let Some((thickness, color, dash_pattern)) = get_edge(cell_left, table_left) {
        elements.push(PositionedElement::Line {
            start: Point { x, y },
            end: Point { x, y: y + h },
            width: thickness,
            color,
            dash_pattern,
        });
    }

    // Right border: use table right for last cell, table insideV otherwise
    let table_right = table_borders.and_then(|b| {
        if cell_idx == num_cells - 1 {
            b.right.as_ref()
        } else {
            b.inside_v.as_ref()
        }
    });
    let cell_right = cell_borders.as_ref().and_then(|b| b.right.as_ref());
    if let Some((thickness, color, dash_pattern)) = get_edge(cell_right, table_right) {
        elements.push(PositionedElement::Line {
            start: Point { x: x + w, y },
            end: Point { x: x + w, y: y + h },
            width: thickness,
            color,
            dash_pattern,
        });
    }
}

/// Paragraph frames measure space to the inside edge and join corresponding
/// single or double bands. Page borders keep their separate existing geometry.
fn render_paragraph_border_edges(
    borders: &CT_PBdr,
    rect: Rect,
    fragment: (bool, bool, f64),
    elements: &mut Vec<PositionedElement>,
) {
    let top = fragment.0.then_some(borders.top.as_ref()).flatten();
    let bottom = fragment.1.then_some(borders.bottom.as_ref()).flatten();
    let left = borders.left.as_ref();
    let right = borders.right.as_ref();
    let band = crate::block::paragraph_border_width;
    let padding = crate::block::paragraph_border_padding;
    let outer_left = rect.x - 1.5 - padding(left);
    let outer_right = rect.x + rect.width + 1.5 + padding(right);
    let outer_top = rect.y - padding(top) - if top.is_none() { fragment.2 } else { 0.0 };
    let outer_bottom = rect.y + rect.height + padding(bottom);
    let inner_inset = |edge: Option<&CT_BorderEdge>, layer: usize| {
        if layer == 1 && edge.is_some_and(|edge| edge.val == ST_Border::Double) {
            band(edge) * 2.0 / 3.0
        } else {
            0.0
        }
    };
    // Horizontal bands own the corner paint, as in the independent Word frame.
    for (edge, horizontal, trailing) in [
        (left, false, false),
        (right, false, true),
        (top, true, false),
        (bottom, true, true),
    ] {
        let full_width = band(edge);
        let Some(edge) = edge.filter(|_| full_width > 0.0) else {
            continue;
        };
        let double = edge.val == ST_Border::Double;
        let width = if double { full_width / 3.0 } else { full_width };
        let color = edge
            .color
            .as_ref()
            .filter(|color| color.as_str() != "auto")
            .map(|color| Color::from_hex(color))
            .unwrap_or(Color::BLACK);
        let dash_pattern = border_dash_pattern(edge.val, width);
        for layer in 0..if double { 2 } else { 1 } {
            let offset = width / 2.0 + layer as f64 * width * 2.0;
            let (start, end) = if horizontal {
                let y = if trailing {
                    outer_bottom - offset
                } else {
                    outer_top + offset
                };
                (
                    Point {
                        x: outer_left + inner_inset(left, layer),
                        y,
                    },
                    Point {
                        x: outer_right - inner_inset(right, layer),
                        y,
                    },
                )
            } else {
                let x = if trailing {
                    outer_right - offset
                } else {
                    outer_left + offset
                };
                (
                    Point {
                        x,
                        y: outer_top + inner_inset(top, layer),
                    },
                    Point {
                        x,
                        y: outer_bottom - inner_inset(bottom, layer),
                    },
                )
            };
            elements.push(PositionedElement::Line {
                start,
                end,
                width,
                color,
                dash_pattern,
            });
        }
    }
}

/// Render paragraph border edges as positioned lines.
fn render_border_edges(
    borders: &rdocx_oxml::borders::CT_PBdr,
    x: f64,
    y: f64,
    w: f64,
    h: f64,
    elements: &mut Vec<PositionedElement>,
) {
    let render_edge = |edge: &rdocx_oxml::borders::CT_BorderEdge,
                       start: Point,
                       end: Point,
                       elements: &mut Vec<PositionedElement>| {
        // A picture border has no line to draw, so it keeps its token and
        // draws nothing, as it did when it read as `none`.
        if edge.val.is_none() || matches!(edge.val, ST_Border::Art(_)) {
            return;
        }
        let thickness = edge.sz.unwrap_or(4) as f64 / 8.0; // sz is in eighths of a point
        let color = edge
            .color
            .as_ref()
            .filter(|c| c.as_str() != "auto")
            .map(|c| Color::from_hex(c))
            .unwrap_or(Color::BLACK);
        let dash_pattern = border_dash_pattern(edge.val, thickness);

        if edge.val == ST_Border::Double {
            // Double border: emit two parallel lines
            let gap = thickness * 2.0;
            let dx = end.x - start.x;
            let dy = end.y - start.y;
            let len = (dx * dx + dy * dy).sqrt();
            let (nx, ny) = if len > 0.0 {
                (-dy / len, dx / len)
            } else {
                (0.0, 1.0)
            };
            let offset = gap / 2.0;
            elements.push(PositionedElement::Line {
                start: Point {
                    x: start.x + nx * offset,
                    y: start.y + ny * offset,
                },
                end: Point {
                    x: end.x + nx * offset,
                    y: end.y + ny * offset,
                },
                width: thickness,
                color,
                dash_pattern: None,
            });
            elements.push(PositionedElement::Line {
                start: Point {
                    x: start.x - nx * offset,
                    y: start.y - ny * offset,
                },
                end: Point {
                    x: end.x - nx * offset,
                    y: end.y - ny * offset,
                },
                width: thickness,
                color,
                dash_pattern: None,
            });
        } else {
            elements.push(PositionedElement::Line {
                start,
                end,
                width: thickness,
                color,
                dash_pattern,
            });
        }
    };

    if let Some(ref edge) = borders.top {
        let space = edge.space.unwrap_or(0) as f64;
        render_edge(
            edge,
            Point { x, y: y - space },
            Point {
                x: x + w,
                y: y - space,
            },
            elements,
        );
    }
    if let Some(ref edge) = borders.bottom {
        let space = edge.space.unwrap_or(0) as f64;
        render_edge(
            edge,
            Point {
                x,
                y: y + h + space,
            },
            Point {
                x: x + w,
                y: y + h + space,
            },
            elements,
        );
    }
    if let Some(ref edge) = borders.left {
        let space = edge.space.unwrap_or(0) as f64;
        render_edge(
            edge,
            Point { x: x - space, y },
            Point {
                x: x - space,
                y: y + h,
            },
            elements,
        );
    }
    if let Some(ref edge) = borders.right {
        let space = edge.space.unwrap_or(0) as f64;
        render_edge(
            edge,
            Point {
                x: x + w + space,
                y,
            },
            Point {
                x: x + w + space,
                y: y + h,
            },
            elements,
        );
    }
}

/// Map a border style to a dash pattern (dash_on, dash_off) in points.
/// Returns None for solid lines (Single, Thick, Double, etc.).
///
/// A style with no pattern of its own draws as the nearest one here:
/// `dashSmallGap` as `dashed` and `dashDotStroked` as `dotDash`.
fn border_dash_pattern(style: ST_Border, thickness: f64) -> Option<(f64, f64)> {
    match style {
        ST_Border::Dashed | ST_Border::DashSmallGap => Some((3.0 * thickness, 2.0 * thickness)),
        ST_Border::Dotted => Some((thickness, thickness)),
        ST_Border::DotDash | ST_Border::DotDotDash | ST_Border::DashDotStroked => {
            Some((3.0 * thickness, thickness))
        }
        _ => None,
    }
}

/// Count inter-word gap positions in a line (spaces within text segments).
fn count_word_gaps(items: &[LineItem]) -> usize {
    let mut count = 0;
    for item in items {
        match item {
            LineItem::Text(seg) | LineItem::Marker(seg) => {
                count += seg.text.chars().filter(|c| *c == ' ').count();
            }
            LineItem::MultilingualText(seg) => {
                count += seg.text().chars().filter(|c| *c == ' ').count();
            }
            LineItem::Tab { .. } => {
                count += 1;
            }
            _ => {}
        }
    }
    count
}

/// Distribute extra justify space across advances by widening space-character advances.
fn distribute_justify_advances(text: &str, advances: &[f64], extra_per_gap: f64) -> Vec<f64> {
    let chars: Vec<char> = text.chars().collect();
    let mut result = advances.to_vec();

    if chars.len() == result.len() {
        // 1:1 char-to-glyph mapping
        for (i, &ch) in chars.iter().enumerate() {
            if ch == ' ' {
                result[i] += extra_per_gap;
            }
        }
    } else {
        // Fallback: distribute evenly across all glyphs
        let total_extra = extra_per_gap * text.chars().filter(|c| *c == ' ').count() as f64;
        if !result.is_empty() {
            let per_glyph = total_extra / result.len() as f64;
            for a in &mut result {
                *a += per_glyph;
            }
        }
    }

    result
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::block::{ParagraphBlock, ParagraphSemantics};
    use oxml_layout::{LayoutLine, Underline};

    fn test_furniture_story(footer: bool) -> FurnitureStory {
        if footer {
            FurnitureStory::Footer {
                skip_exact_own_wrap: false,
            }
        } else {
            FurnitureStory::Header
        }
    }

    fn empty_media() -> MediaRegistry {
        MediaRegistry::new(&HashMap::new())
    }

    fn make_line(height: f64) -> LayoutLine {
        LayoutLine {
            items: vec![],
            width: 100.0,
            ascent: height * 0.77,
            descent: height * 0.23,
            line_gap: 0.0,
            height,
            indent_left: 0.0,
            available_width: 468.0,
            is_last: true,
            forced_break_after: None,
        }
    }

    fn make_para(line_count: usize, line_height: f64) -> ParagraphBlock {
        let mut lines = Vec::new();
        for _ in 0..line_count {
            lines.push(make_line(line_height));
        }
        ParagraphBlock {
            anchored: Vec::new(),
            change_bar: None,
            lines,
            space_before: 0.0,
            space_after: 0.0,
            borders: None,
            shading: None,
            indent_left: 0.0,
            indent_right: 0.0,
            jc: None,
            keep_next: false,
            keep_lines: false,
            page_break_before: false,
            widow_control: true,
            heading_level: None,
            heading_text: None,
            list: None,
            structure_id: None,
            reflow: None,
            content_offset_top: 0.0,
            spacing_context: crate::block::ParagraphSpacingContext::default(),
            comment_anchors: Vec::new(),
            frame: None,
        }
    }

    #[test]
    fn fx423_legacy_footer_keeps_its_frame_as_a_body_obstacle() {
        let mut frame = make_para(1, 12.0);
        frame.lines[0]
            .items
            .push(LineItem::Text(directional_test_segment(
                "frame",
                TextDirection::Auto,
                None,
                None,
            )));
        let facts = [HeaderFooterBlockSemantics {
            frame_exact_line_height: Some(12.0),
            placement: HeaderFooterPlacement::Frame {
                properties: Box::new(rdocx_oxml::CT_FramePr {
                    w: Some(rdocx_oxml::Twips(2880)),
                    h: Some(rdocx_oxml::Twips(400)),
                    x: Some(rdocx_oxml::Twips(0)),
                    y: Some(rdocx_oxml::Twips(2000)),
                    h_rule: Some("exact".into()),
                    v_anchor: Some("text".into()),
                    ..Default::default()
                }),
                paragraphs: 1,
            },
            ..Default::default()
        }];
        let geometry = PageGeometry::default();
        let fm = FontManager::new_deterministic().unwrap();
        for skip_exact_own_wrap in [false, true] {
            let prepared = prepare_furniture(
                std::slice::from_ref(&frame),
                Some(&facts),
                &geometry,
                FurnitureStory::Footer {
                    skip_exact_own_wrap,
                },
                &fm,
            )
            .unwrap();
            let [body_obstacle] = prepared.body_frame_wraps.as_slice() else {
                panic!("the footer supplies exactly one body obstacle");
            };
            assert_eq!(body_obstacle.wrap, WrapType::Square);
            assert_eq!(Some(body_obstacle.rect), prepared.placements[0]);
            assert_eq!(body_obstacle.rect.height, 20.0);
            assert_eq!(body_obstacle.rect.width, 144.0);
            assert_eq!(body_obstacle.rect.y + 20.0, geometry.page_height);
            assert_eq!(prepared.wraps.len(), usize::from(!skip_exact_own_wrap));
        }
    }

    #[test]
    fn a_page_field_after_the_first_number_does_not_move_a_decimal_stop() {
        let text = |text: &str| {
            LineItem::Text(directional_test_segment(
                text,
                TextDirection::Auto,
                None,
                None,
            ))
        };
        let field = || {
            LineItem::Text(directional_test_segment(
                "99",
                TextDirection::Auto,
                None,
                Some(oxml_layout::FieldKind::Page),
            ))
        };
        let tab = |align| LineItem::Tab {
            width: 10.0,
            leader: None,
            align,
            gap: 10.0,
        };
        let shifts = |items: &[LineItem]| {
            tab_aligned_fields(items)
                .iter()
                .flatten()
                .map(|field| field.shift)
                .collect::<Vec<_>>()
        };
        // "Page 99 of 99": the first field is the number the stop aligns,
        // the second comes after it.
        let decimal = [
            tab(TabAlign::Decimal),
            text("Page "),
            field(),
            text(" of "),
            field(),
        ];
        assert_eq!(shifts(&decimal), [1.0, 0.0]);
        let fields = tab_aligned_fields(&decimal);
        let first = fields[2].expect("the first field is aligned");
        assert!((first.start - 10.0).abs() < 1e-9);
        assert!((first.end - (10.0 + 6.0 * 13.0)).abs() < 1e-9);
        assert_eq!(
            shifts(&[tab(TabAlign::Decimal), text("1.5 p. "), field()]),
            [0.0]
        );
        assert_eq!(shifts(&[tab(TabAlign::Center), field()]), [0.5]);
        assert_eq!(
            shifts(&[tab(TabAlign::Right), text("Page "), field()]),
            [1.0]
        );
        assert!(shifts(&[tab(TabAlign::Left), field()]).is_empty());
    }

    fn directional_test_segment(
        text: &str,
        direction: TextDirection,
        source: Option<oxml_layout::SourceSpan>,
        field_kind: Option<oxml_layout::FieldKind>,
    ) -> oxml_layout::TextSegment {
        oxml_layout::TextSegment {
            text: text.to_owned(),
            direction,
            source,
            font_id: oxml_layout::FontId(0),
            font_size: 12.0,
            glyph_ids: text.chars().map(|character| character as u16).collect(),
            advances: vec![6.0; text.chars().count()],
            width: text.chars().count() as f64 * 6.0,
            ascent: 9.0,
            descent: 3.0,
            line_gap: 0.0,
            color: Color::BLACK,
            bold: false,
            italic: false,
            underline: None,
            strike: false,
            dstrike: false,
            highlight: None,
            baseline_offset: 0.0,
            hyperlink_url: None,
            field_kind,
            field_source: None,
            note: None,
            note_reference_source: None,
        }
    }

    #[test]
    fn field_only_directional_reflow_uses_the_bidi_breaker() {
        let fm = FontManager::new_deterministic().expect("bundled fonts load");
        let hebrew = directional_test_segment(
            "אבג",
            TextDirection::RightToLeft,
            None,
            Some(oxml_layout::FieldKind::Page),
        );
        let english = directional_test_segment(
            "ABC",
            TextDirection::LeftToRight,
            None,
            Some(oxml_layout::FieldKind::NumPages),
        );
        let reflow_items = vec![
            oxml_layout::InlineItem::Text(hebrew.clone()),
            oxml_layout::InlineItem::Text(english.clone()),
        ];
        let params = oxml_layout::LineBreakParams {
            available_width: 468.0,
            ..Default::default()
        };
        let lines = break_multilingual_into_lines(
            &[
                oxml_layout::InlineItem::Text(hebrew),
                oxml_layout::InlineItem::Text(english),
            ],
            &params,
            &fm,
            TextDirection::RightToLeft,
        )
        .expect("initial field-only bidi break");
        let mut paragraph = make_para(1, 12.0);
        paragraph.lines = lines;
        paragraph.reflow = Some(Box::new(crate::block::ParagraphReflow {
            items: reflow_items,
            params,
            grid_line_pitch_pt: None,
            paragraph_mark: None,
        }));
        let wrap = PlacedWrap {
            rect: Rect {
                x: 72.0,
                y: 72.0,
                width: 30.0,
                height: 20.0,
            },
            wrap: WrapType::Square,
            dist_top: 0.0,
            dist_bottom: 0.0,
            dist_left: 0.0,
            dist_right: 0.0,
        };

        let reflowed = reflow_around_wraps(
            &paragraph,
            (TextDirection::RightToLeft, None),
            &[wrap],
            0.0,
            &PageGeometry::default(),
            &fm,
            WrapReflowPolicy::Body,
        )
        .map(|result| result.map(|reflowed| reflowed.paragraph))
        .unwrap()
        .expect("wrap overlaps the field line");
        let kinds = reflowed.lines[0]
            .items
            .iter()
            .filter_map(|item| match item {
                LineItem::Text(segment) => segment.field_kind,
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(
            kinds,
            vec![
                oxml_layout::FieldKind::NumPages,
                oxml_layout::FieldKind::Page
            ]
        );
    }

    #[test]
    fn source_less_stored_field_returns_to_logical_extraction_order() {
        let source_node = oxml_layout::SourceNodeId::new(1).expect("source node");
        let hebrew_source = oxml_layout::SourceSpan {
            node: source_node,
            char_start: 0,
            char_end: 3,
        };
        let english_source = oxml_layout::SourceSpan {
            node: source_node,
            char_start: 5,
            char_end: 8,
        };
        let hebrew =
            directional_test_segment("אבג", TextDirection::RightToLeft, Some(hebrew_source), None);
        let field = directional_test_segment(
            "7",
            TextDirection::RightToLeft,
            None,
            Some(oxml_layout::FieldKind::Page),
        );
        let english = directional_test_segment(
            "ABC",
            TextDirection::LeftToRight,
            Some(english_source),
            None,
        );
        let mut paragraph = make_para(1, 12.0);
        paragraph.lines[0].items = vec![
            LineItem::Text(field.clone()),
            LineItem::Text(english.clone()),
            LineItem::Text(hebrew.clone()),
        ];
        paragraph.reflow = Some(Box::new(crate::block::ParagraphReflow {
            items: vec![
                oxml_layout::InlineItem::Text(hebrew),
                oxml_layout::InlineItem::Text(field),
                oxml_layout::InlineItem::Text(english),
            ],
            params: oxml_layout::LineBreakParams {
                available_width: 468.0,
                ..Default::default()
            },
            grid_line_pitch_pt: None,
            paragraph_mark: None,
        }));
        let mut elements = Vec::new();
        elements.extend(
            render_paragraph_lines(
                &paragraph.lines,
                ParagraphView {
                    line_start: 0,
                    paint: None,
                    baseline_policy: None,
                    line_gaps: &[],
                    border_group_before: false,
                    block: &paragraph,
                    semantics: None,
                    reflow_direction: TextDirection::RightToLeft,
                    reflow_allowed: true,
                },
                &PageGeometry::default(),
                0.0,
                (true, true, 0.0),
                &HashMap::new(),
            )
            .expect("checked paragraph paint")
            .flatten()
            .expect("checked paragraph layers")
            .into_parts()
            .expect("checked paragraph map")
            .0,
        );

        let extracted = elements
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run.text.as_str()),
                _ => None,
            })
            .collect::<String>();
        assert_eq!(extracted, "אבג7ABC");
        let origins = elements
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some((run.text.as_str(), run.origin.x)),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert!(origins[0].1 > origins[2].1, "visual origins stay unchanged");
    }

    #[test]
    fn shaped_tab_leader_preserves_source_less_marker_and_field_logical_order() {
        let source_node = oxml_layout::SourceNodeId::new(1).expect("source node");
        let hebrew_source = oxml_layout::SourceSpan {
            node: source_node,
            char_start: 0,
            char_end: 3,
        };
        let english_source = oxml_layout::SourceSpan {
            node: source_node,
            char_start: 5,
            char_end: 8,
        };
        let marker = directional_test_segment("1.", TextDirection::LeftToRight, None, None);
        let leader = directional_test_segment("...", TextDirection::Auto, None, None);
        let hebrew =
            directional_test_segment("אבג", TextDirection::RightToLeft, Some(hebrew_source), None);
        let field = directional_test_segment(
            "7",
            TextDirection::RightToLeft,
            None,
            Some(oxml_layout::FieldKind::Page),
        );
        let english = directional_test_segment(
            "ABC",
            TextDirection::LeftToRight,
            Some(english_source),
            None,
        );
        let mut paragraph = make_para(1, 12.0);
        paragraph.lines[0].items = vec![
            LineItem::Text(english.clone()),
            LineItem::Text(field.clone()),
            LineItem::Text(hebrew.clone()),
            LineItem::Tab {
                width: leader.width,
                leader: Some(leader),
                align: oxml_layout::TabAlign::Left,
                gap: 0.0,
            },
            LineItem::Marker(marker.clone()),
        ];
        paragraph.reflow = Some(Box::new(crate::block::ParagraphReflow {
            items: vec![
                oxml_layout::InlineItem::Marker(marker),
                oxml_layout::InlineItem::Tab,
                oxml_layout::InlineItem::Text(hebrew),
                oxml_layout::InlineItem::Text(field),
                oxml_layout::InlineItem::Text(english),
            ],
            params: oxml_layout::LineBreakParams {
                available_width: 468.0,
                ..Default::default()
            },
            grid_line_pitch_pt: None,
            paragraph_mark: None,
        }));

        let mut elements = Vec::new();
        elements.extend(
            render_paragraph_lines(
                &paragraph.lines,
                ParagraphView {
                    line_start: 0,
                    paint: None,
                    baseline_policy: None,
                    line_gaps: &[],
                    border_group_before: false,
                    block: &paragraph,
                    semantics: None,
                    reflow_direction: TextDirection::RightToLeft,
                    reflow_allowed: true,
                },
                &PageGeometry::default(),
                0.0,
                (true, true, 0.0),
                &HashMap::new(),
            )
            .expect("checked paragraph paint")
            .flatten()
            .expect("checked paragraph layers")
            .into_parts()
            .expect("checked paragraph map")
            .0,
        );

        let text = elements
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run.text.as_str()),
                _ => None,
            })
            .collect::<String>();
        assert_eq!(text, "1....אבג7ABC");
        let origins = elements
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some((run.text.as_str(), run.origin.x)),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert!(origins[0].1 > origins[4].1, "visual origins stay unchanged");
    }

    #[test]
    fn cached_body_and_table_bidi_sources_rebind_before_logical_extraction() {
        let cache_node = oxml_layout::SourceNodeId::new(u32::MAX).expect("cache source node");
        let hebrew_source = oxml_layout::SourceSpan {
            node: cache_node,
            char_start: 0,
            char_end: 3,
        };
        let english_source = oxml_layout::SourceSpan {
            node: cache_node,
            char_start: 3,
            char_end: 6,
        };
        let hebrew =
            directional_test_segment("אבג", TextDirection::RightToLeft, Some(hebrew_source), None);
        let transformed = directional_test_segment("ABC", TextDirection::LeftToRight, None, None);
        let english = directional_test_segment(
            "XYZ",
            TextDirection::LeftToRight,
            Some(english_source),
            None,
        );
        let leader = directional_test_segment("...", TextDirection::Auto, None, None);

        for (story, source_node) in [
            (
                "body",
                oxml_layout::SourceNodeId::new(41).expect("body source node"),
            ),
            (
                "table",
                oxml_layout::SourceNodeId::new(42).expect("table source node"),
            ),
        ] {
            let mut paragraph = make_para(1, 12.0);
            paragraph.lines[0].items = vec![
                LineItem::Text(english.clone()),
                LineItem::Text(transformed.clone()),
                LineItem::Tab {
                    width: leader.width,
                    leader: Some(leader.clone()),
                    align: oxml_layout::TabAlign::Left,
                    gap: 0.0,
                },
                LineItem::Text(hebrew.clone()),
            ];
            paragraph.reflow = Some(Box::new(crate::block::ParagraphReflow {
                items: vec![
                    oxml_layout::InlineItem::Text(hebrew.clone()),
                    oxml_layout::InlineItem::Tab,
                    oxml_layout::InlineItem::Text(transformed.clone()),
                    oxml_layout::InlineItem::Text(english.clone()),
                ],
                params: oxml_layout::LineBreakParams {
                    available_width: 468.0,
                    ..Default::default()
                },
                grid_line_pitch_pt: None,
                paragraph_mark: None,
            }));
            let semantics = ParagraphSemantics {
                paint: Arc::new(WordParagraphPaint::default()),
                tb_rl_exact_baseline: None,
                border_group_before: false,
                source_node: Some(Some(source_node)),
                structure_id: None,
                reflow_direction: TextDirection::RightToLeft,
            };
            let mut elements = Vec::new();
            elements.extend(
                render_paragraph_lines(
                    &paragraph.lines,
                    ParagraphView {
                        line_start: 0,
                        paint: None,
                        baseline_policy: None,
                        line_gaps: &[],
                        border_group_before: false,
                        block: &paragraph,
                        semantics: Some(&semantics),
                        reflow_direction: TextDirection::RightToLeft,
                        reflow_allowed: true,
                    },
                    &PageGeometry::default(),
                    0.0,
                    (true, true, 0.0),
                    &HashMap::new(),
                )
                .expect("checked paragraph paint")
                .flatten()
                .expect("checked paragraph layers")
                .into_parts()
                .expect("checked paragraph map")
                .0,
            );

            let text = elements
                .iter()
                .filter_map(|element| match element {
                    PositionedElement::Text(run) => Some(run.text.as_str()),
                    _ => None,
                })
                .collect::<String>();
            assert_eq!(text, "אבג...ABCXYZ", "{story} PDF and SVG order");
            let sourced = elements
                .iter()
                .filter_map(|element| match element {
                    PositionedElement::Text(run) => run.source,
                    _ => None,
                })
                .collect::<Vec<_>>();
            assert_eq!(sourced.len(), 2, "{story} sourced runs");
            assert!(
                sourced.iter().all(|source| source.node == source_node),
                "{story} sources must use the current story node: {sourced:?}"
            );
        }
    }

    #[test]
    fn generated_note_reference_rebinds_structural_owner_without_text_source() {
        let cache_node = oxml_layout::SourceNodeId::new(u32::MAX).unwrap();
        let rebound = oxml_layout::SourceNodeId::new(73).unwrap();
        for direction in [TextDirection::LeftToRight, TextDirection::RightToLeft] {
            let mut marker = directional_test_segment("1", direction, None, None);
            marker.note = Some(oxml_layout::NoteRef {
                stream: oxml_layout::NoteStream::Footnote,
                id: 17,
            });
            marker.note_reference_source = Some(oxml_layout::SourceSpan {
                node: cache_node,
                char_start: 3,
                char_end: 3,
            });
            let mut paragraph = make_para(1, 12.0);
            paragraph.lines[0].items = vec![LineItem::Text(marker)];
            let semantics = ParagraphSemantics {
                paint: Arc::new(WordParagraphPaint::default()),
                tb_rl_exact_baseline: None,
                border_group_before: false,
                source_node: Some(Some(rebound)),
                structure_id: None,
                reflow_direction: direction,
            };
            let mut elements = Vec::new();
            elements.extend(
                render_paragraph_lines(
                    &paragraph.lines,
                    ParagraphView {
                        line_start: 0,
                        paint: None,
                        baseline_policy: None,
                        line_gaps: &[],
                        border_group_before: false,
                        block: &paragraph,
                        semantics: Some(&semantics),
                        reflow_direction: direction,
                        reflow_allowed: false,
                    },
                    &PageGeometry::default(),
                    0.0,
                    (true, true, 0.0),
                    &HashMap::new(),
                )
                .expect("checked paragraph paint")
                .flatten()
                .expect("checked paragraph layers")
                .into_parts()
                .expect("checked paragraph map")
                .0,
            );
            let references = elements
                .iter()
                .filter_map(|element| match element {
                    PositionedElement::Text(run) if run.note.is_some() => {
                        Some((run.source, run.note_reference_source))
                    }
                    PositionedElement::MultilingualText(run) if run.note.is_some() => {
                        Some((run.source, run.note_reference_source))
                    }
                    _ => None,
                })
                .collect::<Vec<_>>();
            assert_eq!(
                references,
                vec![(
                    None,
                    Some(oxml_layout::SourceSpan {
                        node: rebound,
                        char_start: 3,
                        char_end: 3
                    })
                )]
            );
        }
    }

    #[test]
    fn furniture_anchors_keep_variant_coordinates_and_background_text_layers() {
        for (horizontal, vertical) in [
            (ST_RelativeFromH::Page, ST_RelativeFromV::Page),
            (ST_RelativeFromH::Margin, ST_RelativeFromV::Margin),
            (ST_RelativeFromH::Column, ST_RelativeFromV::Paragraph),
            (ST_RelativeFromH::Character, ST_RelativeFromV::Paragraph),
        ] {
            for border_in_front in [false, true] {
                let story = |id: u64| {
                    let mut para = make_para(1, 14.0);
                    para.indent_left = 13.0;
                    para.lines[0].items = vec![LineItem::Text(directional_test_segment(
                        "FURNITURE",
                        TextDirection::Auto,
                        None,
                        None,
                    ))];
                    for behind in [true, false] {
                        let mut anchor = wrapping_drawing(vertical);
                        anchor.rel_h = horizontal;
                        anchor.off_h = 7.0;
                        anchor.off_v = 5.0;
                        anchor.height = 200.0;
                        anchor.wrap = WrapType::None;
                        anchor.behind_doc = behind;
                        anchor.content = AnchoredContent::Image {
                            media_id: MediaId(id + u64::from(!behind)),
                        };
                        para.anchored.push(anchor);
                    }
                    let mut neighbor = make_para(1, 14.0);
                    neighbor.lines[0].items = vec![LineItem::Text(directional_test_segment(
                        "NEIGHBOR",
                        TextDirection::Auto,
                        None,
                        None,
                    ))];
                    vec![para, neighbor]
                };
                let watermark = GroupElement {
                    transform: Transform::IDENTITY,
                    clip: None,
                    opacity: 0.75,
                    effects: Vec::new(),
                    children: Vec::new(),
                };
                let hf = HeaderFooterContent {
                    header_blocks: story(10),
                    footer_blocks: story(20),
                    first_header_blocks: story(30),
                    first_footer_blocks: story(40),
                    even_header_blocks: story(50),
                    even_footer_blocks: story(60),
                    even_headers_active: true,
                    watermark: Some(watermark.clone()),
                    first_watermark: Some(watermark.clone()),
                    even_watermark: Some(watermark),
                };
                let mut geometry = PageGeometry::default();
                let mut edge = CT_BorderEdge::new(ST_Border::Single);
                edge.color = Some("123456".into());
                edge.sz = Some(8);
                geometry.page_borders = Some(PageBorderFrame {
                    display: ST_PageBorderDisplay::AllPages,
                    offset_from: ST_PageBorderOffset::Page,
                    in_front: border_in_front,
                    edges: CT_PBdr {
                        top: Some(edge),
                        ..Default::default()
                    },
                });
                let mut blocks = Vec::new();
                for page in 0..3 {
                    let mut para = make_para(1, 14.0);
                    para.page_break_before = page > 0;
                    para.lines[0].items = vec![LineItem::Text(directional_test_segment(
                        "BODY",
                        TextDirection::Auto,
                        None,
                        None,
                    ))];
                    blocks.push(LayoutBlock::Paragraph(para));
                }
                let (pages, _) = paginate(
                    &blocks,
                    geometry.clone(),
                    Some(&hf),
                    true,
                    &FontManager::new(),
                    &empty_media(),
                    &NoteRegistry::default(),
                );
                assert_eq!(pages.len(), 3);
                for (page_index, page) in pages.iter().enumerate() {
                    let (header, footer) = match page_index {
                        0 => (30, 40),
                        1 => (50, 60),
                        _ => (10, 20),
                    };
                    let mut images = Vec::new();
                    let mut text = Vec::new();
                    for (index, element) in page.elements.iter().enumerate() {
                        oxml_layout::walk(std::slice::from_ref(element), &mut |element, _| {
                            match element {
                                PositionedElement::Image { media_id, rect, .. } => {
                                    images.push((index, media_id.0, *rect))
                                }
                                PositionedElement::Text(_)
                                | PositionedElement::MultilingualText(_) => text.push(index),
                                _ => {}
                            }
                        });
                    }
                    assert_eq!(
                        images.iter().map(|(_, id, _)| *id).collect::<Vec<_>>(),
                        [header, footer, header + 1, footer + 1]
                    );
                    let watermark=page.elements.iter().position(|element| matches!(element,PositionedElement::Group(group) if group.opacity==0.75)).unwrap();
                    assert!(watermark < images[0].0);
                    assert!(images[1].0 < *text.iter().min().unwrap());
                    assert!(*text.iter().max().unwrap() < images[2].0);
                    let border=page.elements.iter().position(|element| matches!(element,PositionedElement::Line {color,..} if *color == Color::from_hex("123456"))).unwrap();
                    if border_in_front {
                        assert!(images[3].0 < border);
                    } else {
                        assert!(border < watermark);
                    }
                    for (_, id, rect) in &images {
                        let story_top = if *id == header || *id == header + 1 {
                            geometry.header_distance
                        } else {
                            geometry.page_height - geometry.footer_distance - 28.0
                        };
                        let x = match horizontal {
                            ST_RelativeFromH::Page => 7.0,
                            ST_RelativeFromH::Margin | ST_RelativeFromH::Column => {
                                geometry.margin_left + 7.0
                            }
                            _ => geometry.margin_left + 13.0 + 7.0,
                        };
                        let y = match vertical {
                            ST_RelativeFromV::Page => 5.0,
                            ST_RelativeFromV::Margin => geometry.margin_top + 5.0,
                            _ => story_top + 5.0,
                        };
                        assert_eq!(rect.x, x);
                        assert_eq!(rect.y, y);
                    }
                }
            }
        }
    }

    #[test]
    fn cached_header_hyphen_and_leader_rebind_before_logical_extraction() {
        let cache_node = oxml_layout::SourceNodeId::new(u32::MAX).expect("cache source node");
        let rebound = oxml_layout::SourceNodeId::new(73).expect("header source node");
        let hebrew_source = oxml_layout::SourceSpan {
            node: cache_node,
            char_start: 0,
            char_end: 3,
        };
        let word_source = oxml_layout::SourceSpan {
            node: cache_node,
            char_start: 3,
            char_end: 17,
        };
        let prefix_source = oxml_layout::SourceSpan {
            node: cache_node,
            char_start: 3,
            char_end: 8,
        };
        let hebrew =
            directional_test_segment("אבג", TextDirection::RightToLeft, Some(hebrew_source), None);
        let word = directional_test_segment(
            "representation",
            TextDirection::LeftToRight,
            Some(word_source),
            None,
        );
        let prefix = directional_test_segment(
            "repre",
            TextDirection::LeftToRight,
            Some(prefix_source),
            None,
        );
        let hyphen = directional_test_segment("-", TextDirection::LeftToRight, None, None);
        let leader = directional_test_segment("...", TextDirection::Auto, None, None);
        let mut paragraph = make_para(1, 12.0);
        paragraph.lines[0].items = vec![
            LineItem::Text(prefix),
            LineItem::Text(hyphen),
            LineItem::Tab {
                width: leader.width,
                leader: Some(leader),
                align: oxml_layout::TabAlign::Left,
                gap: 0.0,
            },
            LineItem::Text(hebrew.clone()),
        ];
        paragraph.reflow = Some(Box::new(crate::block::ParagraphReflow {
            items: vec![
                oxml_layout::InlineItem::Text(hebrew),
                oxml_layout::InlineItem::Tab,
                oxml_layout::InlineItem::HyphenatedText {
                    segment: word,
                    language: "en-US".to_owned(),
                },
            ],
            params: oxml_layout::LineBreakParams {
                available_width: 468.0,
                ..Default::default()
            },
            grid_line_pitch_pt: None,
            paragraph_mark: None,
        }));
        let semantics = ParagraphSemantics {
            paint: Arc::new(WordParagraphPaint::default()),
            tb_rl_exact_baseline: None,
            border_group_before: false,
            source_node: Some(Some(rebound)),
            structure_id: None,
            reflow_direction: TextDirection::RightToLeft,
        };
        let mut elements = Vec::new();
        elements.extend(
            render_paragraph_lines(
                &paragraph.lines,
                ParagraphView {
                    line_start: 0,
                    paint: None,
                    baseline_policy: None,
                    line_gaps: &[],
                    border_group_before: false,
                    block: &paragraph,
                    semantics: Some(&semantics),
                    reflow_direction: TextDirection::RightToLeft,
                    reflow_allowed: true,
                },
                &PageGeometry::default(),
                0.0,
                (true, true, 0.0),
                &HashMap::new(),
            )
            .expect("checked paragraph paint")
            .flatten()
            .expect("checked paragraph layers")
            .into_parts()
            .expect("checked paragraph map")
            .0,
        );

        let text = elements
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run.text.as_str()),
                _ => None,
            })
            .collect::<String>();
        assert_eq!(text, "אבג...repre-", "PDF and SVG consume logical order");
        assert!(
            elements
                .iter()
                .filter_map(|element| match element {
                    PositionedElement::Text(run) => run.source,
                    _ => None,
                })
                .all(|source| source.node == rebound),
            "all cached header sources rebind to the current header node"
        );
    }

    #[test]
    fn selected_conditional_hyphen_keeps_hybrid_pdf_and_svg_text_logical_with_or_without_a_leader()
    {
        let source_node = oxml_layout::SourceNodeId::new(1).expect("source node");
        let hebrew_source = oxml_layout::SourceSpan {
            node: source_node,
            char_start: 0,
            char_end: 3,
        };
        let word_source = oxml_layout::SourceSpan {
            node: source_node,
            char_start: 3,
            char_end: 17,
        };
        let prefix_source = oxml_layout::SourceSpan {
            node: source_node,
            char_start: 3,
            char_end: 8,
        };
        let mut fm = FontManager::new_deterministic().expect("bundled fonts load");
        let mut hebrew_base =
            directional_test_segment("אבג", TextDirection::RightToLeft, Some(hebrew_source), None);
        hebrew_base.font_id = fm
            .resolve_font_for_text(None, false, false, "אבג")
            .expect("Hebrew fallback font");
        let hebrew = fm
            .shape_multilingual_text(
                hebrew_base,
                Some("he-IL"),
                TextDirection::RightToLeft,
                false,
            )
            .expect("Hebrew uses rich shaping")
            .remove(0);
        let field = directional_test_segment(
            "7",
            TextDirection::RightToLeft,
            None,
            Some(oxml_layout::FieldKind::Page),
        );
        let word = directional_test_segment(
            "representation",
            TextDirection::LeftToRight,
            Some(word_source),
            None,
        );
        let prefix = directional_test_segment(
            "repre",
            TextDirection::LeftToRight,
            Some(prefix_source),
            None,
        );
        let hyphen = directional_test_segment("-", TextDirection::LeftToRight, None, None);
        let leader = directional_test_segment("...", TextDirection::Auto, None, None);

        for with_leader in [false, true] {
            let mut visual_items = vec![
                LineItem::Text(prefix.clone()),
                LineItem::Text(hyphen.clone()),
            ];
            if with_leader {
                visual_items.push(LineItem::Tab {
                    width: leader.width,
                    leader: Some(leader.clone()),
                    align: oxml_layout::TabAlign::Left,
                    gap: 0.0,
                });
            }
            visual_items.push(LineItem::Text(field.clone()));
            visual_items.push(LineItem::MultilingualText(hebrew.clone()));

            let mut logical_items = vec![
                oxml_layout::InlineItem::MultilingualText(hebrew.clone()),
                oxml_layout::InlineItem::Text(field.clone()),
            ];
            if with_leader {
                logical_items.push(oxml_layout::InlineItem::Tab);
            }
            logical_items.push(oxml_layout::InlineItem::HyphenatedText {
                segment: word.clone(),
                language: "en-US".to_owned(),
            });

            let mut paragraph = make_para(1, 12.0);
            paragraph.lines[0].items = visual_items;
            paragraph.reflow = Some(Box::new(crate::block::ParagraphReflow {
                items: logical_items,
                params: oxml_layout::LineBreakParams {
                    available_width: 468.0,
                    ..Default::default()
                },
                grid_line_pitch_pt: None,
                paragraph_mark: None,
            }));
            let mut elements = Vec::new();
            elements.extend(
                render_paragraph_lines(
                    &paragraph.lines,
                    ParagraphView {
                        line_start: 0,
                        paint: None,
                        baseline_policy: None,
                        line_gaps: &[],
                        border_group_before: false,
                        block: &paragraph,
                        semantics: None,
                        reflow_direction: TextDirection::RightToLeft,
                        reflow_allowed: true,
                    },
                    &PageGeometry::default(),
                    0.0,
                    (true, true, 0.0),
                    &HashMap::new(),
                )
                .expect("checked paragraph paint")
                .flatten()
                .expect("checked paragraph layers")
                .into_parts()
                .expect("checked paragraph map")
                .0,
            );

            let text = elements
                .iter()
                .filter_map(|element| match element {
                    PositionedElement::Text(run) => Some(run.text.as_str()),
                    PositionedElement::MultilingualText(run) => Some(run.logical_text.as_str()),
                    _ => None,
                })
                .collect::<String>();
            let expected = if with_leader {
                "אבג7...repre-"
            } else {
                "אבג7repre-"
            };
            assert_eq!(text, expected, "PDF and SVG consume this logical order");

            let origins = elements
                .iter()
                .filter_map(|element| match element {
                    PositionedElement::Text(run) => Some((run.text.as_str(), run.origin.x)),
                    PositionedElement::MultilingualText(run) => {
                        Some((run.logical_text.as_str(), run.origin.x))
                    }
                    _ => None,
                })
                .collect::<Vec<_>>();
            let hebrew_x = origins
                .iter()
                .find_map(|(text, x)| (*text == "אבג").then_some(*x))
                .expect("Hebrew origin");
            let prefix_x = origins
                .iter()
                .find_map(|(text, x)| (*text == "repre").then_some(*x))
                .expect("prefix origin");
            assert!(prefix_x < hebrew_x, "visual origins stay unchanged");
        }
    }

    #[test]
    fn generated_hyphen_does_not_claim_an_identical_marker_or_untyped_field() {
        let source_node = oxml_layout::SourceNodeId::new(1).expect("source node");
        let hebrew_source = oxml_layout::SourceSpan {
            node: source_node,
            char_start: 2,
            char_end: 5,
        };
        let word_source = oxml_layout::SourceSpan {
            node: source_node,
            char_start: 5,
            char_end: 19,
        };
        let prefix_source = oxml_layout::SourceSpan {
            node: source_node,
            char_start: 5,
            char_end: 10,
        };
        let mut marker = directional_test_segment("-", TextDirection::Auto, None, None);
        marker.bold = true;
        let mut untyped_field =
            directional_test_segment("-", TextDirection::RightToLeft, None, None);
        untyped_field.italic = true;
        let hebrew =
            directional_test_segment("אבג", TextDirection::RightToLeft, Some(hebrew_source), None);
        let word = directional_test_segment(
            "representation",
            TextDirection::Auto,
            Some(word_source),
            None,
        );
        let prefix =
            directional_test_segment("repre", TextDirection::Auto, Some(prefix_source), None);
        let generated_hyphen = directional_test_segment("-", TextDirection::Auto, None, None);

        let mut paragraph = make_para(1, 12.0);
        paragraph.lines[0].items = vec![
            LineItem::Text(prefix.clone()),
            LineItem::Text(generated_hyphen),
            LineItem::Text(hebrew.clone()),
            LineItem::Text(untyped_field.clone()),
            LineItem::Marker(marker.clone()),
        ];
        paragraph.reflow = Some(Box::new(crate::block::ParagraphReflow {
            items: vec![
                oxml_layout::InlineItem::Marker(marker),
                oxml_layout::InlineItem::Text(untyped_field),
                oxml_layout::InlineItem::Text(hebrew),
                oxml_layout::InlineItem::HyphenatedText {
                    segment: word,
                    language: "en-US".to_owned(),
                },
            ],
            params: oxml_layout::LineBreakParams {
                available_width: 468.0,
                ..Default::default()
            },
            grid_line_pitch_pt: None,
            paragraph_mark: None,
        }));

        let mut elements = Vec::new();
        elements.extend(
            render_paragraph_lines(
                &paragraph.lines,
                ParagraphView {
                    line_start: 0,
                    paint: None,
                    baseline_policy: None,
                    line_gaps: &[],
                    border_group_before: false,
                    block: &paragraph,
                    semantics: None,
                    reflow_direction: TextDirection::RightToLeft,
                    reflow_allowed: true,
                },
                &PageGeometry::default(),
                0.0,
                (true, true, 0.0),
                &HashMap::new(),
            )
            .expect("checked paragraph paint")
            .flatten()
            .expect("checked paragraph layers")
            .into_parts()
            .expect("checked paragraph map")
            .0,
        );

        let text_runs = elements
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(
            text_runs
                .iter()
                .map(|run| run.text.as_str())
                .collect::<String>(),
            "--אבגrepre-"
        );
        assert!(text_runs[0].bold, "numbering marker keeps logical rank");
        assert!(text_runs[1].italic, "untyped field keeps logical rank");
        assert!(
            !text_runs[4].bold && !text_runs[4].italic,
            "generated hyphen follows its source-bearing prefix"
        );
    }

    #[test]
    fn leader_provenance_skips_plain_tabs_and_survives_visual_tab_reversal() {
        let source_node = oxml_layout::SourceNodeId::new(1).expect("source node");
        let sourced = |text: &str, start| {
            directional_test_segment(
                text,
                TextDirection::LeftToRight,
                Some(oxml_layout::SourceSpan {
                    node: source_node,
                    char_start: start,
                    char_end: start + 1,
                }),
                None,
            )
        };
        let a = sourced("A", 0);
        let b = sourced("B", 1);
        let c = sourced("C", 2);
        let d = sourced("D", 3);
        let dots = directional_test_segment("...", TextDirection::Auto, None, None);
        let dashes = directional_test_segment("---", TextDirection::Auto, None, None);
        let mut paragraph = make_para(1, 12.0);
        paragraph.lines[0].items = vec![
            LineItem::Text(d.clone()),
            LineItem::Tab {
                width: dashes.width,
                leader: Some(dashes),
                align: oxml_layout::TabAlign::Left,
                gap: 0.0,
            },
            LineItem::Text(c.clone()),
            LineItem::Tab {
                width: dots.width,
                leader: Some(dots),
                align: oxml_layout::TabAlign::Left,
                gap: 0.0,
            },
            LineItem::Text(b.clone()),
            LineItem::Tab {
                width: 12.0,
                leader: None,
                align: oxml_layout::TabAlign::Left,
                gap: 0.0,
            },
            LineItem::Text(a.clone()),
        ];
        paragraph.reflow = Some(Box::new(crate::block::ParagraphReflow {
            items: vec![
                oxml_layout::InlineItem::Text(a),
                oxml_layout::InlineItem::Tab,
                oxml_layout::InlineItem::Text(b),
                oxml_layout::InlineItem::Tab,
                oxml_layout::InlineItem::Text(c),
                oxml_layout::InlineItem::Tab,
                oxml_layout::InlineItem::Text(d),
            ],
            params: oxml_layout::LineBreakParams {
                available_width: 468.0,
                ..Default::default()
            },
            grid_line_pitch_pt: None,
            paragraph_mark: None,
        }));

        let mut elements = Vec::new();
        elements.extend(
            render_paragraph_lines(
                &paragraph.lines,
                ParagraphView {
                    line_start: 0,
                    paint: None,
                    baseline_policy: None,
                    line_gaps: &[],
                    border_group_before: false,
                    block: &paragraph,
                    semantics: None,
                    reflow_direction: TextDirection::RightToLeft,
                    reflow_allowed: true,
                },
                &PageGeometry::default(),
                0.0,
                (true, true, 0.0),
                &HashMap::new(),
            )
            .expect("checked paragraph paint")
            .flatten()
            .expect("checked paragraph layers")
            .into_parts()
            .expect("checked paragraph map")
            .0,
        );

        let text = elements
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Text(run) => Some(run.text.as_str()),
                _ => None,
            })
            .collect::<String>();
        assert_eq!(text, "AB...C---D");
    }

    #[test]
    fn descriptionless_inline_drawings_are_paragraph_artifacts() {
        let mut paragraph = make_para(1, 14.0);
        paragraph.structure_id = oxml_layout::StructureId::new(1);
        paragraph.lines[0].items = vec![
            LineItem::Image {
                width: 10.0,
                height: 10.0,
                media_id: MediaId(1),
            },
            LineItem::Group {
                width: 10.0,
                height: 10.0,
                baseline: None,
                group: oxml_layout::GroupElement {
                    transform: oxml_layout::Transform::IDENTITY,
                    clip: None,
                    opacity: 1.0,
                    effects: Vec::new(),
                    children: vec![PositionedElement::FilledRect {
                        rect: Rect {
                            x: 0.0,
                            y: 0.0,
                            width: 10.0,
                            height: 10.0,
                        },
                        color: Color::BLACK,
                    }],
                },
            },
        ];
        let mut elements = Vec::new();
        let media = HashMap::new();

        elements.extend(
            render_paragraph_lines(
                &paragraph.lines,
                ParagraphView {
                    line_start: 0,
                    paint: None,
                    baseline_policy: None,
                    line_gaps: &[],
                    border_group_before: false,
                    block: &paragraph,
                    semantics: None,
                    reflow_direction: TextDirection::Auto,
                    reflow_allowed: true,
                },
                &PageGeometry::default(),
                0.0,
                (true, true, 0.0),
                &media,
            )
            .expect("checked paragraph paint")
            .flatten()
            .expect("checked paragraph layers")
            .into_parts()
            .expect("checked paragraph map")
            .0,
        );

        assert_eq!(elements.len(), 2);
        assert!(elements.iter().all(|element| matches!(
            element,
            PositionedElement::MarkedContent {
                structure: None,
                children,
            } if matches!(
                children.as_slice(),
                [PositionedElement::Image { .. }] | [PositionedElement::Group(_)]
            )
        )));
    }

    #[test]
    fn single_page_layout() {
        let fm = FontManager::new();
        let blocks = vec![LayoutBlock::Paragraph(make_para(3, 14.0))];
        let geom = PageGeometry::default();
        let (pages, _outlines) = paginate(
            &blocks,
            geom,
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );
        assert_eq!(pages.len(), 1);
        assert_eq!(pages[0].page_number, 1);
    }

    #[test]
    fn multi_page_overflow() {
        let fm = FontManager::new();
        // 648pt content height / 14pt per line ≈ 46 lines per page
        let blocks = vec![LayoutBlock::Paragraph(make_para(100, 14.0))];
        let geom = PageGeometry::default();
        let (pages, _outlines) = paginate(
            &blocks,
            geom,
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );
        assert!(pages.len() >= 2);
    }

    #[test]
    fn forced_page_break() {
        let fm = FontManager::new();
        let mut para2 = make_para(3, 14.0);
        para2.page_break_before = true;
        let blocks = vec![
            LayoutBlock::Paragraph(make_para(3, 14.0)),
            LayoutBlock::Paragraph(para2),
        ];
        let geom = PageGeometry::default();
        let (pages, _outlines) = paginate(
            &blocks,
            geom,
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );
        assert_eq!(pages.len(), 2);
    }

    #[test]
    fn line_page_breaks_start_new_pages_inside_a_paragraph() {
        let fm = FontManager::new();
        let page_count = |para: ParagraphBlock| {
            let blocks = vec![LayoutBlock::Paragraph(para)];
            paginate(
                &blocks,
                PageGeometry::default(),
                None,
                false,
                &fm,
                &empty_media(),
                &NoteRegistry::default(),
            )
            .0
            .len()
        };

        let mut two_breaks = make_para(3, 14.0);
        two_breaks.lines[0].forced_break_after = Some(ForcedBreakKind::Page);
        two_breaks.lines[1].forced_break_after = Some(ForcedBreakKind::Page);
        assert_eq!(page_count(two_breaks), 3);

        let mut kept = make_para(2, 14.0);
        kept.keep_lines = true;
        kept.lines[0].forced_break_after = Some(ForcedBreakKind::Page);
        assert_eq!(page_count(kept), 2);

        let mut overflowing = make_para(80, 14.0);
        assert_eq!(page_count(overflowing.clone()), 2);
        overflowing.lines[60].forced_break_after = Some(ForcedBreakKind::Page);
        assert_eq!(page_count(overflowing), 3);

        let mut trailing = make_para(3, 14.0);
        trailing.lines[2].forced_break_after = Some(ForcedBreakKind::Page);
        assert_eq!(page_count(trailing), 1);

        for kind in [ForcedBreakKind::Line, ForcedBreakKind::Column] {
            let mut paragraph = make_para(2, 14.0);
            paragraph.lines[0].forced_break_after = Some(kind);
            assert_eq!(page_count(paragraph), 1);
        }
    }

    #[test]
    fn adjacent_trailing_run_and_paragraph_page_breaks_share_one_transition() {
        let fm = FontManager::new();
        let page_count = |blocks: Vec<LayoutBlock>| {
            paginate(
                &blocks,
                PageGeometry::default(),
                None,
                false,
                &fm,
                &empty_media(),
                &NoteRegistry::default(),
            )
            .0
            .len()
        };

        let mut trailing_run_break = make_para(2, 14.0);
        trailing_run_break.lines[0].forced_break_after = Some(ForcedBreakKind::Page);
        trailing_run_break.lines[1].items.clear();
        let mut paragraph_break = make_para(1, 14.0);
        paragraph_break.page_break_before = true;

        assert_eq!(
            page_count(vec![
                LayoutBlock::Paragraph(trailing_run_break.clone()),
                LayoutBlock::Paragraph(paragraph_break.clone()),
            ]),
            2
        );

        let mut visible_boundaries = Vec::new();
        let mut shaded = trailing_run_break.clone();
        shaded.shading = Some(Color::BLACK);
        visible_boundaries.push(shaded);
        let mut revised = trailing_run_break.clone();
        revised.change_bar = Some(Color::BLACK);
        visible_boundaries.push(revised);
        let mut cleared = trailing_run_break.clone();
        cleared.content_offset_top = 12.0;
        visible_boundaries.push(cleared);
        let mut bordered = trailing_run_break.clone();
        bordered.borders = Some(rdocx_oxml::borders::CT_PBdr {
            top: Some(rdocx_oxml::borders::CT_BorderEdge {
                val: ST_Border::Single,
                sz: Some(4),
                space: Some(0),
                color: Some("000000".to_owned()),
                extra_attributes: Vec::new(),
                source_xml: None,
            }),
            ..Default::default()
        });
        visible_boundaries.push(bordered);
        for visible in visible_boundaries {
            assert_eq!(
                page_count(vec![
                    LayoutBlock::Paragraph(visible),
                    LayoutBlock::Paragraph(paragraph_break.clone()),
                ]),
                3
            );
        }

        assert_eq!(
            page_count(vec![
                LayoutBlock::Paragraph(trailing_run_break),
                LayoutBlock::Paragraph(make_para(1, 14.0)),
                LayoutBlock::Paragraph(paragraph_break),
            ]),
            3
        );

        for intervening_break in [ForcedBreakKind::Line, ForcedBreakKind::Column] {
            let mut mixed_breaks = make_para(3, 14.0);
            mixed_breaks.lines[0].forced_break_after = Some(ForcedBreakKind::Page);
            mixed_breaks.lines[1].forced_break_after = Some(intervening_break);
            mixed_breaks.lines[2].items.clear();
            let mut paragraph_break = make_para(1, 14.0);
            paragraph_break.page_break_before = true;
            assert_eq!(
                page_count(vec![
                    LayoutBlock::Paragraph(mixed_breaks),
                    LayoutBlock::Paragraph(paragraph_break),
                ]),
                3
            );
        }
    }

    #[test]
    fn page_dimensions() {
        let fm = FontManager::new();
        let blocks = vec![LayoutBlock::Paragraph(make_para(1, 14.0))];
        let geom = PageGeometry::default();
        let (pages, _outlines) = paginate(
            &blocks,
            geom,
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );
        assert!((pages[0].width - 612.0).abs() < 0.01);
        assert!((pages[0].height - 792.0).abs() < 0.01);
    }

    fn make_text_line(height: f64, underline: Option<Underline>, strike: bool) -> LayoutLine {
        use oxml_layout::TextSegment;
        let seg = TextSegment {
            text: "Hello".to_string(),
            direction: TextDirection::Auto,
            source: None,
            font_id: oxml_layout::FontId(0),
            font_size: 12.0,
            glyph_ids: vec![1, 2, 3],
            advances: vec![6.0, 6.0, 6.0],
            width: 40.0,
            ascent: height * 0.77,
            descent: height * 0.23,
            line_gap: 0.0,
            color: Color::BLACK,
            bold: false,
            italic: false,
            underline,
            strike,
            dstrike: false,
            highlight: None,
            baseline_offset: 0.0,
            hyperlink_url: None,
            field_kind: None,
            field_source: None,
            note: None,
            note_reference_source: None,
        };
        LayoutLine {
            items: vec![LineItem::Text(seg)],
            width: 40.0,
            ascent: height * 0.77,
            descent: height * 0.23,
            line_gap: 0.0,
            height,
            indent_left: 0.0,
            available_width: 468.0,
            is_last: true,
            forced_break_after: None,
        }
    }

    #[test]
    fn underline_renders_line_element() {
        let fm = FontManager::new();
        let para = ParagraphBlock {
            anchored: Vec::new(),
            change_bar: None,
            lines: vec![make_text_line(14.0, Some(Underline::Single), false)],
            space_before: 0.0,
            space_after: 0.0,
            borders: None,
            shading: None,
            indent_left: 0.0,
            indent_right: 0.0,
            jc: None,
            keep_next: false,
            keep_lines: false,
            page_break_before: false,
            widow_control: true,
            heading_level: None,
            heading_text: None,
            list: None,
            structure_id: None,
            reflow: None,
            content_offset_top: 0.0,
            spacing_context: crate::block::ParagraphSpacingContext::default(),
            comment_anchors: Vec::new(),
            frame: None,
        };
        let blocks = vec![LayoutBlock::Paragraph(para)];
        let (pages, _outlines) = paginate(
            &blocks,
            PageGeometry::default(),
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );
        // Should have Text + Line (underline)
        let lines: Vec<_> = pages[0]
            .elements
            .iter()
            .filter(|e| matches!(e, PositionedElement::Line { .. }))
            .collect();
        assert_eq!(lines.len(), 1, "expected 1 underline line");
    }

    #[test]
    fn strikethrough_renders_line_element() {
        let fm = FontManager::new();
        let para = ParagraphBlock {
            anchored: Vec::new(),
            change_bar: None,
            lines: vec![make_text_line(14.0, None, true)],
            space_before: 0.0,
            space_after: 0.0,
            borders: None,
            shading: None,
            indent_left: 0.0,
            indent_right: 0.0,
            jc: None,
            keep_next: false,
            keep_lines: false,
            page_break_before: false,
            widow_control: true,
            heading_level: None,
            heading_text: None,
            list: None,
            structure_id: None,
            reflow: None,
            content_offset_top: 0.0,
            spacing_context: crate::block::ParagraphSpacingContext::default(),
            comment_anchors: Vec::new(),
            frame: None,
        };
        let blocks = vec![LayoutBlock::Paragraph(para)];
        let (pages, _outlines) = paginate(
            &blocks,
            PageGeometry::default(),
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );
        let lines: Vec<_> = pages[0]
            .elements
            .iter()
            .filter(|e| matches!(e, PositionedElement::Line { .. }))
            .collect();
        assert_eq!(lines.len(), 1, "expected 1 strikethrough line");
    }

    #[test]
    fn highlight_renders_filled_rect() {
        use oxml_layout::TextSegment;
        let fm = FontManager::new();
        let seg = TextSegment {
            text: "Hi".to_string(),
            direction: TextDirection::Auto,
            source: None,
            font_id: oxml_layout::FontId(0),
            font_size: 12.0,
            glyph_ids: vec![1],
            advances: vec![10.0],
            width: 20.0,
            ascent: 10.0,
            descent: 3.0,
            line_gap: 0.0,
            color: Color::BLACK,
            bold: false,
            italic: false,
            underline: None,
            strike: false,
            dstrike: false,
            highlight: Some(Color {
                r: 1.0,
                g: 1.0,
                b: 0.0,
                a: 1.0,
            }),
            baseline_offset: 0.0,
            hyperlink_url: None,
            field_kind: None,
            field_source: None,
            note: None,
            note_reference_source: None,
        };
        let line = LayoutLine {
            items: vec![LineItem::Text(seg)],
            width: 20.0,
            ascent: 10.0,
            descent: 3.0,
            line_gap: 0.0,
            height: 13.0,
            indent_left: 0.0,
            available_width: 468.0,
            is_last: true,
            forced_break_after: None,
        };
        let para = ParagraphBlock {
            anchored: Vec::new(),
            change_bar: None,
            lines: vec![line],
            space_before: 0.0,
            space_after: 0.0,
            borders: None,
            shading: None,
            indent_left: 0.0,
            indent_right: 0.0,
            jc: None,
            keep_next: false,
            keep_lines: false,
            page_break_before: false,
            widow_control: true,
            heading_level: None,
            heading_text: None,
            list: None,
            structure_id: None,
            reflow: None,
            content_offset_top: 0.0,
            spacing_context: crate::block::ParagraphSpacingContext::default(),
            comment_anchors: Vec::new(),
            frame: None,
        };
        let blocks = vec![LayoutBlock::Paragraph(para)];
        let (pages, _outlines) = paginate(
            &blocks,
            PageGeometry::default(),
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );
        let rects: Vec<_> = pages[0]
            .elements
            .iter()
            .filter(|e| matches!(e, PositionedElement::FilledRect { .. }))
            .collect();
        assert_eq!(rects.len(), 1, "expected 1 highlight rect");
    }

    #[test]
    fn paragraph_borders_render_lines() {
        use rdocx_oxml::borders::{CT_BorderEdge, CT_PBdr};
        let fm = FontManager::new();
        let para = ParagraphBlock {
            anchored: Vec::new(),
            change_bar: None,
            lines: vec![make_line(14.0)],
            space_before: 0.0,
            space_after: 0.0,
            borders: Some(CT_PBdr {
                top: Some(CT_BorderEdge {
                    val: ST_Border::Single,
                    sz: Some(4),
                    space: Some(1),
                    color: Some("000000".to_string()),
                    extra_attributes: Vec::new(),
                    source_xml: None,
                }),
                bottom: Some(CT_BorderEdge {
                    val: ST_Border::Single,
                    sz: Some(4),
                    space: Some(1),
                    color: Some("000000".to_string()),
                    extra_attributes: Vec::new(),
                    source_xml: None,
                }),
                ..Default::default()
            }),
            shading: None,
            indent_left: 0.0,
            indent_right: 0.0,
            jc: None,
            keep_next: false,
            keep_lines: false,
            page_break_before: false,
            widow_control: true,
            heading_level: None,
            heading_text: None,
            list: None,
            structure_id: None,
            reflow: None,
            content_offset_top: 0.0,
            spacing_context: crate::block::ParagraphSpacingContext::default(),
            comment_anchors: Vec::new(),
            frame: None,
        };
        let blocks = vec![LayoutBlock::Paragraph(para)];
        let (pages, _outlines) = paginate(
            &blocks,
            PageGeometry::default(),
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );
        let lines: Vec<_> = pages[0]
            .elements
            .iter()
            .filter(|e| matches!(e, PositionedElement::Line { .. }))
            .collect();
        assert_eq!(lines.len(), 2, "expected 2 border lines (top + bottom)");
    }

    #[test]
    fn paragraph_shading_renders_filled_rect() {
        let fm = FontManager::new();
        let para = ParagraphBlock {
            anchored: Vec::new(),
            change_bar: None,
            lines: vec![make_line(14.0)],
            space_before: 0.0,
            space_after: 0.0,
            borders: None,
            shading: Some(Color {
                r: 1.0,
                g: 1.0,
                b: 0.0,
                a: 1.0,
            }),
            indent_left: 0.0,
            indent_right: 0.0,
            jc: None,
            keep_next: false,
            keep_lines: false,
            page_break_before: false,
            widow_control: true,
            heading_level: None,
            heading_text: None,
            list: None,
            structure_id: None,
            reflow: None,
            content_offset_top: 0.0,
            spacing_context: crate::block::ParagraphSpacingContext::default(),
            comment_anchors: Vec::new(),
            frame: None,
        };
        let blocks = vec![LayoutBlock::Paragraph(para)];
        let (pages, _outlines) = paginate(
            &blocks,
            PageGeometry::default(),
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );
        let rects: Vec<_> = pages[0]
            .elements
            .iter()
            .filter(|e| matches!(e, PositionedElement::FilledRect { .. }))
            .collect();
        assert_eq!(rects.len(), 1, "expected 1 paragraph shading rect");
    }

    #[test]
    fn fx232_double_underline_has_two_separate_strokes() {
        let fm = FontManager::new();
        let para = ParagraphBlock {
            anchored: Vec::new(),
            change_bar: None,
            lines: vec![make_text_line(14.0, Some(Underline::Double), false)],
            space_before: 0.0,
            space_after: 0.0,
            borders: None,
            shading: None,
            indent_left: 0.0,
            indent_right: 0.0,
            jc: None,
            keep_next: false,
            keep_lines: false,
            page_break_before: false,
            widow_control: true,
            heading_level: None,
            heading_text: None,
            list: None,
            structure_id: None,
            reflow: None,
            content_offset_top: 0.0,
            spacing_context: crate::block::ParagraphSpacingContext::default(),
            comment_anchors: Vec::new(),
            frame: None,
        };
        let blocks = vec![LayoutBlock::Paragraph(para)];
        let (pages, _outlines) = paginate(
            &blocks,
            PageGeometry::default(),
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );
        let lines: Vec<_> = pages[0]
            .elements
            .iter()
            .filter(|e| matches!(e, PositionedElement::Line { .. }))
            .collect();
        assert_eq!(lines.len(), 2, "expected 2 lines for double underline");
        // The gap between the lines is twice their width, so they do not
        // blur into one at screen resolutions.
        let [
            PositionedElement::Line {
                start: first,
                width,
                ..
            },
            PositionedElement::Line { start: second, .. },
        ] = lines.as_slice()
        else {
            unreachable!()
        };
        assert!((second.y - first.y - width - 2.0 * width).abs() < 1e-9);
    }

    fn make_justified_line(text: &str, seg_width: f64, is_last: bool) -> LayoutLine {
        use oxml_layout::TextSegment;
        let seg = TextSegment {
            text: text.to_string(),
            direction: TextDirection::Auto,
            source: None,
            font_id: oxml_layout::FontId(0),
            font_size: 12.0,
            glyph_ids: vec![1; text.len()],
            advances: vec![seg_width / text.len() as f64; text.len()],
            width: seg_width,
            ascent: 10.0,
            descent: 3.0,
            line_gap: 0.0,
            color: Color::BLACK,
            bold: false,
            italic: false,
            underline: None,
            strike: false,
            dstrike: false,
            highlight: None,
            baseline_offset: 0.0,
            hyperlink_url: None,
            field_kind: None,
            field_source: None,
            note: None,
            note_reference_source: None,
        };
        LayoutLine {
            items: vec![LineItem::Text(seg)],
            width: seg_width,
            ascent: 10.0,
            descent: 3.0,
            line_gap: 0.0,
            height: 13.0,
            indent_left: 0.0,
            available_width: 468.0,
            is_last,
            forced_break_after: None,
        }
    }

    #[test]
    fn hyperlink_emits_link_annotation() {
        use oxml_layout::TextSegment;
        let fm = FontManager::new();
        let seg = TextSegment {
            text: "Click me".to_string(),
            direction: TextDirection::Auto,
            source: None,
            font_id: oxml_layout::FontId(0),
            font_size: 12.0,
            glyph_ids: vec![1, 2, 3],
            advances: vec![8.0, 8.0, 8.0],
            width: 60.0,
            ascent: 10.0,
            descent: 3.0,
            line_gap: 0.0,
            color: Color::BLACK,
            bold: false,
            italic: false,
            underline: None,
            strike: false,
            dstrike: false,
            highlight: None,
            baseline_offset: 0.0,
            hyperlink_url: Some("https://example.com".to_string()),
            field_kind: None,
            field_source: None,
            note: None,
            note_reference_source: None,
        };
        let line = LayoutLine {
            items: vec![LineItem::Text(seg)],
            width: 60.0,
            ascent: 10.0,
            descent: 3.0,
            line_gap: 0.0,
            height: 13.0,
            indent_left: 0.0,
            available_width: 468.0,
            is_last: true,
            forced_break_after: None,
        };
        let para = ParagraphBlock {
            anchored: Vec::new(),
            change_bar: None,
            lines: vec![line],
            space_before: 0.0,
            space_after: 0.0,
            borders: None,
            shading: None,
            indent_left: 0.0,
            indent_right: 0.0,
            jc: None,
            keep_next: false,
            keep_lines: false,
            page_break_before: false,
            widow_control: true,
            heading_level: None,
            heading_text: None,
            list: None,
            structure_id: None,
            reflow: None,
            content_offset_top: 0.0,
            spacing_context: crate::block::ParagraphSpacingContext::default(),
            comment_anchors: Vec::new(),
            frame: None,
        };
        let blocks = vec![LayoutBlock::Paragraph(para)];
        let (pages, _outlines) = paginate(
            &blocks,
            PageGeometry::default(),
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );
        let annotations: Vec<_> = pages[0]
            .elements
            .iter()
            .filter(|e| matches!(e, PositionedElement::LinkAnnotation { .. }))
            .collect();
        assert_eq!(annotations.len(), 1, "expected 1 link annotation");
        if let PositionedElement::LinkAnnotation { url, .. } = annotations[0] {
            assert_eq!(url, "https://example.com");
        }
    }

    #[test]
    fn justified_text_fills_line_width() {
        let fm = FontManager::new();
        // Line with "Hello World" (1 space = 1 gap), width 200 out of 468 available
        let para = ParagraphBlock {
            anchored: Vec::new(),
            change_bar: None,
            lines: vec![
                make_justified_line("Hello World", 200.0, false),
                make_justified_line("End.", 40.0, true),
            ],
            space_before: 0.0,
            space_after: 0.0,
            borders: None,
            shading: None,
            indent_left: 0.0,
            indent_right: 0.0,
            jc: Some(Align::Justify),
            keep_next: false,
            keep_lines: false,
            page_break_before: false,
            widow_control: true,
            heading_level: None,
            heading_text: None,
            list: None,
            structure_id: None,
            reflow: None,
            content_offset_top: 0.0,
            spacing_context: crate::block::ParagraphSpacingContext::default(),
            comment_anchors: Vec::new(),
            frame: None,
        };

        let blocks = vec![LayoutBlock::Paragraph(para)];
        let (pages, _outlines) = paginate(
            &blocks,
            PageGeometry::default(),
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );

        // The first line's text run should have widened advances
        let first_text = pages[0].elements.iter().find_map(|e| {
            if let PositionedElement::Text(run) = e {
                Some(run)
            } else {
                None
            }
        });
        assert!(first_text.is_some());
        let run = first_text.unwrap();
        // The total advance should be wider than the original 200pt
        let total_advance: f64 = run.advances.iter().sum();
        assert!(
            total_advance > 200.0,
            "justified text should be wider than original: {total_advance}"
        );
    }

    #[test]
    fn justified_last_line_stays_left_aligned() {
        let fm = FontManager::new();
        let para = ParagraphBlock {
            anchored: Vec::new(),
            change_bar: None,
            lines: vec![
                make_justified_line("Hello World Test", 200.0, false),
                make_justified_line("End.", 40.0, true),
            ],
            space_before: 0.0,
            space_after: 0.0,
            borders: None,
            shading: None,
            indent_left: 0.0,
            indent_right: 0.0,
            jc: Some(Align::Justify),
            keep_next: false,
            keep_lines: false,
            page_break_before: false,
            widow_control: true,
            heading_level: None,
            heading_text: None,
            list: None,
            structure_id: None,
            reflow: None,
            content_offset_top: 0.0,
            spacing_context: crate::block::ParagraphSpacingContext::default(),
            comment_anchors: Vec::new(),
            frame: None,
        };

        let blocks = vec![LayoutBlock::Paragraph(para)];
        let (pages, _outlines) = paginate(
            &blocks,
            PageGeometry::default(),
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );

        // Find the second text run (last line)
        let text_runs: Vec<_> = pages[0]
            .elements
            .iter()
            .filter_map(|e| {
                if let PositionedElement::Text(run) = e {
                    Some(run)
                } else {
                    None
                }
            })
            .collect();

        assert!(text_runs.len() >= 2);
        // Last line should NOT be stretched — advances should sum to original width
        let last_advance: f64 = text_runs[1].advances.iter().sum();
        assert!(
            (last_advance - 40.0).abs() < 0.1,
            "last line should stay at original width: {last_advance}"
        );
    }

    #[test]
    fn justified_single_word_not_stretched() {
        let fm = FontManager::new();
        // A line with a single word (no spaces) should not be stretched
        let para = ParagraphBlock {
            anchored: Vec::new(),
            change_bar: None,
            lines: vec![
                make_justified_line("Superlongword", 100.0, false),
                make_justified_line("End.", 40.0, true),
            ],
            space_before: 0.0,
            space_after: 0.0,
            borders: None,
            shading: None,
            indent_left: 0.0,
            indent_right: 0.0,
            jc: Some(Align::Justify),
            keep_next: false,
            keep_lines: false,
            page_break_before: false,
            widow_control: true,
            heading_level: None,
            heading_text: None,
            list: None,
            structure_id: None,
            reflow: None,
            content_offset_top: 0.0,
            spacing_context: crate::block::ParagraphSpacingContext::default(),
            comment_anchors: Vec::new(),
            frame: None,
        };

        let blocks = vec![LayoutBlock::Paragraph(para)];
        let (pages, _outlines) = paginate(
            &blocks,
            PageGeometry::default(),
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );

        let first_text = pages[0].elements.iter().find_map(|e| {
            if let PositionedElement::Text(run) = e {
                Some(run)
            } else {
                None
            }
        });
        assert!(first_text.is_some());
        let run = first_text.unwrap();
        let total_advance: f64 = run.advances.iter().sum();
        // No spaces → no stretching
        assert!(
            (total_advance - 100.0).abs() < 0.1,
            "single word should not be stretched: {total_advance}"
        );
    }

    /// A wp:anchor offset means nothing without the frame it is measured from.
    /// Treating every offset as a page coordinate put anchored drawings in the
    /// corner of the sheet instead of beside their paragraph.
    #[test]
    fn anchor_offsets_resolve_against_their_frame() {
        let g = PageGeometry::default(); // 612 x 792, 72pt margins
        let para_top = 100.0;
        let off = 10.0;

        assert_eq!(
            resolve_anchor_h(ST_RelativeFromH::Page, off, None, 0.0, &g, 0.0),
            10.0
        );
        assert_eq!(
            resolve_anchor_h(ST_RelativeFromH::LeftMargin, off, None, 0.0, &g, 0.0),
            10.0
        );
        assert_eq!(
            resolve_anchor_h(ST_RelativeFromH::Margin, off, None, 0.0, &g, 0.0),
            82.0,
            "margin-relative starts at the left margin"
        );
        assert_eq!(
            resolve_anchor_h(ST_RelativeFromH::Column, off, None, 0.0, &g, 0.0),
            82.0,
            "column-relative starts at the text area"
        );
        assert_eq!(
            resolve_anchor_h(ST_RelativeFromH::RightMargin, off, None, 0.0, &g, 0.0),
            550.0,
            "right-margin-relative starts at the right margin edge"
        );
        assert_eq!(
            resolve_anchor_h(ST_RelativeFromH::Character, off, None, 0.0, &g, 36.0),
            118.0,
            "character-relative includes the paragraph indent"
        );

        assert_eq!(
            resolve_anchor_v(ST_RelativeFromV::Page, off, None, 0.0, &g, para_top),
            10.0
        );
        assert_eq!(
            resolve_anchor_v(ST_RelativeFromV::TopMargin, off, None, 0.0, &g, para_top),
            10.0
        );
        assert_eq!(
            resolve_anchor_v(ST_RelativeFromV::Margin, off, None, 0.0, &g, para_top),
            82.0
        );
        assert_eq!(
            resolve_anchor_v(ST_RelativeFromV::Paragraph, off, None, 0.0, &g, para_top),
            182.0,
            "paragraph-relative follows the paragraph down the page"
        );
        assert_eq!(
            resolve_anchor_v(ST_RelativeFromV::Line, off, None, 0.0, &g, para_top),
            182.0
        );
        assert_eq!(
            resolve_anchor_v(ST_RelativeFromV::BottomMargin, off, None, 0.0, &g, para_top),
            730.0
        );
    }

    #[test]
    fn cell_anchors_use_cell_coordinates_and_page_behind_order() {
        let page = PageGeometry::default();
        let cell = PageGeometry {
            margin_left: 200.0,
            margin_right: 0.0,
            page_width: 300.0,
            ..page.clone()
        };
        let anchor = |behind_doc| AnchoredDrawing {
            rotation_degrees: 0.0,
            behind_doc,
            rel_h: ST_RelativeFromH::Column,
            off_h: 5.0,
            rel_v: ST_RelativeFromV::Paragraph,
            off_v: 4.0,
            width: 20.0,
            height: 10.0,
            wrap: WrapType::None,
            dist_top: 0.0,
            dist_bottom: 0.0,
            dist_left: 0.0,
            dist_right: 0.0,
            align_h: None,
            align_v: None,
            content: AnchoredContent::Shape {
                preset: ShapePreset::Rect,
                fill: Some(Color::from_hex("CC0000")),
                stroke: None,
                text: Vec::new(),
            },
            alternate_text: Some("cell stamp".to_owned()),
            structure_id: None,
        };
        let mut foreground = Vec::new();
        let mut behind = Vec::new();
        {
            let mut painted = place_cell_anchored(
                &[anchor(false)],
                None,
                &page,
                &cell,
                30.0,
                0.0,
                &HashMap::new(),
            )
            .expect("neutral cell anchor paint");
            painted.regular.append(&mut painted.front).unwrap();
            foreground.extend(painted.regular.into_parts().unwrap().0);
            behind.extend(painted.behind.into_parts().unwrap().0);
        };
        let PositionedElement::MarkedContent { children, .. } = &foreground[0] else {
            panic!("foreground anchor remains marked content");
        };
        let PositionedElement::FilledRect { rect, .. } = children[0] else {
            panic!("foreground stamp rectangle");
        };
        assert_eq!(rect.x, 205.0);
        assert_eq!(rect.y, page.margin_top + 34.0);
        assert!(behind.is_empty());

        let mut character_anchor = anchor(false);
        character_anchor.rel_h = ST_RelativeFromH::Character;
        let mut character_elements = Vec::new();
        {
            let mut painted = place_cell_anchored(
                &[character_anchor],
                None,
                &page,
                &cell,
                30.0,
                12.0,
                &HashMap::new(),
            )
            .expect("neutral cell anchor paint");
            painted.regular.append(&mut painted.front).unwrap();
            character_elements.extend(painted.regular.into_parts().unwrap().0);
            behind.extend(painted.behind.into_parts().unwrap().0);
        };
        let PositionedElement::MarkedContent { children, .. } = &character_elements[0] else {
            panic!("character anchor remains marked content");
        };
        let PositionedElement::FilledRect { rect, .. } = children[0] else {
            panic!("character stamp rectangle");
        };
        assert_eq!(rect.x, 217.0, "character origin includes paragraph indent");

        {
            let mut painted = place_cell_anchored(
                &[anchor(true)],
                None,
                &page,
                &cell,
                30.0,
                0.0,
                &HashMap::new(),
            )
            .expect("neutral cell anchor paint");
            painted.regular.append(&mut painted.front).unwrap();
            foreground.extend(painted.regular.into_parts().unwrap().0);
            behind.extend(painted.behind.into_parts().unwrap().0);
        };
        assert_eq!(foreground.len(), 1);
        assert_eq!(behind.len(), 1);
        let mut page_order = behind;
        page_order.extend(foreground);
        let PositionedElement::MarkedContent { children, .. } = &page_order[0] else {
            panic!("behind anchor remains marked content");
        };
        assert!(matches!(children[0], PositionedElement::FilledRect { .. }));

        let mut page_anchor = anchor(false);
        page_anchor.rel_h = ST_RelativeFromH::Page;
        page_anchor.rel_v = ST_RelativeFromV::Page;
        let page_paint = place_cell_anchored(
            &[page_anchor],
            None,
            &page,
            &cell,
            30.0,
            12.0,
            &HashMap::new(),
        )
        .expect("true cell Page offsets retain the section-page origin");
        let page_elements = page_paint.front.into_parts().unwrap().0;
        let PositionedElement::MarkedContent { children, .. } = &page_elements[0] else {
            panic!("cell page anchor retains marked content");
        };
        let PositionedElement::FilledRect { rect, .. } = children[0] else {
            panic!("cell page stamp rectangle");
        };
        assert_eq!((rect.x, rect.y), (5.0, 4.0));

        // A same-page late note inserts into each saved physical layer, ahead
        // of front furniture and the front page border, with exact companions.
        let element = |index: usize| PositionedElement::FilledRect {
            rect: Rect {
                x: index as f64,
                y: 0.0,
                width: 1.0,
                height: 1.0,
            },
            color: Color::BLACK,
        };
        let mut pages = vec![PageFrame::new(
            1,
            100.0,
            100.0,
            (0..5).map(element).collect(),
        )];
        let mut records = PagePaintRecords::neutral(&pages).unwrap();
        records.boundaries[0] = PagePaintBoundary {
            behind_end: 1,
            regular_end: 2,
            body_front_end: 3,
            furniture_front_end: 4,
            elements_len: 5,
        };
        let layers = PaintLayers {
            behind: PaintedElements::non_field(vec![element(10)]).unwrap(),
            regular: PaintedElements::non_field(vec![element(11)]).unwrap(),
            front: PaintedElements::non_field(vec![element(12)]).unwrap(),
        };
        records.append_late(&mut pages, layers).unwrap();
        let order = pages[0]
            .elements
            .iter()
            .map(|element| match element {
                PositionedElement::FilledRect { rect, .. } => rect.x as usize,
                _ => unreachable!(),
            })
            .collect::<Vec<_>>();
        assert_eq!(order, vec![0, 10, 1, 11, 2, 12, 3, 4]);
        assert_eq!(
            records.boundaries[0],
            PagePaintBoundary {
                behind_end: 2,
                regular_end: 4,
                body_front_end: 6,
                furniture_front_end: 7,
                elements_len: 8
            }
        );
        records.validate(&pages).unwrap();
        let before = format!("{pages:?}");
        records.boundaries[0].regular_end = 1;
        assert!(
            records
                .append_late(&mut pages, PaintLayers::default())
                .is_err()
        );
        assert_eq!(format!("{pages:?}"), before);
    }

    #[test]
    fn exact_height_cell_content_is_group_clipped_to_the_row() {
        let mut paragraph = make_para(2, 12.0);
        paragraph.lines = vec![
            make_text_line(12.0, None, false),
            make_text_line(12.0, None, false),
        ];
        let row = crate::table::TableRow {
            structure_id: None,
            cells: vec![crate::table::TableCell {
                structure_id: None,
                blocks: vec![crate::table::CellBlock::Paragraph(paragraph)],
                width: 40.0,
                height: 10.0,
                grid_span: 1,
                is_vmerge_continue: false,
                starts_vmerge: false,
                merged_height: 10.0,
                merge_with_below: false,
                clip_content: true,
                col_index: 0,
                borders: None,
                shading: None,
                margin_left: 0.0,
                margin_right: 0.0,
                margin_top: 0.0,
                margin_bottom: 0.0,
                border_band_top: 0.0,
                border_band_bottom: 0.0,
                is_first_row: true,
                is_last_row: true,
                v_align: None,
                rotation: None,
            }],
            height: 10.0,
            is_header: false,
            cant_split: false,
            min_height: 0.0,
            offset_left: 0.0,
        };
        let mut elements = Vec::new();
        {
            let mut painted = render_table_row(
                &row,
                None,
                &[40.0],
                10.0,
                20.0,
                &PageGeometry::default(),
                &PageGeometry::default(),
                0,
                None,
                false,
                &HashMap::new(),
                true,
                true,
            )
            .expect("checked table row paint");
            painted.regular.append(&mut painted.front).unwrap();
            elements.extend(painted.regular.into_parts().unwrap().0);
            Vec::new().extend(painted.behind.into_parts().unwrap().0);
        };
        let [PositionedElement::Group(group)] = elements.as_slice() else {
            panic!("exact cell content is one clipped group: {elements:?}");
        };
        assert!(group.clip.is_some());
        assert_eq!(
            group.children.len(),
            2,
            "both overflow lines remain in the clip"
        );
    }

    #[test]
    fn cell_nil_removes_every_edge_and_cell_none_falls_back_to_the_table() {
        use rdocx_oxml::borders::CT_BorderEdge;
        use rdocx_oxml::table::CT_TblBorders;

        let mut visible = CT_BorderEdge::new(ST_Border::Single);
        visible.sz = Some(8);
        visible.color = Some("112233".to_owned());
        let table = CT_TblBorders {
            top: Some(visible.clone()),
            bottom: Some(visible.clone()),
            left: Some(visible.clone()),
            right: Some(visible.clone()),
            inside_h: Some(visible.clone()),
            inside_v: Some(visible),
            extra_xml: Vec::new(),
        };
        let cell_edges = |val: ST_Border| {
            let edge = CT_BorderEdge::new(val);
            Some(CT_TblBorders {
                top: Some(edge.clone()),
                bottom: Some(edge.clone()),
                left: Some(edge.clone()),
                right: Some(edge),
                inside_h: None,
                inside_v: None,
                extra_xml: Vec::new(),
            })
        };
        // A lone cell has only outer edges, the middle cell of a middle row
        // only inside ones.
        let drawn = |cell: &Option<CT_TblBorders>, outer: bool| {
            let (cell_idx, num_cells) = if outer { (0, 1) } else { (1, 3) };
            let mut elements = Vec::new();
            render_cell_borders(
                10.0,
                20.0,
                30.0,
                40.0,
                cell,
                Some(&table),
                cell_idx,
                num_cells,
                outer,
                outer,
                true,
                true,
                &mut elements,
            );
            elements.len()
        };

        let nil = cell_edges(ST_Border::Nil);
        assert_eq!(drawn(&nil, true), 0, "nil removes the table's outer edges");
        assert_eq!(drawn(&nil, false), 0, "nil removes the inside edges");
        let none = cell_edges(ST_Border::None);
        assert_eq!(
            drawn(&none, true),
            4,
            "none leaves the outer edges to the table"
        );
        assert_eq!(
            drawn(&none, false),
            4,
            "none leaves the inside edges to the table"
        );
    }

    fn fx233_input(body: &str) -> crate::input::LayoutInput {
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>{body}</w:body></w:document>"#
        );
        crate::input::LayoutInput {
            sequence_snapshot: None,
            revision_view: crate::input::RevisionView::Accepted,
            revision_style: crate::input::RevisionStyle::Plain,
            automatic_hyphenation: false,
            mirror_margins: false,
            gutter_at_top: false,
            do_not_use_html_paragraph_auto_spacing: false,
            default_tab_stop: None,
            clamp_tabs_past_margin: false,
            legacy_table_positioning: false,
            modern_footnote_layout: false,
            footnote_layout_like_word8: false,
            math_properties: None,
            note_defaults: [None, None],
            document: rdocx_oxml::CT_Document::from_xml(xml.as_bytes()).unwrap(),
            styles: rdocx_oxml::styles::CT_Styles::new_default(),
            numbering: None,
            story_part_names: Default::default(),
            story_bodies: Default::default(),
            headers: HashMap::new(),
            footers: HashMap::new(),
            images: HashMap::new(),
            charts: HashMap::new(),
            chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
            chart_color_map: oxml_drawing::color::ColorMap::default(),
            core_properties: None,
            hyperlink_urls: HashMap::new(),
            footnotes: None,
            endnotes: None,
            theme: None,
            fonts: Vec::new(),
            embedded_fonts: Vec::new(),
        }
    }

    #[test]
    fn fx233_spaced_groups_bridge_body_cell_header_footer_and_note_once() {
        fn pair(prefix: &str, after: u32, before: u32) -> String {
            let paragraph = |suffix, before, after| {
                format!(
                    r#"<w:p><w:pPr><w:pBdr><w:top w:val="single" w:sz="24" w:space="8"/><w:left w:val="single" w:sz="24" w:space="8"/><w:bottom w:val="single" w:sz="24" w:space="8"/><w:right w:val="single" w:sz="24" w:space="8"/></w:pBdr><w:spacing w:before="{before}" w:after="{after}" w:line="400" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="40"/></w:rPr><w:t>{prefix}{suffix}</w:t></w:r></w:p>"#
                )
            };
            paragraph("FIRST", 0, after * 20) + &paragraph("SECOND", before * 20, 0)
        }
        fn collect<'a>(elements: &'a [PositionedElement], all: &mut Vec<&'a PositionedElement>) {
            for element in elements {
                match element {
                    PositionedElement::MarkedContent { children, .. } => collect(children, all),
                    PositionedElement::Group(group) => collect(&group.children, all),
                    _ => all.push(element),
                }
            }
        }
        let mut engine = crate::engine::Engine::new_deterministic().unwrap();
        for (after, before, additive) in
            [(8, 12, false), (12, 8, false), (0, 0, false), (8, 12, true)]
        {
            let body = format!(
                r#"{}<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr></w:tbl><w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="H"/><w:footerReference w:type="default" r:id="F"/></w:sectPr>"#,
                pair("BODY", after, before),
                pair("CELL", after, before)
            );
            let mut input = fx233_input(&body);
            input.do_not_use_html_paragraph_auto_spacing = additive;
            for (id, is_header, prefix) in [("H", true, "HEADER"), ("F", false, "FOOTER")] {
                let tag = if is_header { "hdr" } else { "ftr" };
                let xml = format!(
                    r#"<w:{tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{}</w:{tag}>"#,
                    pair(prefix, after, before)
                );
                let part = rdocx_oxml::header_footer::CT_HdrFtr::from_xml(xml.as_bytes()).unwrap();
                if is_header {
                    input.headers.insert(id.into(), part);
                } else {
                    input.footers.insert(id.into(), part);
                }
            }
            let note = format!(
                r#"<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="1">{}</w:footnote></w:footnotes>"#,
                pair("NOTE", after, before)
            );
            input.footnotes =
                Some(rdocx_oxml::footnotes::CT_Footnotes::from_xml(note.as_bytes()).unwrap());
            for _ in 0..2 {
                let layout = engine.layout(&input).unwrap();
                let cold = crate::engine::Engine::new_deterministic()
                    .unwrap()
                    .layout(&input)
                    .unwrap();
                assert_eq!(format!("{:?}", layout.pages), format!("{:?}", cold.pages));
                let mut elements = Vec::new();
                collect(&layout.pages[0].elements, &mut elements);
                let gap = if additive {
                    after + before
                } else {
                    after.max(before)
                } as f64;
                for prefix in ["BODY", "CELL", "HEADER", "FOOTER", "NOTE"] {
                    let origin = |suffix| {
                        elements
                            .iter()
                            .find_map(|element| match element {
                                PositionedElement::Text(run)
                                    if run.text == format!("{prefix}{suffix}") =>
                                {
                                    Some(run.origin)
                                }
                                _ => None,
                            })
                            .unwrap_or_else(|| panic!("missing {prefix}{suffix}"))
                    };
                    let first = origin("FIRST");
                    let second = origin("SECOND");
                    assert!(
                        (second.y - first.y - 20.0 - gap).abs() < 0.001,
                        "{prefix} prices spacing once: {first:?} {second:?}"
                    );
                    if gap > 0.0 {
                        // Exact 20pt lines put the bridge after FIRST's remaining
                        // descent and before SECOND's ascent, independent of contour.
                        let bridge_y = first.y + (20.0 - 15.4) + gap / 2.0;
                        let covering = elements.iter().filter(|element| matches!(element,
                            PositionedElement::Line { start, end, width, .. }
                            if *width == 3.0 && start.x == end.x && start.y.min(end.y) <= bridge_y && start.y.max(end.y) >= bridge_y
                                && (start.x - first.x).abs() < 500.0
                        )).count();
                        assert!(
                            covering >= 2,
                            "{prefix} has continuous sides across {gap}pt spacing at {bridge_y}"
                        );
                    }
                }
            }
        }
    }

    #[test]
    fn fx233_real_cache_transitions_cover_empty_keep_cell_header_and_note_frames() {
        let frame = |label: &str, enabled: bool| {
            format!(
                r#"<w:p><w:pPr>{}<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="40"/></w:rPr><w:t>{label}</w:t></w:r></w:p>"#,
                if enabled {
                    r#"<w:pBdr><w:top w:val="single" w:sz="24" w:space="8"/><w:left w:val="single" w:sz="24" w:space="8"/><w:bottom w:val="single" w:sz="24" w:space="8"/><w:right w:val="single" w:sz="24" w:space="8"/></w:pBdr>"#
                } else {
                    ""
                }
            )
        };
        fn border_lines(elements: &[PositionedElement]) -> usize {
            elements
                .iter()
                .map(|element| match element {
                    PositionedElement::Line { width, .. } => usize::from(*width == 3.0),
                    PositionedElement::MarkedContent { children, .. } => border_lines(children),
                    PositionedElement::Group(group) => border_lines(&group.children),
                    _ => 0,
                })
                .sum()
        }
        let mut engine = crate::engine::Engine::new_deterministic().unwrap();
        for enabled in [true, false, true] {
            let body = format!(
                r#"{}{}<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/><w:tcMar><w:left w:w="360" w:type="dxa"/><w:right w:w="360" w:type="dxa"/></w:tcMar></w:tcPr>{}</w:tc></w:tr></w:tbl><w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>"#,
                frame("FIRST", enabled),
                frame("SECOND", enabled),
                frame("CELL", enabled)
            );
            let mut input = fx233_input(&body);
            let note_xml = format!(
                r#"<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="1">{}</w:footnote></w:footnotes>"#,
                frame("NOTE", enabled)
            );
            input.footnotes =
                Some(rdocx_oxml::footnotes::CT_Footnotes::from_xml(note_xml.as_bytes()).unwrap());
            let header_xml = format!(
                r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{}</w:hdr>"#,
                frame("HEADER", enabled)
            );
            input.headers.insert(
                "rIdHeader".into(),
                rdocx_oxml::header_footer::CT_HdrFtr::from_xml(header_xml.as_bytes()).unwrap(),
            );
            for _ in 0..2 {
                let warm = engine.layout(&input).unwrap();
                let cold = crate::engine::Engine::new_deterministic()
                    .unwrap()
                    .layout(&input)
                    .unwrap();
                assert_eq!(
                    format!("{:?}", warm.pages),
                    format!("{:?}", cold.pages),
                    "real retained cache versus cold frames"
                );
                assert_eq!(
                    warm.pages
                        .iter()
                        .map(|page| border_lines(&page.elements))
                        .sum::<usize>(),
                    if enabled { 18 } else { 0 },
                    "grouped body, header, cell and note all paint their owned edges"
                );
            }
        }
        let mut empty = fx233_bordered_paragraph(1, ST_Border::Single, 24, 8);
        empty.keep_next = true;
        let fm = FontManager::new_deterministic().unwrap();
        let blocks = vec![
            LayoutBlock::Paragraph(make_para(1, 580.0)),
            LayoutBlock::Paragraph(empty),
            LayoutBlock::Paragraph(make_para(1, 40.0)),
        ];
        let (pages, _) = paginate(
            &blocks,
            PageGeometry::default(),
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );
        assert_eq!(
            pages.len(),
            2,
            "empty framed paragraph and next line move as a priced keep chain"
        );
        assert!(
            pages[0].elements.is_empty(),
            "first page has no invented empty border"
        );
        assert!(
            pages[1]
                .elements
                .iter()
                .any(|element| matches!(element,PositionedElement::Line {width,..} if *width==3.0))
        );
    }

    fn fx233_bordered_paragraph(
        lines: usize,
        style: ST_Border,
        size: u32,
        space: u32,
    ) -> ParagraphBlock {
        let mut paragraph = make_para(lines, 20.0);
        let edge = |color: &str| {
            let mut edge = CT_BorderEdge::new(style);
            edge.sz = Some(size);
            edge.space = Some(space);
            edge.color = Some(color.to_owned());
            edge
        };
        paragraph.borders = Some(CT_PBdr {
            top: Some(edge("000000")),
            left: Some(edge("00FF00")),
            bottom: Some(edge("0000FF")),
            right: Some(edge("00FFFF")),
            ..Default::default()
        });
        paragraph.add_border_padding();
        paragraph
    }

    #[test]
    fn fx233_word_frame_metrics_cover_space_width_double_and_indent() {
        // Independently exported Word geometry-controls pages 1,2,3,4,7.
        // Native .24pt quantization is bounded before implementation.
        for (style, size, space, indent, native) in [
            (ST_Border::Single, 24, 0, 0.0, [67.68, 84.0, 544.32, 109.92]),
            (ST_Border::Single, 24, 8, 0.0, [59.76, 84.24, 552.24, 126.0]),
            (ST_Border::Single, 48, 8, 0.0, [56.64, 84.0, 555.36, 132.0]),
            (ST_Border::Double, 24, 8, 0.0, [54.0, 84.48, 558.0, 137.76]),
            (
                ST_Border::Single,
                24,
                8,
                36.0,
                [95.76, 84.24, 534.24, 126.0],
            ),
        ] {
            let paragraph = fx233_bordered_paragraph(1, style, size, space);
            let borders = paragraph.borders.as_ref().unwrap();
            let top = crate::block::paragraph_border_padding(borders.top.as_ref());
            let mut elements = Vec::new();
            render_paragraph_border_edges(
                borders,
                Rect {
                    x: 72.0 + indent,
                    y: 84.0 + top,
                    width: if indent == 0.0 { 468.0 } else { 414.0 },
                    height: 20.0,
                },
                (true, true, 0.0),
                &mut elements,
            );
            let mut outside = [
                f64::INFINITY,
                f64::INFINITY,
                f64::NEG_INFINITY,
                f64::NEG_INFINITY,
            ];
            for element in &elements {
                let PositionedElement::Line {
                    start, end, width, ..
                } = element
                else {
                    panic!("border primitive")
                };
                let horizontal = start.y == end.y;
                outside[0] =
                    outside[0].min(start.x.min(end.x) - if horizontal { 0.0 } else { width / 2.0 });
                outside[1] =
                    outside[1].min(start.y.min(end.y) - if horizontal { width / 2.0 } else { 0.0 });
                outside[2] =
                    outside[2].max(start.x.max(end.x) + if horizontal { 0.0 } else { width / 2.0 });
                outside[3] =
                    outside[3].max(start.y.max(end.y) + if horizontal { width / 2.0 } else { 0.0 });
                let expected = if style == ST_Border::Double {
                    2.88
                } else if size == 48 {
                    6.0
                } else {
                    2.88
                };
                assert!(
                    (width - expected).abs() <= 0.36,
                    "native stroke {width} vs {expected}"
                );
            }
            for (actual, expected) in outside.into_iter().zip(native) {
                assert!(
                    (actual - expected).abs() <= 0.60,
                    "native frame {outside:?} vs {native:?}"
                );
            }
            assert_eq!(paragraph.content_height(), outside[3] - outside[1]);
        }
    }

    #[test]
    fn fx233_border_groups_preserve_cache_blocks_and_price_one_outer_frame() {
        use std::sync::Arc;
        let cached = Arc::new(fx233_bordered_paragraph(1, ST_Border::Single, 24, 8));
        let shared = |block: Arc<ParagraphBlock>| SharedLayoutBlock::Paragraph {
            block,
            semantics: crate::block::ParagraphSemantics {
                paint: Arc::new(WordParagraphPaint::default()),
                tb_rl_exact_baseline: None,
                border_group_before: false,
                source_node: Some(None),
                structure_id: None,
                reflow_direction: TextDirection::Auto,
            },
            body_index: None,
        };
        let mut blocks = vec![shared(cached.clone()), shared(cached.clone())];
        crate::block::collapse_shared_border_groups(&mut blocks);
        assert_eq!(
            cached.content_height(),
            42.0,
            "cached source frame stays complete"
        );
        let first = blocks[0].paragraph().unwrap();
        let second = blocks[1].paragraph().unwrap();
        assert_eq!(first.content_height() + second.content_height(), 62.0);
        assert!(first.borders.as_ref().unwrap().bottom.is_none());
        assert!(second.borders.as_ref().unwrap().top.is_none());
        // A new neighbour/style or break uses the original cache input again.
        let mut other = fx233_bordered_paragraph(1, ST_Border::Single, 48, 8);
        other.page_break_before = true;
        let mut changed = vec![shared(cached.clone()), shared(Arc::new(other))];
        crate::block::collapse_shared_border_groups(&mut changed);
        assert_eq!(changed[0].paragraph().unwrap().content_height(), 42.0);
        assert!(
            changed[0]
                .paragraph()
                .unwrap()
                .borders
                .as_ref()
                .unwrap()
                .bottom
                .is_some()
        );
        let mut warm = vec![shared(cached.clone()), shared(cached.clone())];
        crate::block::collapse_shared_border_groups(&mut warm);
        assert_eq!(format!("{blocks:?}"), format!("{warm:?}"));
    }

    #[test]
    fn fx233_group_bridge_stops_at_new_page() {
        let owned = |paragraph| SharedLayoutBlock::Owned {
            semantics: Some(crate::block::ParagraphSemantics {
                paint: Arc::new(WordParagraphPaint::default()),
                tb_rl_exact_baseline: None,
                border_group_before: false,
                source_node: Some(None),
                structure_id: None,
                reflow_direction: TextDirection::Auto,
            }),
            block: Box::new(LayoutBlock::Paragraph(paragraph)),
            reflow_direction: TextDirection::Auto,
            border_group_before: false,
            body_index: None,
        };
        let mut first = fx233_bordered_paragraph(1, ST_Border::Single, 24, 8);
        first.space_after = 12.0;
        let mut second = first.clone();
        second.space_before = 8.0;
        second.space_after = 0.0;
        let mut blocks = vec![owned(make_para(1, 580.0)), owned(first), owned(second)];
        crate::block::collapse_shared_border_groups(&mut blocks);
        let (pages, _) = paginate_with_media(
            &blocks,
            PageGeometry::default(),
            None,
            None,
            false,
            &FontManager::new_deterministic().unwrap(),
            &HashMap::new(),
            &NoteRegistry::default(),
            1,
            1,
        );
        assert_eq!(pages.len(), 2);
        let sides = pages[1]
            .elements
            .iter()
            .filter_map(|element| match element {
                PositionedElement::Line {
                    start, end, width, ..
                } if *width == 3.0 && start.x == end.x => {
                    Some((start.y.min(end.y), start.y.max(end.y)))
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(sides.len(), 2);
        assert!(
            sides
                .iter()
                .all(|(top, bottom)| *top == 72.0 && *bottom == 103.0),
            "no bridge or prior spacing crosses the page boundary: {sides:?}"
        );
    }

    #[test]
    fn fx233_split_frames_keep_first_top_last_bottom_and_all_verticals() {
        let fm = FontManager::new_deterministic().unwrap();
        let blocks = vec![
            LayoutBlock::Paragraph(make_para(1, 12.0)),
            LayoutBlock::Paragraph(fx233_bordered_paragraph(70, ST_Border::Single, 24, 8)),
        ];
        let (pages, _) = paginate(
            &blocks,
            PageGeometry::default(),
            None,
            false,
            &fm,
            &empty_media(),
            &NoteRegistry::default(),
        );
        assert_eq!(pages.len(), 3);
        for (page_index, page) in pages.iter().enumerate() {
            let lines = page
                .elements
                .iter()
                .filter_map(|element| match element {
                    PositionedElement::Line {
                        start, end, color, ..
                    } => Some((start, end, color)),
                    _ => None,
                })
                .collect::<Vec<_>>();
            assert_eq!(
                lines
                    .iter()
                    .filter(|(start, end, _)| start.x == end.x)
                    .count(),
                2,
                "every fragment has vertical edges"
            );
            assert_eq!(
                lines
                    .iter()
                    .filter(|(_, _, color)| **color == Color::BLACK)
                    .count(),
                usize::from(page_index == 0)
            );
            assert_eq!(
                lines
                    .iter()
                    .filter(|(_, _, color)| **color == Color::from_hex("0000FF"))
                    .count(),
                usize::from(page_index == 2)
            );
            for (start, end, _) in lines {
                assert!(
                    start.y >= 72.0 && end.y <= 720.0,
                    "fragment clipped {start:?} {end:?}"
                );
            }
        }
    }

    fn issue424_drawing_obstacles(
        mut blocks: Vec<ParagraphBlock>,
        mut facts: Vec<HeaderFooterBlockSemantics>,
    ) -> (Vec<ParagraphBlock>, Vec<HeaderFooterBlockSemantics>) {
        for (block, fact) in blocks.iter_mut().zip(&mut facts) {
            let HeaderFooterPlacement::Frame { properties, .. } = &fact.placement else {
                continue;
            };
            let drawing = AnchoredDrawing {
                rotation_degrees: 0.0,
                behind_doc: false,
                rel_h: ST_RelativeFromH::Margin,
                off_h: properties.x.map_or(0.0, |v| v.to_pt()),
                rel_v: if properties.v_anchor.as_deref() == Some("text") {
                    ST_RelativeFromV::Paragraph
                } else {
                    ST_RelativeFromV::Page
                },
                off_v: properties.y.map_or(0.0, |v| v.to_pt()),
                width: properties.w.unwrap().to_pt(),
                height: properties.h.unwrap().to_pt(),
                wrap: if properties.wrap.as_deref() == Some("notBeside") {
                    WrapType::TopAndBottom
                } else {
                    WrapType::Square
                },
                dist_top: 0.0,
                dist_bottom: 0.0,
                dist_left: 0.0,
                dist_right: 0.0,
                align_h: None,
                align_v: None,
                content: AnchoredContent::Shape {
                    preset: ShapePreset::Rect,
                    fill: None,
                    stroke: None,
                    text: Vec::new(),
                },
                alternate_text: None,
                structure_id: None,
            };
            block.lines.clear();
            block.anchored.push(drawing);
            Arc::make_mut(&mut fact.paint)
                .anchors
                .push(WordAnchorPaint::Shape {
                    paragraphs: Vec::new(),
                });
            fact.placement = HeaderFooterPlacement::Flow;
        }
        (blocks, facts)
    }

    #[test]
    fn issue424_tb_rl_baseline_keeps_reflow_metrics_decorations_groups_and_container_boxes_distinct()
     {
        for rich in [false, true] {
            let rtl = if rich { "<w:rtl/>" } else { "" };
            let text = if rich {
                "אבגד flowword ".repeat(30)
            } else {
                "flowword ".repeat(30)
            };
            let body = format!(
                r#"<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr><w:hyperlink r:id="link"><w:r><w:rPr>{rtl}<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="32"/><w:position w:val="4"/><w:u w:val="single"/><w:strike/><w:highlight w:val="yellow"/></w:rPr><w:t>{text}</w:t></w:r></w:hyperlink><w:fldSimple w:instr="PAGE"><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="32"/></w:rPr><w:t>0</w:t></w:r></w:fldSimple></w:p>"#
            );
            let mut input = fx233_input(&body);
            input
                .hyperlink_urls
                .insert("link".into(), "https://example.com/rotated".into());
            let rdocx_oxml::BodyContent::Paragraph(source) =
                input.document.body.content[0].as_ref()
            else {
                unreachable!()
            };
            let mut fm = FontManager::new_deterministic().unwrap();
            let original = crate::engine::layout_paragraph_with_source(
                source,
                468.0,
                &input.styles,
                &input,
                &MediaRegistry::new(&input.images),
                &mut fm,
                &mut crate::style_resolver::NumberingState::new(),
                &mut Vec::new(),
                None,
            )
            .unwrap();
            let original_bytes = format!("{original:?}");
            let geometry = PageGeometry::default();
            let wraps = [PlacedWrap {
                rect: Rect {
                    x: 72.0,
                    y: 82.0,
                    width: 72.0,
                    height: 24.0,
                },
                wrap: WrapType::Square,
                dist_top: 0.0,
                dist_bottom: 0.0,
                dist_left: 0.0,
                dist_right: 0.0,
            }];
            let reflow = reflow_around_wraps(
                &original,
                (
                    if rich {
                        TextDirection::RightToLeft
                    } else {
                        TextDirection::Auto
                    },
                    None,
                ),
                &wraps,
                10.0,
                &geometry,
                &fm,
                WrapReflowPolicy::Furniture,
            )
            .unwrap()
            .unwrap();
            let repeated = reflow_around_wraps(
                &original,
                (
                    if rich {
                        TextDirection::RightToLeft
                    } else {
                        TextDirection::Auto
                    },
                    None,
                ),
                &wraps,
                10.0,
                &geometry,
                &fm,
                WrapReflowPolicy::Furniture,
            )
            .unwrap()
            .unwrap();
            assert_eq!(
                format!("{:?}", reflow.paragraph.lines),
                format!("{:?}", repeated.paragraph.lines)
            );
            assert_ne!(
                format!("{:?}", original.lines),
                format!("{:?}", reflow.paragraph.lines),
                "must rebreak actual lines"
            );
            let raw = format!("{:?}", reflow.paragraph.lines);
            let mut elements = Vec::new();
            elements.extend(
                render_paragraph_lines(
                    &reflow.paragraph.lines,
                    ParagraphView {
                        line_start: 0,
                        paint: None,
                        baseline_policy: Some(ParagraphPaintBaseline::RotatedExact {
                            height: 12.0,
                            central: true,
                            fm: &fm,
                        }),
                        line_gaps: &reflow.before_lines,
                        border_group_before: false,
                        block: &reflow.paragraph,
                        semantics: None,
                        reflow_direction: if rich {
                            TextDirection::RightToLeft
                        } else {
                            TextDirection::Auto
                        },
                        reflow_allowed: false,
                    },
                    &geometry,
                    10.0,
                    (true, true, 0.0),
                    &HashMap::new(),
                )
                .expect("checked paragraph paint")
                .flatten()
                .expect("checked paragraph layers")
                .into_parts()
                .expect("checked paragraph map")
                .0,
            );
            let mut glyphs = 0;
            let mut boxes = 0;
            let mut fields = 0;
            let mut decorations = 0;
            let font = fm
                .resolve_font_for_metrics(Some("Arial"), false, false)
                .unwrap();
            let metrics = fm.metrics(font, 16.0).unwrap();
            let baseline = 0.8 * 12.0 + (metrics.ascent - metrics.descent) / 2.0;
            let mut decorated_metrics = None;
            for line in &reflow.paragraph.lines {
                for item in &line.items {
                    let segment = match item {
                        LineItem::Text(segment) => Some(segment),
                        LineItem::MultilingualText(segment) => Some(segment.base()),
                        _ => None,
                    };
                    if let Some(segment) = segment.filter(|segment| segment.strike) {
                        let observed = (segment.ascent, segment.descent);
                        if let Some(previous) = decorated_metrics {
                            assert_eq!(previous, observed, "fixture has uniform decorated metrics");
                        } else {
                            decorated_metrics = Some(observed);
                        }
                    }
                }
            }
            let (strike_ascent, underline_descent) =
                decorated_metrics.expect("actual raw decorated items");
            oxml_layout::walk(&elements, &mut |element, transform| {
                let run = match element {
                    PositionedElement::Text(run) => {
                        Some((run.origin, run.field_kind, run.text.as_str()))
                    }
                    PositionedElement::MultilingualText(run) => {
                        Some((run.origin, run.field_kind, run.logical_text.as_str()))
                    }
                    _ => None,
                };
                if let Some((origin, field, text)) = run
                    && !text.is_empty()
                {
                    glyphs += 1;
                    let physical = transform.apply(origin);
                    let authored_raise = if field.is_some() { 0.0 } else { 2.0 };
                    let line = (physical.y - 82.0 - baseline + authored_raise) / 12.0;
                    assert!(
                        (line - line.round()).abs() < 0.001,
                        "rich={rich}, text={text}, origin={physical:?}, baseline={baseline}"
                    );
                    if field == Some(oxml_layout::FieldKind::Page) {
                        fields += 1;
                    }
                }
                match element {
                    PositionedElement::FilledRect { rect, .. }
                    | PositionedElement::LinkAnnotation { rect, .. } => {
                        boxes += 1;
                        let rect = transform.transform_rect_bbox(*rect);
                        assert!((rect.height - 12.0).abs() < 0.001);
                        let line = (rect.y - 82.0) / 12.0;
                        assert!(
                            (line - line.round()).abs() < 0.001,
                            "container remains the restored line band: {rect:?}"
                        );
                    }
                    PositionedElement::Line { start, .. } => {
                        decorations += 1;
                        let y = transform.apply(*start).y;
                        // Every underline/strike follows the moved glyph baseline,
                        // including the authored2pt raise, rather than the raw ascent.
                        let underline =
                            (y - 82.0 - baseline + 2.0 - underline_descent * 0.3) / 12.0;
                        let strike = (y - 82.0 - baseline + 2.0 + strike_ascent * 0.3) / 12.0;
                        assert!(
                            (underline - underline.round()).abs() < 0.001
                                || (strike - strike.round()).abs() < 0.001,
                            "rich={rich}, decoration y={y}, raw ascent={strike_ascent}, raw descent={underline_descent}"
                        );
                    }
                    _ => {}
                }
            });
            assert!(
                glyphs > 10 && boxes > 10 && decorations > 10 && fields == 1,
                "all actual paint consumers must execute: {glyphs}/{boxes}/{decorations}/{fields}"
            );
            assert_eq!(
                raw,
                format!("{:?}", reflow.paragraph.lines),
                "painting preserves transient metrics"
            );
            assert_eq!(original_bytes, format!("{original:?}"));

            // An actual nested MarkedContent/Group text carrier shares the same
            // policy without replacing the child's font, size or local offset.
            let glyph = elements
                .iter()
                .find_map(|e| match e {
                    PositionedElement::Text(run) if !run.text.is_empty() => Some(run.clone()),
                    _ => None,
                })
                .unwrap_or_else(|| {
                    elements
                        .iter()
                        .find_map(|e| match e {
                            PositionedElement::MultilingualText(run) => {
                                Some(run.legacy_projection())
                            }
                            _ => None,
                        })
                        .unwrap()
                });
            let mut glyph = glyph;
            glyph.origin = Point { x: 0.0, y: 8.0 };
            let child_before = glyph.clone();
            let mut grouped = original.clone();
            grouped.lines[0].items = vec![LineItem::Group {
                width: 30.0,
                height: 12.0,
                baseline: Some(10.0),
                group: GroupElement {
                    transform: Transform::IDENTITY,
                    clip: None,
                    opacity: 1.0,
                    effects: Vec::new(),
                    children: vec![PositionedElement::MarkedContent {
                        structure: None,
                        children: vec![PositionedElement::Text(glyph)],
                    }],
                },
            }];
            let group_raw = format!("{:?}", grouped.lines);
            let mut painted = Vec::new();
            painted.extend(
                render_paragraph_lines(
                    &grouped.lines[..1],
                    ParagraphView {
                        line_start: 0,
                        paint: None,
                        baseline_policy: Some(ParagraphPaintBaseline::RotatedExact {
                            height: 12.0,
                            central: true,
                            fm: &fm,
                        }),
                        line_gaps: &[],
                        border_group_before: false,
                        block: &grouped,
                        semantics: None,
                        reflow_direction: TextDirection::Auto,
                        reflow_allowed: false,
                    },
                    &geometry,
                    10.0,
                    (true, true, 0.0),
                    &HashMap::new(),
                )
                .expect("checked paragraph paint")
                .flatten()
                .expect("checked paragraph layers")
                .into_parts()
                .expect("checked paragraph map")
                .0,
            );
            let mut found = 0;
            oxml_layout::walk(&painted, &mut |element, transform| {
                if let PositionedElement::Text(run) = element {
                    found += 1;
                    assert_eq!(run, &child_before);
                    assert!((transform.apply(run.origin).y - 82.0 - baseline + 2.0).abs() < 0.001);
                }
            });
            assert_eq!(found, 1);
            assert_eq!(group_raw, format!("{:?}", grouped.lines));

            // A graphics-only line supplies no text-face metric authority.
            // The text policy must retain its existing explicit group baseline.
            let mut graphic = original.clone();
            graphic.lines[0].ascent = 18.0;
            graphic.lines[0].descent = 2.0;
            graphic.lines[0].items = vec![LineItem::Group {
                width: 20.0,
                height: 20.0,
                baseline: Some(18.0),
                group: GroupElement {
                    transform: Transform::IDENTITY,
                    clip: None,
                    opacity: 1.0,
                    effects: Vec::new(),
                    children: vec![PositionedElement::FilledRect {
                        rect: Rect {
                            x: 0.0,
                            y: 0.0,
                            width: 20.0,
                            height: 20.0,
                        },
                        color: Color::BLACK,
                    }],
                },
            }];
            let mut graphic_paints = Vec::new();
            for policy in [
                None,
                Some(ParagraphPaintBaseline::RotatedExact {
                    height: 12.0,
                    central: true,
                    fm: &fm,
                }),
            ] {
                let mut painted = Vec::new();
                painted.extend(
                    render_paragraph_lines(
                        &graphic.lines[..1],
                        ParagraphView {
                            line_start: 0,
                            paint: None,
                            baseline_policy: policy,
                            line_gaps: &[],
                            border_group_before: false,
                            block: &graphic,
                            semantics: None,
                            reflow_direction: TextDirection::Auto,
                            reflow_allowed: false,
                        },
                        &geometry,
                        10.0,
                        (true, true, 0.0),
                        &HashMap::new(),
                    )
                    .expect("checked paragraph paint")
                    .flatten()
                    .expect("checked paragraph layers")
                    .into_parts()
                    .expect("checked paragraph map")
                    .0,
                );
                graphic_paints.push(format!("{painted:?}"));
            }
            assert_eq!(
                graphic_paints[0], graphic_paints[1],
                "a text baseline cannot move a carrier without qualified text metrics"
            );
        }
    }

    #[test]
    fn issue424_furniture_clearance_keeps_decorated_text_and_hit_boxes_in_content_bands() {
        let mut failures = Vec::new();
        for (rich, with_source, bordered, footer) in [
            (false, false, false, false),
            (false, true, true, true),
            (true, false, true, false),
            (true, true, false, true),
        ] {
            let border = if bordered {
                r#"<w:pBdr><w:top w:val="single" w:sz="8" w:space="2"/><w:bottom w:val="single" w:sz="8" w:space="2"/></w:pBdr>"#
            } else {
                ""
            };
            let rtl = if rich { "<w:rtl/>" } else { "" };
            let content = if rich {
                "אבגד flowword ".repeat(100)
            } else {
                "flowword ".repeat(100)
            };
            let body = format!(
                r#"<w:p><w:pPr>{border}<w:spacing w:line="240" w:lineRule="exact"/></w:pPr><w:hyperlink r:id="link"><w:r><w:rPr>{rtl}<w:highlight w:val="yellow"/></w:rPr><w:t>{content}</w:t></w:r></w:hyperlink><w:fldSimple w:instr="PAGE"><w:r><w:t>0</w:t></w:r></w:fldSimple></w:p>"#
            );
            let mut input = fx233_input(&body);
            input
                .hyperlink_urls
                .insert("link".into(), "https://example.com/clearance".into());
            let rdocx_oxml::document::BodyContent::Paragraph(p) =
                input.document.body.content[0].as_ref()
            else {
                panic!("paragraph")
            };
            let mut fm = FontManager::new_deterministic().unwrap();
            let node = oxml_layout::SourceNodeId::new(42).unwrap();
            let (paragraph, direction, paint) =
                crate::engine::layout_paragraph_with_source_and_direction(
                    p,
                    468.0,
                    &input.styles,
                    &input,
                    &MediaRegistry::new(&input.images),
                    &mut fm,
                    &mut crate::style_resolver::NumberingState::new(),
                    &mut Vec::new(),
                    with_source.then_some(node),
                    with_source.then_some(node),
                    None,
                )
                .unwrap();
            let first_ascent = paragraph.lines[0].ascent;
            let frame = |width: i32, y: i32, wrap: &str| HeaderFooterBlockSemantics {
                placement: HeaderFooterPlacement::Frame {
                    properties: Box::new(rdocx_oxml::CT_FramePr {
                        w: Some(rdocx_oxml::Twips(width)),
                        h: Some(rdocx_oxml::Twips(1200)),
                        h_rule: Some("exact".into()),
                        h_anchor: Some("margin".into()),
                        v_anchor: Some(if footer { "text" } else { "page" }.into()),
                        y: Some(rdocx_oxml::Twips(y)),
                        wrap: Some(wrap.into()),
                        ..Default::default()
                    }),
                    paragraphs: 1,
                },
                ..Default::default()
            };
            // A real narrow side reservation also exercises line rebreak and
            // makes the later vertical gap distinct from an unchanged paragraph.
            let facts = vec![
                frame(100, if footer { 0 } else { 360 }, "around"),
                frame(2400, if footer { 1040 } else { 1400 }, "notBeside"),
                HeaderFooterBlockSemantics {
                    paint: Arc::new(paint),
                    direction,
                    ..Default::default()
                },
            ];
            let original = vec![make_para(1, 12.0), make_para(1, 12.0), paragraph];

            let geometry = PageGeometry {
                header_distance: 18.0,
                footer_distance: 18.0,
                ..Default::default()
            };
            let (original, facts) = issue424_drawing_obstacles(original, facts);
            let before = format!("{original:?}");
            let prepared = prepare_furniture(
                &original,
                Some(&facts),
                &geometry,
                test_furniture_story(footer),
                &fm,
            )
            .unwrap();
            let obstacle = prepared.wraps[1].rect;
            let mut elements = Vec::new();
            let mut behind = Vec::new();
            let mut front = Vec::new();
            {
                let painted =
                    render_hf_blocks(&prepared, Some(&facts), &geometry, 1, &HashMap::new())
                        .expect("checked furniture paint");
                elements.extend(painted.regular.into_parts().unwrap().0);
                behind.extend(painted.behind.into_parts().unwrap().0);
                front.extend(painted.front.into_parts().unwrap().0);
            };
            let mut glyphs = 0;
            let mut multilingual = 0;
            let mut highlights = 0;
            let mut links = 0;
            let mut fields = 0;
            let mut first = None;
            oxml_layout::walk(&elements, &mut |element, transform| {
                let mut check_box = |kind: &str, rect: &Rect| {
                    let rect = transform.transform_rect_bbox(*rect);
                    if rect.height > 12.01
                        || rect.y < obstacle.y + obstacle.height - 0.01
                            && rect.y + rect.height > obstacle.y + 0.01
                    {
                        failures.push(format!("rich={rich},source={with_source},bordered={bordered},footer={footer}: {kind} spans skipped band: {rect:?} vs{obstacle:?}"));
                    }
                };
                match element {
                    PositionedElement::FilledRect { rect, color }
                        if *color == Color::from_hex("FFFF00") =>
                    {
                        highlights += 1;
                        check_box("highlight", rect);
                    }
                    PositionedElement::LinkAnnotation { rect, url } => {
                        assert_eq!(url, "https://example.com/clearance");
                        links += 1;
                        check_box("link", rect);
                    }
                    PositionedElement::Text(run) => {
                        glyphs += 1;
                        first.get_or_insert(transform.apply(run.origin).y);
                        if run.field_kind == Some(oxml_layout::FieldKind::Page) {
                            fields += 1;
                            if with_source {
                                assert_eq!(run.field_source.unwrap().node, node);
                            }
                        } else if with_source {
                            assert_eq!(run.source.unwrap().node, node);
                        }
                    }
                    PositionedElement::MultilingualText(run) => {
                        glyphs += 1;
                        multilingual += 1;
                        first.get_or_insert(transform.apply(run.origin).y);
                        if run.field_kind == Some(oxml_layout::FieldKind::Page) {
                            fields += 1;
                            if with_source {
                                assert_eq!(run.field_source.unwrap().node, node);
                            }
                        } else if with_source {
                            assert_eq!(run.source.unwrap().node, node);
                        }
                    }
                    _ => {}
                }
            });
            assert!(
                glyphs > 5 && highlights > 5 && links > 5 && fields == 1,
                "actual decorated publishers must execute"
            );
            assert_eq!(multilingual > 0, rich);
            if (first.unwrap() - prepared.origin - first_ascent).abs() > 0.01 {
                failures.push(format!(
                    "earlier baseline changed rich={rich},footer={footer}"
                ));
            }
            assert_eq!(format!("{original:?}"), before);
        }
        assert!(
            failures.is_empty(),
            "{} occupied-band mismatches, first={:?}",
            failures.len(),
            failures.first()
        );
    }

    #[test]
    fn issue424_furniture_keeps_earlier_lines_and_prices_later_clearance_once() {
        let mut failures = Vec::new();
        for footer in [false, true] {
            for (bordered, at_origin) in [(false, false), (true, false), (true, true)] {
                let borders = if bordered {
                    r#"<w:pBdr><w:top w:val="single" w:sz="8" w:space="2"/><w:bottom w:val="single" w:sz="8" w:space="2"/></w:pBdr>"#
                } else {
                    ""
                };
                let body = format!(
                    r#"<w:p><w:pPr>{borders}<w:spacing w:after="160" w:line="240" w:lineRule="exact"/></w:pPr><w:r><w:t>{}</w:t></w:r></w:p><w:p><w:r><w:t>AFTER_WORD</w:t></w:r></w:p>"#,
                    "flowword ".repeat(100)
                );
                let input = fx233_input(&body);
                let mut fm = FontManager::new_deterministic().unwrap();
                let mut shaped = Vec::new();
                for item in &input.document.body.content {
                    let rdocx_oxml::document::BodyContent::Paragraph(p) = item.as_ref() else {
                        panic!("paragraph")
                    };
                    shaped.push(
                        crate::engine::layout_paragraph(
                            p,
                            468.0,
                            &input.styles,
                            &input,
                            &MediaRegistry::new(&input.images),
                            &mut fm,
                            &mut crate::style_resolver::NumberingState::new(),
                            &mut Vec::new(),
                        )
                        .unwrap(),
                    );
                }
                let natural_first = shaped[0].lines[0].ascent;
                let original = vec![make_para(1, 12.0), shaped.remove(0), shaped.remove(0)];

                let facts = vec![
                    HeaderFooterBlockSemantics {
                        placement: HeaderFooterPlacement::Frame {
                            properties: Box::new(rdocx_oxml::CT_FramePr {
                                w: Some(rdocx_oxml::Twips(2400)),
                                h: Some(rdocx_oxml::Twips(1200)),
                                h_rule: Some("exact".into()),
                                h_anchor: Some("margin".into()),
                                v_anchor: Some(if footer { "text" } else { "page" }.into()),
                                y: Some(rdocx_oxml::Twips(if at_origin {
                                    if footer { 0 } else { 360 }
                                } else if footer {
                                    1040
                                } else {
                                    1400
                                })),
                                wrap: Some("notBeside".into()),
                                ..Default::default()
                            }),
                            paragraphs: 1,
                        },
                        ..Default::default()
                    },
                    HeaderFooterBlockSemantics::default(),
                    HeaderFooterBlockSemantics {
                        flow_gap: 8.0,
                        ..Default::default()
                    },
                ];
                let geometry = PageGeometry {
                    header_distance: 18.0,
                    footer_distance: 18.0,
                    ..Default::default()
                };
                let (original, facts) = issue424_drawing_obstacles(original, facts);
                let before = format!("{original:?}");
                let prepared = prepare_furniture(
                    &original,
                    Some(&facts),
                    &geometry,
                    test_furniture_story(footer),
                    &fm,
                )
                .unwrap();
                let mut elements = Vec::new();
                let mut behind = Vec::new();
                let mut front = Vec::new();
                {
                    let painted =
                        render_hf_blocks(&prepared, Some(&facts), &geometry, 1, &HashMap::new())
                            .expect("checked furniture paint");
                    elements.extend(painted.regular.into_parts().unwrap().0);
                    behind.extend(painted.behind.into_parts().unwrap().0);
                    front.extend(painted.front.into_parts().unwrap().0);
                };
                let obstacle = prepared.wraps[0].rect;
                let mut flow = Vec::new();
                let mut following = Vec::new();
                oxml_layout::walk(&elements, &mut |element, transform| {
                    if let PositionedElement::Text(run) = element {
                        if run.text.contains("flowword") {
                            flow.push(transform.apply(run.origin));
                        }
                        if run.text.contains("AFTER_WORD") {
                            following.push(transform.apply(run.origin));
                        }
                    }
                });
                let expected_first = if at_origin {
                    obstacle.y + obstacle.height + natural_first - 3.0
                } else {
                    prepared.origin + natural_first
                };
                if (flow[0].y - expected_first).abs() > 0.01 {
                    failures.push(format!("footer={footer},bordered={bordered},at_origin={at_origin}: first line expected{expected_first},actual{}",flow[0].y));
                }
                let plain_baseline = original[1].lines[1].ascent;
                let mut above = 0;
                let mut below = 0;
                for point in &flow {
                    let top = point.y - plain_baseline;
                    if top + 12.0 <= obstacle.y + 0.01 {
                        above += 1;
                    }
                    if top >= obstacle.y + obstacle.height - 0.01 {
                        below += 1;
                    }
                    if top < obstacle.y + obstacle.height - 0.01 && top + 12.0 > obstacle.y + 0.01 {
                        failures.push(format!("footer={footer},bordered={bordered}: content band{top}..{} intersects {obstacle:?}",top+12.0));
                    }
                }
                if (!at_origin && above < 3) || (at_origin && above != 0) || below < 1 {
                    failures.push(format!("footer={footer},bordered={bordered}: requires both earlier/later text, above={above},below={below}"));
                }
                if bordered {
                    let mut horizontal = Vec::new();
                    oxml_layout::walk(&elements, &mut |element, transform| {
                        if let PositionedElement::Line { start, end, .. } = element
                            && start.y == end.y
                        {
                            horizontal.push(transform.apply(*start).y);
                        }
                    });
                    assert_eq!(horizontal.len(), 2);
                    let bottom = horizontal.into_iter().fold(f64::NEG_INFINITY, f64::max);
                    let expected = prepared.starts[1] + prepared.block_height(1) - 0.5;
                    assert!(
                        (bottom - expected).abs() < 0.01,
                        "border prices later gaps once and first offset only at origin: bottom={bottom},expected={expected},at_origin={at_origin}"
                    );
                }
                assert_eq!(following.len(), 1);
                assert!(
                    (prepared.starts[2] - prepared.starts[1] - prepared.block_height(1) - 8.0)
                        .abs()
                        < 0.01,
                    "following paragraph prices prepared height and after spacing once"
                );
                assert!(
                    (following[0].y - prepared.starts[2] - original[2].lines[0].ascent).abs()
                        < 0.01
                );
                assert_eq!(
                    prepared.blocks[1]
                        .lines
                        .iter()
                        .map(|line| (line.height, line.ascent))
                        .collect::<Vec<_>>(),
                    original[1]
                        .lines
                        .iter()
                        .map(|line| (line.height, line.ascent))
                        .collect::<Vec<_>>(),
                    "clearance must not rewrite raw Word line metrics"
                );
                assert_eq!(format!("{original:?}"), before);
            }
        }
        assert!(failures.is_empty(), "{failures:?}");
    }

    #[test]
    fn issue424_furniture_narrowing_reserves_later_obstacles_in_complete_line_bands() {
        let mut failures = Vec::new();
        for words in [24, 30, 36] {
            for footer in [false, true] {
                let body = format!(
                    r#"<w:p><w:pPr><w:spacing w:line="240" w:lineRule="exact"/></w:pPr><w:r><w:t>{}</w:t></w:r></w:p>"#,
                    "flowword ".repeat(words)
                );
                let input = fx233_input(&body);
                let rdocx_oxml::document::BodyContent::Paragraph(source) =
                    input.document.body.content[0].as_ref()
                else {
                    panic!("paragraph")
                };
                let mut fm = FontManager::new_deterministic().unwrap();
                let paragraph = crate::engine::layout_paragraph(
                    source,
                    468.0,
                    &input.styles,
                    &input,
                    &MediaRegistry::new(&input.images),
                    &mut fm,
                    &mut crate::style_resolver::NumberingState::new(),
                    &mut Vec::new(),
                )
                .unwrap();
                let original_lines = paragraph.lines.len();
                let frame = |width: i32, x: i32, y: i32| HeaderFooterBlockSemantics {
                    placement: HeaderFooterPlacement::Frame {
                        properties: Box::new(rdocx_oxml::CT_FramePr {
                            w: Some(rdocx_oxml::Twips(width)),
                            h: Some(rdocx_oxml::Twips(1200)),
                            h_rule: Some("exact".into()),
                            h_anchor: Some("margin".into()),
                            v_anchor: Some(if footer { "text" } else { "page" }.into()),
                            x: Some(rdocx_oxml::Twips(x)),
                            y: Some(rdocx_oxml::Twips(y)),
                            wrap: Some("around".into()),
                            ..Default::default()
                        }),
                        paragraphs: 1,
                    },
                    ..Default::default()
                };
                let facts = vec![
                    frame(7200, 0, if footer { 0 } else { 360 }),
                    frame(2160, 7200, if footer { 1440 } else { 1800 }),
                    HeaderFooterBlockSemantics::default(),
                ];
                let source = vec![make_para(1, 12.0), make_para(1, 12.0), paragraph];

                let geometry = PageGeometry {
                    header_distance: 18.0,
                    footer_distance: 18.0,
                    ..Default::default()
                };
                let (source, facts) = issue424_drawing_obstacles(source, facts);
                let before = format!("{source:?}");
                let prepared = prepare_furniture(
                    &source,
                    Some(&facts),
                    &geometry,
                    test_furniture_story(footer),
                    &fm,
                )
                .unwrap();
                let obstacle = prepared.wraps[1].rect;
                let mut y = prepared.starts[2] + prepared.blocks[2].content_offset_top;
                let mut reached = false;
                for (index, line) in prepared.blocks[2].lines.iter().enumerate() {
                    if y + line.height > obstacle.y && y < obstacle.y + obstacle.height {
                        reached = true;
                        if line.indent_left + line.available_width > 360.0 + 0.01 {
                            failures.push(format!("words={words},footer={footer},original={original_lines},final={},line{index} band{y}..{} reaches later obstacle{obstacle:?}, allowed right={}",prepared.blocks[2].lines.len(),y+line.height,line.indent_left+line.available_width));
                        }
                    }
                    y += line.height;
                }
                assert!(
                    reached,
                    "must exercise growth into later obstacle, words={words},footer={footer}"
                );
                assert_eq!(format!("{source:?}"), before);
            }
        }
        assert!(failures.is_empty(), "{failures:?}");
    }

    #[test]
    fn fx233_short_wrap_reserves_the_actual_first_text_band_on_every_pass() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let mut segment = directional_test_segment("Wrapped text", TextDirection::Auto, None, None);
        segment.font_id = fm.resolve_font(Some("Calibri"), false, false).unwrap();
        let items = vec![oxml_layout::InlineItem::Text(segment)];
        let params = oxml_layout::LineBreakParams {
            available_width: 468.0,
            line_spacing: oxml_layout::LineSpacing::Exact(20.0),
            ..Default::default()
        };
        let mut paragraph = fx233_bordered_paragraph(1, ST_Border::Single, 24, 8);
        paragraph.lines = break_into_lines(&items, &params, &fm).unwrap();
        paragraph.add_border_padding();
        paragraph.reflow = Some(Box::new(crate::block::ParagraphReflow {
            items,
            params,
            grid_line_pitch_pt: None,
            paragraph_mark: None,
        }));
        let wrap = PlacedWrap {
            // Below the unpadded20pt extent, inside the actual83..103pt
            // text band after the11pt top frame band.
            rect: Rect {
                x: 72.0,
                y: 93.0,
                width: 30.0,
                height: 4.0,
            },
            wrap: WrapType::Square,
            dist_top: 0.0,
            dist_bottom: 0.0,
            dist_left: 0.0,
            dist_right: 0.0,
        };
        let geometry = PageGeometry::default();
        let adjusted = reflow_around_wraps(
            &paragraph,
            (TextDirection::Auto, None),
            std::slice::from_ref(&wrap),
            0.0,
            &geometry,
            &fm,
            WrapReflowPolicy::Body,
        )
        .map(|result| result.map(|reflowed| reflowed.paragraph))
        .unwrap()
        .expect("short drawing intersects the padded first content band");
        assert_eq!(
            adjusted.lines[0].indent_left, 30.0,
            "first-line reservation survives both passes"
        );
        let repeated = reflow_around_wraps(
            &adjusted,
            (TextDirection::Auto, None),
            std::slice::from_ref(&wrap),
            0.0,
            &geometry,
            &fm,
            WrapReflowPolicy::Body,
        )
        .map(|result| result.map(|reflowed| reflowed.paragraph))
        .unwrap()
        .unwrap();
        assert_eq!(
            format!("{:?}", adjusted.lines),
            format!("{:?}", repeated.lines)
        );
        let mut elements = Vec::new();
        elements.extend(
            render_paragraph_lines(
                &adjusted.lines,
                ParagraphView {
                    line_start: 0,
                    paint: None,
                    baseline_policy: None,
                    line_gaps: &[],
                    block: &adjusted,
                    border_group_before: false,
                    semantics: None,
                    reflow_direction: TextDirection::Auto,
                    reflow_allowed: false,
                },
                &geometry,
                0.0,
                (true, true, 0.0),
                &HashMap::new(),
            )
            .expect("checked paragraph paint")
            .flatten()
            .expect("checked paragraph layers")
            .into_parts()
            .expect("checked paragraph map")
            .0,
        );
        assert!(
            elements
                .iter()
                .filter_map(|element| match element {
                    PositionedElement::Text(run) => Some(run.origin.x),
                    _ => None,
                })
                .all(|x| x >= wrap.rect.x + wrap.rect.width),
            "text clears the drawing horizontally"
        );
        paragraph.remove_group_border_edges(true, true);
        assert!(
            reflow_around_wraps(
                &paragraph,
                (TextDirection::Auto, None),
                &[wrap],
                0.0,
                &geometry,
                &fm,
                WrapReflowPolicy::Body
            )
            .map(|result| result.map(|reflowed| reflowed.paragraph))
            .unwrap()
            .is_none(),
            "unbordered first line does not intersect this drawing"
        );
    }

    #[test]
    fn fx233_wrap_reflow_reapplies_border_bands_once() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let mut segment = directional_test_segment("Wrapped text", TextDirection::Auto, None, None);
        segment.font_id = fm.resolve_font(Some("Calibri"), false, false).unwrap();
        let items = vec![oxml_layout::InlineItem::Text(segment)];
        let params = oxml_layout::LineBreakParams {
            available_width: 468.0,
            ..Default::default()
        };
        let fresh_lines = break_into_lines(&items, &params, &fm).unwrap();
        let mut paragraph = fx233_bordered_paragraph(1, ST_Border::Single, 24, 8);
        paragraph.lines = fresh_lines;
        paragraph.add_border_padding();
        paragraph.reflow = Some(Box::new(crate::block::ParagraphReflow {
            items,
            params,
            grid_line_pitch_pt: None,
            paragraph_mark: None,
        }));
        let wrap = PlacedWrap {
            rect: Rect {
                x: 72.0,
                y: 72.0,
                width: 30.0,
                height: 80.0,
            },
            wrap: WrapType::Square,
            dist_top: 0.0,
            dist_bottom: 0.0,
            dist_left: 0.0,
            dist_right: 0.0,
        };
        let adjusted = reflow_around_wraps(
            &paragraph,
            (TextDirection::Auto, None),
            std::slice::from_ref(&wrap),
            0.0,
            &PageGeometry::default(),
            &fm,
            WrapReflowPolicy::Body,
        )
        .map(|result| result.map(|reflowed| reflowed.paragraph))
        .unwrap()
        .unwrap();
        let repeated = reflow_around_wraps(
            &adjusted,
            (TextDirection::Auto, None),
            &[wrap],
            0.0,
            &PageGeometry::default(),
            &fm,
            WrapReflowPolicy::Body,
        )
        .map(|result| result.map(|reflowed| reflowed.paragraph))
        .unwrap()
        .unwrap();
        assert_eq!(
            format!("{:?}", adjusted.lines),
            format!("{:?}", repeated.lines),
            "fresh re-break never stacks existing frame bands"
        );
        let mut unframed = adjusted.clone();
        unframed.remove_group_border_edges(true, true);
        assert_eq!(adjusted.content_height() - unframed.content_height(), 22.0);
        assert_eq!(adjusted.lines[0].ascent - unframed.lines[0].ascent, 11.0);
    }

    #[test]
    fn fx233_frame_bands_preserve_glyph_highlight_and_note_line_geometry() {
        let mut paragraph = fx233_bordered_paragraph(1, ST_Border::Single, 24, 8);
        let mut segment = directional_test_segment("X", TextDirection::Auto, None, None);
        segment.highlight = Some(Color::from_hex("FFFF00"));
        paragraph.lines[0].items = vec![LineItem::Text(segment)];
        let mut elements = Vec::new();
        elements.extend(
            render_paragraph_lines(
                &paragraph.lines,
                ParagraphView {
                    line_start: 0,
                    paint: None,
                    baseline_policy: None,
                    line_gaps: &[],
                    border_group_before: false,
                    block: &paragraph,
                    semantics: None,
                    reflow_direction: TextDirection::Auto,
                    reflow_allowed: false,
                },
                &PageGeometry::default(),
                0.0,
                (true, true, 0.0),
                &HashMap::new(),
            )
            .expect("checked paragraph paint")
            .flatten()
            .expect("checked paragraph layers")
            .into_parts()
            .expect("checked paragraph map")
            .0,
        );
        let highlight = elements
            .iter()
            .find_map(|element| match element {
                PositionedElement::FilledRect { rect, color }
                    if *color == Color::from_hex("FFFF00") =>
                {
                    Some(rect)
                }
                _ => None,
            })
            .unwrap();
        assert_eq!(highlight.y, 83.0);
        assert_eq!(highlight.height, 20.0);
        let glyph = elements
            .iter()
            .find_map(|element| match element {
                PositionedElement::Text(run) => Some(run),
                _ => None,
            })
            .unwrap();
        assert_eq!(glyph.origin.y, 83.0 + 20.0 * 0.77);
        // Notes flatten these same lines, preserving both frame bands once.
        assert_eq!(
            paragraph.lines.iter().map(|line| line.height).sum::<f64>(),
            42.0
        );
        assert_eq!(paragraph.lines[0].ascent, 20.0 * 0.77 + 11.0);
    }

    #[test]
    fn fx233_fifteen_point_border_has_correct_paint_geometry() {
        let mut edge = CT_BorderEdge::new(ST_Border::Dashed);
        edge.sz = Some(120);
        edge.space = Some(8);
        let borders = CT_PBdr {
            top: Some(edge),
            ..CT_PBdr::default()
        };
        let mut elements = Vec::new();
        render_paragraph_border_edges(
            &borders,
            Rect {
                x: 72.0,
                y: 72.0,
                width: 200.0,
                height: 48.0,
            },
            (true, true, 0.0),
            &mut elements,
        );
        let PositionedElement::Line { start, width, .. } = elements[0] else {
            panic!("expected a top border line");
        };
        assert_eq!(width, 15.0, "sz120 is fifteen points");
        assert_eq!(
            start.y + width / 2.0,
            64.0,
            "space measures clear distance to the inner border edge"
        );
    }

    #[test]
    fn fx233_raw_fifteen_border_size_keeps_eighth_point_units() {
        let mut edge = CT_BorderEdge::new(ST_Border::Dashed);
        edge.sz = Some(15);
        let borders = CT_PBdr {
            top: Some(edge),
            ..CT_PBdr::default()
        };
        let mut elements = Vec::new();
        render_paragraph_border_edges(
            &borders,
            Rect {
                x: 72.0,
                y: 72.0,
                width: 200.0,
                height: 48.0,
            },
            (true, true, 0.0),
            &mut elements,
        );
        let PositionedElement::Line { width, .. } = elements[0] else {
            panic!("expected a top border line");
        };
        assert_eq!(width, 1.875, "raw sz15 retains eighth-point units");
    }

    #[test]
    fn line_styles_without_a_pattern_draw_as_the_nearest_one_and_art_draws_none() {
        use rdocx_oxml::borders::{CT_BorderEdge, CT_PBdr};

        let drawn = |token: &str| {
            let mut edge = CT_BorderEdge::new(ST_Border::from_str(token).unwrap());
            edge.sz = Some(8);
            let borders = CT_PBdr {
                top: Some(edge),
                ..CT_PBdr::default()
            };
            let mut elements = Vec::new();
            render_border_edges(&borders, 72.0, 72.0, 200.0, 20.0, &mut elements);
            elements
                .iter()
                .map(|element| match element {
                    PositionedElement::Line { dash_pattern, .. } => *dash_pattern,
                    other => panic!("{token} drew {other:?}"),
                })
                .collect::<Vec<_>>()
        };

        assert_eq!(drawn("dashSmallGap"), drawn("dashed"));
        assert_eq!(drawn("dashSmallGap"), [Some((3.0, 2.0))]);
        assert_eq!(drawn("dashDotStroked"), drawn("dotDash"));
        assert_eq!(drawn("thinThickThinSmallGap"), [None]);
        assert_eq!(drawn("thinThickThinLargeGap"), drawn("triple"));
        assert!(drawn("apples").is_empty());
        assert!(drawn("custom").is_empty());
    }

    /// The same offset must land somewhere different once the paragraph moves.
    /// This is the property the old code could not express at all.
    #[test]
    fn paragraph_relative_anchor_tracks_the_paragraph() {
        let g = PageGeometry::default();
        let near_top = resolve_anchor_v(ST_RelativeFromV::Paragraph, 5.0, None, 0.0, &g, 0.0);
        let further_down = resolve_anchor_v(ST_RelativeFromV::Paragraph, 5.0, None, 0.0, &g, 300.0);
        assert_eq!(near_top, 77.0);
        assert_eq!(further_down, 377.0);
        assert!(further_down > near_top);
    }

    // F-X016, alignment placement and text wrapping.

    #[test]
    fn an_aligned_anchor_resolves_against_its_frame() {
        let g = PageGeometry::default();
        let width = 100.0;
        let height = 50.0;

        // Margin frame: the text area.
        let text_left = g.margin_left;
        let text_width = g.page_width - g.margin_left - g.margin_right;

        assert_eq!(
            resolve_anchor_h(
                ST_RelativeFromH::Margin,
                999.0,
                Some(AnchorAlignH::Left),
                width,
                &g,
                0.0
            ),
            text_left,
            "an alignment replaces the offset rather than adding to it"
        );
        assert_eq!(
            resolve_anchor_h(
                ST_RelativeFromH::Margin,
                0.0,
                Some(AnchorAlignH::Right),
                width,
                &g,
                0.0
            ),
            text_left + text_width - width
        );
        assert_eq!(
            resolve_anchor_h(
                ST_RelativeFromH::Margin,
                0.0,
                Some(AnchorAlignH::Center),
                width,
                &g,
                0.0
            ),
            text_left + (text_width - width) / 2.0
        );

        // Page frame, vertical axis.
        assert_eq!(
            resolve_anchor_v(
                ST_RelativeFromV::Page,
                0.0,
                Some(AnchorAlignV::Top),
                height,
                &g,
                0.0
            ),
            0.0
        );
        assert_eq!(
            resolve_anchor_v(
                ST_RelativeFromV::Page,
                0.0,
                Some(AnchorAlignV::Bottom),
                height,
                &g,
                0.0
            ),
            g.page_height - height
        );
    }

    #[test]
    fn an_anchor_without_an_alignment_still_uses_its_offset() {
        // This is what keeps every existing baseline still.
        let g = PageGeometry::default();
        assert_eq!(
            resolve_anchor_h(ST_RelativeFromH::Page, 10.0, None, 100.0, &g, 0.0),
            10.0
        );
        assert_eq!(
            resolve_anchor_h(ST_RelativeFromH::Margin, 10.0, None, 100.0, &g, 0.0),
            g.margin_left + 10.0
        );
        assert_eq!(
            resolve_anchor_v(ST_RelativeFromV::Paragraph, 5.0, None, 50.0, &g, 300.0),
            g.margin_top + 300.0 + 5.0
        );
    }

    // F-X019, paragraph-relative drawings in later blocks should wrap.

    fn wrapping_drawing(rel_v: ST_RelativeFromV) -> AnchoredDrawing {
        AnchoredDrawing {
            rotation_degrees: 0.0,
            behind_doc: false,
            rel_h: ST_RelativeFromH::Margin,
            off_h: 0.0,
            rel_v,
            off_v: 0.0,
            width: 100.0,
            height: 50.0,
            wrap: WrapType::Square,
            dist_top: 0.0,
            dist_bottom: 0.0,
            dist_left: 0.0,
            dist_right: 0.0,
            align_h: None,
            align_v: None,
            content: AnchoredContent::Image {
                media_id: MediaId(1),
            },
            alternate_text: None,
            structure_id: None,
        }
    }

    fn para_anchoring(rel_v: ST_RelativeFromV) -> LayoutBlock {
        let mut para = make_para(1, 14.0);
        para.anchored = vec![wrapping_drawing(rel_v)];
        LayoutBlock::Paragraph(para)
    }

    #[test]
    fn the_two_pass_predicate_matches_only_paragraph_relative_wraps() {
        assert!(!has_paragraph_relative_wrap(&[LayoutBlock::Paragraph(
            make_para(3, 14.0)
        )]));
        assert!(!has_paragraph_relative_wrap(&[para_anchoring(
            ST_RelativeFromV::Page
        )]));
        assert!(has_paragraph_relative_wrap(&[para_anchoring(
            ST_RelativeFromV::Paragraph
        )]));
        assert!(has_paragraph_relative_wrap(&[para_anchoring(
            ST_RelativeFromV::Line
        )]));

        // A paragraph-relative drawing that does not wrap pushes nothing
        // aside, so it must not buy the document a second pass.
        let mut still = wrapping_drawing(ST_RelativeFromV::Paragraph);
        still.wrap = WrapType::None;
        let mut para = make_para(1, 14.0);
        para.anchored = vec![still];
        assert!(!has_paragraph_relative_wrap(&[LayoutBlock::Paragraph(
            para
        )]));
    }

    /// One empty row, which is all the two-pass predicate looks at.
    fn table_block(floating: Option<FloatingTable>) -> LayoutBlock {
        LayoutBlock::Table(crate::table::TableBlock {
            structure_id: None,
            col_widths: vec![100.0],
            rows: vec![crate::table::TableRow {
                structure_id: None,
                cells: Vec::new(),
                height: 12.0,
                is_header: false,
                cant_split: false,
                min_height: 0.0,
                offset_left: 0.0,
            }],
            header_row_indices: Vec::new(),
            table_width: 100.0,
            table_indent: 0.0,
            borders: None,
            bidi_visual: false,
            floating: floating.map(Box::new),
        })
    }

    fn float_anchored(rel_v: ST_RelativeFromV) -> FloatingTable {
        FloatingTable {
            rel_h: ST_RelativeFromH::Margin,
            off_h: 0.0,
            align_h: None,
            rel_v,
            off_v: 0.0,
            align_v: None,
            dist_top: 4.0,
            dist_bottom: 4.0,
            dist_left: 9.0,
            dist_right: 9.0,
            overlap_allowed: true,
        }
    }

    /// The guard for the wrap extensions staying inert on a document with no
    /// float. `has_paragraph_relative_wrap` gates the second pagination pass,
    /// and that gate is on the path every sample and every corpus document
    /// takes. Widening it to see a floating table must not widen it to see an
    /// ordinary one.
    #[test]
    fn a_document_with_no_floating_table_still_paginates_in_one_pass() {
        assert!(!has_paragraph_relative_wrap(&[
            LayoutBlock::Paragraph(make_para(3, 14.0)),
            table_block(None),
            LayoutBlock::Paragraph(make_para(2, 14.0)),
        ]));

        // A float measured from the page or a margin resolves to the same place
        // on every page, so it does not buy a second pass either.
        assert!(!has_paragraph_relative_wrap(&[table_block(Some(
            float_anchored(ST_RelativeFromV::Page)
        ))]));
        assert!(!has_paragraph_relative_wrap(&[table_block(Some(
            float_anchored(ST_RelativeFromV::Margin)
        ))]));

        // A float measured from its own block is the one case that does.
        assert!(has_paragraph_relative_wrap(&[table_block(Some(
            float_anchored(ST_RelativeFromV::Paragraph)
        ))]));
        assert!(has_paragraph_relative_wrap(&[table_block(Some(
            float_anchored(ST_RelativeFromV::Line)
        ))]));
    }

    #[test]
    fn pass_one_ignores_paragraph_relative_anchors() {
        let fm = FontManager::new();
        let media = HashMap::new();
        let notes = NoteRegistry::default();
        let empty = ResolvedWraps::new();
        let blocks = vec![
            LayoutBlock::Paragraph(make_para(3, 14.0)),
            para_anchoring(ST_RelativeFromV::Paragraph),
            para_anchoring(ST_RelativeFromV::Page),
        ];
        let pager = Pager::new(
            PageGeometry::default(),
            None,
            None,
            false,
            false,
            false,
            None,
            &media,
            &notes,
            &fm,
            &empty,
            1,
            1,
            true,
            None,
            None,
        );

        // With nothing resolved, the look-ahead offers the page-relative
        // drawing and nothing else, which is what it did before this story.
        assert_eq!(pager.lookahead_wraps(0, &blocks).len(), 1);
    }

    #[test]
    fn the_lookahead_offers_a_resolved_rect_only_on_its_own_page() {
        let fm = FontManager::new();
        let media = HashMap::new();
        let notes = NoteRegistry::default();
        let blocks = vec![
            LayoutBlock::Paragraph(make_para(3, 14.0)),
            para_anchoring(ST_RelativeFromV::Paragraph),
        ];
        let placed = PlacedWrap {
            rect: Rect {
                x: 100.0,
                y: 200.0,
                width: 100.0,
                height: 50.0,
            },
            wrap: WrapType::Square,
            dist_top: 0.0,
            dist_bottom: 0.0,
            dist_left: 0.0,
            dist_right: 0.0,
        };

        for (recorded_page, expected) in [(1usize, 1usize), (2, 0)] {
            let mut resolved = ResolvedWraps::new();
            resolved.insert((1, 0), (recorded_page, placed));
            let pager = Pager::new(
                PageGeometry::default(),
                None,
                None,
                false,
                false,
                false,
                None,
                &media,
                &notes,
                &fm,
                &resolved,
                1,
                1,
                true,
                None,
                None,
            );

            // The pager is building page one. A drawing the previous pass put
            // on page two must not push page one's text aside.
            assert_eq!(
                pager.lookahead_wraps(0, &blocks).len(),
                expected,
                "recorded on page {recorded_page}"
            );
        }
    }

    #[test]
    fn a_placed_paragraph_relative_wrap_is_recorded_for_the_next_pass() {
        let fm = FontManager::new();
        let media = HashMap::new();
        let notes = NoteRegistry::default();
        let empty = ResolvedWraps::new();
        let blocks = vec![
            LayoutBlock::Paragraph(make_para(3, 14.0)),
            para_anchoring(ST_RelativeFromV::Paragraph),
            para_anchoring(ST_RelativeFromV::Page),
        ];

        let context = PassContext {
            line_number_style: None,
            written_tb_rl_band: false,
            geometry: PageGeometry::default(),
            header_footer: None,
            header_footer_semantics: None,
            title_pg: false,
            footnotes_beneath_text: false,
            fm: &fm,
            media: &media,
            notes: &notes,
            first_page_number: 1,
            first_header_page_number: 1,
            continuous_sections: None,
        };
        let pass = paginate_pass(&blocks, &context, &empty);

        // Only the paragraph-relative one is recorded. The page-relative one
        // needs no second pass to be known.
        assert_eq!(pass.resolved.len(), 1);
        let (page, placed) = pass.resolved.get(&(1, 0)).expect("block one, anchor zero");
        assert_eq!(*page, 1);
        assert_eq!(placed.wrap, WrapType::Square);
    }

    #[test]
    fn neutral_prelaid_wraps_keep_placement_but_word_requires_reflow_source() {
        let fm = FontManager::new_deterministic().expect("bundled fonts");
        let para = make_para(1, 14.0);
        let geometry = PageGeometry::default();
        let wraps = [PlacedWrap {
            rect: Rect {
                x: geometry.margin_left,
                y: geometry.margin_top,
                width: 100.0,
                height: 50.0,
            },
            wrap: WrapType::Square,
            dist_top: 0.0,
            dist_bottom: 0.0,
            dist_left: 0.0,
            dist_right: 0.0,
        }];
        assert!(
            reflow_around_wraps(
                &para,
                (TextDirection::Auto, None),
                &wraps,
                0.0,
                &geometry,
                &fm,
                WrapReflowPolicy::Body
            )
            .expect("neutral prelaid compatibility")
            .is_none()
        );
        let paint = WordParagraphPaint::default();
        assert_eq!(
            reflow_around_wraps(
                &para,
                (TextDirection::Auto, Some(&paint)),
                &wraps,
                0.0,
                &geometry,
                &fm,
                WrapReflowPolicy::Body
            )
            .err()
            .expect("Word flow requires retained reflow source"),
            "intersecting furniture flow has no retained line-break input"
        );
    }
}
