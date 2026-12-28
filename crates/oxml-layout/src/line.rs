//! Line breaking: converts inline items into laid-out lines.
//!
//! Uses a greedy algorithm with unicode-linebreak for break opportunities.

use crate::error::{LayoutError, Result};
use crate::font::{
    FontManager, GlyphCluster, MultilingualTextSegment, TextDirection, explicit_direction_levels,
};
use crate::output::{
    Color, FieldKind, FieldSource, FontId, GroupElement, MediaId, SourceSpan, StructureId,
};

/// A tab stop positioned in typographic points.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct TabStop {
    pub pos_pt: f64,
    pub align: TabAlign,
    pub leader: Option<TabLeader>,
}

/// Paragraph alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Align {
    Start,
    Center,
    End,
    Justify,
    Distribute,
}

/// Alignment relative to a tab stop.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TabAlign {
    Left,
    Center,
    Right,
    Decimal,
    Bar,
}

/// Leader style used to fill a tab gap.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TabLeader {
    None,
    Dot,
    Hyphen,
    Underscore,
    Heavy,
    MiddleDot,
}

/// Underline style applied to a text segment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Underline {
    Single,
    Words,
    Double,
    Thick,
    Dotted,
    DottedHeavy,
    Dash,
    DashedHeavy,
    DashLong,
    DashLongHeavy,
    DotDash,
    DashDotHeavy,
    DotDotDash,
    DashDotDotHeavy,
    Wave,
    WavyHeavy,
    WavyDouble,
}

/// Line height rule.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum LineSpacing {
    Single,
    /// A multiple of the largest text point size on the line.
    Multiple(f64),
    Exact(f64),
    AtLeast(f64),
}

/// Run-level text decoration carried by a styled `<w:tab/>` run so underline
/// and strikethrough paint across the tab's resolved width.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct TabDecoration {
    pub font_id: FontId,
    pub font_size: f64,
    pub ascent: f64,
    pub descent: f64,
    pub color: Color,
    pub underline: Option<Underline>,
    pub underline_color: Option<Color>,
    pub strike: bool,
    pub dstrike: bool,
    pub baseline_offset: f64,
}

/// An inline item to be placed on a line.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub enum InlineItem {
    /// A shaped text segment.
    Text(TextSegment),
    /// A validated script, font, and bidi-level text span.
    MultilingualText(MultilingualTextSegment),
    /// A shaped text segment eligible for language-aware automatic hyphenation.
    HyphenatedText {
        segment: TextSegment,
        language: String,
    },
    /// A plain tab character without run underline or strikethrough.
    Tab,
    /// An automatic tab inserted after a numbering marker (`ST_LvlSuffix::Tab`),
    /// optionally carrying an explicit `w:tab w:val="num"` / `"list"` position
    /// in points that replaces the implicit hanging-indent stop, and optional
    /// run decoration when the numbering marker carries underline or strike.
    ListTab {
        stop_pt: Option<f64>,
        decoration: Option<TabDecoration>,
    },
    /// A tab character carrying run-level underline or strikethrough decoration.
    StyledTab(TabDecoration),
    /// A Word absolute positional tab (`<w:ptab>`), aligned relative to the
    /// section margins or paragraph indents with an optional leader.
    PositionalTab {
        align: TabAlign,
        relative_to_margin: bool,
        leader: Option<TabLeader>,
    },
    /// A forced line break.
    LineBreak,
    /// A float-clearing text-wrapping line break (`w:br/@w:clear`).
    LineBreakClear(BreakClear),
    /// A forced page break.
    PageBreak,
    /// A forced column break.
    ColumnBreak,
    /// An inline image.
    Image {
        width: f64,
        height: f64,
        media_id: MediaId,
    },
    /// A backend-neutral group with child-local coordinates.
    Group {
        width: f64,
        height: f64,
        /// Distance from the group top to its text baseline. `None` keeps the
        /// established top-aligned drawing behavior.
        baseline: Option<f64>,
        group: GroupElement,
    },
    /// An informative drawing carried to a semantic output container.
    Figure {
        item: Box<InlineItem>,
        alternate_text: String,
        structure_id: Option<StructureId>,
    },
    /// A numbering marker (rendered before the first line).
    Marker(TextSegment),
}

/// Which stream a note reference belongs to.
///
/// A reference carries only a number in the markup, and the two streams
/// number independently, so a document can hold a footnote and an endnote
/// that share a number. Without the stream the two are indistinguishable and
/// one silently shadows the other.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum NoteStream {
    /// Rendered at the foot of the page carrying the reference.
    Footnote,
    /// Rendered at the end of the document.
    Endnote,
}

/// A reference to one note, unique across both streams.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct NoteRef {
    pub stream: NoteStream,
    pub id: i32,
}

/// Stroke style for a run-level character border (`w:rPr/w:bdr`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CharBorderStyle {
    Solid,
    Double,
    Dotted,
    Dashed,
}

/// Resolved run-level character border (`w:rPr/w:bdr`).
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct CharBorder {
    pub color: Color,
    pub width: f64,
    pub space: f64,
    pub style: CharBorderStyle,
}

/// A shaped text segment with associated formatting.
#[derive(Debug, Clone)]
pub struct TextSegment {
    pub text: String,
    /// Requested character direction before paragraph-wide bidi resolution.
    pub direction: TextDirection,
    /// Exact source range for this segment, when directly attributable.
    pub source: Option<SourceSpan>,
    pub font_id: FontId,
    pub font_size: f64,
    pub glyph_ids: Vec<u16>,
    pub advances: Vec<f64>,
    pub width: f64,
    pub ascent: f64,
    pub descent: f64,
    /// Additional font leading included in the natural line advance.
    pub line_gap: f64,
    pub color: Color,
    pub bold: bool,
    pub italic: bool,
    /// Underline style (None = no underline).
    pub underline: Option<Underline>,
    /// Optional explicit underline stroke color (`<w:u w:color="..." w:themeColor="..."/>`).
    /// Falls back to `color` when `None`.
    pub underline_color: Option<Color>,
    /// Single strikethrough.
    pub strike: bool,
    /// Double strikethrough.
    pub dstrike: bool,
    /// Highlight/background color for the run.
    pub highlight: Option<Color>,
    /// Optional run-level character border (`w:rPr/w:bdr`).
    pub char_border: Option<CharBorder>,
    /// Optional horizontal glyph scale factor (`w:rPr/w:w`, e.g., `0.8` for 80%).
    /// `None` represents unscaled 100% (`1.0`).
    pub horizontal_scale: Option<f64>,
    /// Baseline offset in points (positive = raise, negative = lower).
    pub baseline_offset: f64,
    /// Hyperlink URL if this segment is inside a hyperlink.
    pub hyperlink_url: Option<String>,
    /// If this segment is a field placeholder, the kind of field.
    pub field_kind: Option<FieldKind>,
    /// Source field of a page-number placeholder, when attributable.
    pub field_source: Option<FieldSource>,
    /// If this segment is a note reference marker, which note it points at.
    pub note: Option<NoteRef>,
    /// Structural source of a note reference, independent of generated glyph text.
    pub note_reference_source: Option<SourceSpan>,
}

impl TextSegment {
    /// Effective positive horizontal glyph scaling factor (`1.0` when unset or invalid).
    pub fn horizontal_scale_factor(&self) -> f64 {
        self.horizontal_scale
            .filter(|s| s.is_finite() && *s > 0.0)
            .unwrap_or(1.0)
    }
}

/// A single item positioned on a line.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub enum LineItem {
    Text(TextSegment),
    /// A validated script, font, and bidi-level text span.
    MultilingualText(MultilingualTextSegment),
    Tab {
        width: f64,
        /// Pre-shaped leader text to fill the tab gap (e.g., dots, hyphens).
        leader: Option<TextSegment>,
        /// The stop's alignment. Text after a right, centre or decimal stop
        /// is aligned on it up to the next tab or the end of the line.
        align: TabAlign,
        /// The width the tab would take if the text after it could start
        /// before it. It is below `width` only when that text is too wide to
        /// align on its stop.
        gap: f64,
        /// Optional run-level underline/strike decoration carried by `<w:tab/>`.
        decoration: Option<TabDecoration>,
    },
    Image {
        width: f64,
        height: f64,
        media_id: MediaId,
    },
    Group {
        width: f64,
        height: f64,
        /// Distance from the group top to its text baseline.
        baseline: Option<f64>,
        group: GroupElement,
    },
    /// An informative drawing carried to a semantic output container.
    Figure {
        item: Box<LineItem>,
        alternate_text: String,
        structure_id: Option<StructureId>,
    },
    Marker(TextSegment),
}

impl LineItem {
    pub fn width(&self) -> f64 {
        match self {
            LineItem::Text(seg) => seg.width,
            LineItem::MultilingualText(seg) => seg.width(),
            LineItem::Tab { width, .. } => *width,
            LineItem::Image { width, .. } => *width,
            LineItem::Group { width, .. } => *width,
            LineItem::Figure { item, .. } => item.width(),
            LineItem::Marker(seg) => seg.width,
        }
    }
}

/// Side of floating wrap obstacles cleared by a text-wrapping line break.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BreakClear {
    Left,
    Right,
    All,
}

/// The kind of explicit break that ended a laid-out line.
#[non_exhaustive]
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ForcedBreakKind {
    Line,
    LineClear(BreakClear),
    Page,
    Column,
}

/// A laid-out line within a paragraph.
#[derive(Debug, Clone)]
pub struct LayoutLine {
    pub items: Vec<LineItem>,
    /// Total content width of the line.
    ///
    /// Spaces that end a line hang past its end, so they can take this past
    /// `available_width`. See [`LayoutLine::hanging_space_counts`].
    pub width: f64,
    /// Maximum ascent on this line (above baseline).
    pub ascent: f64,
    /// Maximum descent on this line (below baseline).
    pub descent: f64,
    /// Effective leading needed to preserve the tallest run's natural advance.
    pub line_gap: f64,
    /// Total line height.
    pub height: f64,
    /// Left indent for this line.
    pub indent_left: f64,
    /// Available width this line was laid out against.
    pub available_width: f64,
    /// Whether this is the last line of the paragraph.
    pub is_last: bool,
    /// The explicit break that ended this line, when present.
    pub forced_break_after: Option<ForcedBreakKind>,
}

impl LayoutLine {
    /// Distance from the line-box top to its text baseline.
    pub fn baseline_offset(&self) -> f64 {
        let leading = self.height - self.ascent - self.descent;
        self.ascent + if leading >= 0.0 { leading / 2.0 } else { 0.0 }
    }

    /// How many items at the visual start and at the visual end of the line
    /// are spaces that end it logically.
    ///
    /// Those spaces hang past the line end, which is its visual right in
    /// left-to-right text and its visual left in right-to-left text. Alignment
    /// leaves them out of the width, and they may pass the available width.
    ///
    /// Plain text is never reordered, so its spaces hang at the visual end,
    /// after an item that is not a space. Line breaking gives the spaces that
    /// end a plain line an item of their own.
    pub fn hanging_space_counts(&self) -> (usize, usize) {
        let is_plain_space = |item: &LineItem| match item {
            LineItem::Text(segment) => is_space_run(&segment.text),
            LineItem::MultilingualText(segment) if segment.uses_legacy_shaping() => {
                is_space_run(segment.text())
            }
            _ => false,
        };
        let plain_end = self
            .items
            .iter()
            .rev()
            .take_while(|item| is_plain_space(item))
            .count();
        if plain_end > 0 && plain_end < self.items.len() {
            return (0, plain_end);
        }
        let last_content = self
            .items
            .iter()
            .filter_map(|item| match item {
                LineItem::MultilingualText(span)
                    if !span.uses_legacy_shaping() && !is_space_run(span.text()) =>
                {
                    Some(span.logical_index())
                }
                _ => None,
            })
            .max();
        let hangs = |item: &LineItem| match (item, last_content) {
            (LineItem::MultilingualText(span), Some(last)) => {
                !span.uses_legacy_shaping()
                    && is_space_run(span.text())
                    && span.logical_index() > last
            }
            _ => false,
        };
        let start = self.items.iter().take_while(|item| hangs(item)).count();
        let end = self.items[start..]
            .iter()
            .rev()
            .take_while(|item| hangs(item))
            .count();
        (start, end)
    }
}

/// Whether text is only U+0020 spaces, the one character UAX 14 classes SP,
/// which is what hangs at a line end.
fn is_space_run(text: &str) -> bool {
    !text.is_empty() && text.chars().all(|character| character == ' ')
}

/// Parameters for line breaking.
#[derive(Debug, Clone)]
pub struct LineBreakParams {
    /// Total available width (page width minus margins).
    pub available_width: f64,
    /// Left indentation in points.
    pub ind_left: f64,
    /// Right indentation in points.
    pub ind_right: f64,
    /// First line indent in points (positive = indent, 0 if hanging).
    pub ind_first_line: f64,
    /// Hanging indent in points (positive = text lines indented relative to first).
    pub ind_hanging: f64,
    /// Tab stops.
    pub tab_stops: Vec<TabStop>,
    /// Line spacing rule and value.
    pub line_spacing: LineSpacing,
    /// Paragraph justification.
    pub jc: Option<Align>,
    /// Whether width overflow may create automatic line breaks.
    pub wrap: bool,
    /// Extra width kept clear at the start of individual lines, by line index.
    ///
    /// This is how a floating drawing pushes text aside. An empty vector, the
    /// default, reserves nothing and reproduces unwrapped line breaking
    /// exactly.
    pub line_prefix_widths: Vec<f64>,
    /// Extra width kept clear at the end of individual lines, by line index.
    pub line_suffix_widths: Vec<f64>,
    /// Interval between implicit tab stops, in points.
    ///
    /// Word calls this the default tab stop. `36.0`, half an inch, is the
    /// value used when a document says nothing.
    pub default_tab_interval_pt: f64,
    /// Whether a tab stop past the right margin moves to the end of the line.
    ///
    /// Word 2013 and later do this, in a document whose `w:compatibilityMode`
    /// is 15. Earlier versions keep such a stop, and the text after a stop at
    /// or past the margin then runs on past it, which `false` gives.
    pub clamp_tabs_past_margin: bool,
    /// Whether an overlong uninterrupted token standing alone on an empty line
    /// splits character-by-character to fit `available_width`.
    ///
    /// Normal Word layout enables this (`true`). Autofit minimum-width trials
    /// disable it (`false`) so a narrow trial measures the longest unbreakable
    /// word rather than one glyph.
    pub break_overlong_words: bool,
    /// Whether `ind_first_line` and `ind_hanging` indent the visual right edge
    /// (explicit `<w:bidi/>` RTL paragraphs) rather than the visual left edge.
    pub rtl_indents: bool,
    /// Whether `<w:compat>/<w:wpJustification/>` enables WordPerfect 6.x
    /// uniform glyph and space compression on justified Word lines.
    pub wp_justification: bool,
    /// Whether `<w:autoSpaceDE>` inserts automatic spacing (`0.25 * ea_font_size`)
    /// between East Asian characters and Latin letters.
    pub auto_space_de: bool,
    /// Whether `<w:autoSpaceDN>` inserts automatic spacing (`0.25 * ea_font_size`)
    /// between East Asian characters and ASCII digits.
    pub auto_space_dn: bool,
}

impl Default for LineBreakParams {
    fn default() -> Self {
        LineBreakParams {
            available_width: 468.0, // US Letter with 1" margins
            line_prefix_widths: Vec::new(),
            line_suffix_widths: Vec::new(),
            ind_left: 0.0,
            ind_right: 0.0,
            ind_first_line: 0.0,
            ind_hanging: 0.0,
            tab_stops: Vec::new(),
            line_spacing: LineSpacing::Single,
            jc: None,
            wrap: true,
            default_tab_interval_pt: 36.0,
            clamp_tabs_past_margin: false,
            break_overlong_words: true,
            rtl_indents: false,
            wp_justification: false,
            auto_space_de: false,
            auto_space_dn: false,
        }
    }
}

/// Break inline items into lines using a greedy algorithm.
///
/// Tab stops are measured from the zero indent, the margin in Word, so a tab
/// resolves against where its line starts rather than against the line's own
/// origin. A right, centre or decimal tab takes its width from the text after
/// it, up to the next tab or the end of the line.
pub fn break_into_lines(
    items: &[InlineItem],
    params: &LineBreakParams,
    fm: &FontManager,
) -> Result<Vec<LayoutLine>> {
    break_into_lines_recorded(items, params, fm, false, false, false).map(|(lines, _)| lines)
}

/// Preserve actual top-level opaque input occurrences through wrapping and bidi.
/// The Word compatibility-15 justified route also permits bounded space fitting.
#[doc(hidden)]
// Keep the neutral bridge in existing public types, without a new model.
#[allow(clippy::type_complexity)]
pub fn break_into_lines_with_opaque_origins(
    items: &[InlineItem],
    params: &LineBreakParams,
    fm: &FontManager,
    base_direction: Option<TextDirection>,
) -> Result<(Vec<LayoutLine>, Vec<(usize, usize, usize)>)> {
    let (mut lines, mut origins) = break_into_lines_recorded(
        items,
        params,
        fm,
        true,
        true,
        base_direction != Some(TextDirection::RightToLeft),
    )?;
    if let Some(direction) = base_direction {
        reorder_multilingual_lines(&mut lines, direction, Some(&mut origins))?;
    }
    origins.sort_unstable_by_key(|(line, item, _)| (*line, *item));
    let mut used = Vec::new();
    used.try_reserve_exact(items.len())
        .map_err(|_| LayoutError::Layout("opaque origin validation allocation refused".into()))?;
    used.resize(items.len(), false);
    let mut previous = None;
    for &(line, item, input) in &origins {
        let output = lines.get(line).and_then(|line| line.items.get(item));
        let valid = matches!(
            (items.get(input), output),
            (Some(InlineItem::Group { .. }), Some(LineItem::Group { .. }))
                | (
                    Some(InlineItem::Figure { .. }),
                    Some(LineItem::Figure { .. })
                )
        );
        if !valid
            || used.get(input).copied().unwrap_or(true)
            || previous.is_some_and(|key| key >= (line, item))
        {
            return Err(LayoutError::Layout(
                "inconsistent opaque input origin".into(),
            ));
        }
        used[input] = true;
        previous = Some((line, item));
    }
    let output_opaque_count = lines
        .iter()
        .flat_map(|line| &line.items)
        .filter(|item| matches!(item, LineItem::Group { .. } | LineItem::Figure { .. }))
        .count();
    if output_opaque_count != origins.len() {
        return Err(LayoutError::Layout("unbound opaque output origin".into()));
    }
    if items.iter().zip(&used).any(|(item, used)| {
        matches!(item, InlineItem::Group { .. } | InlineItem::Figure { .. }) != *used
    }) {
        return Err(LayoutError::Layout("missing opaque input origin".into()));
    }
    Ok((lines, origins))
}

fn push_layout_line(
    lines: &mut Vec<LayoutLine>,
    origins: &mut Vec<(usize, usize, usize)>,
    line: &mut LineState,
    params: &LineBreakParams,
    fm: &FontManager,
    is_last: bool,
    forced: Option<ForcedBreakKind>,
) -> Result<()> {
    origins
        .try_reserve(line.opaque_origins.len())
        .map_err(|_| LayoutError::Layout("opaque origin allocation refused".into()))?;
    for (item, input) in line.opaque_origins.drain(..) {
        origins.push((lines.len(), item, input));
    }
    lines.push(line.break_line(params, fm, is_last, forced));
    Ok(())
}

// The private core shares the bridge's existing-type return shape.
#[allow(clippy::type_complexity)]
fn break_into_lines_recorded(
    items: &[InlineItem],
    params: &LineBreakParams,
    fm: &FontManager,
    capture_origins: bool,
    word_mode: bool,
    word_ltr: bool,
) -> Result<(Vec<LayoutLine>, Vec<(usize, usize, usize)>)> {
    if items.is_empty() {
        // Empty paragraph still gets one empty line
        return Ok((
            vec![LayoutLine {
                items: Vec::new(),
                width: 0.0,
                ascent: 0.0,
                descent: 0.0,
                line_gap: 0.0,
                height: compute_line_height(0.0, 0.0, 0.0, 0.0, params),
                indent_left: line_indent_at(params, 0, true),
                available_width: line_width_at(params, 0, true),
                is_last: true,
                forced_break_after: None,
            }],
            Vec::new(),
        ));
    }

    let mut lines: Vec<LayoutLine> = Vec::new();
    let mut origins = Vec::new();
    if capture_origins {
        let count = items
            .iter()
            .filter(|item| matches!(item, InlineItem::Group { .. } | InlineItem::Figure { .. }))
            .count();
        count
            .checked_mul(3 * std::mem::size_of::<usize>())
            .ok_or_else(|| LayoutError::Layout("opaque origin byte overflow".into()))?;
        origins
            .try_reserve_exact(count)
            .map_err(|_| LayoutError::Layout("opaque origin allocation refused".into()))?;
    }
    let line_is_ltr = word_ltr && base_direction_is_ltr(items);
    let word_space_fit = line_is_ltr
        && params.wrap
        && params.clamp_tabs_past_margin
        && !params.wp_justification
        && params.jc == Some(Align::Justify);
    let mut line = LineState::new(params, 0, true);
    line.word_space_fit = word_space_fit;
    line.space_fit = word_space_fit.then_some(WordSpaceFit::default());

    // Track the most recent font context for shaping tab leaders
    let mut font_ctx: Option<(FontId, f64)> = None;
    // Initialize from the first text segment if available
    for item in items {
        if let InlineItem::Text(seg)
        | InlineItem::HyphenatedText { segment: seg, .. }
        | InlineItem::Marker(seg) = item
        {
            font_ctx = Some((seg.font_id, seg.font_size));
            break;
        }
        if let InlineItem::MultilingualText(seg) = item {
            font_ctx = Some((seg.font_id(), seg.nominal_font_size()));
            break;
        }
        if let InlineItem::StyledTab(dec)
        | InlineItem::ListTab {
            decoration: Some(dec),
            ..
        } = item
        {
            font_ctx = Some((dec.font_id, dec.font_size));
            break;
        }
    }

    // Build breakable segments from inline items
    let mut segments = std::collections::VecDeque::from(build_breakable_segments(
        items,
        fm,
        capture_origins,
        word_mode,
    )?);

    while let Some(seg) = segments.pop_front() {
        match seg {
            BreakableSegment::Items(seg_items, _)
                if matches!(
                    seg_items[..],
                    [InlineItem::Tab | InlineItem::ListTab { .. } | InlineItem::StyledTab(_)]
                ) =>
            {
                let (list_tab_stop, tab_decoration) = match &seg_items[0] {
                    InlineItem::ListTab {
                        stop_pt,
                        decoration,
                    } => (*stop_pt, *decoration),
                    InlineItem::StyledTab(dec) => (None, Some(*dec)),
                    _ => (None, None),
                };
                line.settle_tab(fm);
                let mut tab = line.next_tab(params, list_tab_stop);
                // Only ASCII U+0020 hangs at the right margin (matching
                // `hanging_space_width`); non-breaking/ideographic spaces
                // behave as non-whitespace content so they wrap with the tab.
                let is_hanging_only = |text: &str| text.bytes().all(|b| b == b' ');
                let mut has_following_non_ws = false;
                for next in &segments {
                    match next {
                        BreakableSegment::ForcedBreak(_) => break,
                        BreakableSegment::Hyphenated(h) => {
                            let has_text = match &h.segment {
                                InlineItem::Text(seg) => !is_hanging_only(&seg.text),
                                InlineItem::MultilingualText(seg) => !is_hanging_only(seg.text()),
                                _ => true,
                            };
                            if has_text {
                                has_following_non_ws = true;
                                break;
                            }
                        }
                        BreakableSegment::Items(items, _) => {
                            if items.iter().any(|item| match item {
                                InlineItem::Text(seg) => !is_hanging_only(&seg.text),
                                InlineItem::MultilingualText(seg) => !is_hanging_only(seg.text()),
                                InlineItem::Tab
                                | InlineItem::ListTab { .. }
                                | InlineItem::StyledTab(_)
                                | InlineItem::PositionalTab { .. } => false,
                                _ => true,
                            }) {
                                has_following_non_ws = true;
                                break;
                            }
                        }
                    }
                }
                let is_list_tab = matches!(seg_items[0], InlineItem::ListTab { .. });
                let trailing_tab_at_margin = !has_following_non_ws
                    && (is_list_tab
                        || (tab.is_default && tab.stop <= line.tab_origin + line.limit + 0.01));
                let post_tab_width = (tab.stop - line.tab_origin).max(line.width);
                let effective_limit = line.limit.max(tab.reach - line.tab_origin);
                let next_non_empty = segments.iter().find(|seg| {
                    !matches!(
                        seg,
                        BreakableSegment::Items(items, _)
                            if items.iter().all(is_zero_width_empty_text_item)
                    )
                });
                let next_overflows_after_tab = !is_list_tab
                    && word_mode
                    && params.wrap
                    && !tab.wraps
                    && !line.items.is_empty()
                    && tab.align == TabAlign::Left
                    && effective_limit.is_finite()
                    && tab.reach.is_finite()
                    && match next_non_empty {
                        Some(BreakableSegment::Items(next_items, _))
                            if !matches!(
                                next_items.as_slice(),
                                [InlineItem::Tab
                                    | InlineItem::ListTab { .. }
                                    | InlineItem::StyledTab(_)
                                    | InlineItem::PositionalTab { .. }]
                            ) && !next_items.iter().all(word_space_only) =>
                        {
                            let raw = items_width_with_ea(
                                next_items,
                                params.auto_space_de,
                                params.auto_space_dn,
                            );
                            let hanging = if post_tab_width + raw > effective_limit + 0.01 {
                                hanging_space_width(next_items, fm)?
                            } else {
                                0.0
                            };
                            post_tab_width + raw - hanging > effective_limit + 0.01
                        }
                        Some(BreakableSegment::Hyphenated(boxed)) => {
                            let raw = inline_item_width(&boxed.segment)
                                + intra_item_ea_auto_space_extra(
                                    &boxed.segment,
                                    params.auto_space_de,
                                    params.auto_space_dn,
                                );
                            let hanging =
                                terminal_u0020_width(hyphenation_base(&boxed.segment)?, fm)?;
                            post_tab_width + raw - hanging > effective_limit + 0.01
                                && fitting_hyphenation(
                                    &boxed.segment,
                                    &boxed.break_points,
                                    post_tab_width,
                                    effective_limit,
                                    fm,
                                    None,
                                    (params.auto_space_de, params.auto_space_dn),
                                )?
                                .is_none()
                        }
                        _ => false,
                    };
                if params.wrap && (tab.wraps || next_overflows_after_tab) && !line.items.is_empty()
                {
                    if tab.wraps && trailing_tab_at_margin {
                        tab.stop = tab.stop.min(line.tab_origin + line.limit);
                    } else {
                        // A tab with no stop left on its line, or a left tab
                        // whose immediately following token overflows the line,
                        // starts the next line.
                        push_layout_line(
                            &mut lines,
                            &mut origins,
                            &mut line,
                            params,
                            fm,
                            false,
                            None,
                        )?;
                        tab = line.next_tab(params, list_tab_stop);
                    }
                }
                let was_empty = line.items.is_empty();
                let is_leading_left_tab = was_empty && !is_list_tab && tab.align == TabAlign::Left;
                line.push_tab(tab, fm, font_ctx, tab_decoration);
                line.leading_non_list_tab = is_leading_left_tab;
            }
            BreakableSegment::Items(seg_items, seg_origins) => {
                if let [
                    InlineItem::PositionalTab {
                        align,
                        relative_to_margin,
                        leader,
                    },
                ] = seg_items.as_slice()
                {
                    line.settle_tab(fm);
                    let mut tab =
                        line.next_positional_tab(params, *align, *relative_to_margin, *leader);
                    if params.wrap && tab.wraps && !line.items.is_empty() {
                        push_layout_line(
                            &mut lines,
                            &mut origins,
                            &mut line,
                            params,
                            fm,
                            false,
                            None,
                        )?;
                        tab =
                            line.next_positional_tab(params, *align, *relative_to_margin, *leader);
                    }
                    line.push_tab(tab, fm, font_ctx, None);
                    continue;
                }
                if params.wrap && !line.items.is_empty() {
                    let natural = line.width_with(&seg_items, fm)?;
                    let hanging = if natural > line.limit + 0.01 {
                        hanging_space_width(&seg_items, fm)?
                    } else {
                        0.0
                    };
                    if natural > line.limit + 0.01 && natural - hanging > line.limit + 0.01 {
                        let space_only = seg_items.iter().all(word_space_only);
                        let wp_can_fit = word_mode
                            && line_is_ltr
                            && params.wp_justification
                            && params.jc == Some(Align::Justify)
                            && line.limit.is_finite()
                            && line.limit > 0.0
                            && line.pending.is_none()
                            && !followed_by_forced_break(&segments)
                            && wp_scalable_start(&line.items).is_some_and(|scalable_start| {
                                if line.wp_compressed && space_only {
                                    return true;
                                }
                                if space_only {
                                    return false;
                                }
                                let visible_width = natural - hanging;
                                let overage = visible_width - line.limit;
                                let seg_font_size = seg_items
                                    .iter()
                                    .map(|item| item_metrics(item).4)
                                    .fold(0.0_f64, f64::max);
                                let eff_font_size = line.font_size.max(seg_font_size);
                                let fixed_width =
                                    wp_line_fixed_width(&line.items, &seg_items, scalable_start);
                                let scalable_limit = line.limit - fixed_width;
                                let cap = (WP_JUSTIFY_MAX_EM_OVERAGE * eff_font_size)
                                    .min(scalable_limit * WP_JUSTIFY_MAX_LINE_FRACTION);
                                visible_width.is_finite()
                                    && fixed_width.is_finite()
                                    && scalable_limit > 0.0
                                    && visible_width > fixed_width
                                    && overage > 0.0
                                    && overage <= cap
                            });
                        if wp_can_fit {
                            line.wp_compressed = true;
                        } else {
                            let can_fit = line
                                .space_fit
                                .and_then(|prev_fit| {
                                    prev_fit
                                        .with_items(&seg_items, fm)
                                        .map(|fit| (prev_fit, fit))
                                })
                                .is_some_and(|(prev_fit, fit)| {
                                    if natural
                                        - fit.trailing_width
                                        - fit.width * WORD_SPACE_REDUCTION
                                        > line.limit + 0.01
                                    {
                                        return false;
                                    }
                                    if line.compressed && space_only {
                                        return true;
                                    }
                                    if !following_word_on_line(&segments)
                                        && (space_only
                                            || !ends_with_eligible_spaces(&segments, fit, fm))
                                    {
                                        return false;
                                    }
                                    if prev_fit.width <= 0.0 {
                                        return true;
                                    }
                                    if fit.width <= 0.0 {
                                        return false;
                                    }
                                    let overage =
                                        (natural - fit.trailing_width - line.limit).max(0.0);
                                    let compress = overage / fit.width;
                                    let shortfall = (line.limit
                                        - (line.width - prev_fit.trailing_width))
                                        .max(0.0);
                                    let expand = shortfall / prev_fit.width;
                                    expand + 1e-9 >= WORD_COMPRESS_EXPANSION_PENALTY * compress
                                });
                            if can_fit {
                                line.compressed = true;
                            } else if word_mode
                                && params.break_overlong_words
                                && line.leading_non_list_tab
                                && seg_origins.is_empty()
                                && line.limit.is_finite()
                                && line.limit > line.width + 0.01
                                && line_prefix_width(params, line.index) == 0.0
                                && line_suffix_width(params, line.index) == 0.0
                                && let Some((prefix, remainder)) = split_overlong_segment(
                                    &seg_items,
                                    line.limit - line.width,
                                    fm,
                                    (params.auto_space_de, params.auto_space_dn),
                                )?
                            {
                                for item in &prefix {
                                    if let InlineItem::Text(seg) | InlineItem::Marker(seg) = item {
                                        font_ctx = Some((seg.font_id, seg.font_size));
                                    } else if let InlineItem::MultilingualText(seg) = item {
                                        font_ctx = Some((seg.font_id(), seg.nominal_font_size()));
                                    }
                                    line.push(item, fm, None)?;
                                }
                                push_layout_line(
                                    &mut lines,
                                    &mut origins,
                                    &mut line,
                                    params,
                                    fm,
                                    false,
                                    None,
                                )?;
                                segments.push_front(BreakableSegment::Items(remainder, Vec::new()));
                                continue;
                            } else {
                                push_layout_line(
                                    &mut lines,
                                    &mut origins,
                                    &mut line,
                                    params,
                                    fm,
                                    false,
                                    None,
                                )?;
                            }
                        }
                    }
                }

                // Word wraps an overlong uninterrupted token character-by-character
                // once it stands alone on an empty, non-float-narrowed line and
                // still exceeds `line.limit`. Lines narrowed by a floating wrap
                // obstacle must remain unsplit so the paginator can clear below
                // the obstacle rather than cramming fragments into a sliver.
                if word_mode
                    && params.wrap
                    && params.break_overlong_words
                    && line.items.is_empty()
                    && seg_origins.is_empty()
                    && line.limit.is_finite()
                    && line.limit > 0.0
                    && line_prefix_width(params, line.index) == 0.0
                    && line_suffix_width(params, line.index) == 0.0
                {
                    let natural = line.width_with(&seg_items, fm)?;
                    if natural > line.limit + 0.01
                        && natural - hanging_space_width(&seg_items, fm)? > line.limit + 0.01
                        && let Some((prefix, remainder)) = split_overlong_segment(
                            &seg_items,
                            line.limit,
                            fm,
                            (params.auto_space_de, params.auto_space_dn),
                        )?
                    {
                        for item in &prefix {
                            if let InlineItem::Text(seg) | InlineItem::Marker(seg) = item {
                                font_ctx = Some((seg.font_id, seg.font_size));
                            } else if let InlineItem::MultilingualText(seg) = item {
                                font_ctx = Some((seg.font_id(), seg.nominal_font_size()));
                            }
                            line.push(item, fm, None)?;
                        }
                        push_layout_line(
                            &mut lines,
                            &mut origins,
                            &mut line,
                            params,
                            fm,
                            false,
                            None,
                        )?;
                        segments.push_front(BreakableSegment::Items(remainder, Vec::new()));
                        continue;
                    }
                }

                // Add segment items to current line
                for (item_index, item) in seg_items.iter().enumerate() {
                    // Update font context from text segments
                    if let InlineItem::Text(seg) | InlineItem::Marker(seg) = item {
                        font_ctx = Some((seg.font_id, seg.font_size));
                    } else if let InlineItem::MultilingualText(seg) = item {
                        font_ctx = Some((seg.font_id(), seg.nominal_font_size()));
                    }
                    line.push(
                        item,
                        fm,
                        seg_origins
                            .iter()
                            .find_map(|(index, origin)| (*index == item_index).then_some(*origin)),
                    )?;
                }
            }
            BreakableSegment::Hyphenated(boxed) => {
                let HyphenatedSegment {
                    segment,
                    break_points,
                } = *boxed;
                let hanging = terminal_u0020_width(hyphenation_base(&segment)?, fm)?;
                let whole = segment;
                if !params.wrap
                    || line.width_with(std::slice::from_ref(&whole), fm)? <= line.limit + 0.01
                    || line.width_with(std::slice::from_ref(&whole), fm)? - hanging
                        <= line.limit + 0.01
                {
                    font_ctx = Some((segment_font_id(&whole), segment_font_size(&whole)));
                    line.push(&whole, fm, None)?;
                    continue;
                }
                let segment = whole;

                let prev_end = line.last_text_end();
                if let Some(FittingHyphenation {
                    prefix,
                    hyphen,
                    remainder,
                    remaining_points,
                }) = fitting_hyphenation(
                    &segment,
                    &break_points,
                    line.used_width(),
                    line.limit,
                    fm,
                    prev_end,
                    (params.auto_space_de, params.auto_space_dn),
                )? {
                    for item in [prefix, hyphen] {
                        font_ctx = Some((segment_font_id(&item), segment_font_size(&item)));
                        line.push(&item, fm, None)?;
                    }
                    push_layout_line(&mut lines, &mut origins, &mut line, params, fm, false, None)?;
                    segments.push_front(BreakableSegment::Hyphenated(Box::new(
                        HyphenatedSegment {
                            segment: remainder,
                            break_points: remaining_points,
                        },
                    )));
                } else if word_mode
                    && params.wrap
                    && params.break_overlong_words
                    && line.leading_non_list_tab
                    && line.limit.is_finite()
                    && line.limit > line.width + 0.01
                    && line_prefix_width(params, line.index) == 0.0
                    && line_suffix_width(params, line.index) == 0.0
                    && let Some((prefix, mut remainder)) = split_overlong_segment(
                        std::slice::from_ref(&segment),
                        line.limit - line.width,
                        fm,
                        (params.auto_space_de, params.auto_space_dn),
                    )?
                {
                    let mut consumed_bytes = 0usize;
                    for item in &prefix {
                        consumed_bytes += hyphenation_base(item)?.text.len();
                        font_ctx = Some((segment_font_id(item), segment_font_size(item)));
                        line.push(item, fm, None)?;
                    }
                    push_layout_line(&mut lines, &mut origins, &mut line, params, fm, false, None)?;
                    let remaining_points: Vec<usize> = break_points
                        .iter()
                        .copied()
                        .filter(|&point| point > consumed_bytes)
                        .map(|point| point - consumed_bytes)
                        .collect();
                    if remainder.len() == 1 && !remaining_points.is_empty() {
                        segments.push_front(BreakableSegment::Hyphenated(Box::new(
                            HyphenatedSegment {
                                segment: remainder.pop().expect("single remainder"),
                                break_points: remaining_points,
                            },
                        )));
                    } else {
                        segments.push_front(BreakableSegment::Items(remainder, Vec::new()));
                    }
                } else if !line.items.is_empty() {
                    push_layout_line(&mut lines, &mut origins, &mut line, params, fm, false, None)?;
                    segments.push_front(BreakableSegment::Hyphenated(Box::new(
                        HyphenatedSegment {
                            segment,
                            break_points,
                        },
                    )));
                } else if word_mode
                    && params.wrap
                    && params.break_overlong_words
                    && line.items.is_empty()
                    && line.limit.is_finite()
                    && line.limit > 0.0
                    && line_prefix_width(params, line.index) == 0.0
                    && line_suffix_width(params, line.index) == 0.0
                    && let Some((prefix, mut remainder)) = split_overlong_segment(
                        std::slice::from_ref(&segment),
                        line.limit,
                        fm,
                        (params.auto_space_de, params.auto_space_dn),
                    )?
                {
                    let mut consumed_bytes = 0usize;
                    for item in &prefix {
                        consumed_bytes += hyphenation_base(item)?.text.len();
                        font_ctx = Some((segment_font_id(item), segment_font_size(item)));
                        line.push(item, fm, None)?;
                    }
                    push_layout_line(&mut lines, &mut origins, &mut line, params, fm, false, None)?;
                    let remaining_points: Vec<usize> = break_points
                        .iter()
                        .copied()
                        .filter(|&point| point > consumed_bytes)
                        .map(|point| point - consumed_bytes)
                        .collect();
                    if remainder.len() == 1 && !remaining_points.is_empty() {
                        segments.push_front(BreakableSegment::Hyphenated(Box::new(
                            HyphenatedSegment {
                                segment: remainder.pop().expect("single remainder"),
                                break_points: remaining_points,
                            },
                        )));
                    } else {
                        segments.push_front(BreakableSegment::Items(remainder, Vec::new()));
                    }
                } else {
                    let item = segment;
                    font_ctx = Some((segment_font_id(&item), segment_font_size(&item)));
                    line.push(&item, fm, None)?;
                }
            }
            BreakableSegment::ForcedBreak(break_kind) => {
                let is_last = matches!(
                    break_kind,
                    ForcedBreakKind::Page | ForcedBreakKind::Column | ForcedBreakKind::LineClear(_)
                );
                push_layout_line(
                    &mut lines,
                    &mut origins,
                    &mut line,
                    params,
                    fm,
                    is_last,
                    Some(break_kind),
                )?;
            }
        }
    }

    // Flush remaining items as the last line
    push_layout_line(&mut lines, &mut origins, &mut line, params, fm, true, None)?;

    for line in &mut lines {
        split_hanging_spaces(&mut line.items, fm)?;
    }

    Ok((lines, origins))
}

/// Give the spaces that end a plain line an item of their own while retaining
/// their glyph advances and source spans.
fn split_hanging_spaces(items: &mut Vec<LineItem>, fm: &FontManager) -> Result<()> {
    let Some(target_index) = items.iter().rposition(|item| match item {
        LineItem::Text(segment) => !is_space_run(&segment.text),
        LineItem::MultilingualText(span) if span.uses_legacy_shaping() => {
            !is_space_run(span.text())
        }
        _ => true,
    }) else {
        return Ok(());
    };
    if let LineItem::MultilingualText(span) = &items[target_index]
        && span.uses_legacy_shaping()
    {
        let Some(spaces) = trailing_spaces(span.base(), fm)? else {
            return Ok(());
        };
        let span = span.clone();
        let base = span.base();
        let glyph_cut = base.glyph_ids.len() - spaces;
        let char_cut = base.text.chars().count() - spaces;
        if span.clusters().iter().any(|cluster| {
            ((cluster.glyph_start as usize) < glyph_cut && cluster.glyph_end as usize > glyph_cut)
                || ((cluster.char_start as usize) < char_cut
                    && cluster.char_end as usize > char_cut)
        }) {
            return Err(LayoutError::Layout(
                "hanging-space split crosses a shaped cluster".into(),
            ));
        }
        let mut ink = base.clone();
        let mut hanging = base.clone();
        ink.text.truncate(base.text.len() - spaces);
        hanging.text = base.text[base.text.len() - spaces..].to_owned();
        ink.glyph_ids.truncate(glyph_cut);
        ink.advances.truncate(glyph_cut);
        ink.width = ink.advances.iter().sum();
        hanging.glyph_ids = base.glyph_ids[glyph_cut..].to_vec();
        hanging.advances = base.advances[glyph_cut..].to_vec();
        hanging.width = hanging.advances.iter().sum();
        if let Some(source) = base.source {
            ink.source = Some(SourceSpan {
                char_end: source.char_end - spaces as u32,
                ..source
            });
            hanging.source = Some(SourceSpan {
                char_start: source.char_end - spaces as u32,
                ..source
            });
        }
        let build = |base: TextSegment, start: usize, end: usize, char_start: usize| {
            MultilingualTextSegment::new_with_legacy_shaping(
                base,
                span.logical_index(),
                span.language().map(str::to_owned),
                span.script(),
                span.direction(),
                span.bidi_level(),
                span.x_advances()[start..end].to_vec(),
                span.y_advances()[start..end].to_vec(),
                span.x_offsets()[start..end].to_vec(),
                span.y_offsets()[start..end].to_vec(),
                span.clusters()
                    .iter()
                    .filter(|cluster| {
                        cluster.glyph_start as usize >= start && cluster.glyph_end as usize <= end
                    })
                    .map(|cluster| crate::font::GlyphCluster {
                        glyph_start: cluster.glyph_start - start as u32,
                        glyph_end: cluster.glyph_end - start as u32,
                        char_start: cluster.char_start - char_start as u32,
                        char_end: cluster.char_end - char_start as u32,
                    })
                    .collect(),
                span.break_after(),
                span.uses_legacy_shaping(),
            )
            .map(|result| result.inherit_shaping_context(&span))
        };
        let ink = build(ink, 0, glyph_cut, 0)?;
        let hanging = build(hanging, glyph_cut, base.glyph_ids.len(), char_cut)?;
        items[target_index] = LineItem::MultilingualText(ink);
        items.insert(target_index + 1, LineItem::MultilingualText(hanging));
        return Ok(());
    }
    let LineItem::Text(segment) = &items[target_index] else {
        return Ok(());
    };
    if segment.field_kind.is_some() || segment.note.is_some() {
        return Ok(());
    }
    let Some(spaces) = trailing_spaces(segment, fm)? else {
        return Ok(());
    };
    let LineItem::Text(ink) = &mut items[target_index] else {
        unreachable!("the target item is text");
    };
    let glyphs = ink.glyph_ids.len() - spaces;
    let advances = ink.advances.split_off(glyphs);
    let width = advances.iter().sum::<f64>();
    ink.width -= width;
    let source = ink.source.as_mut().map(|source| {
        source.char_end -= spaces as u32;
        SourceSpan {
            char_start: source.char_end,
            char_end: source.char_end + spaces as u32,
            ..*source
        }
    });
    let hanging = TextSegment {
        text: ink.text.split_off(ink.text.len() - spaces),
        glyph_ids: ink.glyph_ids.split_off(glyphs),
        advances,
        width,
        source,
        hyperlink_url: ink.hyperlink_url.clone(),
        ..*ink
    };
    items.insert(target_index + 1, LineItem::Text(hanging));
    Ok(())
}

fn is_zero_width_empty_text_item(item: &InlineItem) -> bool {
    match item {
        InlineItem::Text(seg) => seg.text.is_empty() && seg.width == 0.0,
        InlineItem::MultilingualText(seg) => seg.text().is_empty() && seg.width() == 0.0,
        _ => false,
    }
}

fn word_space_only(item: &InlineItem) -> bool {
    match item {
        InlineItem::Text(base) => base.text.trim_matches(' ').is_empty(),
        InlineItem::MultilingualText(span) => span.text().trim_matches(' ').is_empty(),
        _ => false,
    }
}

fn followed_by_forced_break(segments: &std::collections::VecDeque<BreakableSegment>) -> bool {
    for segment in segments {
        match segment {
            BreakableSegment::ForcedBreak(_) => return true,
            BreakableSegment::Items(items, _) if items.iter().all(word_space_only) => continue,
            _ => return false,
        }
    }
    false
}

fn following_word_on_line(segments: &std::collections::VecDeque<BreakableSegment>) -> bool {
    for segment in segments {
        let BreakableSegment::Items(items, _) = segment else {
            return false;
        };
        if let Some(item) = items.iter().find(|item| !word_space_only(item)) {
            return matches!(item, InlineItem::Text(_) | InlineItem::MultilingualText(_));
        }
    }
    false
}

fn ends_with_eligible_spaces(
    segments: &std::collections::VecDeque<BreakableSegment>,
    mut fit: WordSpaceFit,
    fm: &FontManager,
) -> bool {
    for segment in segments {
        let BreakableSegment::Items(items, _) = segment else {
            return false;
        };
        if !items.iter().all(word_space_only) {
            return false;
        }
        let Some(next) = fit.with_items(items, fm) else {
            return false;
        };
        fit = next;
    }
    true
}

const WORD_SPACE_REDUCTION: f64 = 0.25;
const WORD_COMPRESS_EXPANSION_PENALTY: f64 = 2.0;
const WP_JUSTIFY_MAX_EM_OVERAGE: f64 = 1.67;
const WP_JUSTIFY_MAX_LINE_FRACTION: f64 = 0.05;

/// Return the first item index eligible for `<w:wpJustification/>` compression.
/// Items up to and including the last tab stay fixed so tab-stop geometry is
/// preserved, and non-left final tabs disable compression (matching justified
/// tab rendering in `rdocx-layout`).
fn wp_scalable_start(line_items: &[LineItem]) -> Option<usize> {
    match line_items
        .iter()
        .enumerate()
        .rev()
        .find_map(|(idx, item)| match item {
            LineItem::Tab { align, .. } => Some((idx, *align)),
            _ => None,
        }) {
        None => Some(0),
        Some((idx, TabAlign::Left)) => Some(idx + 1),
        Some(_) => None,
    }
}

fn wp_line_fixed_width(
    line_items: &[LineItem],
    seg_items: &[InlineItem],
    scalable_start: usize,
) -> f64 {
    let mut fixed = 0.0;
    for (idx, item) in line_items.iter().enumerate() {
        if idx < scalable_start
            || !matches!(item, LineItem::Text(_) | LineItem::MultilingualText(_))
        {
            fixed += item.width();
        }
    }
    for item in seg_items {
        if !matches!(
            item,
            InlineItem::Text(_)
                | InlineItem::MultilingualText(_)
                | InlineItem::HyphenatedText { .. }
        ) {
            fixed += item_metrics(item).0;
        }
    }
    fixed
}

fn wp_trailing_space_glyphs_multilingual(
    span: &MultilingualTextSegment,
    fm: &FontManager,
) -> usize {
    let text = span.text();
    let total_glyphs = span.glyph_ids().len();
    if text.trim_matches(' ').is_empty() {
        return total_glyphs;
    }
    let trailing_chars = text.len() - text.trim_end_matches(' ').len();
    if trailing_chars == 0 || total_glyphs < trailing_chars {
        return 0;
    }
    let clusters = span.clusters();
    let total_chars = text.chars().count();
    if clusters.len() >= trailing_chars {
        let tail = &clusters[clusters.len() - trailing_chars..];
        let base_char = total_chars - trailing_chars;
        let base_glyph = total_glyphs - trailing_chars;
        let clean = tail.iter().enumerate().all(|(offset, cluster)| {
            cluster.char_start as usize == base_char + offset
                && cluster.char_end as usize == base_char + offset + 1
                && cluster.glyph_start as usize == base_glyph + offset
                && cluster.glyph_end as usize == base_glyph + offset + 1
        });
        if clean {
            return trailing_chars;
        }
    }
    trailing_spaces(span.base(), fm).ok().flatten().unwrap_or(0)
}

fn apply_wp_compression(line: &mut LineState, fm: &FontManager) {
    let Some(scalable_start) = wp_scalable_start(&line.items) else {
        return;
    };
    let mut visible_glyphs: Vec<usize> = line
        .items
        .iter()
        .enumerate()
        .map(|(idx, item)| {
            if idx < scalable_start {
                return 0;
            }
            match item {
                LineItem::Text(base) => base.advances.len(),
                LineItem::MultilingualText(span) => span.x_advances().len(),
                _ => 0,
            }
        })
        .collect();
    for (idx, item) in line.items.iter().enumerate().rev() {
        if idx < scalable_start {
            break;
        }
        match item {
            LineItem::Text(base) => {
                if base.text.is_empty() {
                    continue;
                }
                if base.text.trim_matches(' ').is_empty() {
                    visible_glyphs[idx] = 0;
                    continue;
                }
                let sp = trailing_spaces(base, fm).ok().flatten().unwrap_or(0);
                visible_glyphs[idx] = base.advances.len().saturating_sub(sp);
                break;
            }
            LineItem::MultilingualText(span) => {
                if span.text().is_empty() {
                    continue;
                }
                if span.text().trim_matches(' ').is_empty() {
                    visible_glyphs[idx] = 0;
                    continue;
                }
                let sp = wp_trailing_space_glyphs_multilingual(span, fm);
                visible_glyphs[idx] = span.x_advances().len().saturating_sub(sp);
                break;
            }
            _ => break,
        }
    }

    let mut scalable_width = 0.0;
    let mut fixed_width = 0.0;
    for (idx, item) in line.items.iter().enumerate() {
        if idx < scalable_start {
            fixed_width += item.width();
            continue;
        }
        match item {
            LineItem::Text(base) => {
                scalable_width += base.advances[..visible_glyphs[idx]].iter().sum::<f64>();
            }
            LineItem::MultilingualText(span) => {
                scalable_width += span.x_advances()[..visible_glyphs[idx]].iter().sum::<f64>();
            }
            _ => fixed_width += item.width(),
        }
    }

    let visible_width = scalable_width + fixed_width;
    if !visible_width.is_finite()
        || !scalable_width.is_finite()
        || !fixed_width.is_finite()
        || !line.limit.is_finite()
        || visible_width <= line.limit + 0.01
        || scalable_width <= 0.0
        || line.limit <= fixed_width
    {
        return;
    }
    let scale = ((line.limit - fixed_width) / scalable_width).clamp(0.5, 1.0);
    let mut total_delta = 0.0;
    for (idx, item) in line.items.iter_mut().enumerate() {
        let limit = visible_glyphs[idx];
        if limit == 0 {
            continue;
        }
        match item {
            LineItem::Text(base) => {
                let mut delta = 0.0;
                for adv in &mut base.advances[..limit] {
                    let old = *adv;
                    let new = old * scale;
                    *adv = new;
                    delta += new - old;
                }
                base.width += delta;
                total_delta += delta;
            }
            LineItem::MultilingualText(span) => {
                total_delta += span.scale_visible_advances(limit, scale);
            }
            _ => {}
        }
    }
    line.width += total_delta;
}

/// Width and glyph count of spaces bounded by text on both sides.
#[derive(Clone, Copy, Default)]
struct WordSpaceFit {
    width: f64,
    count: usize,
    trailing_width: f64,
    trailing_count: usize,
    has_word: bool,
}

fn base_direction_is_ltr(items: &[InlineItem]) -> bool {
    items.iter().all(|item| match item {
        InlineItem::Text(text)
        | InlineItem::Marker(text)
        | InlineItem::HyphenatedText { segment: text, .. } => {
            text.direction != TextDirection::RightToLeft
                && !text.text.chars().any(|ch| {
                    matches!(
                        unicode_bidi::bidi_class(ch),
                        unicode_bidi::BidiClass::R | unicode_bidi::BidiClass::AL
                    )
                })
        }
        InlineItem::MultilingualText(span) => span.bidi_level() == 0,
        _ => true,
    })
}

fn space_glyph_index(char_index: usize, clusters: &mut &[GlyphCluster]) -> Option<usize> {
    let char_index = u32::try_from(char_index).ok()?;
    while let Some((cluster, rest)) = clusters.split_first() {
        if cluster.char_end > char_index {
            return (cluster.char_start == char_index
                && cluster.char_end == char_index + 1
                && cluster.glyph_end == cluster.glyph_start + 1)
                .then_some(cluster.glyph_start as usize);
        }
        *clusters = rest;
    }
    None
}

impl WordSpaceFit {
    fn with_items(self, items: &[InlineItem], fm: &FontManager) -> Option<Self> {
        items
            .iter()
            .try_fold(self, |fit, item| fit.with_item(item, fm))
    }

    fn with_item(mut self, item: &InlineItem, fm: &FontManager) -> Option<Self> {
        let (base, advances, mut clusters, space_glyph) = match item {
            InlineItem::Marker(_) if !self.has_word => return Some(self),
            InlineItem::Text(base) => {
                if base.text.chars().count() != base.advances.len() {
                    return None;
                }
                let space_glyph = if base.text.contains(' ') {
                    let shape = fm.shape_text(base.font_id, " ", base.font_size).ok()?;
                    let [glyph] = shape.glyph_ids.as_slice() else {
                        return None;
                    };
                    Some(*glyph)
                } else {
                    None
                };
                (base, base.advances.as_slice(), None, space_glyph)
            }
            InlineItem::MultilingualText(span) => {
                (span.base(), span.x_advances(), Some(span.clusters()), None)
            }
            _ => return None,
        };
        if base.field_kind.is_some() || base.field_source.is_some() || base.note.is_some() {
            return None;
        }
        for (index, ch) in base.text.chars().enumerate() {
            if ch == ' ' {
                let glyph_index = match clusters.as_mut() {
                    Some(clusters) => space_glyph_index(index, clusters)?,
                    None if base.glyph_ids.get(index) == space_glyph.as_ref() => index,
                    None => return None,
                };
                let advance = advances.get(glyph_index)?;
                if self.has_word {
                    if !advance.is_finite() || *advance <= 0.0 {
                        return None;
                    }
                    self.trailing_width += advance;
                    self.trailing_count += 1;
                }
            } else {
                self.has_word = true;
                self.width += self.trailing_width;
                self.count += self.trailing_count;
                self.trailing_width = 0.0;
                self.trailing_count = 0;
            }
        }
        Some(self)
    }

    fn apply(self, items: &mut [LineItem], reduction: f64) {
        let mut remaining = self.count;
        let mut has_word = false;
        for item in items {
            let (text, mut clusters) = match item {
                LineItem::Text(base) => (&base.text, None),
                LineItem::MultilingualText(span) => (&span.base().text, Some(span.clusters())),
                _ => continue,
            };
            // Read the logical text in order while preserving ownership of each glyph.
            let mut glyphs = Vec::new();
            for (i, ch) in text.chars().enumerate() {
                if ch != ' ' {
                    has_word = true;
                } else if has_word && remaining > 0 {
                    let glyph = match clusters.as_mut() {
                        Some(clusters) => space_glyph_index(i, clusters)
                            .expect("fitting proved that this space owns one glyph"),
                        None => i,
                    };
                    glyphs.push(glyph);
                    remaining -= 1;
                }
            }
            for i in glyphs {
                match item {
                    LineItem::Text(base) => {
                        let reduced = base.advances[i] * reduction;
                        base.advances[i] -= reduced;
                        base.width -= reduced;
                    }
                    LineItem::MultilingualText(span) => span.reduce_space_advance(i, reduction),
                    _ => unreachable!("only text contributes eligible space glyphs"),
                }
            }
            if remaining == 0 {
                break;
            }
        }
    }
}

/// The line `break_into_lines` is filling.
struct LineState {
    /// The line index drives the per-line reservations a floating drawing
    /// creates, so it is tracked rather than a plain first-or-not flag.
    index: usize,
    /// Where the line starts, measured from the zero indent.
    start: f64,
    /// Logical line-start offset from the start margin used for tab-stop
    /// resolution (equals `start` in LTR and the right-side logical start
    /// indent when `params.rtl_indents` is true).
    tab_origin: f64,
    /// Width the line is laid out against.
    available: f64,
    /// Width the line may fill before its next segment wraps. It is
    /// `available` unless a tab stop took the line past it.
    limit: f64,
    items: Vec<LineItem>,
    opaque_origins: Vec<(usize, usize)>,
    width: f64,
    ascent: f64,
    descent: f64,
    natural_height: f64,
    font_size: f64,
    /// A right, centre or decimal tab still waiting for the text after it.
    pending: Option<PendingTab>,
    word_space_fit: bool,
    space_fit: Option<WordSpaceFit>,
    compressed: bool,
    wp_compressed: bool,
    leading_non_list_tab: bool,
    auto_space_de: bool,
    auto_space_dn: bool,
}

fn is_ea_autospace_char(c: char) -> bool {
    matches!(
        c,
        '\u{1100}'..='\u{11FF}'
            | '\u{3040}'..='\u{309F}'
            | '\u{30A1}'..='\u{30FA}'
            | '\u{30FC}'..='\u{30FF}'
            | '\u{3100}'..='\u{312F}'
            | '\u{3130}'..='\u{318F}'
            | '\u{31F0}'..='\u{31FF}'
            | '\u{3400}'..='\u{4DBF}'
            | '\u{4E00}'..='\u{9FFF}'
            | '\u{AC00}'..='\u{D7AF}'
            | '\u{F900}'..='\u{FAFF}'
            | '\u{20000}'..='\u{2FFFF}'
    )
}

fn is_latin_autospace_char(c: char) -> bool {
    c.is_ascii_alphabetic()
        || (matches!(c, '\u{00C0}'..='\u{024F}') && !matches!(c, '\u{00D7}' | '\u{00F7}'))
}

fn is_digit_autospace_char(c: char) -> bool {
    c.is_ascii_digit()
}

fn ea_auto_space_gap(
    prev: char,
    next: char,
    prev_size: f64,
    next_size: f64,
    auto_space_de: bool,
    auto_space_dn: bool,
) -> f64 {
    if !auto_space_de && !auto_space_dn {
        return 0.0;
    }
    let prev_ea = is_ea_autospace_char(prev);
    let next_ea = is_ea_autospace_char(next);
    if prev_ea == next_ea {
        return 0.0;
    }
    let other = if prev_ea { next } else { prev };
    let matches_rule = (auto_space_de && is_latin_autospace_char(other))
        || (auto_space_dn && is_digit_autospace_char(other));
    if matches_rule {
        let ea_size = if prev_ea { prev_size } else { next_size };
        0.25 * ea_size
    } else {
        0.0
    }
}

fn line_item_text_ends(item: &LineItem) -> Option<(char, char, f64)> {
    match item {
        LineItem::Text(seg)
            if !seg.text.is_empty() && seg.direction != TextDirection::RightToLeft =>
        {
            let first = seg.text.chars().next()?;
            let last = seg.text.chars().next_back()?;
            Some((first, last, seg.font_size))
        }
        LineItem::MultilingualText(span)
            if !span.text().is_empty()
                && span.direction() != TextDirection::RightToLeft
                && span.bidi_level() % 2 == 0 =>
        {
            let first = span.text().chars().next()?;
            let last = span.text().chars().next_back()?;
            Some((first, last, span.base().font_size))
        }
        _ => None,
    }
}

fn inline_item_text_ends(item: &InlineItem) -> Option<(char, char, f64)> {
    match item {
        InlineItem::Text(seg) | InlineItem::HyphenatedText { segment: seg, .. }
            if !seg.text.is_empty() && seg.direction != TextDirection::RightToLeft =>
        {
            let first = seg.text.chars().next()?;
            let last = seg.text.chars().next_back()?;
            Some((first, last, seg.font_size))
        }
        InlineItem::MultilingualText(span)
            if !span.text().is_empty()
                && span.direction() != TextDirection::RightToLeft
                && span.bidi_level() % 2 == 0 =>
        {
            let first = span.text().chars().next()?;
            let last = span.text().chars().next_back()?;
            Some((first, last, span.base().font_size))
        }
        _ => None,
    }
}

fn is_zero_width_empty_line_item(item: &LineItem) -> bool {
    match item {
        LineItem::Text(seg) => seg.text.is_empty() && seg.width == 0.0,
        LineItem::MultilingualText(span) => span.text().is_empty() && span.width() == 0.0,
        _ => false,
    }
}

fn intra_item_ea_auto_space_prefix(
    item: &InlineItem,
    byte_limit: usize,
    auto_space_de: bool,
    auto_space_dn: bool,
) -> f64 {
    if (!auto_space_de && !auto_space_dn) || byte_limit == 0 {
        return 0.0;
    }
    match item {
        InlineItem::Text(seg) | InlineItem::HyphenatedText { segment: seg, .. }
            if seg.direction != TextDirection::RightToLeft =>
        {
            if seg.text.is_ascii() || seg.advances.len() != seg.text.chars().count() {
                return 0.0;
            }
            let prefix = &seg.text[..byte_limit.min(seg.text.len())];
            let mut extra = 0.0;
            let mut prev: Option<char> = None;
            for ch in prefix.chars() {
                if let Some(p) = prev {
                    extra += ea_auto_space_gap(
                        p,
                        ch,
                        seg.font_size,
                        seg.font_size,
                        auto_space_de,
                        auto_space_dn,
                    );
                }
                prev = Some(ch);
            }
            extra
        }
        InlineItem::MultilingualText(span)
            if span.direction() != TextDirection::RightToLeft && span.bidi_level() % 2 == 0 =>
        {
            if span.text().is_ascii() {
                return 0.0;
            }
            let prefix = &span.text()[..byte_limit.min(span.text().len())];
            let chars: Vec<char> = prefix.chars().collect();
            let font_size = span.base().font_size;
            let mut extra = 0.0;
            for i in 0..chars.len().saturating_sub(1) {
                let gap = ea_auto_space_gap(
                    chars[i],
                    chars[i + 1],
                    font_size,
                    font_size,
                    auto_space_de,
                    auto_space_dn,
                );
                if gap > 0.0
                    && let Ok(ci) = u32::try_from(i)
                    && span
                        .clusters()
                        .iter()
                        .any(|cl| cl.char_start <= ci && ci < cl.char_end && cl.glyph_end > 0)
                {
                    extra += gap;
                }
            }
            extra
        }
        _ => 0.0,
    }
}

fn intra_item_ea_auto_space_extra(
    item: &InlineItem,
    auto_space_de: bool,
    auto_space_dn: bool,
) -> f64 {
    let len = match item {
        InlineItem::Text(seg) | InlineItem::HyphenatedText { segment: seg, .. } => seg.text.len(),
        InlineItem::MultilingualText(span) => span.text().len(),
        _ => return 0.0,
    };
    intra_item_ea_auto_space_prefix(item, len, auto_space_de, auto_space_dn)
}

fn items_width_with_ea(items: &[InlineItem], auto_space_de: bool, auto_space_dn: bool) -> f64 {
    let mut total = 0.0;
    let mut prev_end: Option<(char, f64)> = None;
    for item in items {
        let intra = intra_item_ea_auto_space_extra(item, auto_space_de, auto_space_dn);
        let mut boundary = 0.0;
        if !is_zero_width_empty_text_item(item) {
            if let Some((first, last, size)) = inline_item_text_ends(item) {
                if let Some((prev_last, prev_size)) = prev_end {
                    boundary = ea_auto_space_gap(
                        prev_last,
                        first,
                        prev_size,
                        size,
                        auto_space_de,
                        auto_space_dn,
                    );
                }
                prev_end = Some((last, size));
            } else {
                prev_end = None;
            }
        }
        total += boundary + inline_item_width(item) + intra;
    }
    total
}

fn apply_intra_item_ea_auto_spacing(
    item: &mut LineItem,
    auto_space_de: bool,
    auto_space_dn: bool,
) -> f64 {
    if !auto_space_de && !auto_space_dn {
        return 0.0;
    }
    match item {
        LineItem::Text(seg) if seg.direction != TextDirection::RightToLeft => {
            if seg.text.is_ascii() {
                return 0.0;
            }
            let chars: Vec<char> = seg.text.chars().collect();
            if seg.advances.len() != chars.len() {
                return 0.0;
            }
            let font_size = seg.font_size;
            let mut extra = 0.0;
            for i in 0..chars.len().saturating_sub(1) {
                let gap = ea_auto_space_gap(
                    chars[i],
                    chars[i + 1],
                    font_size,
                    font_size,
                    auto_space_de,
                    auto_space_dn,
                );
                if gap > 0.0 {
                    seg.advances[i] += gap;
                    seg.width += gap;
                    extra += gap;
                }
            }
            extra
        }
        LineItem::MultilingualText(span)
            if span.direction() != TextDirection::RightToLeft && span.bidi_level() % 2 == 0 =>
        {
            if span.text().is_ascii() {
                return 0.0;
            }
            let font_size = span.base().font_size;
            let chars: Vec<char> = span.text().chars().collect();
            let mut adjustments = Vec::new();
            let mut extra = 0.0;
            for i in 0..chars.len().saturating_sub(1) {
                let gap = ea_auto_space_gap(
                    chars[i],
                    chars[i + 1],
                    font_size,
                    font_size,
                    auto_space_de,
                    auto_space_dn,
                );
                if gap > 0.0
                    && let Ok(ci) = u32::try_from(i)
                    && let Some(cluster) = span
                        .clusters()
                        .iter()
                        .rfind(|cl| cl.char_start <= ci && ci < cl.char_end && cl.glyph_end > 0)
                {
                    adjustments.push((cluster.glyph_end as usize - 1, gap));
                    extra += gap;
                }
            }
            for (glyph_idx, gap) in adjustments {
                span.add_glyph_advance(glyph_idx, gap);
            }
            extra
        }
        _ => 0.0,
    }
}

fn apply_prev_boundary_ea_auto_spacing(
    prev_items: &mut [LineItem],
    next_item: &LineItem,
    auto_space_de: bool,
    auto_space_dn: bool,
) -> f64 {
    if !auto_space_de && !auto_space_dn {
        return 0.0;
    }
    let Some((next_first, _, next_size)) = line_item_text_ends(next_item) else {
        return 0.0;
    };
    let Some(prev_idx) = prev_items
        .iter()
        .rposition(|item| !is_zero_width_empty_line_item(item))
    else {
        return 0.0;
    };
    let Some((_, prev_last, prev_size)) = line_item_text_ends(&prev_items[prev_idx]) else {
        return 0.0;
    };
    let gap = ea_auto_space_gap(
        prev_last,
        next_first,
        prev_size,
        next_size,
        auto_space_de,
        auto_space_dn,
    );
    if gap <= 0.0 {
        return 0.0;
    }
    match &mut prev_items[prev_idx] {
        LineItem::Text(seg) => {
            if let Some(last) = seg.advances.last_mut() {
                *last += gap;
            }
            seg.width += gap;
        }
        LineItem::MultilingualText(span) => {
            if let Some(last_idx) = span.x_advances().len().checked_sub(1) {
                span.add_glyph_advance(last_idx, gap);
            }
        }
        _ => return 0.0,
    }
    gap
}

impl LineState {
    fn new(params: &LineBreakParams, index: usize, is_first_line: bool) -> Self {
        let available = line_width_at(params, index, is_first_line);
        let start = line_indent_at(params, index, is_first_line);
        let tab_origin = if params.rtl_indents {
            rtl_logical_indent_at(params, index, is_first_line)
        } else {
            start
        };
        LineState {
            index,
            start,
            tab_origin,
            available,
            limit: available,
            items: Vec::new(),
            opaque_origins: Vec::new(),
            width: 0.0,
            ascent: 0.0,
            descent: 0.0,
            natural_height: 0.0,
            font_size: 0.0,
            pending: None,
            word_space_fit: false,
            space_fit: None,
            compressed: false,
            wp_compressed: false,
            leading_non_list_tab: false,
            auto_space_de: params.auto_space_de,
            auto_space_dn: params.auto_space_dn,
        }
    }

    fn push(&mut self, item: &InlineItem, fm: &FontManager, origin: Option<usize>) -> Result<()> {
        if !is_zero_width_empty_text_item(item) {
            self.leading_non_list_tab = false;
        }
        if origin.is_some() {
            self.opaque_origins
                .try_reserve(1)
                .map_err(|_| LayoutError::Layout("line opaque origin allocation refused".into()))?;
        }
        let (width, ascent, descent, natural_height, font_size) = item_metrics(item);
        let mut line_item = inline_to_line_item(item);
        let intra_extra = apply_intra_item_ea_auto_spacing(
            &mut line_item,
            self.auto_space_de,
            self.auto_space_dn,
        );
        let boundary_gap = apply_prev_boundary_ea_auto_spacing(
            &mut self.items,
            &line_item,
            self.auto_space_de,
            self.auto_space_dn,
        );
        self.ascent = self.ascent.max(ascent);
        self.descent = self.descent.max(descent);
        self.natural_height = self.natural_height.max(natural_height);
        self.font_size = self.font_size.max(font_size);
        match self.pending.as_mut() {
            Some(tab) => {
                if boundary_gap > 0.0 {
                    tab.following += boundary_gap;
                    if tab.align == TabAlign::Decimal && !tab.aligned_found && !tab.in_number {
                        tab.aligned += boundary_gap;
                    }
                }
                tab.add(
                    item,
                    width + intra_extra,
                    fm,
                    self.auto_space_de,
                    self.auto_space_dn,
                )?;
                self.width = tab.start + tab.width() + tab.following;
            }
            None => self.width += boundary_gap + width + intra_extra,
        }
        if let Some(input) = origin {
            if !matches!(item, InlineItem::Group { .. } | InlineItem::Figure { .. }) {
                return Err(LayoutError::Layout("opaque origin attached to text".into()));
            }
            self.opaque_origins.push((self.items.len(), input));
        }
        self.space_fit = self.space_fit.and_then(|fit| fit.with_item(item, fm));
        self.items.push(line_item);
        Ok(())
    }

    /// The line's width once `items` are appended to it.
    fn width_with(&self, items: &[InlineItem], fm: &FontManager) -> Result<f64> {
        let mut prev_end = if self.auto_space_de || self.auto_space_dn {
            self.items
                .iter()
                .rev()
                .find(|item| !is_zero_width_empty_line_item(item))
                .and_then(line_item_text_ends)
                .map(|(_, last, size)| (last, size))
        } else {
            None
        };
        Ok(match self.pending {
            Some(mut tab) => {
                for item in items {
                    let intra = intra_item_ea_auto_space_extra(
                        item,
                        self.auto_space_de,
                        self.auto_space_dn,
                    );
                    let mut boundary = 0.0;
                    if !is_zero_width_empty_text_item(item) {
                        if let Some((first, last, size)) = inline_item_text_ends(item) {
                            if let Some((prev_last, prev_size)) = prev_end {
                                boundary = ea_auto_space_gap(
                                    prev_last,
                                    first,
                                    prev_size,
                                    size,
                                    self.auto_space_de,
                                    self.auto_space_dn,
                                );
                            }
                            prev_end = Some((last, size));
                        } else {
                            prev_end = None;
                        }
                    }
                    if boundary > 0.0 {
                        tab.following += boundary;
                        if tab.align == TabAlign::Decimal && !tab.aligned_found && !tab.in_number {
                            tab.aligned += boundary;
                        }
                    }
                    tab.add(
                        item,
                        inline_item_width(item) + intra,
                        fm,
                        self.auto_space_de,
                        self.auto_space_dn,
                    )?;
                }
                tab.visible_line_width()
            }
            None => {
                let mut total = self.width;
                for item in items {
                    let intra = intra_item_ea_auto_space_extra(
                        item,
                        self.auto_space_de,
                        self.auto_space_dn,
                    );
                    let mut boundary = 0.0;
                    if !is_zero_width_empty_text_item(item) {
                        if let Some((first, last, size)) = inline_item_text_ends(item) {
                            if let Some((prev_last, prev_size)) = prev_end {
                                boundary = ea_auto_space_gap(
                                    prev_last,
                                    first,
                                    prev_size,
                                    size,
                                    self.auto_space_de,
                                    self.auto_space_dn,
                                );
                            }
                            prev_end = Some((last, size));
                        } else {
                            prev_end = None;
                        }
                    }
                    total += boundary + inline_item_width(item) + intra;
                }
                total
            }
        })
    }

    /// The width appended text starts from, once a waiting tab has given up
    /// its gap to it.
    fn used_width(&self) -> f64 {
        self.width - self.pending.map_or(0.0, |tab| tab.width())
    }

    fn last_text_end(&self) -> Option<(char, f64)> {
        if !self.auto_space_de && !self.auto_space_dn {
            return None;
        }
        self.items
            .iter()
            .rev()
            .find(|item| !is_zero_width_empty_line_item(item))
            .and_then(line_item_text_ends)
            .map(|(_, last, size)| (last, size))
    }

    /// Where a tab appended to this line goes.
    ///
    /// The first explicit stop past the tab wins, in the order the stops are
    /// listed as Word reads them, bar stops excepted. A hanging indent adds a
    /// left stop at the left indent, which is where the tab after a list
    /// number goes. Past the last explicit stop the tab takes the next
    /// multiple of the default interval.
    fn next_tab(&self, params: &LineBreakParams, list_tab_stop: Option<f64>) -> ResolvedTab {
        let x = self.tab_origin + self.width;
        let line_end = self.tab_origin + self.available;
        let margin = params.available_width;
        let hanging_pos = if params.rtl_indents {
            params.ind_right
        } else {
            params.ind_left
        };
        let hanging = if let Some(list_pos) = list_tab_stop
            && list_pos.is_finite()
        {
            Some(TabStop {
                pos_pt: list_pos,
                align: TabAlign::Left,
                leader: None,
            })
        } else {
            (params.ind_hanging > 0.0).then_some(TabStop {
                pos_pt: hanging_pos,
                align: TabAlign::Left,
                leader: None,
            })
        };
        let stops = || {
            params
                .tab_stops
                .iter()
                .copied()
                .filter(|stop| stop.align != TabAlign::Bar)
        };
        let next = match (
            stops().find(|stop| stop.pos_pt > x),
            hanging.filter(|stop| stop.pos_pt > x),
        ) {
            (Some(listed), Some(hanging)) if hanging.pos_pt < listed.pos_pt => Some(hanging),
            (listed, hanging) => listed.or(hanging),
        };
        if let Some(stop) = next {
            // Word 2013 and later move a stop past the right margin to the
            // end of the line. Earlier versions keep it, and the text after a
            // stop at or past the margin then runs on past it. A stop past the
            // right indent lets the text run to the margin. Text after a
            // right, centre or decimal stop is pushed back so it ends at the
            // margin, unless an earlier version keeps the stop at or past it.
            let past_margin = stop.pos_pt > margin;
            let pos = if past_margin && params.clamp_tabs_past_margin {
                line_end
            } else {
                stop.pos_pt
            };
            let reach = if !params.clamp_tabs_past_margin && pos >= margin {
                f64::INFINITY
            } else if pos > line_end {
                margin.max(line_end)
            } else {
                line_end
            };
            return ResolvedTab {
                stop: pos,
                align: stop.align,
                leader: leader_char(stop.leader),
                // Word 2013 moves a left tab that reaches the end of its line
                // to a line of its own, and the text after it to the next.
                wraps: params.clamp_tabs_past_margin
                    && stop.align == TabAlign::Left
                    && pos > reach - 0.01,
                is_default: false,
                reach,
                shift_limit: (params.clamp_tabs_past_margin || pos < margin)
                    .then_some(margin.max(line_end)),
            };
        }
        let interval = if params.default_tab_interval_pt > 0.0 {
            params.default_tab_interval_pt
        } else {
            36.0
        };
        let last = stops()
            .chain(hanging)
            .map(|stop| stop.pos_pt)
            .fold(f64::NEG_INFINITY, f64::max);
        let pos = ((x.max(last) / interval).floor() + 1.0) * interval;
        ResolvedTab {
            stop: pos,
            align: TabAlign::Left,
            leader: None,
            // A default stop at or past the end of the line is no stop, unless
            // an earlier stop took the line past its end.
            wraps: pos > self.tab_origin + self.limit - 0.01,
            is_default: true,
            reach: line_end,
            shift_limit: None,
        }
    }

    /// Resolve a Word `<w:ptab>` positional tab against the section margins or
    /// paragraph indents (ECMA-376 §17.3.3.23).
    fn next_positional_tab(
        &self,
        params: &LineBreakParams,
        align: TabAlign,
        relative_to_margin: bool,
        leader: Option<TabLeader>,
    ) -> ResolvedTab {
        let x = self.tab_origin + self.width;
        let line_end = self.tab_origin + self.available;
        let margin = params.available_width;
        let (left, right) = if relative_to_margin {
            (0.0, margin.max(0.0))
        } else if params.rtl_indents {
            let start = params.ind_right;
            let end = (margin - params.ind_left).max(start);
            (start, end)
        } else {
            let start = params.ind_left;
            let end = (margin - params.ind_right).max(start);
            (start, end)
        };
        let pos = match align {
            TabAlign::Center => (left + right) * 0.5,
            TabAlign::Right => right,
            _ => left,
        };
        let reach = if pos > line_end {
            margin.max(line_end)
        } else {
            line_end
        };
        ResolvedTab {
            stop: pos,
            align,
            leader: leader_char(leader),
            wraps: x > pos + 0.01,
            is_default: false,
            reach,
            shift_limit: Some(margin.max(line_end)),
        }
    }

    fn push_tab(
        &mut self,
        tab: ResolvedTab,
        fm: &FontManager,
        font_ctx: Option<(FontId, f64)>,
        decoration: Option<TabDecoration>,
    ) {
        self.leading_non_list_tab = false;
        if tab.align != TabAlign::Left
            || !tab.reach.is_finite()
            || !self.items.iter().all(|item| {
                matches!(
                    item,
                    LineItem::Marker(_)
                        | LineItem::Tab {
                            align: TabAlign::Left,
                            ..
                        }
                )
            })
        {
            self.space_fit = None;
        }
        self.limit = self.limit.max(tab.reach - self.tab_origin);
        let start = self.width;
        let stop = tab.stop - self.tab_origin;
        if matches!(
            tab.align,
            TabAlign::Right | TabAlign::Center | TabAlign::Decimal
        ) {
            let pending = PendingTab {
                index: self.items.len(),
                start,
                stop,
                align: tab.align,
                leader: tab.leader,
                decoration,
                following: 0.0,
                trailing: 0.0,
                aligned: 0.0,
                aligned_found: false,
                in_number: false,
                shift_limit: tab.shift_limit.map(|limit| limit - self.tab_origin),
                font_ctx,
            };
            self.width = start + pending.width();
            self.pending = Some(pending);
            // The width is settled once the text after the tab is known.
            self.items.push(LineItem::Tab {
                width: 0.0,
                leader: None,
                align: tab.align,
                gap: 0.0,
                decoration,
            });
        } else {
            let width = (stop - start).max(0.0);
            let leader = tab
                .leader
                .and_then(|ch| shape_leader(fm, font_ctx, ch, width));
            self.items.push(LineItem::Tab {
                width,
                leader,
                align: TabAlign::Left,
                gap: width,
                decoration,
            });
            self.width += width;
        }
    }

    /// Fix the width of a tab that was waiting for the text after it.
    fn settle_tab(&mut self, fm: &FontManager) {
        if let Some(tab) = self.pending.take() {
            let width = tab.width();
            let leader = tab
                .leader
                .and_then(|ch| shape_leader(fm, tab.font_ctx, ch, width));
            self.items[tab.index] = LineItem::Tab {
                width,
                leader,
                align: tab.align,
                gap: tab.gap(),
                decoration: tab.decoration,
            };
        }
    }

    /// Close this line and start the next one in its place.
    fn break_line(
        &mut self,
        params: &LineBreakParams,
        fm: &FontManager,
        is_last: bool,
        forced_break_after: Option<ForcedBreakKind>,
    ) -> LayoutLine {
        self.settle_tab(fm);
        let mut next = LineState::new(params, self.index + 1, false);
        next.word_space_fit = self.word_space_fit;
        next.space_fit = self.word_space_fit.then_some(WordSpaceFit::default());
        let mut line = std::mem::replace(self, next);
        if forced_break_after.is_none() && line.wp_compressed {
            apply_wp_compression(&mut line, fm);
        } else if forced_break_after.is_none()
            && line.compressed
            && let Some(fit) = line.space_fit.filter(|fit| fit.width > 0.0)
        {
            let overage = line.width - fit.trailing_width - line.limit;
            let ratio = (overage / fit.width).clamp(0.0, WORD_SPACE_REDUCTION);
            fit.apply(&mut line.items, ratio);
            line.width -= fit.width * ratio;
        }
        let line_gap = effective_line_gap(line.ascent, line.descent, line.natural_height);
        LayoutLine {
            height: compute_line_height(
                line.ascent,
                line.descent,
                line_gap,
                line.font_size,
                params,
            ),
            items: line.items,
            width: line.width,
            ascent: line.ascent,
            descent: line.descent,
            line_gap,
            indent_left: line.start,
            available_width: line.available,
            is_last,
            forced_break_after,
        }
    }
}

/// The stop a tab goes to, measured from the zero indent.
struct ResolvedTab {
    stop: f64,
    align: TabAlign,
    leader: Option<char>,
    /// Whether the tab found no stop before the end of its line, so it moves
    /// to the next one.
    wraps: bool,
    /// Whether this tab resolved to an implicit default tab interval rather
    /// than an explicit or positional tab stop.
    is_default: bool,
    /// How far the line may reach once the tab is on it.
    reach: f64,
    /// The position text after a right, centre or decimal tab may not pass.
    shift_limit: Option<f64>,
}

/// A right, centre or decimal tab, which takes its width from the text after
/// it. Positions are measured from the start of the line.
#[derive(Debug, Clone, Copy)]
struct PendingTab {
    /// Index of the tab among the line's items.
    index: usize,
    start: f64,
    stop: f64,
    align: TabAlign,
    leader: Option<char>,
    decoration: Option<TabDecoration>,
    /// Width of the items after the tab.
    following: f64,
    /// Width of the spaces that end the items after the tab. Word aligns the
    /// text without them, so text that wraps ends on its stop.
    trailing: f64,
    /// For a decimal tab, the width of the text before its alignment point.
    aligned: f64,
    aligned_found: bool,
    /// Whether the text scanned so far ends inside a number.
    in_number: bool,
    shift_limit: Option<f64>,
    font_ctx: Option<(FontId, f64)>,
}

impl PendingTab {
    fn add(
        &mut self,
        item: &InlineItem,
        width: f64,
        fm: &FontManager,
        auto_space_de: bool,
        auto_space_dn: bool,
    ) -> Result<()> {
        self.following += width;
        self.trailing = match item {
            InlineItem::Text(segment) | InlineItem::HyphenatedText { segment, .. }
                if segment.text.chars().all(char::is_whitespace) =>
            {
                self.trailing + width
            }
            InlineItem::Text(segment) | InlineItem::HyphenatedText { segment, .. } => {
                trailing_space_width(segment, fm)
            }
            InlineItem::MultilingualText(segment)
                if segment.uses_legacy_shaping()
                    && segment.text().chars().all(char::is_whitespace) =>
            {
                self.trailing + width
            }
            InlineItem::MultilingualText(segment) if segment.uses_legacy_shaping() => {
                let trimmed = segment.text().trim_end_matches(char::is_whitespace);
                segment.width() - fm.context_prefix_width(segment, trimmed.len())?
            }
            _ => 0.0,
        };
        if self.align == TabAlign::Decimal && !self.aligned_found {
            match decimal_alignment_offset(
                item,
                &mut self.in_number,
                fm,
                auto_space_de,
                auto_space_dn,
            )? {
                Some(offset) => {
                    self.aligned += offset;
                    self.aligned_found = true;
                }
                None => self.aligned += width,
            }
        }
        Ok(())
    }

    /// The tab's width, which never goes negative: text too wide to end at
    /// its stop starts where the tab does.
    fn width(&self) -> f64 {
        self.gap().max(0.0)
    }

    /// The tab's width before it is kept from going negative.
    fn gap(&self) -> f64 {
        let visible = self.following - self.trailing;
        let before_stop = match self.align {
            TabAlign::Center => visible / 2.0,
            TabAlign::Decimal if self.aligned_found => self.aligned,
            TabAlign::Decimal => self.aligned - self.trailing,
            _ => visible,
        };
        let mut width = self.stop - self.start - before_stop;
        if let Some(limit) = self.shift_limit {
            width = width.min(limit - self.start - visible);
        }
        width
    }

    /// How wide the line is with this tab, less the spaces that end it,
    /// which may run past the stop.
    fn visible_line_width(&self) -> f64 {
        self.start + self.width() + self.following - self.trailing
    }
}

/// Where a decimal tab aligns within one item, as a width from its start.
///
/// Word aligns the first full stop, or else the end of the first number, a
/// comma inside a number belonging to it whatever the document's decimal
/// symbol. `in_number` carries a number from one item to the next.
fn decimal_alignment_offset(
    item: &InlineItem,
    in_number: &mut bool,
    fm: &FontManager,
    auto_space_de: bool,
    auto_space_dn: bool,
) -> Result<Option<f64>> {
    let segment = match item {
        InlineItem::Text(segment) | InlineItem::HyphenatedText { segment, .. } => segment,
        InlineItem::MultilingualText(segment) if segment.uses_legacy_shaping() => segment.base(),
        _ => return Ok(in_number.then_some(0.0)),
    };
    for (index, ch) in segment.text.char_indices() {
        if ch == '.' || (*in_number && !ch.is_ascii_digit() && ch != ',') {
            let base = match item {
                InlineItem::MultilingualText(span) => fm.context_prefix_width(span, index)?,
                _ => text_prefix_width(segment, index, fm),
            };
            let ea_extra =
                intra_item_ea_auto_space_prefix(item, index, auto_space_de, auto_space_dn);
            return Ok(Some(base + ea_extra));
        }
        *in_number |= ch.is_ascii_digit();
    }
    Ok(None)
}

/// Width of the spaces that end a segment's text.
fn trailing_space_width(segment: &TextSegment, fm: &FontManager) -> f64 {
    let trimmed = segment.text.trim_end_matches(char::is_whitespace);
    if trimmed.len() == segment.text.len() {
        return 0.0;
    }
    segment.width - text_prefix_width(segment, trimmed.len(), fm)
}

/// Width of a segment's text before a byte offset.
fn text_prefix_width(segment: &TextSegment, byte_index: usize, fm: &FontManager) -> f64 {
    if byte_index == 0 {
        return 0.0;
    }
    let prefix = &segment.text[..byte_index];
    if segment.advances.len() == segment.text.chars().count() {
        return segment.advances[..prefix.chars().count()].iter().sum();
    }
    let sx = segment.horizontal_scale_factor();
    fm.shape_text(segment.font_id, prefix, segment.font_size)
        .map_or(segment.width, |shaped| shaped.width * sx)
}

fn leader_char(leader: Option<TabLeader>) -> Option<char> {
    leader.and_then(|leader| match leader {
        TabLeader::Dot => Some('.'),
        TabLeader::Hyphen => Some('-'),
        TabLeader::Underscore => Some('_'),
        TabLeader::MiddleDot => Some('\u{00B7}'),
        TabLeader::Heavy => Some('_'),
        TabLeader::None => None,
    })
}

/// Break rich text in logical order, then reorder each completed line for painting.
pub fn break_multilingual_into_lines(
    items: &[InlineItem],
    params: &LineBreakParams,
    fm: &FontManager,
    base_direction: TextDirection,
) -> Result<Vec<LayoutLine>> {
    let mut lines = break_into_lines(items, params, fm)?;
    reorder_multilingual_lines(&mut lines, base_direction, None)?;
    Ok(lines)
}

fn reorder_multilingual_lines(
    lines: &mut [LayoutLine],
    base_direction: TextDirection,
    mut origins: Option<&mut Vec<(usize, usize, usize)>>,
) -> Result<()> {
    let mut paragraph_text = String::new();
    let mut line_maps = Vec::with_capacity(lines.len());
    let mut has_text = false;
    for line in lines.iter() {
        let line_start = paragraph_text.len();
        let mut positions = Vec::new();
        for (index, item) in line.items.iter().enumerate() {
            let (text, direction, shaped_level) = match item {
                LineItem::Text(segment) | LineItem::Marker(segment) => {
                    (segment.text.as_str(), segment.direction, None)
                }
                LineItem::MultilingualText(segment) => (
                    segment.text(),
                    segment.base().direction,
                    if segment.uses_legacy_shaping() {
                        None
                    } else {
                        Some(unicode_bidi::Level::new(segment.bidi_level()).map_err(|_| {
                            LayoutError::Layout(
                                "rich text carried an invalid bidi level".to_owned(),
                            )
                        })?)
                    },
                ),
                LineItem::Tab { .. } => ("\t", TextDirection::Auto, None),
                LineItem::Image { .. } | LineItem::Group { .. } | LineItem::Figure { .. } => {
                    ("\u{fffc}", TextDirection::Auto, None)
                }
            };
            has_text |= !text.is_empty();
            let start = paragraph_text.len();
            paragraph_text.push_str(text);
            let end = paragraph_text.len();
            positions.push((
                index,
                start,
                end,
                direction,
                text.chars().all(char::is_whitespace),
                shaped_level,
            ));
        }
        line_maps.push((line_start..paragraph_text.len(), positions));
    }
    if !has_text {
        return Ok(());
    }
    let paragraph_level = match base_direction {
        TextDirection::Auto => None,
        TextDirection::LeftToRight => Some(unicode_bidi::Level::ltr()),
        TextDirection::RightToLeft => Some(unicode_bidi::Level::rtl()),
    };
    let bidi = unicode_bidi::BidiInfo::new(&paragraph_text, paragraph_level);
    let [paragraph] = bidi.paragraphs.as_slice() else {
        return Err(LayoutError::Layout(
            "multilingual line layout requires one bidi paragraph".to_owned(),
        ));
    };
    for (line_index, (line, (line_range, mapped_positions))) in
        lines.iter_mut().zip(line_maps).enumerate()
    {
        let positions = mapped_positions
            .iter()
            .map(|(index, _, _, _, _, _)| *index)
            .collect::<Vec<_>>();
        if positions.is_empty() {
            continue;
        }
        let adjusted_levels = bidi.reordered_levels(paragraph, line_range);
        let levels = mapped_positions
            .into_iter()
            .map(|(_, start, end, direction, whitespace, shaped_level)| {
                let adjusted = adjusted_levels.get(start).copied().ok_or_else(|| {
                    LayoutError::Layout(
                        "multilingual line range exceeded its bidi paragraph".to_owned(),
                    )
                })?;
                Ok(if whitespace {
                    adjusted
                } else if let Some(shaped_level) = shaped_level {
                    shaped_level
                } else if direction == TextDirection::Auto {
                    adjusted
                } else {
                    explicit_direction_levels(
                        &paragraph_text[start..end],
                        direction,
                        paragraph.level,
                    )?
                    .first()
                    .copied()
                    .unwrap_or(adjusted)
                })
            })
            .collect::<Result<Vec<_>>>()?;
        let visual_order = unicode_bidi::BidiInfo::reorder_visual(&levels);
        if let Some(origins) = origins.as_deref_mut() {
            let mut destination_for_old = Vec::new();
            destination_for_old
                .try_reserve_exact(positions.len())
                .map_err(|_| LayoutError::Layout("bidi opaque origin allocation refused".into()))?;
            destination_for_old.resize(positions.len(), usize::MAX);
            for (destination, old) in visual_order.iter().copied().enumerate() {
                destination_for_old[old] = positions[destination];
            }
            for (origin_line, origin_item, _) in origins
                .iter_mut()
                .filter(|(origin_line, _, _)| *origin_line == line_index)
            {
                let old = positions.binary_search(origin_item).map_err(|_| {
                    LayoutError::Layout("bidi opaque origin lost its actual slot".into())
                })?;
                *origin_line = line_index;
                *origin_item = destination_for_old[old];
            }
        }
        let logical_items = positions
            .iter()
            .zip(&levels)
            .map(|(index, level)| match &line.items[*index] {
                LineItem::MultilingualText(segment) if !segment.uses_legacy_shaping() => Ok(
                    LineItem::MultilingualText(multilingual_segment_with_level(segment, *level)?),
                ),
                item => Ok(item.clone()),
            })
            .collect::<Result<Vec<_>>>()?;
        for (visual_slot, logical_index) in positions.into_iter().zip(visual_order) {
            line.items[visual_slot] = logical_items[logical_index].clone();
        }
    }
    Ok(())
}

fn multilingual_segment_with_level(
    segment: &MultilingualTextSegment,
    level: unicode_bidi::Level,
) -> Result<MultilingualTextSegment> {
    let parity_changed = segment.bidi_level() % 2 != level.number() % 2;
    let cluster_order = if parity_changed {
        (0..segment.clusters().len()).rev().collect::<Vec<_>>()
    } else {
        (0..segment.clusters().len()).collect::<Vec<_>>()
    };
    let mut glyph_ids = Vec::with_capacity(segment.glyph_ids().len());
    let mut x_advances = Vec::with_capacity(segment.x_advances().len());
    let mut y_advances = Vec::with_capacity(segment.y_advances().len());
    let mut x_offsets = Vec::with_capacity(segment.x_offsets().len());
    let mut y_offsets = Vec::with_capacity(segment.y_offsets().len());
    let mut clusters = Vec::with_capacity(segment.clusters().len());
    for index in cluster_order {
        let cluster = &segment.clusters()[index];
        let glyph_range = cluster.glyph_start as usize..cluster.glyph_end as usize;
        let glyph_start = glyph_ids.len() as u32;
        glyph_ids.extend_from_slice(&segment.glyph_ids()[glyph_range.clone()]);
        x_advances.extend_from_slice(&segment.x_advances()[glyph_range.clone()]);
        y_advances.extend_from_slice(&segment.y_advances()[glyph_range.clone()]);
        x_offsets.extend_from_slice(&segment.x_offsets()[glyph_range.clone()]);
        y_offsets.extend_from_slice(&segment.y_offsets()[glyph_range]);
        clusters.push(crate::font::GlyphCluster {
            glyph_start,
            glyph_end: glyph_ids.len() as u32,
            char_start: cluster.char_start,
            char_end: cluster.char_end,
        });
    }
    let mut base = segment.base().clone();
    base.glyph_ids = glyph_ids;
    base.advances = x_advances.clone();

    MultilingualTextSegment::new(
        base,
        segment.logical_index(),
        segment.language().map(str::to_owned),
        segment.script(),
        if level.is_rtl() {
            TextDirection::RightToLeft
        } else {
            TextDirection::LeftToRight
        },
        level.number(),
        x_advances,
        y_advances,
        x_offsets,
        y_offsets,
        clusters,
        segment.break_after(),
    )
    .map(|span| span.inherit_shaping_context(segment))
}

// ---- Internal helpers ----

#[derive(Debug)]
enum BreakableSegment {
    /// A group of items that should be kept together (word or cluster).
    Items(Vec<InlineItem>, Vec<(usize, usize)>),
    /// One language-aware text chunk and its byte-index break candidates.
    Hyphenated(Box<HyphenatedSegment>),
    /// A forced break.
    ForcedBreak(ForcedBreakKind),
}

#[derive(Debug)]
struct HyphenatedSegment {
    segment: InlineItem,
    break_points: Vec<usize>,
}

struct FittingHyphenation {
    prefix: InlineItem,
    hyphen: InlineItem,
    remainder: InlineItem,
    remaining_points: Vec<usize>,
}

/// Whether a complex-script line may break between two logical characters.
pub(crate) fn multilingual_break_allowed(before: char, after: char) -> bool {
    const OPENING: &[char] = &['(', '[', '{', '〈', '《', '「', '『', '【', '〔', '〖'];
    const CLOSING_OR_NONSTARTER: &[char] = &[
        ')', ']', '}', '〉', '》', '」', '』', '】', '〕', '〗', '、', '。', '，', '．', '！',
        '？', '：', '；', '％', '‰',
    ];
    !OPENING.contains(&before) && !CLOSING_OR_NONSTARTER.contains(&after)
}

/// Build breakable segments by finding break opportunities in text.
///
/// Text items are split at unicode line-break opportunities (word boundaries,
/// hyphens, etc.). Non-text items (tabs, images, markers) are treated as
/// atomic units with break opportunities around them.
fn build_breakable_segments(
    items: &[InlineItem],
    fm: &FontManager,
    capture_origins: bool,
    word_mode: bool,
) -> Result<Vec<BreakableSegment>> {
    let mut segments = Vec::new();
    let mut current_group: Vec<InlineItem> = Vec::new();
    let mut current_origins = Vec::new();
    let mut pending_hyphen_points: Vec<usize> = Vec::new();

    for (input_slot, item) in items.iter().enumerate() {
        match item {
            InlineItem::LineBreak => {
                flush_breakable_group(
                    &mut segments,
                    &mut current_group,
                    &mut current_origins,
                    &mut pending_hyphen_points,
                );
                segments.push(BreakableSegment::ForcedBreak(ForcedBreakKind::Line));
            }
            InlineItem::LineBreakClear(clear) => {
                flush_breakable_group(
                    &mut segments,
                    &mut current_group,
                    &mut current_origins,
                    &mut pending_hyphen_points,
                );
                segments.push(BreakableSegment::ForcedBreak(ForcedBreakKind::LineClear(
                    *clear,
                )));
            }
            InlineItem::PageBreak => {
                flush_breakable_group(
                    &mut segments,
                    &mut current_group,
                    &mut current_origins,
                    &mut pending_hyphen_points,
                );
                segments.push(BreakableSegment::ForcedBreak(ForcedBreakKind::Page));
            }
            InlineItem::ColumnBreak => {
                flush_breakable_group(
                    &mut segments,
                    &mut current_group,
                    &mut current_origins,
                    &mut pending_hyphen_points,
                );
                segments.push(BreakableSegment::ForcedBreak(ForcedBreakKind::Column));
            }
            InlineItem::Tab
            | InlineItem::ListTab { .. }
            | InlineItem::StyledTab(_)
            | InlineItem::PositionalTab { .. } => {
                // Tab is a break opportunity
                flush_breakable_group(
                    &mut segments,
                    &mut current_group,
                    &mut current_origins,
                    &mut pending_hyphen_points,
                );
                segments.push(BreakableSegment::Items(vec![item.clone()], Vec::new()));
            }
            InlineItem::Text(_) | InlineItem::HyphenatedText { .. } => {
                append_legacy_breakable_item(
                    item,
                    fm,
                    word_mode,
                    &mut segments,
                    &mut current_group,
                    &mut current_origins,
                    &mut pending_hyphen_points,
                )?;
            }
            InlineItem::MultilingualText(segment) => {
                if segment.uses_legacy_shaping() {
                    append_legacy_breakable_item(
                        item,
                        fm,
                        word_mode,
                        &mut segments,
                        &mut current_group,
                        &mut current_origins,
                        &mut pending_hyphen_points,
                    )?;
                    continue;
                }
                if segment.text().is_empty() && current_group.is_empty() {
                    segments.push(BreakableSegment::Items(
                        vec![InlineItem::MultilingualText(segment.clone())],
                        Vec::new(),
                    ));
                    continue;
                }
                if !current_group.is_empty()
                    && let Some(next) = segment.text().chars().next()
                {
                    let flush = match legacy_cross_run_break(&current_group, next, word_mode) {
                        Some(allowed) => allowed || next == ' ',
                        None => !pending_hyphen_points.is_empty() && next == ' ',
                    };
                    if flush {
                        flush_breakable_group(
                            &mut segments,
                            &mut current_group,
                            &mut current_origins,
                            &mut pending_hyphen_points,
                        );
                    }
                }
                if current_group.is_empty() {
                    pending_hyphen_points = segment
                        .hyphenation_language()
                        .map_or_else(Vec::new, |language| {
                            hyphenation_opportunities(language, segment.text())
                        });
                } else {
                    pending_hyphen_points.clear();
                }
                current_group.push(InlineItem::MultilingualText(segment.clone()));
                if segment.break_after() {
                    flush_breakable_group(
                        &mut segments,
                        &mut current_group,
                        &mut current_origins,
                        &mut pending_hyphen_points,
                    );
                }
            }
            InlineItem::Marker(_)
            | InlineItem::Image { .. }
            | InlineItem::Group { .. }
            | InlineItem::Figure { .. } => {
                if group_ends_with_legacy_text(&current_group) {
                    flush_breakable_group(
                        &mut segments,
                        &mut current_group,
                        &mut current_origins,
                        &mut pending_hyphen_points,
                    );
                }
                pending_hyphen_points.clear();
                if capture_origins
                    && matches!(item, InlineItem::Group { .. } | InlineItem::Figure { .. })
                {
                    current_origins.try_reserve(1).map_err(|_| {
                        LayoutError::Layout("breakable opaque origin allocation refused".into())
                    })?;
                    current_origins.push((current_group.len(), input_slot));
                }
                current_group.push(item.clone());
            }
        }
    }

    flush_breakable_group(
        &mut segments,
        &mut current_group,
        &mut current_origins,
        &mut pending_hyphen_points,
    );

    Ok(segments)
}

fn flush_breakable_group(
    segments: &mut Vec<BreakableSegment>,
    current_group: &mut Vec<InlineItem>,
    current_origins: &mut Vec<(usize, usize)>,
    pending_hyphen_points: &mut Vec<usize>,
) {
    let break_points = std::mem::take(pending_hyphen_points);
    if current_group.is_empty() {
        return;
    }
    if current_group.len() == 1 && current_origins.is_empty() && !break_points.is_empty() {
        let segment = current_group.pop().expect("single item");
        segments.push(BreakableSegment::Hyphenated(Box::new(HyphenatedSegment {
            segment,
            break_points,
        })));
        return;
    }
    segments.push(BreakableSegment::Items(
        std::mem::take(current_group),
        std::mem::take(current_origins),
    ));
}

/// Preserve the former plain tokenization while a legacy carrier retains
/// its explicit shaping and hyphenation context.
fn append_legacy_breakable_item(
    item: &InlineItem,
    fm: &FontManager,
    word_mode: bool,
    segments: &mut Vec<BreakableSegment>,
    current_group: &mut Vec<InlineItem>,
    current_origins: &mut Vec<(usize, usize)>,
    pending_hyphen_points: &mut Vec<usize>,
) -> Result<()> {
    let seg = match item {
        InlineItem::Text(base) | InlineItem::HyphenatedText { segment: base, .. } => base,
        InlineItem::MultilingualText(span) if span.uses_legacy_shaping() => span.base(),
        _ => {
            return Err(LayoutError::Layout(
                "plain tokenization lacks a legacy producer".into(),
            ));
        }
    };
    if seg.text.is_empty() {
        if current_group.is_empty() {
            segments.push(BreakableSegment::Items(vec![item.clone()], Vec::new()));
        } else {
            pending_hyphen_points.clear();
            current_group.push(item.clone());
        }
        return Ok(());
    }
    // Use unicode-linebreak to find break opportunities within text
    let breaks = split_text_at_break_opportunities(seg, word_mode);
    let spacing = if breaks.len() == 1 && breaks[0].start == 0 && breaks[0].end == seg.text.len() {
        0.0
    } else if let InlineItem::MultilingualText(span) = item {
        fm.context_character_spacing(span)?
    } else {
        let sx = seg.horizontal_scale_factor();
        let original = fm.shape_text(seg.font_id, &seg.text, seg.font_size)?;
        if original.advances.len() == seg.advances.len() && !original.advances.is_empty() {
            (seg.width - original.width * sx) / original.advances.len() as f64
        } else {
            0.0
        }
    };

    let mut source_cursor = seg.source.map(|_| (0usize, 0u32));
    for tb in &breaks {
        let chunk = &seg.text[tb.start..tb.end];
        if chunk.is_empty() {
            continue;
        }

        // Flush the previous group only when UAX 14 allows a break across the
        // run boundary, so mid-word run splits stay together.
        if !current_group.is_empty()
            && let Some(next) = chunk.chars().next()
        {
            let flush = match legacy_cross_run_break(current_group, next, word_mode) {
                Some(allowed) => allowed || (!pending_hyphen_points.is_empty() && next == ' '),
                None => next.is_whitespace(),
            };
            if flush {
                flush_breakable_group(
                    segments,
                    current_group,
                    current_origins,
                    pending_hyphen_points,
                );
            }
        }

        // Count each scalar once for monotone source-bearing slices only.
        // Full clones and source-free text keep their original early behavior.
        let source_range = if tb.start == 0 && tb.end == seg.text.len() {
            None
        } else {
            let range = source_cursor.and_then(|(previous_byte, previous_scalar)| {
                let count = |text: &str| {
                    let chars = text.chars();
                    #[cfg(test)]
                    let chars = chars.inspect(|_| {
                        tests::FX300_SOURCE_SCALARS
                            .set(tests::FX300_SOURCE_SCALARS.get().checked_add(1).unwrap());
                    });
                    u32::try_from(chars.count()).ok()
                };
                let start =
                    previous_scalar.checked_add(count(seg.text.get(previous_byte..tb.start)?)?)?;
                let end = start.checked_add(count(seg.text.get(tb.start..tb.end)?)?)?;
                Some((start, end))
            });
            source_cursor = range.map(|(_, end)| (tb.end, end));
            range
        };
        // Create a sub-segment for just this chunk (not the entire text)
        let sub_item = if matches!(item, InlineItem::MultilingualText(_)) {
            split_hyphenation_item(item, tb.start, tb.end, spacing, fm, source_range)?
        } else {
            split_text_subsegment(seg, tb.start, tb.end, spacing, fm, source_range)?
        };
        let language = match item {
            InlineItem::HyphenatedText { language, .. } => Some(language.as_str()),
            InlineItem::MultilingualText(span) => span.hyphenation_language(),
            _ => None,
        };
        if current_group.is_empty() {
            *pending_hyphen_points = language.map_or_else(Vec::new, |language| {
                hyphenation_opportunities(language, chunk)
            });
        } else {
            pending_hyphen_points.clear();
        }
        current_group.push(sub_item);

        if tb.is_break {
            flush_breakable_group(
                segments,
                current_group,
                current_origins,
                pending_hyphen_points,
            );
        }
    }

    Ok(())
}

const MAX_CROSS_RUN_CONTEXT_CHARS: usize = 64;

/// Whether the last non-empty item in `group` is a legacy text item.
fn group_ends_with_legacy_text(group: &[InlineItem]) -> bool {
    for item in group.iter().rev() {
        match item {
            InlineItem::Text(base) | InlineItem::HyphenatedText { segment: base, .. } => {
                if !base.text.is_empty() {
                    return true;
                }
            }
            InlineItem::MultilingualText(span) if span.uses_legacy_shaping() => {
                if !span.text().is_empty() {
                    return true;
                }
            }
            InlineItem::MultilingualText(span) if span.text().is_empty() => continue,
            _ => return false,
        }
    }
    false
}

/// Evaluate UAX 14 (and Word's medial-hyphen-before-digit rule) across the
/// trailing legacy text in `group` and the incoming character `next`.
///
/// Returns `None` when `group` does not end with non-empty legacy text.
fn legacy_cross_run_break(group: &[InlineItem], next: char, word_mode: bool) -> Option<bool> {
    use unicode_linebreak::{BreakOpportunity, linebreaks};

    let mut left_rev = ['\0'; MAX_CROSS_RUN_CONTEXT_CHARS];
    let mut left_len = 0usize;
    let mut saw_legacy = false;
    for item in group.iter().rev() {
        let text = match item {
            InlineItem::Text(base) | InlineItem::HyphenatedText { segment: base, .. } => {
                saw_legacy = true;
                base.text.as_str()
            }
            InlineItem::MultilingualText(span) if span.uses_legacy_shaping() => {
                saw_legacy = true;
                span.text()
            }
            InlineItem::MultilingualText(span) if span.text().is_empty() => continue,
            _ => break,
        };
        for ch in text.chars().rev() {
            if left_len == MAX_CROSS_RUN_CONTEXT_CHARS {
                break;
            }
            left_rev[left_len] = ch;
            left_len += 1;
        }
        if left_len == MAX_CROSS_RUN_CONTEXT_CHARS {
            break;
        }
    }
    if !saw_legacy || left_len == 0 {
        return None;
    }

    let prev = left_rev[0];
    let prev_before = (left_len >= 2).then_some(left_rev[1]);
    if prev == '-'
        && next.is_ascii_digit()
        && prev_before.is_some_and(|ch| ch.is_ascii_alphanumeric())
    {
        return Some(true);
    }

    let mut buf = [0u8; (MAX_CROSS_RUN_CONTEXT_CHARS + 1) * 4];
    let mut len = 0usize;
    for &ch in left_rev[..left_len].iter().rev() {
        len += ch.encode_utf8(&mut buf[len..]).len();
    }
    let split_pos = len;
    len += next.encode_utf8(&mut buf[len..]).len();
    let sample = std::str::from_utf8(&buf[..len]).expect("UTF-8 encoded chars");
    if linebreaks(sample).any(|(pos, opp)| {
        pos == split_pos && matches!(opp, BreakOpportunity::Allowed | BreakOpportunity::Mandatory)
    }) {
        return Some(true);
    }
    if word_mode && prev == ' ' && is_word_lb13_punctuation(next) {
        buf[split_pos] = b'a';
        let probe = std::str::from_utf8(&buf[..split_pos + 1]).expect("UTF-8 encoded chars");
        if linebreaks(probe).any(|(pos, opp)| {
            pos == split_pos
                && matches!(opp, BreakOpportunity::Allowed | BreakOpportunity::Mandatory)
        }) {
            return Some(true);
        }
    }
    Some(false)
}

/// Whether `ch` belongs to the five UAX 14 LB13 punctuation classes (`CL`, `CP`,
/// `EX`, `IS`, `SY`) after which Word still permits a line break following an
/// ASCII U+0020 space outside opening-bracket `OP SP*` contexts (while leaving
/// UAX 14 LB15 `QU SP* x OP` and LB17 `B2 SP* x B2` intact).
fn is_word_lb13_punctuation(ch: char) -> bool {
    use unicode_linebreak::{BreakClass, break_property};
    matches!(
        break_property(ch as u32),
        BreakClass::ClosePunctuation
            | BreakClass::CloseParenthesis
            | BreakClass::Exclamation
            | BreakClass::InfixSeparator
            | BreakClass::Symbol
    )
}

fn overlong_splittable_base(item: &InlineItem) -> Option<&TextSegment> {
    let base = match item {
        InlineItem::Text(base) => base,
        InlineItem::MultilingualText(span) if span.uses_legacy_shaping() => span.base(),
        _ => return None,
    };
    (base.field_kind.is_none()
        && base.field_source.is_none()
        && base.note.is_none()
        && base.note_reference_source.is_none())
    .then_some(base)
}

/// Slice a 1-to-1 LTR `TextSegment` directly by `(byte_cut, char_cut)` without
/// reshaping, keeping exact per-glyph advances, spacing, and `SourceSpan`.
fn slice_direct_text_segment(
    seg: &TextSegment,
    byte_cut: usize,
    char_cut: usize,
) -> (TextSegment, TextSegment) {
    let head_adv = seg.advances[..char_cut].to_vec();
    let tail_adv = seg.advances[char_cut..].to_vec();
    let head_width: f64 = head_adv.iter().sum();
    let tail_width: f64 = tail_adv.iter().sum();
    let cut_u32 = char_cut as u32;
    let head_source = seg.source.map(|s| SourceSpan {
        node: s.node,
        char_start: s.char_start,
        char_end: s.char_start + cut_u32,
    });
    let tail_source = seg.source.map(|s| SourceSpan {
        node: s.node,
        char_start: s.char_start + cut_u32,
        char_end: s.char_end,
    });
    let head = TextSegment {
        text: seg.text[..byte_cut].to_owned(),
        source: head_source,
        glyph_ids: seg.glyph_ids[..char_cut].to_vec(),
        advances: head_adv,
        width: head_width,
        hyperlink_url: seg.hyperlink_url.clone(),
        ..*seg
    };
    let tail = TextSegment {
        text: seg.text[byte_cut..].to_owned(),
        source: tail_source,
        glyph_ids: seg.glyph_ids[char_cut..].to_vec(),
        advances: tail_adv,
        width: tail_width,
        hyperlink_url: seg.hyperlink_url.clone(),
        ..*seg
    };
    (head, tail)
}

fn slice_direct_item(
    item: &InlineItem,
    byte_cut: usize,
    char_cut: usize,
) -> Result<(InlineItem, InlineItem)> {
    match item {
        InlineItem::Text(seg) => {
            let (head, tail) = slice_direct_text_segment(seg, byte_cut, char_cut);
            Ok((InlineItem::Text(head), InlineItem::Text(tail)))
        }
        InlineItem::MultilingualText(span) => {
            let (head_base, tail_base) = slice_direct_text_segment(span.base(), byte_cut, char_cut);
            let total_glyphs = span.x_advances().len();
            let build = |base: TextSegment, start: usize, end: usize, break_after: bool| {
                MultilingualTextSegment::new_with_legacy_shaping(
                    base,
                    span.logical_index(),
                    span.language().map(str::to_owned),
                    span.script(),
                    span.direction(),
                    span.bidi_level(),
                    span.x_advances()[start..end].to_vec(),
                    span.y_advances()[start..end].to_vec(),
                    span.x_offsets()[start..end].to_vec(),
                    span.y_offsets()[start..end].to_vec(),
                    span.clusters()
                        .iter()
                        .filter(|cluster| {
                            cluster.glyph_start as usize >= start
                                && cluster.glyph_end as usize <= end
                        })
                        .map(|cluster| crate::font::GlyphCluster {
                            glyph_start: cluster.glyph_start - start as u32,
                            glyph_end: cluster.glyph_end - start as u32,
                            char_start: cluster.char_start - start as u32,
                            char_end: cluster.char_end - start as u32,
                        })
                        .collect(),
                    break_after,
                    true,
                )
                .map(|built| InlineItem::MultilingualText(built.inherit_shaping_context(span)))
            };
            let head = build(head_base, 0, char_cut, false)?;
            let tail = build(tail_base, char_cut, total_glyphs, span.break_after())?;
            Ok((head, tail))
        }
        _ => Err(LayoutError::Layout(
            "direct overlong slice requires plain or legacy text".into(),
        )),
    }
}

fn can_slice_item_directly(item: &InlineItem) -> bool {
    let base = match item {
        InlineItem::Text(seg) => seg,
        InlineItem::MultilingualText(span) if span.uses_legacy_shaping() => {
            let char_count = span.base().text.chars().count();
            if span.x_advances().len() != char_count
                || span.y_advances().len() != char_count
                || span.x_offsets().len() != char_count
                || span.y_offsets().len() != char_count
                || span.clusters().iter().any(|cluster| {
                    cluster.glyph_start != cluster.char_start
                        || cluster.glyph_end != cluster.char_end
                        || cluster.char_end != cluster.char_start + 1
                })
            {
                return false;
            }
            span.base()
        }
        _ => return false,
    };
    let char_count = base.text.chars().count();
    base.direction != TextDirection::RightToLeft
        && base.advances.len() == char_count
        && base.glyph_ids.len() == char_count
        && !base.text.chars().any(|ch| {
            matches!(
                unicode_bidi::bidi_class(ch),
                unicode_bidi::BidiClass::R | unicode_bidi::BidiClass::AL
            )
        })
}

fn split_overlong_segment(
    items: &[InlineItem],
    limit: f64,
    fm: &FontManager,
    ea_flags: (bool, bool),
) -> Result<Option<(Vec<InlineItem>, Vec<InlineItem>)>> {
    // Exclude trailing hanging ASCII U+0020 spaces and trailing empty items from
    // splittable character counts so we never produce a space-only or empty line.
    let mut visible_ends = Vec::with_capacity(items.len());
    for item in items {
        let Some(base) = overlong_splittable_base(item) else {
            return Ok(None);
        };
        visible_ends.push(base.text.len());
    }
    for (idx, item) in items.iter().enumerate().rev() {
        let base = hyphenation_base(item)?;
        if base.text.is_empty() || is_space_run(&base.text) {
            visible_ends[idx] = 0;
        } else {
            visible_ends[idx] = base.text.trim_end_matches(' ').len();
            break;
        }
    }

    let segmenter = icu_segmenter::GraphemeClusterSegmenter::new();
    let mut total_visible_clusters = 0usize;
    let mut remaining_visible_after = vec![0usize; items.len()];
    for (idx, item) in items.iter().enumerate().rev() {
        remaining_visible_after[idx] = total_visible_clusters;
        let vis_end = visible_ends[idx];
        if vis_end > 0 {
            let base = hyphenation_base(item)?;
            total_visible_clusters += segmenter.segment_str(&base.text[..vis_end]).skip(1).count();
        }
    }
    if total_visible_clusters < 2 {
        return Ok(None);
    }

    let (auto_space_de, auto_space_dn) = ea_flags;
    let mut acc_width = 0.0;
    let mut prev_end: Option<(char, f64)> = None;
    let mut taken_any_cluster = false;
    let mut prefix: Vec<InlineItem> = Vec::new();

    for (idx, item) in items.iter().enumerate() {
        let base = hyphenation_base(item)?;
        let vis_end = visible_ends[idx];
        if vis_end == 0 {
            if !taken_any_cluster || remaining_visible_after[idx] > 0 {
                prefix.push(item.clone());
                continue;
            }
            break;
        }
        let boundary = if let Some((first, _, size)) = inline_item_text_ends(item)
            && let Some((prev_last, prev_size)) = prev_end
        {
            ea_auto_space_gap(
                prev_last,
                first,
                prev_size,
                size,
                auto_space_de,
                auto_space_dn,
            )
        } else {
            0.0
        };
        let item_w = boundary
            + inline_item_width(item)
            + intra_item_ea_auto_space_extra(item, auto_space_de, auto_space_dn);
        if acc_width + item_w <= limit + 0.01 {
            prefix.push(item.clone());
            acc_width += item_w;
            prev_end = inline_item_text_ends(item).map(|(_, last, size)| (last, size));
            taken_any_cluster = true;
            continue;
        }

        let vis_slice = &base.text[..vis_end];
        let cluster_ends: Vec<usize> = segmenter.segment_str(vis_slice).skip(1).collect();
        let remaining_limit = (limit + 0.01 - acc_width - boundary).max(0.0);

        if can_slice_item_directly(item) {
            let mut fit_clusters = 0usize;
            let mut sum = 0.0;
            let mut char_cursor = 0usize;
            let mut prev_byte = 0usize;
            for &end_byte in &cluster_ends {
                let cluster_chars = vis_slice[prev_byte..end_byte].chars().count();
                let cluster_w: f64 = base.advances[char_cursor..char_cursor + cluster_chars]
                    .iter()
                    .sum();
                let ea_prefix =
                    intra_item_ea_auto_space_prefix(item, end_byte, auto_space_de, auto_space_dn);
                if sum + cluster_w + ea_prefix <= remaining_limit {
                    sum += cluster_w;
                    fit_clusters += 1;
                    char_cursor += cluster_chars;
                    prev_byte = end_byte;
                } else {
                    break;
                }
            }
            if fit_clusters == 0 && !taken_any_cluster {
                fit_clusters = 1;
            }
            if fit_clusters == 0 {
                return Ok(Some((prefix, items[idx..].to_vec())));
            }
            if fit_clusters >= cluster_ends.len() {
                if remaining_visible_after[idx] == 0 {
                    return Ok(None);
                }
                prefix.push(item.clone());
                return Ok(Some((prefix, items[idx + 1..].to_vec())));
            }
            let cut_byte = cluster_ends[fit_clusters - 1];
            let cut_chars = vis_slice[..cut_byte].chars().count();
            let (head, tail) = slice_direct_item(item, cut_byte, cut_chars)?;
            prefix.push(head);
            let mut remainder = Vec::with_capacity(items.len() - idx);
            remainder.push(tail);
            remainder.extend_from_slice(&items[idx + 1..]);
            return Ok(Some((prefix, remainder)));
        }

        let spacing = hyphenation_spacing(item, fm)?;
        let mut lo = 0usize;
        let mut hi = cluster_ends.len();
        let mut best_head: Option<InlineItem> = None;
        while lo < hi {
            let mid = (lo + hi).div_ceil(2);
            let cut_byte = cluster_ends[mid - 1];
            let candidate = split_hyphenation_item(item, 0, cut_byte, spacing, fm, None)?;
            let cand_w = inline_item_width(&candidate)
                + intra_item_ea_auto_space_extra(&candidate, auto_space_de, auto_space_dn);
            if acc_width + boundary + cand_w <= limit + 0.01 {
                lo = mid;
                best_head = Some(candidate);
            } else {
                hi = mid - 1;
            }
        }
        let fit_clusters = if lo == 0 && !taken_any_cluster { 1 } else { lo };
        if fit_clusters == 0 {
            return Ok(Some((prefix, items[idx..].to_vec())));
        }
        if fit_clusters >= cluster_ends.len() {
            if remaining_visible_after[idx] == 0 {
                return Ok(None);
            }
            prefix.push(item.clone());
            return Ok(Some((prefix, items[idx + 1..].to_vec())));
        }
        let cut_byte = cluster_ends[fit_clusters - 1];
        let head = match best_head {
            Some(candidate) if lo == fit_clusters => candidate,
            _ => split_hyphenation_item(item, 0, cut_byte, spacing, fm, None)?,
        };
        let tail = split_hyphenation_item(item, cut_byte, base.text.len(), spacing, fm, None)?;
        prefix.push(head);
        let mut remainder = Vec::with_capacity(items.len() - idx);
        remainder.push(tail);
        remainder.extend_from_slice(&items[idx + 1..]);
        return Ok(Some((prefix, remainder)));
    }

    Ok(None)
}

/// Create a sub-segment InlineItem from a byte range within a TextSegment.
///
/// Reshapes the selected text and preserves formatting from the parent segment.
fn split_text_subsegment(
    seg: &TextSegment,
    byte_start: usize,
    byte_end: usize,
    spacing: f64,
    fm: &FontManager,
    source_range: Option<(u32, u32)>,
) -> Result<InlineItem> {
    // If this is the full segment, just clone it
    if byte_start == 0 && byte_end == seg.text.len() {
        return Ok(InlineItem::Text(seg.clone()));
    }

    let sub_text = seg.text[byte_start..byte_end].to_string();
    let mut shaped = fm.shape_text(seg.font_id, &sub_text, seg.font_size)?;
    let sx = seg.horizontal_scale_factor();
    for advance in &mut shaped.advances {
        *advance = *advance * sx + spacing;
    }
    shaped.width = shaped.width * sx + spacing * shaped.advances.len() as f64;

    let source = seg.source.map(|source| {
        if let Some((start, end)) = source_range {
            return SourceSpan {
                node: source.node,
                char_start: source.char_start + start,
                char_end: source.char_start + end,
            };
        }
        let start_chars = seg.text[..byte_start].chars();
        #[cfg(test)]
        let start_chars = start_chars.inspect(|_| {
            tests::FX300_SOURCE_SCALARS
                .set(tests::FX300_SOURCE_SCALARS.get().checked_add(1).unwrap())
        });
        let start = start_chars.count() as u32;
        let end_chars = seg.text[..byte_end].chars();
        #[cfg(test)]
        let end_chars = end_chars.inspect(|_| {
            tests::FX300_SOURCE_SCALARS
                .set(tests::FX300_SOURCE_SCALARS.get().checked_add(1).unwrap())
        });
        let end = end_chars.count() as u32;
        SourceSpan {
            node: source.node,
            char_start: source.char_start + start,
            char_end: source.char_start + end,
        }
    });

    Ok(InlineItem::Text(TextSegment {
        text: sub_text,
        direction: seg.direction,
        source,
        font_id: seg.font_id,
        font_size: seg.font_size,
        glyph_ids: shaped.glyph_ids,
        advances: shaped.advances,
        width: shaped.width,
        ascent: seg.ascent,
        descent: seg.descent,
        line_gap: seg.line_gap,
        color: seg.color,
        bold: seg.bold,
        italic: seg.italic,
        underline: seg.underline,
        underline_color: seg.underline_color,
        strike: seg.strike,
        dstrike: seg.dstrike,
        highlight: seg.highlight,
        char_border: seg.char_border,
        horizontal_scale: seg.horizontal_scale,
        baseline_offset: seg.baseline_offset,
        hyperlink_url: seg.hyperlink_url.clone(),
        field_kind: seg.field_kind,
        field_source: seg.field_source,
        note: seg.note,
        note_reference_source: seg.note_reference_source,
    }))
}

fn supported_hyphenation_language(language: &str) -> Option<hypher::Lang> {
    let primary = language.split('-').next()?;
    if primary.eq_ignore_ascii_case("en") {
        Some(hypher::Lang::English)
    } else if primary.eq_ignore_ascii_case("fr") {
        Some(hypher::Lang::French)
    } else if primary.eq_ignore_ascii_case("de") {
        Some(hypher::Lang::German)
    } else if primary.eq_ignore_ascii_case("es") {
        Some(hypher::Lang::Spanish)
    } else {
        None
    }
}

fn hyphenation_opportunities(language: &str, text: &str) -> Vec<usize> {
    let Some(language) = supported_hyphenation_language(language) else {
        return Vec::new();
    };
    let word_end = text
        .char_indices()
        .take_while(|(_, character)| character.is_alphabetic())
        .map(|(offset, character)| offset + character.len_utf8())
        .last()
        .unwrap_or(0);
    if word_end == 0 || text[word_end..].chars().any(char::is_alphabetic) {
        return Vec::new();
    }
    let word = &text[..word_end];
    let syllables = hypher::hyphenate(word, language).collect::<Vec<_>>();
    let mut offset = 0usize;
    syllables
        .iter()
        .take(syllables.len().saturating_sub(1))
        .map(|syllable| {
            offset += syllable.len();
            offset
        })
        .collect()
}

fn hyphenation_base(item: &InlineItem) -> Result<&TextSegment> {
    match item {
        InlineItem::Text(base) => Ok(base),
        InlineItem::MultilingualText(span) => Ok(span.base()),
        _ => Err(LayoutError::Layout(
            "hyphenation lost its text owner".into(),
        )),
    }
}

fn hyphenation_spacing(item: &InlineItem, fm: &FontManager) -> Result<f64> {
    let base = hyphenation_base(item)?;
    match item {
        InlineItem::MultilingualText(span) => fm.context_character_spacing(span),
        _ => text_segment_spacing(base, fm),
    }
}

fn split_hyphenation_item(
    item: &InlineItem,
    start: usize,
    end: usize,
    spacing: f64,
    fm: &FontManager,
    source_range: Option<(u32, u32)>,
) -> Result<InlineItem> {
    let base = hyphenation_base(item)?;
    if start == 0 && end == base.text.len() {
        return Ok(item.clone());
    }
    if let InlineItem::MultilingualText(span) = item {
        let mut slice = base.clone();
        slice.text = base.text[start..end].to_owned();
        slice.source = base.source.map(|source| {
            if let Some((start, end)) = source_range {
                return SourceSpan {
                    node: source.node,
                    char_start: source.char_start + start,
                    char_end: source.char_start + end,
                };
            }
            let start_chars = base.text[..start].chars();
            #[cfg(test)]
            let start_chars = start_chars.inspect(|_| {
                tests::FX300_SOURCE_SCALARS
                    .set(tests::FX300_SOURCE_SCALARS.get().checked_add(1).unwrap())
            });
            let char_start = source.char_start + start_chars.count() as u32;
            let end_chars = base.text[..end].chars();
            #[cfg(test)]
            let end_chars = end_chars.inspect(|_| {
                tests::FX300_SOURCE_SCALARS
                    .set(tests::FX300_SOURCE_SCALARS.get().checked_add(1).unwrap())
            });
            let char_end = source.char_start + end_chars.count() as u32;
            SourceSpan {
                node: source.node,
                char_start,
                char_end,
            }
        });
        return fm
            .reshape_context_segment(span, slice, spacing)
            .map(InlineItem::MultilingualText);
    }
    split_text_subsegment(base, start, end, spacing, fm, source_range)
}

fn fitting_hyphenation(
    segment: &InlineItem,
    break_points: &[usize],
    current_width: f64,
    available_width: f64,
    fm: &FontManager,
    prev_end: Option<(char, f64)>,
    ea_flags: (bool, bool),
) -> Result<Option<FittingHyphenation>> {
    let (auto_space_de, auto_space_dn) = ea_flags;
    let boundary = if let Some((first, _, size)) = inline_item_text_ends(segment)
        && let Some((prev_last, prev_size)) = prev_end
    {
        ea_auto_space_gap(
            prev_last,
            first,
            prev_size,
            size,
            auto_space_de,
            auto_space_dn,
        )
    } else {
        0.0
    };
    let spacing = hyphenation_spacing(segment, fm)?;
    let base = hyphenation_base(segment)?;
    let hyphen = match segment {
        InlineItem::MultilingualText(span) => {
            let mut generated = base.clone();
            generated.text = "-".into();
            generated.source = None;
            InlineItem::MultilingualText(fm.reshape_context_segment(span, generated, spacing)?)
        }
        _ => InlineItem::Text(generated_hyphen(base, spacing, fm)?),
    };
    for &break_point in break_points.iter().rev() {
        let prefix = split_hyphenation_item(segment, 0, break_point, spacing, fm, None)?;
        let intra = intra_item_ea_auto_space_extra(&prefix, auto_space_de, auto_space_dn);
        if current_width
            + boundary
            + inline_item_width(&prefix)
            + intra
            + inline_item_width(&hyphen)
            > available_width + 0.01
        {
            continue;
        }
        let remainder =
            split_hyphenation_item(segment, break_point, base.text.len(), spacing, fm, None)?;
        let remaining_points = break_points
            .iter()
            .copied()
            .filter(|point| *point > break_point)
            .map(|point| point - break_point)
            .collect();
        return Ok(Some(FittingHyphenation {
            prefix,
            hyphen,
            remainder,
            remaining_points,
        }));
    }
    Ok(None)
}

fn text_segment_spacing(segment: &TextSegment, fm: &FontManager) -> Result<f64> {
    let original = fm.shape_text(segment.font_id, &segment.text, segment.font_size)?;
    let sx = segment.horizontal_scale_factor();
    Ok(
        if original.advances.len() == segment.advances.len() && !original.advances.is_empty() {
            (segment.width - original.width * sx) / original.advances.len() as f64
        } else {
            0.0
        },
    )
}

fn generated_hyphen(segment: &TextSegment, spacing: f64, fm: &FontManager) -> Result<TextSegment> {
    let mut shaped = fm.shape_text(segment.font_id, "-", segment.font_size)?;
    let sx = segment.horizontal_scale_factor();
    for advance in &mut shaped.advances {
        *advance = *advance * sx + spacing;
    }
    shaped.width = shaped.width * sx + spacing * shaped.advances.len() as f64;
    Ok(TextSegment {
        text: "-".to_owned(),
        direction: segment.direction,
        source: None,
        font_id: segment.font_id,
        font_size: segment.font_size,
        glyph_ids: shaped.glyph_ids,
        advances: shaped.advances,
        width: shaped.width,
        ascent: segment.ascent,
        descent: segment.descent,
        line_gap: segment.line_gap,
        color: segment.color,
        bold: segment.bold,
        italic: segment.italic,
        underline: segment.underline,
        underline_color: segment.underline_color,
        strike: segment.strike,
        dstrike: segment.dstrike,
        highlight: segment.highlight,
        char_border: segment.char_border,
        horizontal_scale: segment.horizontal_scale,
        baseline_offset: segment.baseline_offset,
        hyperlink_url: segment.hyperlink_url.clone(),
        field_kind: segment.field_kind,
        field_source: segment.field_source,
        note: segment.note,
        note_reference_source: segment.note_reference_source,
    })
}

fn segment_font_id(item: &InlineItem) -> FontId {
    match item {
        InlineItem::Text(segment) | InlineItem::HyphenatedText { segment, .. } => segment.font_id,
        InlineItem::MultilingualText(segment) => segment.font_id(),
        _ => unreachable!("called only for text"),
    }
}

fn segment_font_size(item: &InlineItem) -> f64 {
    match item {
        InlineItem::Text(segment) | InlineItem::HyphenatedText { segment, .. } => segment.font_size,
        InlineItem::MultilingualText(segment) => segment.nominal_font_size(),
        _ => unreachable!("called only for text"),
    }
}

struct TextBreakInfo {
    /// Byte range within the original text.
    start: usize,
    end: usize,
    /// Whether a line break is allowed after this segment.
    is_break: bool,
}

fn split_text_at_break_opportunities(seg: &TextSegment, word_mode: bool) -> Vec<TextBreakInfo> {
    use unicode_linebreak::{BreakOpportunity, linebreaks};

    let text = &seg.text;
    if text.is_empty() {
        return vec![];
    }

    let mut breaks = Vec::new();
    let mut last_start = 0;

    let mut break_positions: Vec<(usize, bool)> = linebreaks(text)
        .filter(|(byte_pos, _)| *byte_pos > 0)
        .map(|(byte_pos, opportunity)| {
            (
                byte_pos,
                matches!(
                    opportunity,
                    BreakOpportunity::Allowed | BreakOpportunity::Mandatory
                ),
            )
        })
        .collect();

    // Match Word's break opportunity after a medial ASCII hyphen before a
    // digit (e.g. `0000-0002-8431-6613`) without splitting leading `-5`, and
    // in Word mode after an ASCII U+0020 space before LB13 punctuation (e.g.
    // `w:ins / w:del` or `WYSIWYG .docx`) outside opening-bracket `OP SP*`
    // contexts (while leaving UAX 14 LB15 and LB17 intact).
    let bytes = text.as_bytes();
    let mut added_extra_break = false;
    for (idx, &byte) in bytes.iter().enumerate() {
        if byte == b'-'
            && idx > 0
            && idx + 1 < bytes.len()
            && bytes[idx - 1].is_ascii_alphanumeric()
            && bytes[idx + 1].is_ascii_digit()
            && !break_positions.iter().any(|(pos, _)| *pos == idx + 1)
        {
            break_positions.push((idx + 1, true));
            added_extra_break = true;
        } else if word_mode
            && byte == b' '
            && idx + 1 < bytes.len()
            && !break_positions.iter().any(|(pos, _)| *pos == idx + 1)
            && let Some(next) = text[idx + 1..].chars().next()
            && is_word_lb13_punctuation(next)
        {
            let left_slice = &text[..=idx];
            let mut buf = [0u8; (MAX_CROSS_RUN_CONTEXT_CHARS + 1) * 4];
            let mut left_chars = ['\0'; MAX_CROSS_RUN_CONTEXT_CHARS];
            let mut count = 0usize;
            for ch in left_slice.chars().rev() {
                if count == MAX_CROSS_RUN_CONTEXT_CHARS {
                    break;
                }
                left_chars[count] = ch;
                count += 1;
            }
            let mut len = 0usize;
            for &ch in left_chars[..count].iter().rev() {
                len += ch.encode_utf8(&mut buf[len..]).len();
            }
            let split_pos = len;
            buf[split_pos] = b'a';
            let probe = std::str::from_utf8(&buf[..split_pos + 1]).expect("UTF-8 encoded chars");
            if linebreaks(probe).any(|(pos, opp)| {
                pos == split_pos
                    && matches!(opp, BreakOpportunity::Allowed | BreakOpportunity::Mandatory)
            }) {
                break_positions.push((idx + 1, true));
                added_extra_break = true;
            }
        }
    }
    if added_extra_break {
        break_positions.sort_unstable_by_key(|(pos, _)| *pos);
    }

    for (byte_pos, is_break) in break_positions {
        breaks.push(TextBreakInfo {
            start: last_start,
            end: byte_pos,
            is_break: is_break && byte_pos < text.len(),
        });
        last_start = byte_pos;
    }

    // If unicode-linebreak didn't produce any breaks, treat as one chunk
    if breaks.is_empty() {
        breaks.push(TextBreakInfo {
            start: 0,
            end: text.len(),
            is_break: false,
        });
    }

    breaks
}

/// Width of the spaces that end a group of text items.
///
/// They hang past the end of a line instead of wrapping the group, as Word and
/// PowerPoint let them.
fn hanging_space_width(items: &[InlineItem], fm: &FontManager) -> Result<f64> {
    let mut width = 0.0;
    for item in items.iter().rev() {
        match item {
            InlineItem::MultilingualText(segment) => {
                let trimmed = segment.text().trim_end_matches(' ');
                width += segment.width() - fm.context_prefix_width(segment, trimmed.len())?;
                if !is_space_run(segment.text()) {
                    break;
                }
            }
            InlineItem::Text(segment) | InlineItem::HyphenatedText { segment, .. } => {
                width += terminal_u0020_width(segment, fm)?;
                if !is_space_run(&segment.text) {
                    break;
                }
            }
            _ => break,
        }
    }
    Ok(width)
}

/// Width of the spaces that end a plain text segment.
fn terminal_u0020_width(segment: &TextSegment, fm: &FontManager) -> Result<f64> {
    Ok(trailing_spaces(segment, fm)?.map_or(0.0, |spaces| {
        segment.advances[segment.advances.len() - spaces..]
            .iter()
            .sum()
    }))
}

/// How many U+0020 spaces end a plain text segment, which are then as many
/// glyphs at its end.
///
/// Plain text is shaped left to right, so its last glyphs are its last
/// characters, whatever ligatures come before them. `None` when it ends with
/// no space, holds a right-to-left character that would reverse its glyphs, or
/// does not end with that many of the font's space glyph.
fn trailing_spaces(segment: &TextSegment, fm: &FontManager) -> Result<Option<usize>> {
    if segment.field_kind.is_some() || segment.note.is_some() {
        return Ok(None);
    }
    let spaces = segment.text.len() - segment.text.trim_end_matches(' ').len();
    let glyphs = segment.glyph_ids.len();
    if spaces == 0
        || glyphs < spaces
        || segment.advances.len() != glyphs
        || segment.text.chars().any(|character| {
            matches!(
                unicode_bidi::bidi_class(character),
                unicode_bidi::BidiClass::R | unicode_bidi::BidiClass::AL
            )
        })
    {
        return Ok(None);
    }
    let space = fm.shape_text(segment.font_id, " ", segment.font_size)?;
    let [space_glyph] = space.glyph_ids[..] else {
        return Ok(None);
    };
    Ok(segment.glyph_ids[glyphs - spaces..]
        .iter()
        .all(|glyph| *glyph == space_glyph)
        .then_some(spaces))
}

fn inline_item_width(item: &InlineItem) -> f64 {
    match item {
        InlineItem::Text(seg) | InlineItem::HyphenatedText { segment: seg, .. } => seg.width,
        InlineItem::MultilingualText(seg) => seg.width(),
        InlineItem::Tab
        | InlineItem::ListTab { .. }
        | InlineItem::StyledTab(_)
        | InlineItem::PositionalTab { .. } => 36.0, // Default tab width, will be resolved
        InlineItem::Image { width, .. } => *width,
        InlineItem::Group { width, .. } => *width,
        InlineItem::Figure { item, .. } => inline_item_width(item),
        InlineItem::Marker(seg) => seg.width,
        InlineItem::LineBreak
        | InlineItem::LineBreakClear(_)
        | InlineItem::PageBreak
        | InlineItem::ColumnBreak => 0.0,
    }
}

fn item_metrics(item: &InlineItem) -> (f64, f64, f64, f64, f64) {
    // Returns (width, ascent, descent, natural height, text font size)
    match item {
        InlineItem::Text(seg) | InlineItem::HyphenatedText { segment: seg, .. } => (
            seg.width,
            seg.ascent,
            seg.descent,
            seg.ascent + seg.descent + seg.line_gap,
            seg.font_size,
        ),
        InlineItem::MultilingualText(seg) => (
            seg.width(),
            seg.base().ascent,
            seg.base().descent,
            seg.base().ascent + seg.base().descent + seg.base().line_gap,
            seg.base().font_size,
        ),
        InlineItem::Marker(seg) => (
            seg.width,
            seg.ascent,
            seg.descent,
            seg.ascent + seg.descent + seg.line_gap,
            0.0,
        ),
        InlineItem::Tab
        | InlineItem::ListTab { .. }
        | InlineItem::StyledTab(_)
        | InlineItem::PositionalTab { .. } => (36.0, 0.0, 0.0, 0.0, 0.0),
        InlineItem::Image { width, height, .. } => (*width, *height, 0.0, *height, 0.0),
        InlineItem::Group {
            width,
            height,
            baseline,
            ..
        } => {
            let baseline = normalized_group_baseline(*height, *baseline).unwrap_or(*height);
            (*width, baseline, *height - baseline, *height, 0.0)
        }
        InlineItem::Figure { item, .. } => item_metrics(item),
        InlineItem::LineBreak
        | InlineItem::LineBreakClear(_)
        | InlineItem::PageBreak
        | InlineItem::ColumnBreak => (0.0, 0.0, 0.0, 0.0, 0.0),
    }
}

fn normalized_group_baseline(height: f64, baseline: Option<f64>) -> Option<f64> {
    if !height.is_finite() {
        return None;
    }
    let upper = height.max(0.0);
    baseline
        .filter(|value| value.is_finite())
        .map(|value| value.clamp(0.0, upper))
}

fn inline_to_line_item(item: &InlineItem) -> LineItem {
    match item {
        InlineItem::Text(seg) | InlineItem::HyphenatedText { segment: seg, .. } => {
            LineItem::Text(seg.clone())
        }
        InlineItem::MultilingualText(seg) => LineItem::MultilingualText(seg.clone()),
        InlineItem::Marker(seg) => LineItem::Marker(seg.clone()),
        // `LineState::push_tab` places tabs, so this is only a placeholder.
        InlineItem::Tab | InlineItem::PositionalTab { .. } => LineItem::Tab {
            width: 0.0,
            leader: None,
            align: TabAlign::Left,
            gap: 0.0,
            decoration: None,
        },
        InlineItem::ListTab { decoration, .. } => LineItem::Tab {
            width: 0.0,
            leader: None,
            align: TabAlign::Left,
            gap: 0.0,
            decoration: *decoration,
        },
        InlineItem::StyledTab(dec) => LineItem::Tab {
            width: 0.0,
            leader: None,
            align: TabAlign::Left,
            gap: 0.0,
            decoration: Some(*dec),
        },
        InlineItem::Image {
            width,
            height,
            media_id,
        } => LineItem::Image {
            width: *width,
            height: *height,
            media_id: *media_id,
        },
        InlineItem::Group {
            width,
            height,
            baseline,
            group,
        } => LineItem::Group {
            width: *width,
            height: *height,
            baseline: normalized_group_baseline(*height, *baseline),
            group: group.clone(),
        },
        InlineItem::Figure {
            item,
            alternate_text,
            structure_id,
        } => LineItem::Figure {
            item: Box::new(inline_to_line_item(item)),
            alternate_text: alternate_text.clone(),
            structure_id: *structure_id,
        },
        InlineItem::LineBreak
        | InlineItem::LineBreakClear(_)
        | InlineItem::PageBreak
        | InlineItem::ColumnBreak => LineItem::Tab {
            width: 0.0,
            leader: None,
            align: TabAlign::Left,
            gap: 0.0,
            decoration: None,
        },
    }
}

/// Shape a leader character repeated to fill the given width.
fn shape_leader(
    fm: &FontManager,
    font_ctx: Option<(FontId, f64)>,
    leader_char: char,
    tab_width: f64,
) -> Option<TextSegment> {
    let (font_id, font_size) = font_ctx?;
    if tab_width < 1.0 {
        return None;
    }

    // Shape a single leader character to get its advance width
    let single = String::from(leader_char);
    let shaped = fm.shape_text(font_id, &single, font_size).ok()?;
    if shaped.glyph_ids.is_empty() {
        return None;
    }
    let char_advance = shaped.advances[0];
    if char_advance < 0.5 {
        return None;
    }

    // Add a small gap between leader chars (about 50% of char width for dots, less for others)
    let spacing = match leader_char {
        '.' | '\u{00B7}' => char_advance * 0.5,
        _ => char_advance * 0.15,
    };
    let step = char_advance + spacing;
    let count = ((tab_width - spacing) / step).floor() as usize;
    if count == 0 {
        return None;
    }

    // Build the repeated leader text and glyph arrays
    let leader_text: String = std::iter::repeat_n(leader_char, count).collect();
    let mut glyph_ids = Vec::with_capacity(count);
    let mut advances = Vec::with_capacity(count);
    for i in 0..count {
        glyph_ids.push(shaped.glyph_ids[0]);
        if i + 1 < count {
            advances.push(char_advance + spacing);
        } else {
            advances.push(char_advance);
        }
    }

    let metrics = fm.metrics(font_id, font_size).ok()?;

    Some(TextSegment {
        text: leader_text,
        direction: TextDirection::Auto,
        source: None,
        font_id,
        font_size,
        glyph_ids,
        advances,
        width: tab_width, // fill the entire tab gap
        ascent: metrics.ascent,
        descent: metrics.descent,
        line_gap: metrics.line_gap,
        color: Color::BLACK,
        bold: false,
        italic: false,
        underline: None,
        underline_color: None,
        strike: false,
        dstrike: false,
        highlight: None,
        char_border: None,
        horizontal_scale: None,
        baseline_offset: 0.0,
        hyperlink_url: None,
        field_kind: None,
        field_source: None,
        note: None,
        note_reference_source: None,
    })
}

fn compute_first_line_width(params: &LineBreakParams) -> f64 {
    if params.ind_hanging > 0.0 {
        // Hanging indent: first line has MORE width (extends left)
        params.available_width - params.ind_left - params.ind_right + params.ind_hanging
    } else {
        params.available_width - params.ind_left - params.ind_right - params.ind_first_line
    }
}

fn compute_subsequent_line_width(params: &LineBreakParams) -> f64 {
    params.available_width - params.ind_left - params.ind_right
}

/// Width kept clear at the start of a given line.
fn line_prefix_width(params: &LineBreakParams, line_index: usize) -> f64 {
    params
        .line_prefix_widths
        .get(line_index)
        .copied()
        .unwrap_or(0.0)
}

/// Width kept clear at the end of a given line.
fn line_suffix_width(params: &LineBreakParams, line_index: usize) -> f64 {
    params
        .line_suffix_widths
        .get(line_index)
        .copied()
        .unwrap_or(0.0)
}

/// Usable width of a line, once anything floating beside it is taken out.
fn line_width_at(params: &LineBreakParams, line_index: usize, is_first_line: bool) -> f64 {
    let base = if is_first_line {
        compute_first_line_width(params)
    } else {
        compute_subsequent_line_width(params)
    };
    (base - line_prefix_width(params, line_index) - line_suffix_width(params, line_index)).max(0.0)
}

/// Where a line starts, once anything floating to its left is taken out.
fn line_indent_at(params: &LineBreakParams, line_index: usize, is_first_line: bool) -> f64 {
    let base = if is_first_line && !params.rtl_indents {
        first_line_indent(params)
    } else {
        subsequent_line_indent(params)
    };
    base + line_prefix_width(params, line_index)
}

/// Logical start offset from the right margin for `<w:bidi/>` (`rtl_indents`)
/// tab-stop resolution.
fn rtl_logical_indent_at(params: &LineBreakParams, line_index: usize, is_first_line: bool) -> f64 {
    let base = if is_first_line {
        if params.ind_hanging > 0.0 {
            params.ind_right - params.ind_hanging
        } else {
            params.ind_right + params.ind_first_line
        }
    } else {
        params.ind_right
    };
    base + line_suffix_width(params, line_index)
}

fn first_line_indent(params: &LineBreakParams) -> f64 {
    if params.ind_hanging > 0.0 {
        params.ind_left - params.ind_hanging
    } else {
        params.ind_left + params.ind_first_line
    }
}

fn subsequent_line_indent(params: &LineBreakParams) -> f64 {
    params.ind_left
}

/// Compute line height based on spacing rules.
fn effective_line_gap(ascent: f64, descent: f64, natural_height: f64) -> f64 {
    (natural_height - ascent - descent).max(0.0)
}

fn compute_line_height(
    ascent: f64,
    descent: f64,
    line_gap: f64,
    font_size: f64,
    params: &LineBreakParams,
) -> f64 {
    let natural = ascent + descent + line_gap;
    let natural = if natural < 1.0 { 12.0 } else { natural }; // minimum for empty lines
    let font_size = if font_size < 1.0 { 12.0 } else { font_size };

    match params.line_spacing {
        LineSpacing::Single => natural,
        LineSpacing::Multiple(factor) => font_size * factor,
        LineSpacing::Exact(points) => points,
        LineSpacing::AtLeast(points) => natural.max(points),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    thread_local! {
        pub(super) static FX300_SOURCE_SCALARS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    }

    #[test]
    fn fx300_scalar_cursor_preserves_chunk_and_arbitrary_range_sources() {
        let mut fm = deterministic_font_manager();
        let mut work_failures = Vec::new();
        for text in [
            "é e\u{301} אבג words more words",
            "  alpha  beta ",
            "",
            "single",
        ] {
            let mut base = shaped_text_segment(&mut fm, text, 0.5);
            base.source = Some(SourceSpan {
                node: crate::SourceNodeId::new(300).unwrap(),
                char_start: 17,
                char_end: 17 + text.chars().count() as u32,
            });
            let mut items = vec![InlineItem::Text(base.clone())];
            let rich = fm
                .shape_paragraph_with_kerning(
                    vec![(base.clone(), None)],
                    TextDirection::LeftToRight,
                    false,
                    &[false],
                    true,
                )
                .unwrap();
            items.extend(rich.into_iter().map(InlineItem::MultilingualText));
            for item in items {
                let segment = hyphenation_base(&item).unwrap();
                let spacing = match &item {
                    InlineItem::MultilingualText(span) => {
                        fm.context_character_spacing(span).unwrap()
                    }
                    _ => text_segment_spacing(segment, &fm).unwrap(),
                };
                let ranges = split_text_at_break_opportunities(segment, false);
                let expected = if segment.text.is_empty() {
                    vec![item.clone()]
                } else {
                    ranges
                        .iter()
                        .filter(|range| range.start != range.end)
                        .map(|range| {
                            split_hyphenation_item(
                                &item,
                                range.start,
                                range.end,
                                spacing,
                                &fm,
                                None,
                            )
                            .unwrap()
                        })
                        .collect::<Vec<_>>()
                };
                FX300_SOURCE_SCALARS.set(0);
                let mut groups = Vec::new();
                let mut pending = Vec::new();
                let mut origins = Vec::new();
                let mut pending_hyphen = Vec::new();
                append_legacy_breakable_item(
                    &item,
                    &fm,
                    false,
                    &mut groups,
                    &mut pending,
                    &mut origins,
                    &mut pending_hyphen,
                )
                .unwrap();
                flush_breakable_group(&mut groups, &mut pending, &mut origins, &mut pending_hyphen);
                assert!(pending.is_empty());
                let actual = groups
                    .into_iter()
                    .flat_map(|group| match group {
                        BreakableSegment::Items(items, _) => items,
                        other => panic!("unexpected non-hyphenating group {other:?}"),
                    })
                    .collect::<Vec<_>>();
                let visits = FX300_SOURCE_SCALARS.get();
                assert_eq!(
                    format!("{actual:?}"),
                    format!("{expected:?}"),
                    "complete item/glyph/context/source for {item:?}"
                );
                let bound = if ranges.len() == 1
                    && ranges[0].start == 0
                    && ranges[0].end == segment.text.len()
                {
                    0
                } else {
                    segment.text.chars().count()
                };
                eprintln!(
                    "FX300_SCALAR_ROW text={:?} multilingual={} actual_prefix_visits={visits} monotone_bound={bound}",
                    segment.text,
                    matches!(item, InlineItem::MultilingualText(_))
                );
                if visits > bound {
                    work_failures.push((segment.text.clone(), visits, bound));
                }
                // Arbitrary decreasing ranges retain independently derived offsets.
                let boundaries = segment
                    .text
                    .char_indices()
                    .map(|(byte, _)| byte)
                    .chain(std::iter::once(segment.text.len()))
                    .collect::<Vec<_>>();
                for pair in boundaries.windows(2).rev().take(3) {
                    let sliced =
                        split_hyphenation_item(&item, pair[0], pair[1], spacing, &fm, None)
                            .unwrap();
                    let source = hyphenation_base(&sliced).unwrap().source.unwrap();
                    let original = segment.source.unwrap();
                    assert_eq!(
                        (source.char_start, source.char_end),
                        (
                            original.char_start + segment.text[..pair[0]].chars().count() as u32,
                            original.char_start + segment.text[..pair[1]].chars().count() as u32
                        )
                    );
                    assert_eq!(
                        hyphenation_base(&sliced).unwrap().text,
                        segment.text[pair[0]..pair[1]]
                    );
                }
                FX300_SOURCE_SCALARS.set(0);
                let full = split_hyphenation_item(&item, 0, segment.text.len(), spacing, &fm, None)
                    .unwrap();
                assert_eq!(format!("{full:?}"), format!("{item:?}"));
                assert_eq!(
                    FX300_SOURCE_SCALARS.get(),
                    0,
                    "full clone has no prefix walk"
                );
            }
            base.source = None;
            let mut no_source = vec![InlineItem::Text(base.clone())];
            no_source.extend(
                fm.shape_paragraph_with_kerning(
                    vec![(base, None)],
                    TextDirection::LeftToRight,
                    false,
                    &[false],
                    true,
                )
                .unwrap()
                .into_iter()
                .map(InlineItem::MultilingualText),
            );
            for item in no_source {
                FX300_SOURCE_SCALARS.set(0);
                let mut groups = Vec::new();
                append_legacy_breakable_item(
                    &item,
                    &fm,
                    false,
                    &mut groups,
                    &mut Vec::new(),
                    &mut Vec::new(),
                    &mut Vec::new(),
                )
                .unwrap();
                assert_eq!(
                    FX300_SOURCE_SCALARS.get(),
                    0,
                    "no-source plain/rich route has no prefix walk"
                );
            }
        }
        let mut hyphenated = shaped_text_segment(&mut fm, "representation", 0.0);
        hyphenated.source = Some(SourceSpan {
            node: crate::SourceNodeId::new(301).unwrap(),
            char_start: 9,
            char_end: 23,
        });
        let width = fm
            .shape_text(hyphenated.font_id, "repres-", hyphenated.font_size)
            .unwrap()
            .width;
        let selected = fitting_hyphenation(
            &InlineItem::Text(hyphenated),
            &[3, 6, 9],
            0.0,
            width,
            &fm,
            None,
            (false, false),
        )
        .unwrap()
        .unwrap();
        assert_eq!(
            hyphenation_base(&selected.prefix)
                .unwrap()
                .source
                .unwrap()
                .char_start,
            9
        );
        assert_eq!(
            hyphenation_base(&selected.remainder)
                .unwrap()
                .source
                .unwrap()
                .char_end,
            23
        );
        let boundary = 9 + u32::try_from(
            hyphenation_base(&selected.prefix)
                .unwrap()
                .text
                .chars()
                .count(),
        )
        .unwrap();
        assert_eq!(
            hyphenation_base(&selected.prefix)
                .unwrap()
                .source
                .unwrap()
                .char_end,
            boundary
        );
        assert_eq!(
            hyphenation_base(&selected.remainder)
                .unwrap()
                .source
                .unwrap()
                .char_start,
            boundary
        );
        assert!(hyphenation_base(&selected.hyphen).unwrap().source.is_none());
        assert!(
            work_failures.is_empty(),
            "actual monotone prefix work after all semantic checks: {work_failures:?}"
        );
    }

    fn make_text_segment(text: &str, width: f64) -> TextSegment {
        TextSegment {
            text: text.to_string(),
            direction: TextDirection::Auto,
            source: None,
            font_id: FontId(0),
            font_size: 12.0,
            glyph_ids: vec![],
            advances: vec![],
            width,
            ascent: 10.0,
            descent: 3.0,
            line_gap: 0.0,
            color: Color::BLACK,
            bold: false,
            italic: false,
            underline: None,
            underline_color: None,
            strike: false,
            dstrike: false,
            highlight: None,
            char_border: None,
            horizontal_scale: None,
            baseline_offset: 0.0,
            hyperlink_url: None,
            field_kind: None,
            field_source: None,
            note: None,
            note_reference_source: None,
        }
    }

    fn deterministic_font_manager() -> FontManager {
        FontManager::new_deterministic().expect("bundled fonts should load")
    }

    fn shaped_text_segment(fm: &mut FontManager, text: &str, spacing: f64) -> TextSegment {
        let font_id = fm
            .resolve_font(Some("Carlito"), false, false)
            .expect("bundled Carlito should resolve");
        let metrics = fm.metrics(font_id, 30.0).expect("Carlito metrics");
        let mut shaped = fm.shape_text(font_id, text, 30.0).expect("shape text");
        for advance in &mut shaped.advances {
            *advance += spacing;
        }
        shaped.width += spacing * shaped.advances.len() as f64;
        TextSegment {
            text: text.to_owned(),
            direction: TextDirection::Auto,
            source: None,
            font_id,
            font_size: 30.0,
            glyph_ids: shaped.glyph_ids,
            advances: shaped.advances,
            width: shaped.width,
            ascent: metrics.ascent,
            descent: metrics.descent,
            line_gap: metrics.line_gap,
            color: Color::BLACK,
            bold: false,
            italic: false,
            underline: None,
            underline_color: None,
            strike: false,
            dstrike: false,
            highlight: None,
            char_border: None,
            horizontal_scale: None,
            baseline_offset: 0.0,
            hyperlink_url: None,
            field_kind: None,
            field_source: None,
            note: None,
            note_reference_source: None,
        }
    }

    #[test]
    fn automatic_hyphenation_selects_the_farthest_fitting_break_and_has_no_source() {
        let mut fm = deterministic_font_manager();
        let node = crate::SourceNodeId::new(9).unwrap();
        let mut segment = shaped_text_segment(&mut fm, "representation", 0.0);
        segment.source = Some(SourceSpan {
            node,
            char_start: 20,
            char_end: 34,
        });
        let width = fm
            .shape_text(segment.font_id, "represen-", segment.font_size)
            .unwrap()
            .width
            + 0.01;
        let lines = break_into_lines(
            &[InlineItem::HyphenatedText {
                segment,
                language: "en-US".to_owned(),
            }],
            &LineBreakParams {
                available_width: width,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        let first = lines[0]
            .items
            .iter()
            .filter_map(|item| match item {
                LineItem::Text(text) => Some(text),
                _ => None,
            })
            .collect::<Vec<_>>();

        assert_eq!(
            first
                .iter()
                .map(|text| text.text.as_str())
                .collect::<String>(),
            "represen-"
        );
        assert_eq!(first.last().unwrap().source, None);
        assert_eq!(first[0].source.unwrap().char_start, 20);
        assert_eq!(first[0].source.unwrap().char_end, 28);
        // Explicit Word context survives a real hyphenation split and its generated mark.
        let mut source = shaped_text_segment(&mut fm, "representation", 0.0);
        source.source = Some(SourceSpan {
            node,
            char_start: 20,
            char_end: 34,
        });
        let spans = fm
            .shape_paragraph_with_kerning(
                vec![(source, None)],
                TextDirection::LeftToRight,
                false,
                &[false],
                true,
            )
            .unwrap();
        let span = spans
            .into_iter()
            .next()
            .unwrap()
            .with_hyphenation_language(Some("en-US".into()));
        let width = fm
            .shape_text_with_kerning(span.font_id(), "represen-", span.base().font_size, false)
            .unwrap()
            .width
            + 0.01;
        let raw = [InlineItem::MultilingualText(span)];
        let lines = break_into_lines(
            &raw,
            &LineBreakParams {
                available_width: width,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        for _ in 0..2 {
            let repeated = break_into_lines(
                &raw,
                &LineBreakParams {
                    available_width: width,
                    ..Default::default()
                },
                &fm,
            )
            .unwrap();
            assert_eq!(format!("{repeated:?}"), format!("{lines:?}"));
        }
        let spans = lines[0]
            .items
            .iter()
            .map(|item| match item {
                LineItem::MultilingualText(span) => span,
                _ => panic!("Word hyphenation lost its private carrier"),
            })
            .collect::<Vec<_>>();
        assert_eq!(
            spans.iter().map(|span| span.text()).collect::<String>(),
            "represen-"
        );
        assert!(
            spans
                .iter()
                .all(|span| span.uses_legacy_shaping() && span.kerning_override() == Some(false))
        );
        assert_eq!(spans.last().unwrap().base().source, None);
        assert_eq!(spans[0].base().source.unwrap().char_end, 28);
        let source = shaped_text_segment(&mut fm, "word ", 0.0);
        let spans = fm
            .shape_paragraph_with_kerning(
                vec![(source, None)],
                TextDirection::LeftToRight,
                false,
                &[false],
                true,
            )
            .unwrap();
        let lines = break_into_lines(
            &spans
                .into_iter()
                .map(InlineItem::MultilingualText)
                .collect::<Vec<_>>(),
            &LineBreakParams {
                available_width: 500.0,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(lines[0].hanging_space_counts(), (0, 1));
    }

    #[test]
    fn liang_candidates_map_supported_regional_languages_only() {
        assert_eq!(
            hyphenation_opportunities("en-US", "representation"),
            vec![3, 5, 8, 10]
        );
        assert_eq!(
            hyphenation_opportunities("fr-CA", "représentation"),
            vec![2, 6, 9, 11]
        );
        assert!(!hyphenation_opportunities("de-AT", "Silbentrennung").is_empty());
        assert!(!hyphenation_opportunities("es-MX", "representación").is_empty());
        assert!(hyphenation_opportunities("it-IT", "rappresentazione").is_empty());
    }

    #[test]
    fn unwrapped_hyphenated_text_never_emits_a_conditional_hyphen() {
        let mut fm = deterministic_font_manager();
        let segment = shaped_text_segment(&mut fm, "representation", 0.0);
        let lines = break_into_lines(
            &[InlineItem::HyphenatedText {
                segment,
                language: "en-US".to_owned(),
            }],
            &LineBreakParams {
                available_width: 20.0,
                wrap: false,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(lines.len(), 1);
        let text = lines[0]
            .items
            .iter()
            .filter_map(|item| match item {
                LineItem::Text(text) => Some(text.text.as_str()),
                _ => None,
            })
            .collect::<String>();

        assert_eq!(text, "representation");
    }

    #[test]
    fn mixed_direction_line_uses_uax9_visual_order_without_changing_logical_text() {
        let mut fm = deterministic_font_manager();
        let mut segment = shaped_text_segment(&mut fm, "abc אבג 123", 0.0);
        segment.source = Some(SourceSpan {
            node: crate::SourceNodeId::new(7).unwrap(),
            char_start: 50,
            char_end: 61,
        });
        let rich = fm
            .shape_multilingual_text(segment, Some("he-IL"), TextDirection::Auto, false)
            .unwrap();
        let logical_text = rich.iter().map(|span| span.text()).collect::<String>();
        let sources = rich
            .iter()
            .map(|span| span.base().source.expect("logical span keeps source"))
            .collect::<Vec<_>>();
        assert_eq!(sources.first().unwrap().char_start, 50);
        assert_eq!(sources.last().unwrap().char_end, 61);
        assert!(
            sources
                .windows(2)
                .all(|pair| pair[0].char_end == pair[1].char_start)
        );
        let items = rich
            .into_iter()
            .map(InlineItem::MultilingualText)
            .collect::<Vec<_>>();
        let lines = break_multilingual_into_lines(
            &items,
            &LineBreakParams {
                available_width: 1_000.0,
                ..Default::default()
            },
            &fm,
            TextDirection::Auto,
        )
        .unwrap();
        let visual_text = lines[0]
            .items
            .iter()
            .filter_map(|item| match item {
                LineItem::MultilingualText(span) => Some(span.text()),
                _ => None,
            })
            .collect::<String>();
        assert_eq!(logical_text, "abc אבג 123");
        assert_eq!(visual_text, "abc 123 אבג");
        assert_eq!(
            lines[0]
                .items
                .iter()
                .filter_map(|item| match item {
                    LineItem::MultilingualText(span) => {
                        Some((span.text(), span.logical_index(), span.bidi_level()))
                    }
                    _ => None,
                })
                .collect::<Vec<_>>(),
            vec![
                ("abc", 0, 0),
                (" ", 1, 0),
                ("123", 4, 2),
                (" ", 3, 1),
                ("אבג", 2, 1)
            ]
        );
    }

    #[test]
    fn explicit_run_directions_reorder_with_the_rtl_paragraph_once() {
        let mut fm = deterministic_font_manager();
        let mut arabic = shaped_text_segment(&mut fm, "العربية ", 0.0);
        arabic.direction = TextDirection::RightToLeft;
        let mut latin = shaped_text_segment(&mut fm, "ABC 123", 0.0);
        latin.direction = TextDirection::LeftToRight;
        let rich = fm
            .shape_multilingual_paragraph(
                vec![
                    (arabic, Some("ar-SA".to_owned())),
                    (latin, Some("en-US".to_owned())),
                ],
                TextDirection::RightToLeft,
                false,
            )
            .unwrap();
        let lines = break_multilingual_into_lines(
            &rich
                .into_iter()
                .map(InlineItem::MultilingualText)
                .collect::<Vec<_>>(),
            &LineBreakParams {
                available_width: 1_000.0,
                ..Default::default()
            },
            &fm,
            TextDirection::RightToLeft,
        )
        .unwrap();

        let visual = lines[0]
            .items
            .iter()
            .filter_map(|item| match item {
                LineItem::MultilingualText(span) => {
                    Some((span.text(), span.bidi_level(), span.base().direction))
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(
            visual.iter().map(|span| span.0).collect::<String>(),
            "ABC 123 العربية",
            "{visual:?}"
        );
        // Legacy mode keeps the explicit-direction level barriers and source owners.
        for enabled in [false, true] {
            let mut inputs = Vec::new();
            let mut expected = Vec::new();
            for (index, (text, direction)) in [
                ("العربية ", TextDirection::RightToLeft),
                ("ABC 123", TextDirection::LeftToRight),
            ]
            .into_iter()
            .enumerate()
            {
                let mut base = shaped_text_segment(&mut fm, text, 0.0);
                base.direction = direction;
                let node = crate::SourceNodeId::new(index as u32 + 77).unwrap();
                base.source = Some(SourceSpan {
                    node,
                    char_start: 0,
                    char_end: text.chars().count() as u32,
                });
                let levels =
                    explicit_direction_levels(text, direction, unicode_bidi::Level::rtl()).unwrap();
                expected.push((node, text, levels));
                inputs.push((base, None));
            }
            let spans = fm
                .shape_paragraph_with_kerning(
                    inputs,
                    TextDirection::RightToLeft,
                    true,
                    &[enabled, enabled],
                    true,
                )
                .unwrap();
            assert_eq!(
                spans.iter().map(|span| span.text()).collect::<String>(),
                "العربية ABC 123"
            );
            for span in spans {
                let source = span.base().source.unwrap();
                let (_, text, levels) = expected
                    .iter()
                    .find(|(node, _, _)| *node == source.node)
                    .unwrap();
                let start = text
                    .char_indices()
                    .nth(source.char_start as usize)
                    .map_or(text.len(), |(byte, _)| byte);
                let end = text
                    .char_indices()
                    .nth(source.char_end as usize)
                    .map_or(text.len(), |(byte, _)| byte);
                assert_eq!(span.text(), &text[start..end]);
                assert!(
                    levels[start..end]
                        .iter()
                        .all(|level| level.number() == span.bidi_level())
                );
                assert_eq!(span.kerning_override(), Some(enabled));
                assert!(!span.break_after());
            }
        }
    }

    #[test]
    fn explicit_rtl_run_retains_numeric_levels_and_line_local_whitespace_reset() {
        let mut fm = deterministic_font_manager();
        let node = crate::SourceNodeId::new(13).unwrap();
        let mut segment = shaped_text_segment(&mut fm, "אבג 123   ", 0.0);
        segment.direction = TextDirection::RightToLeft;
        segment.source = Some(SourceSpan {
            node,
            char_start: 40,
            char_end: 50,
        });
        let rich = fm
            .shape_multilingual_paragraph(
                vec![(segment, Some("he-IL".to_owned()))],
                TextDirection::LeftToRight,
                false,
            )
            .unwrap();
        assert!(
            rich.iter()
                .any(|span| span.text() == "123" && span.bidi_level() == 2),
            "numeric span must retain its higher even level: {:?}",
            rich.iter()
                .map(|span| (span.text(), span.bidi_level()))
                .collect::<Vec<_>>()
        );

        let lines = break_multilingual_into_lines(
            &rich
                .into_iter()
                .map(InlineItem::MultilingualText)
                .collect::<Vec<_>>(),
            &LineBreakParams {
                available_width: 1_000.0,
                ..Default::default()
            },
            &fm,
            TextDirection::LeftToRight,
        )
        .unwrap();
        let spans = lines[0]
            .items
            .iter()
            .filter_map(|item| match item {
                LineItem::MultilingualText(span) => Some(span),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert!(spans.iter().any(|span| {
            span.text().chars().all(char::is_whitespace) && span.bidi_level() == 0
        }));
        assert!(
            spans
                .iter()
                .all(|span| span.base().source.unwrap().node == node)
        );
    }

    #[test]
    fn inline_object_participates_in_rtl_visual_order_without_changing_text_source() {
        let mut fm = deterministic_font_manager();
        let node = crate::SourceNodeId::new(14).unwrap();
        let mut segment = shaped_text_segment(&mut fm, "אבג", 0.0);
        segment.source = Some(SourceSpan {
            node,
            char_start: 8,
            char_end: 11,
        });
        let mut rich = fm
            .shape_multilingual_text(segment, Some("he-IL"), TextDirection::RightToLeft, false)
            .unwrap();
        assert_eq!(rich.len(), 1);
        let items = vec![
            InlineItem::MultilingualText(rich.remove(0)),
            InlineItem::Image {
                width: 12.0,
                height: 12.0,
                media_id: MediaId(77),
            },
        ];

        let lines = break_multilingual_into_lines(
            &items,
            &LineBreakParams {
                available_width: 1_000.0,
                ..Default::default()
            },
            &fm,
            TextDirection::RightToLeft,
        )
        .unwrap();

        assert!(matches!(
            lines[0].items[0],
            LineItem::Image {
                media_id: MediaId(77),
                ..
            }
        ));
        let LineItem::MultilingualText(text) = &lines[0].items[1] else {
            panic!("RTL text must paint after the inline object")
        };
        assert_eq!(text.text(), "אבג");
        assert_eq!(
            text.base().source.unwrap(),
            SourceSpan {
                node,
                char_start: 8,
                char_end: 11,
            }
        );
    }

    #[test]
    fn explicit_rtl_hyphenatable_latin_spans_keep_their_natural_even_levels() {
        let mut fm = deterministic_font_manager();
        let mut letters = shaped_text_segment(&mut fm, "ABC ", 0.0);
        letters.direction = TextDirection::RightToLeft;
        let mut digits = shaped_text_segment(&mut fm, "123", 0.0);
        digits.direction = TextDirection::RightToLeft;
        let lines = break_multilingual_into_lines(
            &[
                InlineItem::HyphenatedText {
                    segment: letters,
                    language: "en-US".to_owned(),
                },
                InlineItem::HyphenatedText {
                    segment: digits,
                    language: "en-US".to_owned(),
                },
            ],
            &LineBreakParams {
                available_width: 1_000.0,
                ..Default::default()
            },
            &fm,
            TextDirection::LeftToRight,
        )
        .unwrap();
        let visual = lines[0]
            .items
            .iter()
            .filter_map(|item| match item {
                LineItem::Text(segment) => Some(segment.text.as_str()),
                _ => None,
            })
            .collect::<String>();
        assert_eq!(visual, "ABC 123");
    }

    #[test]
    fn one_styled_run_applies_line_local_l1_before_l2_without_losing_source() {
        let mut fm = deterministic_font_manager();
        let node = crate::SourceNodeId::new(9).unwrap();
        let mut segment = shaped_text_segment(&mut fm, "אבג   אבג", 0.0);
        segment.source = Some(SourceSpan {
            node,
            char_start: 20,
            char_end: 29,
        });
        let rich = fm
            .shape_multilingual_paragraph(vec![(segment, None)], TextDirection::LeftToRight, false)
            .unwrap();
        assert_eq!(
            rich.iter().map(|span| span.text()).collect::<Vec<_>>(),
            ["אבג", "   ", "אבג"]
        );
        let first_line_width = rich[0].width() + rich[1].width() + 0.01;
        let items = rich
            .into_iter()
            .map(InlineItem::MultilingualText)
            .collect::<Vec<_>>();

        let lines = break_multilingual_into_lines(
            &items,
            &LineBreakParams {
                available_width: first_line_width,
                ..Default::default()
            },
            &fm,
            TextDirection::LeftToRight,
        )
        .unwrap();
        let spans = lines
            .iter()
            .flat_map(|line| &line.items)
            .filter_map(|item| match item {
                LineItem::MultilingualText(span) => Some((
                    span.text(),
                    span.logical_index(),
                    span.bidi_level(),
                    span.direction(),
                    span.base().source.unwrap(),
                )),
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(
            spans
                .iter()
                .map(|(text, index, level, direction, source)| (
                    *text,
                    *index,
                    *level,
                    *direction,
                    source.char_start..source.char_end,
                ))
                .collect::<Vec<_>>(),
            [
                ("אבג", 0, 1, TextDirection::RightToLeft, 20..23),
                ("   ", 1, 0, TextDirection::LeftToRight, 23..26),
                ("אבג", 2, 1, TextDirection::RightToLeft, 26..29),
            ]
        );
        assert!(spans.iter().all(|(_, _, _, _, source)| source.node == node));
        let first_line = lines[0]
            .items
            .iter()
            .filter_map(|item| match item {
                LineItem::MultilingualText(span) => Some(span.text()),
                _ => None,
            })
            .collect::<String>();

        assert_eq!(first_line, "אבג   ");
    }

    #[test]
    fn cjk_prohibited_punctuation_never_starts_or_ends_a_line() {
        let mut fm = deterministic_font_manager();
        let mut segment = shaped_text_segment(&mut fm, "〈中〉、你好世界", 0.0);
        segment.source = Some(SourceSpan {
            node: crate::SourceNodeId::new(8).unwrap(),
            char_start: 5,
            char_end: 13,
        });
        let rich = fm
            .shape_multilingual_text(segment, Some("zh-CN"), TextDirection::LeftToRight, false)
            .unwrap();
        let items = rich
            .into_iter()
            .map(InlineItem::MultilingualText)
            .collect::<Vec<_>>();
        let lines = break_multilingual_into_lines(
            &items,
            &LineBreakParams {
                available_width: 35.0,
                ..Default::default()
            },
            &fm,
            TextDirection::LeftToRight,
        )
        .unwrap();
        let line_text = lines
            .iter()
            .map(|line| {
                line.items
                    .iter()
                    .filter_map(|item| match item {
                        LineItem::MultilingualText(span) => Some(span.text()),
                        _ => None,
                    })
                    .collect::<String>()
            })
            .collect::<Vec<_>>();
        assert_eq!(line_text, ["〈中〉、", "你", "好", "世", "界"]);
        assert!(
            line_text
                .iter()
                .all(|text| { !text.starts_with(['〉', '、']) && !text.ends_with('〈') })
        );
    }

    #[test]
    fn rich_lines_never_start_with_a_comma_a_space_or_a_hyphen() {
        let mut fm = deterministic_font_manager();
        let text = "Repainted in 3 weeks while still in service, or re-coated next spring";
        let segment = shaped_text_segment(&mut fm, text, 0.0);
        let items = fm
            .shape_multilingual_paragraph(vec![(segment, None)], TextDirection::LeftToRight, false)
            .unwrap()
            .into_iter()
            .map(InlineItem::MultilingualText)
            .collect::<Vec<_>>();
        let rich_text = |line: &LayoutLine| {
            line.items
                .iter()
                .filter_map(|item| match item {
                    LineItem::MultilingualText(span) => Some(span.text()),
                    _ => None,
                })
                .collect::<String>()
        };

        for width in (300..=1000).step_by(5) {
            let lines = break_multilingual_into_lines(
                &items,
                &LineBreakParams {
                    available_width: f64::from(width),
                    ..Default::default()
                },
                &fm,
                TextDirection::LeftToRight,
            )
            .unwrap();
            let texts = lines.iter().map(rich_text).collect::<Vec<_>>();
            assert_eq!(texts.concat(), text);
            for line_text in &texts[1..] {
                assert!(
                    !line_text.starts_with([',', ' ', '-']),
                    "{width}: {texts:?}"
                );
            }
            for line in &lines {
                let hanging = line
                    .items
                    .iter()
                    .rev()
                    .map_while(|item| match item {
                        LineItem::MultilingualText(span) if span.text().trim().is_empty() => {
                            Some(span.width())
                        }
                        _ => None,
                    })
                    .sum::<f64>();
                assert!(
                    line.width - hanging <= line.available_width + 0.01,
                    "{width}: {texts:?}"
                );
            }
        }
    }

    #[test]
    fn a_rich_line_lets_the_space_after_its_last_word_hang() {
        let mut fm = deterministic_font_manager();
        let first = "Repainted in 3 weeks while still in service,";
        let segment = shaped_text_segment(&mut fm, &format!("{first} or re-coated"), 0.0);
        let ink = shaped_text_segment(&mut fm, first, 0.0).width;
        let items = fm
            .shape_multilingual_paragraph(vec![(segment, None)], TextDirection::LeftToRight, false)
            .unwrap()
            .into_iter()
            .map(InlineItem::MultilingualText)
            .collect::<Vec<_>>();

        // The comma fits and the space after it does not.
        let lines = break_multilingual_into_lines(
            &items,
            &LineBreakParams {
                available_width: ink + 1.0,
                ..Default::default()
            },
            &fm,
            TextDirection::LeftToRight,
        )
        .unwrap();

        let LineItem::MultilingualText(last) = lines[0].items.last().unwrap() else {
            panic!("the first line ends with rich text");
        };
        assert_eq!(last.text(), " ");
        assert!((lines[0].width - last.width() - ink).abs() < 0.001);
        assert!(lines[0].width > lines[0].available_width);
        let LineItem::MultilingualText(next) = &lines[1].items[0] else {
            panic!("the second line starts with rich text");
        };
        assert_eq!(next.text(), "or");
    }

    #[test]
    fn a_plain_line_lets_the_spaces_after_its_last_word_hang() {
        let mut fm = deterministic_font_manager();
        let plain_text = |line: &LayoutLine| {
            line.items
                .iter()
                .map(|item| match item {
                    LineItem::Text(segment) => segment.text.as_str(),
                    _ => panic!("plain lines hold plain text"),
                })
                .collect::<String>()
        };
        // The comma fits and the spaces after it do not. U+0020 hangs, and a
        // no-break space stays part of its word. Carlito ligates the "ffi" of
        // "office", so the word has fewer glyphs than characters.
        let service = "Repainted in 3 weeks while still in service,";
        let office = "Repainted in 3 weeks while still in office,";
        let cases = [
            (service, " ", format!("{service} "), "or "),
            (service, "   ", format!("{service}   "), "or "),
            (
                service,
                "\u{a0} ",
                "Repainted in 3 weeks while still in ".to_owned(),
                "service,",
            ),
            (office, " ", format!("{office} "), "or "),
        ];
        for (first, spaces, first_line, next_start) in cases {
            let ink = shaped_text_segment(&mut fm, first, 0.0).width;
            let text = format!("{first}{spaces}or re-coated");
            let items = [InlineItem::Text(shaped_text_segment(&mut fm, &text, 0.0))];
            let lines = break_into_lines(
                &items,
                &LineBreakParams {
                    available_width: ink + 1.0,
                    ..Default::default()
                },
                &fm,
            )
            .unwrap();

            assert_eq!(plain_text(&lines[0]), first_line, "{text:?}");
            assert!(plain_text(&lines[1]).starts_with(next_start), "{text:?}");
            // The spaces are an item of their own, past the available width.
            assert_eq!(lines[0].hanging_space_counts(), (0, 1), "{text:?}");
            let LineItem::Text(last) = lines[0].items.last().unwrap() else {
                unreachable!("plain lines hold plain text");
            };
            assert_eq!(last.text, first_line[first_line.trim_end().len()..]);
            assert_eq!(last.glyph_ids.len(), last.text.chars().count());
            assert!(lines[0].width - last.width <= lines[0].available_width + 0.01);
        }
        let ligated = shaped_text_segment(&mut fm, office, 0.0);
        assert!(ligated.glyph_ids.len() < office.chars().count());
    }

    #[test]
    fn hanging_spaces_sit_at_the_visual_end_of_their_direction() {
        let mut fm = deterministic_font_manager();
        let cases = [
            ("שלום עולם זה טקסט ארוך", TextDirection::RightToLeft, (1, 0)),
            (
                "one two three four five",
                TextDirection::LeftToRight,
                (0, 1),
            ),
            // An ideographic space is not UAX 14 SP, so it does not hang.
            (
                "one\u{3000}two\u{3000}three",
                TextDirection::LeftToRight,
                (0, 0),
            ),
        ];
        for (text, direction, wrapped) in cases {
            let segment = shaped_text_segment(&mut fm, text, 0.0);
            let items = fm
                .shape_multilingual_paragraph(vec![(segment, None)], direction, false)
                .unwrap()
                .into_iter()
                .map(InlineItem::MultilingualText)
                .collect::<Vec<_>>();
            let lines = break_multilingual_into_lines(
                &items,
                &LineBreakParams {
                    available_width: 150.0,
                    ..Default::default()
                },
                &fm,
                direction,
            )
            .unwrap();
            assert!(lines.len() > 1, "{text}");
            for line in &lines[..lines.len() - 1] {
                assert_eq!(line.hanging_space_counts(), wrapped, "{text}");
            }
            assert_eq!(lines.last().unwrap().hanging_space_counts(), (0, 0));
        }

        // The exact same initial glyph payload in a legacy carrier follows
        // former Text level/slot/hanging behavior beside genuine rich text.
        for direction in [TextDirection::LeftToRight, TextDirection::RightToLeft] {
            let rich_base = shaped_text_segment(&mut fm, "אבג", 0.0);
            let rich = fm
                .shape_multilingual_paragraph(vec![(rich_base, None)], direction, false)
                .unwrap();
            let mut base = shaped_text_segment(&mut fm, "123  ", 0.0);
            base.field_kind = Some(crate::FieldKind::Page);
            let legacy = fm
                .shape_paragraph_with_kerning(vec![(base, None)], direction, false, &[false], true)
                .unwrap();
            let mut old = rich
                .iter()
                .cloned()
                .map(InlineItem::MultilingualText)
                .collect::<Vec<_>>();
            let mut current = old.clone();
            let mut ordinal = rich.len();
            for span in legacy {
                old.push(InlineItem::Text(span.base().clone()));
                current.push(InlineItem::MultilingualText(
                    span.with_logical_index_and_legacy_shaping(ordinal, true),
                ));
                ordinal += 1;
            }
            let latin_base = shaped_text_segment(&mut fm, "minimum  ", 0.0);
            let latin = fm
                .shape_paragraph_with_kerning(
                    vec![(latin_base, Some("en-US".into()))],
                    direction,
                    true,
                    &[false],
                    false,
                )
                .unwrap();
            if direction == TextDirection::LeftToRight {
                assert!(
                    latin
                        .iter()
                        .any(|span| span.text().ends_with(' ') && !span.text().trim().is_empty()),
                    "the rich-initial Latin control must retain whitespace within a span"
                );
            }
            for span in latin {
                old.push(InlineItem::HyphenatedText {
                    segment: span.base().clone(),
                    language: "en-US".into(),
                });
                current.push(InlineItem::MultilingualText(
                    span.with_hyphenation_language(Some("en-US".into()))
                        .with_logical_index_and_legacy_shaping(ordinal, true),
                ));
                ordinal += 1;
            }
            for width in [200.0, 70.0] {
                let params = LineBreakParams {
                    available_width: width,
                    ..Default::default()
                };
                let expected =
                    break_multilingual_into_lines(&old, &params, &fm, direction).unwrap();
                for _ in 0..2 {
                    let actual =
                        break_multilingual_into_lines(&current, &params, &fm, direction).unwrap();
                    assert_eq!(actual.len(), expected.len());
                    for (actual, expected) in actual.iter().zip(&expected) {
                        assert_eq!(
                            actual.hanging_space_counts(),
                            expected.hanging_space_counts()
                        );
                        let payload = |line: &LayoutLine| {
                            line.items
                                .iter()
                                .filter_map(|item| match item {
                                    LineItem::Text(base) | LineItem::Marker(base) => Some((
                                        base.text.clone(),
                                        base.glyph_ids.clone(),
                                        base.advances.clone(),
                                    )),
                                    LineItem::MultilingualText(span) => Some((
                                        span.text().to_owned(),
                                        span.glyph_ids().to_vec(),
                                        span.x_advances().to_vec(),
                                    )),
                                    _ => None,
                                })
                                .collect::<Vec<_>>()
                        };
                        assert_eq!(payload(actual), payload(expected));
                        assert_eq!(
                            (actual.width, actual.ascent, actual.descent, actual.height),
                            (
                                expected.width,
                                expected.ascent,
                                expected.descent,
                                expected.height
                            )
                        );
                    }
                }
            }
        }
    }

    #[test]
    fn legacy_stable_source_fixture_compiles_unchanged_public_shapes() {
        let segment = make_text_segment("legacy", 42.0);
        let _inline = InlineItem::Text(segment.clone());
        let _line = LineItem::Text(segment.clone());
        let _params = LineBreakParams {
            available_width: 468.0,
            ind_left: 0.0,
            ind_right: 0.0,
            ind_first_line: 0.0,
            ind_hanging: 0.0,
            tab_stops: Vec::new(),
            line_spacing: LineSpacing::Single,
            jc: None,
            wrap: true,
            line_prefix_widths: Vec::new(),
            line_suffix_widths: Vec::new(),
            default_tab_interval_pt: 36.0,
            clamp_tabs_past_margin: false,
            break_overlong_words: true,
            rtl_indents: false,
            wp_justification: false,
            auto_space_de: false,
            auto_space_dn: false,
        };
        let _shaped = crate::ShapedText {
            glyph_ids: segment.glyph_ids.clone(),
            advances: segment.advances.clone(),
            width: segment.width,
        };
        let _run = crate::GlyphRun {
            origin: crate::Point { x: 0.0, y: 0.0 },
            font_id: segment.font_id,
            font_size: segment.font_size,
            glyph_ids: segment.glyph_ids,
            advances: segment.advances,
            text: segment.text,
            source: segment.source,
            color: segment.color,
            bold: segment.bold,
            italic: segment.italic,
            field_kind: segment.field_kind,
            field_source: segment.field_source,
            note: segment.note,
            note_reference_source: segment.note_reference_source,
            tab_aligned: None,
            horizontal_scale: None,
        };
    }

    #[test]
    fn empty_paragraph_gets_one_line() {
        let fm = deterministic_font_manager();
        let lines = break_into_lines(&[], &LineBreakParams::default(), &fm).unwrap();
        assert_eq!(lines.len(), 1);
        assert!(lines[0].is_last);
        assert!(lines[0].items.is_empty());
    }

    #[test]
    fn single_word_fits_one_line() {
        let fm = deterministic_font_manager();
        let items = vec![InlineItem::Text(make_text_segment("Hello", 50.0))];
        let lines = break_into_lines(&items, &LineBreakParams::default(), &fm).unwrap();
        assert_eq!(lines.len(), 1);
        assert!(lines[0].is_last);
    }

    #[test]
    fn words_wrap_to_multiple_lines() {
        let fm = deterministic_font_manager();
        // Each word is 200pt wide, line is 468pt → should wrap
        let mut items = vec![
            InlineItem::Text(make_text_segment("Word1 ", 200.0)),
            InlineItem::Text(make_text_segment("Word2 ", 200.0)),
        ];
        items.push(InlineItem::Text(make_text_segment("Word3", 200.0)));

        let lines = break_into_lines(&items, &LineBreakParams::default(), &fm).unwrap();
        assert!(lines.len() >= 2);
    }

    #[test]
    fn fx447_word_only_fits_a_boundary_word_by_reducing_interword_space() {
        let mut fm = deterministic_font_manager();
        let two = shaped_text_segment(&mut fm, "amber silver", 0.0);
        let space = shaped_text_segment(&mut fm, " ", 0.0).width;
        let all = shaped_text_segment(&mut fm, "amber silver lanterns", 0.0);
        let params = LineBreakParams {
            available_width: two.width - space * 0.2,
            jc: Some(Align::Justify),
            clamp_tabs_past_margin: true,
            ..Default::default()
        };
        let first = |lines: Vec<LayoutLine>| {
            let mut text = String::new();
            let mut width = 0.0;
            let (_, hang) = lines[0].hanging_space_counts();
            for item in &lines[0].items[..lines[0].items.len() - hang] {
                let LineItem::Text(text_run) = item else {
                    panic!("expected simple text");
                };
                text.push_str(&text_run.text);
                width += text_run.advances.iter().sum::<f64>();
            }
            (text.trim_end().to_owned(), width)
        };
        let items = [InlineItem::Text(all)];
        let (lines, _) = break_into_lines_with_opaque_origins(&items, &params, &fm, None).unwrap();
        let (text, width) = first(lines);
        assert_eq!(text, "amber silver");
        assert!((width - params.available_width).abs() < 0.001);

        let old = break_into_lines(&items, &params, &fm).unwrap();
        assert_eq!(first(old).0, "amber");
        let mut narrow = params.clone();
        narrow.available_width = two.width - space * 0.35;
        assert_eq!(
            first(
                break_into_lines_with_opaque_origins(&items, &narrow, &fm, None)
                    .unwrap()
                    .0
            )
            .0,
            "amber"
        );
        let mut left = params.clone();
        left.jc = Some(Align::Start);
        let terminal = [InlineItem::Text(two)];
        assert_eq!(
            first(
                break_into_lines_with_opaque_origins(&terminal, &left, &fm, None)
                    .unwrap()
                    .0
            )
            .0,
            "amber"
        );
    }

    #[test]
    fn fx447_fits_through_separately_formatted_space_runs() {
        let mut fm = deterministic_font_manager();
        let two = shaped_text_segment(&mut fm, "amber silver", 0.0);
        let space = shaped_text_segment(&mut fm, " ", 0.0);
        let params = LineBreakParams {
            available_width: two.width - 0.2 * space.width,
            jc: Some(Align::Justify),
            clamp_tabs_past_margin: true,
            ..Default::default()
        };
        let amber = InlineItem::Text(shaped_text_segment(&mut fm, "amber", 0.0));
        let silver = InlineItem::Text(shaped_text_segment(&mut fm, "silver", 0.0));
        let lanterns = InlineItem::Text(shaped_text_segment(&mut fm, "lanterns", 0.0));
        let gap = InlineItem::Text(space.clone());
        let items = [
            amber.clone(),
            gap.clone(),
            silver.clone(),
            gap.clone(),
            gap.clone(),
            lanterns.clone(),
        ];
        let first_runs = |items: &[InlineItem]| {
            let (mut lines, _) =
                break_into_lines_with_opaque_origins(items, &params, &fm, None).unwrap();
            lines
                .remove(0)
                .items
                .into_iter()
                .map(|item| match item {
                    LineItem::Text(base) => (base.text, base.advances.iter().sum::<f64>()),
                    _ => panic!("expected simple text"),
                })
                .collect::<Vec<_>>()
        };
        let first = first_runs(&items);
        assert_eq!(
            first
                .iter()
                .map(|(text, _)| text.as_str())
                .collect::<String>(),
            "amber silver  "
        );
        let (ink, hanging) = first.split_at(first.len() - 2);
        assert!(
            hanging
                .iter()
                .all(|(text, width)| text == " " && *width == space.width)
        );
        let fitted_width = ink.iter().map(|(_, width)| width).sum::<f64>();
        assert!((fitted_width - params.available_width).abs() < 0.001);
        let forced = [
            amber,
            gap.clone(),
            silver,
            gap,
            InlineItem::LineBreak,
            lanterns,
        ];
        assert_eq!(
            first_runs(&forced)
                .iter()
                .map(|(text, _)| text.as_str())
                .collect::<String>()
                .trim_end(),
            "amber"
        );
    }

    #[test]
    fn fx447_uses_space_clusters_without_changing_a_neighboring_ligature() {
        let mut fm = deterministic_font_manager();
        let mut base = shaped_text_segment(&mut fm, "f x", 0.0);
        let source_advances = base.advances.clone();
        base.text = "fi x".to_owned();
        let clusters = vec![
            GlyphCluster {
                glyph_start: 0,
                glyph_end: 1,
                char_start: 0,
                char_end: 2,
            },
            GlyphCluster {
                glyph_start: 1,
                glyph_end: 2,
                char_start: 2,
                char_end: 3,
            },
            GlyphCluster {
                glyph_start: 2,
                glyph_end: 3,
                char_start: 3,
                char_end: 4,
            },
        ];
        let span = MultilingualTextSegment::new(
            base,
            0,
            None,
            crate::font::TextScript::Latin,
            TextDirection::LeftToRight,
            0,
            source_advances.clone(),
            vec![0.0; 3],
            vec![0.0; 3],
            vec![0.0; 3],
            clusters.clone(),
            true,
        )
        .unwrap();
        let fit = WordSpaceFit::default()
            .with_item(&InlineItem::MultilingualText(span.clone()), &fm)
            .unwrap();
        assert_eq!(fit.count, 1);
        assert_eq!(fit.width, source_advances[1]);
        let mut items = [LineItem::MultilingualText(span)];
        fit.apply(&mut items, 0.2);
        let LineItem::MultilingualText(fitted) = &items[0] else {
            panic!("expected multilingual text");
        };
        assert_eq!(fitted.clusters(), clusters);
        assert_eq!(fitted.x_advances()[0], source_advances[0]);
        assert_eq!(fitted.x_advances()[2], source_advances[2]);
        assert!((fitted.x_advances()[1] - source_advances[1] * 0.8).abs() < 0.001);
        assert_eq!(fitted.base().advances, fitted.x_advances());
    }

    #[test]
    fn fx447_preserves_fixed_number_tabs_and_refuses_forced_or_rtl_fitting() {
        let mut fm = deterministic_font_manager();
        let two = shaped_text_segment(&mut fm, "amber silver", 0.0);
        let space = shaped_text_segment(&mut fm, " ", 0.0).width;
        let all = shaped_text_segment(&mut fm, "amber silver lanterns", 0.0);
        let tab_stop = 48.0;
        let available = two.width - 0.2 * space;
        let params = LineBreakParams {
            available_width: available + tab_stop,
            jc: Some(Align::Justify),
            tab_stops: vec![stop(tab_stop, TabAlign::Left)],
            clamp_tabs_past_margin: true,
            ..Default::default()
        };
        let marker = shaped_text_segment(&mut fm, "1.", 0.0);
        let marker_width = marker.width;
        let numbered = [
            InlineItem::Marker(marker),
            InlineItem::Tab,
            InlineItem::Text(all.clone()),
        ];
        let (lines, _) =
            break_into_lines_with_opaque_origins(&numbered, &params, &fm, None).unwrap();
        let LineItem::Tab { width, .. } = lines[0].items[1] else {
            panic!("expected fixed left tab");
        };
        assert!((width + marker_width - tab_stop).abs() < 0.001);
        let ink = |line: &LayoutLine| {
            line.items
                .iter()
                .filter_map(|item| match item {
                    LineItem::Text(run) => Some(run.text.as_str()),
                    _ => None,
                })
                .collect::<String>()
                .trim_end()
                .to_owned()
        };
        assert_eq!(ink(&lines[0]), "amber silver");

        let mut reflow = params;
        reflow.line_prefix_widths = vec![tab_stop];
        reflow.tab_stops.clear();
        let plain = [InlineItem::Text(all.clone())];
        let (lines, _) = break_into_lines_with_opaque_origins(&plain, &reflow, &fm, None).unwrap();
        assert_eq!(ink(&lines[0]), "amber silver");
        assert!((lines[0].indent_left - tab_stop).abs() < 0.001);

        let (rtl, _) = break_into_lines_with_opaque_origins(
            &plain,
            &reflow,
            &fm,
            Some(TextDirection::RightToLeft),
        )
        .unwrap();
        assert_eq!(ink(&rtl[0]).trim(), "amber");

        let forced = [
            InlineItem::Text(two),
            InlineItem::LineBreak,
            InlineItem::Text(all),
        ];
        let (lines, _) = break_into_lines_with_opaque_origins(&forced, &reflow, &fm, None).unwrap();
        assert_eq!(ink(&lines[0]), "amber");
        assert_eq!(lines[1].forced_break_after, Some(ForcedBreakKind::Line));

        let mut bad_space = shaped_text_segment(&mut fm, "amber silver", 0.0);
        bad_space.glyph_ids[5] = bad_space.glyph_ids[0];
        assert!(
            WordSpaceFit::default()
                .with_item(&InlineItem::Text(bad_space), &fm)
                .is_none()
        );
    }

    #[test]
    fn fx481_fits_a_final_justified_word_within_word_space_allowance() {
        let mut fm = deterministic_font_manager();
        let two = shaped_text_segment(&mut fm, "amber silver", 0.0);
        let space = shaped_text_segment(&mut fm, " ", 0.0);
        let all = shaped_text_segment(&mut fm, "amber silver lanterns", 0.0);
        let params = LineBreakParams {
            available_width: two.width - space.width * 0.2,
            jc: Some(Align::Justify),
            clamp_tabs_past_margin: true,
            ..Default::default()
        };
        let line_ink = |line: &LayoutLine| {
            let (_, hang) = line.hanging_space_counts();
            let mut text = String::new();
            let mut width = 0.0;
            for item in &line.items[..line.items.len() - hang] {
                match item {
                    LineItem::Text(run) => {
                        text.push_str(&run.text);
                        width += run.advances.iter().sum::<f64>();
                    }
                    LineItem::Marker(_) | LineItem::Tab { .. } => {}
                    _ => panic!("unexpected line item"),
                }
            }
            (text.trim_end().to_owned(), width)
        };

        // Justified compat-15 final word fits with modest space compression.
        let final_only = [InlineItem::Text(two.clone())];
        let (lines, _) =
            break_into_lines_with_opaque_origins(&final_only, &params, &fm, None).unwrap();
        assert_eq!(lines.len(), 1);
        assert!(lines[0].is_last);
        let (text, width) = line_ink(&lines[0]);
        assert_eq!(text, "amber silver");
        assert!((width - params.available_width).abs() < 0.01);
        // Word glyphs keep their natural advances; only the internal U+0020 shrinks.
        let mut advances = Vec::new();
        for item in &lines[0].items {
            if let LineItem::Text(run) = item {
                advances.extend(run.advances.iter().copied());
            }
        }
        assert_eq!(advances.len(), two.advances.len());
        for (idx, (&actual, &natural)) in advances.iter().zip(&two.advances).enumerate() {
            if idx == 5 {
                assert!((actual - space.width * 0.8).abs() < 0.001);
            } else {
                assert!((actual - natural).abs() < 1e-9, "glyph {idx} changed");
            }
        }

        // Left-aligned control wraps the final word.
        let mut left = params.clone();
        left.jc = Some(Align::Start);
        let (left_lines, _) =
            break_into_lines_with_opaque_origins(&final_only, &left, &fm, None).unwrap();
        assert_eq!(left_lines.len(), 2);
        assert_eq!(line_ink(&left_lines[0]).0, "amber");

        // Followed-word control keeps the same first-line fit.
        let followed = [InlineItem::Text(all)];
        let (followed_lines, _) =
            break_into_lines_with_opaque_origins(&followed, &params, &fm, None).unwrap();
        assert_eq!(followed_lines.len(), 2);
        assert_eq!(line_ink(&followed_lines[0]).0, "amber silver");

        // Narrower width beyond the 25% space allowance wraps the final word.
        let mut narrow = params.clone();
        narrow.available_width = two.width - space.width * 0.35;
        let (narrow_lines, _) =
            break_into_lines_with_opaque_origins(&final_only, &narrow, &fm, None).unwrap();
        assert_eq!(narrow_lines.len(), 2);
        assert_eq!(line_ink(&narrow_lines[0]).0, "amber");

        // Naturally fitting final line keeps unexpanded, uncompressed geometry.
        let mut natural_params = params.clone();
        natural_params.available_width = two.width + 24.0;
        let (natural_lines, _) =
            break_into_lines_with_opaque_origins(&final_only, &natural_params, &fm, None).unwrap();
        assert_eq!(natural_lines.len(), 1);
        assert!((line_ink(&natural_lines[0]).1 - two.width).abs() < 1e-9);

        // Non-Word neutral entry point does not compress the final word.
        let neutral = break_into_lines(&final_only, &params, &fm).unwrap();
        assert_eq!(neutral.len(), 2);
        assert_eq!(line_ink(&neutral[0]).0, "amber");

        // Legacy compat (< 15), RTL and no-wrap controls keep their existing behavior.
        let mut legacy = params.clone();
        legacy.clamp_tabs_past_margin = false;
        let (legacy_lines, _) =
            break_into_lines_with_opaque_origins(&final_only, &legacy, &fm, None).unwrap();
        assert_eq!(legacy_lines.len(), 2);
        assert_eq!(line_ink(&legacy_lines[0]).0, "amber");

        let (rtl_lines, _) = break_into_lines_with_opaque_origins(
            &final_only,
            &params,
            &fm,
            Some(TextDirection::RightToLeft),
        )
        .unwrap();
        assert_eq!(rtl_lines.len(), 2);
        assert_eq!(line_ink(&rtl_lines[0]).0.trim(), "amber");

        let mut no_wrap = params.clone();
        no_wrap.wrap = false;
        let (no_wrap_lines, _) =
            break_into_lines_with_opaque_origins(&final_only, &no_wrap, &fm, None).unwrap();
        assert_eq!(no_wrap_lines.len(), 1);
        assert!((line_ink(&no_wrap_lines[0]).1 - two.width).abs() < 1e-9);

        // A trailing ineligible space run (e.g. field-bearing space) declines final-word
        // compression so the final word wraps with it rather than stranding a blank line.
        let mut field_space = space.clone();
        field_space.field_kind = Some(FieldKind::Page);
        let with_ineligible_tail = [
            InlineItem::Text(shaped_text_segment(&mut fm, "amber", 0.0)),
            InlineItem::Text(space.clone()),
            InlineItem::Text(shaped_text_segment(&mut fm, "silver", 0.0)),
            InlineItem::Text(field_space),
        ];
        let (ineligible_lines, _) =
            break_into_lines_with_opaque_origins(&with_ineligible_tail, &params, &fm, None)
                .unwrap();
        assert_eq!(ineligible_lines.len(), 2);
        assert_eq!(line_ink(&ineligible_lines[0]).0, "amber");
        assert_eq!(line_ink(&ineligible_lines[1]).0, "silver");

        // Explicit breaks keep their existing wrapping behavior, with or without trailing spaces.
        for forced_item in [
            InlineItem::LineBreak,
            InlineItem::PageBreak,
            InlineItem::ColumnBreak,
        ] {
            let direct_break = [InlineItem::Text(two.clone()), forced_item.clone()];
            let (direct_lines, _) =
                break_into_lines_with_opaque_origins(&direct_break, &params, &fm, None).unwrap();
            assert_eq!(line_ink(&direct_lines[0]).0, "amber");

            let spaced_break = [
                InlineItem::Text(two.clone()),
                InlineItem::Text(space.clone()),
                forced_item,
            ];
            let (spaced_lines, _) =
                break_into_lines_with_opaque_origins(&spaced_break, &params, &fm, None).unwrap();
            assert_eq!(line_ink(&spaced_lines[0]).0, "amber");
        }

        // Numbering marker + fixed left tab + split formatted runs with trailing spaces preserve
        // marker/tab geometry, hanging space advance and source spans.
        let tab_stop = 36.0;
        let marker = shaped_text_segment(&mut fm, "1.", 0.0);
        let marker_width = marker.width;
        let mut amber_seg = shaped_text_segment(&mut fm, "amber", 0.0);
        amber_seg.source = Some(SourceSpan {
            node: crate::SourceNodeId::new(1).unwrap(),
            char_start: 0,
            char_end: 5,
        });
        let mut gap_seg = space.clone();
        gap_seg.source = Some(SourceSpan {
            node: crate::SourceNodeId::new(2).unwrap(),
            char_start: 0,
            char_end: 1,
        });
        let mut silver_seg = shaped_text_segment(&mut fm, "silver", 0.0);
        silver_seg.source = Some(SourceSpan {
            node: crate::SourceNodeId::new(3).unwrap(),
            char_start: 0,
            char_end: 6,
        });
        let mut trail_seg = space.clone();
        trail_seg.source = Some(SourceSpan {
            node: crate::SourceNodeId::new(4).unwrap(),
            char_start: 0,
            char_end: 1,
        });
        let numbered = [
            InlineItem::Marker(marker),
            InlineItem::Tab,
            InlineItem::Text(amber_seg),
            InlineItem::Text(gap_seg),
            InlineItem::Text(silver_seg),
            InlineItem::Text(trail_seg),
        ];
        let numbered_params = LineBreakParams {
            available_width: tab_stop + two.width - space.width * 0.2,
            jc: Some(Align::Justify),
            tab_stops: vec![stop(tab_stop, TabAlign::Left)],
            clamp_tabs_past_margin: true,
            ..Default::default()
        };
        let (numbered_lines, _) =
            break_into_lines_with_opaque_origins(&numbered, &numbered_params, &fm, None).unwrap();
        assert_eq!(numbered_lines.len(), 1);
        assert!(numbered_lines[0].is_last);
        let LineItem::Tab { width: tab_w, .. } = numbered_lines[0].items[1] else {
            panic!("expected fixed left tab");
        };
        assert!((marker_width + tab_w - tab_stop).abs() < 0.001);
        let (num_text, num_ink_w) = line_ink(&numbered_lines[0]);
        assert_eq!(num_text, "amber silver");
        assert!((tab_stop + num_ink_w - numbered_params.available_width).abs() < 0.01);
        let LineItem::Text(last_hanging) = numbered_lines[0].items.last().unwrap() else {
            panic!("expected trailing hanging space");
        };
        assert_eq!(last_hanging.text, " ");
        assert!((last_hanging.width - space.width).abs() < 1e-9);
        assert_eq!(
            last_hanging.source.unwrap().node,
            crate::SourceNodeId::new(4).unwrap()
        );
    }

    #[test]
    fn ligature_runs_reshape_each_break_chunk_without_duplicate_glyphs() {
        let mut fm = deterministic_font_manager();
        let text = "by providing opportunities to crawl in cluttered spaces and handle 3-dimensional objects";
        let spacing = 0.4;
        let segment = shaped_text_segment(&mut fm, text, spacing);
        assert_ne!(segment.glyph_ids.len(), text.chars().count());

        let lines = break_into_lines(
            &[InlineItem::Text(segment)],
            &LineBreakParams {
                available_width: 260.0,
                ..LineBreakParams::default()
            },
            &fm,
        )
        .expect("wrap ligature-bearing text");
        assert!(lines.len() > 1);

        let mut rendered_text = String::new();
        for text_segment in lines.iter().flat_map(|line| {
            line.items.iter().filter_map(|item| match item {
                LineItem::Text(segment) => Some(segment),
                _ => None,
            })
        }) {
            rendered_text.push_str(&text_segment.text);
            let exact = fm
                .shape_text(
                    text_segment.font_id,
                    &text_segment.text,
                    text_segment.font_size,
                )
                .expect("reshape emitted chunk");
            assert_eq!(text_segment.glyph_ids, exact.glyph_ids);
            assert_eq!(text_segment.advances.len(), exact.advances.len());
            for (actual, unspaced) in text_segment.advances.iter().zip(exact.advances) {
                assert!((actual - (unspaced + spacing)).abs() < 1.0e-10);
            }
        }
        assert_eq!(rendered_text, text);
        // The two retained pipeline witnesses distinguish script-only and real Unicode cuts.
        let face = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let metrics = fm.word_line_metrics(face, 11.0).unwrap();
        let node = crate::SourceNodeId::new(77).unwrap();
        for text in ["ΑVТoA\u{301}ΩЖfi", "ΑVТoA\u{301}—ΩЖfi"] {
            let shaped = fm.shape_text(face, text, 11.0).unwrap();
            let mut base = make_text_segment(text, shaped.width);
            base.font_id = face;
            base.font_size = 11.0;
            base.glyph_ids = shaped.glyph_ids;
            base.advances = shaped.advances;
            base.ascent = metrics.ascent;
            base.descent = metrics.descent;
            base.line_gap = metrics.line_gap;
            base.source = Some(SourceSpan {
                node,
                char_start: 0,
                char_end: text.chars().count() as u32,
            });
            for (width, wrap) in [(468.0, true), (20.0, true), (468.0, false)] {
                let params = LineBreakParams {
                    available_width: width,
                    wrap,
                    ..Default::default()
                };
                let old =
                    break_into_lines(&[InlineItem::Text(base.clone())], &params, &fm).unwrap();
                assert_eq!(
                    old.len(),
                    if width == 20.0 && text.contains('—') {
                        3
                    } else {
                        1
                    }
                );
                for enabled in [false, true] {
                    let spans = fm
                        .shape_paragraph_with_kerning(
                            vec![(base.clone(), None)],
                            TextDirection::Auto,
                            !wrap,
                            &[enabled],
                            true,
                        )
                        .unwrap();
                    assert!(spans.iter().all(|span| span.break_after() == wrap));
                    let items = spans
                        .into_iter()
                        .map(InlineItem::MultilingualText)
                        .collect::<Vec<_>>();
                    let candidate = break_into_lines(&items, &params, &fm).unwrap();
                    assert_eq!(candidate.len(), old.len());
                    for (actual, expected) in candidate.iter().zip(&old) {
                        assert_eq!(actual.width.to_bits(), expected.width.to_bits());
                        let chunks = expected
                            .items
                            .iter()
                            .map(|item| match item {
                                LineItem::Text(base) => base,
                                _ => panic!("plain witness changed item kind"),
                            })
                            .collect::<Vec<_>>();
                        let rich = actual
                            .items
                            .iter()
                            .map(|item| match item {
                                LineItem::MultilingualText(span) => span,
                                _ => panic!("legacy context erased"),
                            })
                            .collect::<Vec<_>>();
                        assert_eq!(rich.len(), chunks.len());
                        for (span, chunk) in rich.into_iter().zip(chunks) {
                            let reference = fm
                                .shape_text_with_kerning(face, &chunk.text, 11.0, enabled)
                                .unwrap();
                            assert_eq!(span.text(), chunk.text);
                            assert_eq!(span.glyph_ids(), reference.glyph_ids);
                            assert_eq!(span.x_advances(), reference.advances);
                            assert_eq!(span.base().source, chunk.source);
                            assert_eq!(span.kerning_override(), Some(enabled));
                            assert!(span.uses_legacy_shaping());
                        }
                    }
                }
            }
        }
    }

    #[test]
    fn line_splitting_preserves_contiguous_unicode_source_ranges() {
        let mut fm = deterministic_font_manager();
        let node = crate::SourceNodeId::new(7).expect("a non-zero source id");
        let mut segment = shaped_text_segment(&mut fm, "ab 🚀界 cd", 0.0);
        segment.source = Some(crate::SourceSpan {
            node,
            char_start: 11,
            char_end: 19,
        });

        let lines = break_into_lines(
            &[InlineItem::Text(segment)],
            &LineBreakParams {
                available_width: 55.0,
                ..LineBreakParams::default()
            },
            &fm,
        )
        .expect("split mixed Unicode text");
        let sourced = lines
            .iter()
            .flat_map(|line| &line.items)
            .filter_map(|item| match item {
                LineItem::Text(segment) => segment.source,
                _ => None,
            })
            .collect::<Vec<_>>();

        assert!(sourced.len() > 1, "the fixture must cross a line boundary");
        assert_eq!(sourced.first().expect("first range").char_start, 11);
        assert_eq!(sourced.last().expect("last range").char_end, 19);
        for pair in sourced.windows(2) {
            assert_eq!(pair[0].node, node);
            assert_eq!(pair[0].char_end, pair[1].char_start);
        }
    }

    #[test]
    fn forced_line_break() {
        let fm = deterministic_font_manager();
        let items = vec![
            InlineItem::Text(make_text_segment("Before", 50.0)),
            InlineItem::LineBreak,
            InlineItem::Text(make_text_segment("After", 50.0)),
        ];
        let lines = break_into_lines(&items, &LineBreakParams::default(), &fm).unwrap();
        assert!(lines.len() >= 2);
    }

    #[test]
    fn line_page_and_column_breaks_retain_their_kind() {
        let fm = deterministic_font_manager();
        let items = vec![
            InlineItem::LineBreak,
            InlineItem::PageBreak,
            InlineItem::ColumnBreak,
            InlineItem::Text(make_text_segment("after", 30.0)),
        ];
        let lines = break_into_lines(&items, &LineBreakParams::default(), &fm).unwrap();

        assert_eq!(
            lines
                .iter()
                .map(|line| line.forced_break_after)
                .collect::<Vec<_>>(),
            [
                Some(ForcedBreakKind::Line),
                Some(ForcedBreakKind::Page),
                Some(ForcedBreakKind::Column),
                None,
            ]
        );
    }

    #[test]
    fn line_height_exact() {
        let params = LineBreakParams {
            line_spacing: LineSpacing::Exact(24.0),
            ..Default::default()
        };
        let h = compute_line_height(10.0, 3.0, 5.0, 12.0, &params);
        assert!((h - 24.0).abs() < 0.01);
    }

    #[test]
    fn line_height_auto() {
        let params = LineBreakParams {
            line_spacing: LineSpacing::Multiple(2.0),
            ..Default::default()
        };
        let h = compute_line_height(10.0, 3.0, 2.0, 15.0, &params);
        assert!((h - 30.0).abs() < 0.01); // 15 * 2.0
    }

    #[test]
    fn first_line_indent() {
        let params = LineBreakParams {
            ind_first_line: 36.0,
            ..Default::default()
        };
        let first_w = compute_first_line_width(&params);
        let subseq_w = compute_subsequent_line_width(&params);
        assert!(first_w < subseq_w);
    }

    #[test]
    fn hanging_indent() {
        let params = LineBreakParams {
            ind_left: 36.0,
            ind_hanging: 36.0,
            ..Default::default()
        };
        let first_indent = super::first_line_indent(&params);
        let subseq_indent = super::subsequent_line_indent(&params);
        assert!(first_indent < subseq_indent);
    }

    fn text_item(text: &str, width: f64) -> InlineItem {
        InlineItem::Text(make_text_segment(text, width))
    }

    /// A segment whose every character advances by `advance`.
    fn even_text_item(text: &str, advance: f64) -> InlineItem {
        let count = text.chars().count();
        let mut segment = make_text_segment(text, advance * count as f64);
        segment.glyph_ids = vec![0; count];
        segment.advances = vec![advance; count];
        InlineItem::Text(segment)
    }

    fn stop(pos_pt: f64, align: TabAlign) -> TabStop {
        TabStop {
            pos_pt,
            align,
            leader: None,
        }
    }

    fn with_stops(tab_stops: Vec<TabStop>) -> LineBreakParams {
        LineBreakParams {
            tab_stops,
            ..Default::default()
        }
    }

    fn tab_widths(line: &LayoutLine) -> Vec<f64> {
        line.items
            .iter()
            .filter_map(|item| match item {
                LineItem::Tab { width, .. } => Some(*width),
                _ => None,
            })
            .collect()
    }

    /// Tab widths on each line of `items`.
    fn tab_widths_by_line(items: &[InlineItem], params: &LineBreakParams) -> Vec<Vec<f64>> {
        break_into_lines(items, params, &deterministic_font_manager())
            .unwrap()
            .iter()
            .map(tab_widths)
            .collect()
    }

    fn assert_widths(actual: &[f64], expected: &[f64]) {
        assert_eq!(actual.len(), expected.len(), "{actual:?} != {expected:?}");
        for (actual_width, expected_width) in actual.iter().zip(expected) {
            assert!(
                (actual_width - expected_width).abs() < 0.01,
                "{actual:?} != {expected:?}"
            );
        }
    }

    #[test]
    fn tab_stop_resolution() {
        let widths = tab_widths_by_line(
            &[
                text_item("abc", 36.0),
                InlineItem::Tab,
                text_item("x", 10.0),
            ],
            &with_stops(vec![stop(72.0, TabAlign::Left)]),
        );
        assert_widths(&widths[0], &[36.0]);
    }

    #[test]
    fn default_tab_stops() {
        let items = [
            text_item("a", 10.0),
            InlineItem::Tab,
            text_item("b", 5.0),
            InlineItem::Tab,
            text_item("c", 5.0),
        ];
        // The tab ends at the next half inch after where it starts, not
        // after where a half-inch placeholder would end.
        assert_widths(
            &tab_widths_by_line(&items, &LineBreakParams::default())[0],
            &[26.0, 31.0],
        );

        // A document default tab stop moves every implicit stop with it.
        let params = LineBreakParams {
            default_tab_interval_pt: 72.0,
            ..Default::default()
        };
        assert_widths(&tab_widths_by_line(&items, &params)[0], &[62.0, 67.0]);
    }

    #[test]
    fn tab_stop_with_dot_leader() {
        let mut fm = deterministic_font_manager();
        let title = shaped_text_segment(&mut fm, "Title", 0.0);
        let number = shaped_text_segment(&mut fm, "12", 0.0);
        let (title_width, number_width) = (title.width, number.width);
        let params = with_stops(vec![TabStop {
            pos_pt: 400.0,
            align: TabAlign::Right,
            leader: Some(TabLeader::Dot),
        }]);
        let lines = break_into_lines(
            &[
                InlineItem::Text(title),
                InlineItem::Tab,
                InlineItem::Text(number),
            ],
            &params,
            &fm,
        )
        .unwrap();

        // The text after a right stop ends at the stop.
        let expected = 400.0 - title_width - number_width;
        let LineItem::Tab {
            width,
            leader: Some(leader),
            align: TabAlign::Right,
            ..
        } = &lines[0].items[1]
        else {
            panic!("a right stop with a dot leader shapes its leader");
        };
        assert!((width - expected).abs() < 0.01);
        assert!((leader.width - expected).abs() < 0.01);
        assert!(!leader.glyph_ids.is_empty());
        assert!(leader.text.chars().all(|ch| ch == '.'));
        assert!((lines[0].width - 400.0).abs() < 0.01);
    }

    #[test]
    fn tab_stops_are_measured_from_the_zero_indent() {
        let params = LineBreakParams {
            ind_left: 36.0,
            tab_stops: vec![stop(150.0, TabAlign::Left)],
            ..Default::default()
        };
        let items = [
            text_item("Title", 26.5),
            InlineItem::Tab,
            text_item("12", 18.0),
        ];
        let widths = tab_widths_by_line(&items, &params);
        assert_widths(&widths[0], &[150.0 - 36.0 - 26.5]);

        // Default stops too: Word puts them at multiples of the interval
        // from the margin, not from the indent.
        let params = LineBreakParams {
            ind_left: 20.0,
            ..Default::default()
        };
        let widths = tab_widths_by_line(&items, &params);
        assert_widths(&widths[0], &[72.0 - 20.0 - 26.5]);
    }

    #[test]
    fn centre_and_decimal_stops_align_the_text_after_them() {
        let centred = tab_widths_by_line(
            &[
                text_item("T", 10.0),
                InlineItem::Tab,
                text_item("ABCDEF", 50.0),
            ],
            &with_stops(vec![stop(150.0, TabAlign::Center)]),
        );
        assert_widths(&centred[0], &[150.0 - 10.0 - 25.0]);

        // The first full stop sits on the stop, or else the end of the
        // first number, as Word aligns them.
        for (text, before) in [
            ("123.45", 3),
            ("12345e", 5),
            ("-12.5", 3),
            ("12,5e", 4),
            ("Ab12cd.5", 4),
            (".5", 0),
            ("abc", 3),
        ] {
            let widths = tab_widths_by_line(
                &[
                    text_item("T", 10.0),
                    InlineItem::Tab,
                    even_text_item(text, 6.0),
                ],
                &with_stops(vec![stop(150.0, TabAlign::Decimal)]),
            );
            assert_widths(&widths[0], &[150.0 - 10.0 - 6.0 * before as f64]);
        }

        // A number split across runs is still one number.
        let widths = tab_widths_by_line(
            &[
                text_item("T", 10.0),
                InlineItem::Tab,
                even_text_item("12", 6.0),
                even_text_item("34kg", 6.0),
            ],
            &with_stops(vec![stop(150.0, TabAlign::Decimal)]),
        );
        assert_widths(&widths[0], &[150.0 - 10.0 - 24.0]);
        let mut fm = deterministic_font_manager();
        for enabled in [false, true] {
            for (text, align) in [
                ("ABCDEF", TabAlign::Center),
                ("ABCDEF", TabAlign::Right),
                ("123.45", TabAlign::Decimal),
            ] {
                let base = shaped_text_segment(&mut fm, text, 0.0);
                let font = base.font_id;
                let reference = fm
                    .shape_text_with_kerning(font, text, base.font_size, enabled)
                    .unwrap();
                let offset = if align == TabAlign::Decimal {
                    fm.shape_text_with_kerning(font, "123", base.font_size, enabled)
                        .unwrap()
                        .width
                } else if align == TabAlign::Center {
                    reference.width / 2.0
                } else {
                    reference.width
                };
                let spans = fm
                    .shape_paragraph_with_kerning(
                        vec![(base, None)],
                        TextDirection::Auto,
                        false,
                        &[enabled],
                        true,
                    )
                    .unwrap();
                let mut items = vec![text_item("T", 10.0), InlineItem::Tab];
                items.extend(spans.into_iter().map(InlineItem::MultilingualText));
                let lines =
                    break_into_lines(&items, &with_stops(vec![stop(150.0, align)]), &fm).unwrap();
                assert_widths(&tab_widths(&lines[0]), &[150.0 - 10.0 - offset]);
                assert!(
                    lines[0]
                        .items
                        .iter()
                        .filter_map(|item| match item {
                            LineItem::MultilingualText(span) => Some(span),
                            _ => None,
                        })
                        .all(|span| span.kerning_override() == Some(enabled))
                );
            }
        }
        // Genuine rich owners keep the pre-legacy opaque tab fallback, even
        // when they carry an explicit kerning request. Only legacy carriers
        // acquire Text-like trailing-space and decimal-prefix scanning.
        let mut rich_tab_mismatches = Vec::new();
        for requested in [None, Some(false), Some(true)] {
            let base = shaped_text_segment(&mut fm, "123.45  ", 0.0);
            let inputs = vec![(base, None)];
            let spans = match requested {
                Some(enabled) => fm
                    .shape_paragraph_with_kerning(
                        inputs,
                        TextDirection::LeftToRight,
                        true,
                        &[enabled],
                        false,
                    )
                    .unwrap(),
                None => fm
                    .shape_multilingual_paragraph(inputs, TextDirection::LeftToRight, true)
                    .unwrap(),
            };
            assert!(spans.iter().all(|span| {
                !span.uses_legacy_shaping() && span.kerning_override() == requested
            }));
            let following = spans.iter().flat_map(|span| span.x_advances()).sum::<f64>();
            assert!(spans.iter().any(|span| {
                span.text().ends_with(' ') && span.x_advances().iter().sum::<f64>() > 0.0
            }));
            let mut items = vec![text_item("T", 10.0), InlineItem::Tab];
            items.extend(spans.into_iter().map(InlineItem::MultilingualText));
            for align in [TabAlign::Right, TabAlign::Decimal] {
                let params = LineBreakParams {
                    available_width: 468.0,
                    wrap: false,
                    tab_stops: vec![stop(150.0, align)],
                    ..Default::default()
                };
                let lines =
                    break_multilingual_into_lines(&items, &params, &fm, TextDirection::LeftToRight)
                        .unwrap();
                assert_eq!(lines.len(), 1);
                let widths = tab_widths(&lines[0]);
                assert_eq!(widths.len(), 1);
                let expected = 150.0 - 10.0 - following;
                assert!(expected > 0.0, "the control must not clamp its tab gap");
                if (widths[0] - expected).abs() >= 0.01 {
                    rich_tab_mismatches.push(format!(
                        "{requested:?}/{align:?}: actual={}, opaque fallback={expected}",
                        widths[0]
                    ));
                }
            }
        }
        assert!(rich_tab_mismatches.is_empty(), "{rich_tab_mismatches:#?}");
    }

    #[test]
    fn text_too_wide_for_its_stop_starts_where_the_tab_does() {
        for align in [TabAlign::Right, TabAlign::Center, TabAlign::Decimal] {
            let widths = tab_widths_by_line(
                &[
                    text_item("Title", 26.5),
                    InlineItem::Tab,
                    text_item("wide", 136.0),
                ],
                &with_stops(vec![stop(60.0, align)]),
            );
            assert_widths(&widths[0], &[0.0]);
        }
    }

    #[test]
    fn bar_stops_neither_stop_a_tab_nor_clear_default_stops() {
        let widths = tab_widths_by_line(
            &[text_item("T", 10.0), InlineItem::Tab, text_item("12", 18.0)],
            &with_stops(vec![stop(75.0, TabAlign::Bar)]),
        );
        assert_widths(&widths[0], &[26.0]);
    }

    #[test]
    fn default_stops_start_after_the_last_explicit_stop() {
        let params = with_stops(vec![
            stop(20.0, TabAlign::Left),
            stop(150.0, TabAlign::Left),
        ]);
        let widths = tab_widths_by_line(
            &[
                text_item("T", 10.0),
                InlineItem::Tab,
                text_item("A", 10.0),
                InlineItem::Tab,
                text_item("B", 10.0),
                InlineItem::Tab,
                text_item("C", 10.0),
            ],
            &params,
        );
        // 20, then 150 skipping the default stops before it, then 180.
        assert_widths(&widths[0], &[10.0, 120.0, 20.0]);
    }

    #[test]
    fn a_hanging_indent_is_a_stop_for_the_first_line() {
        // Left 72, hanging 72: the first line starts at 0 and the tab after
        // a list number goes to 72, not to the default stop at 36.
        let params = LineBreakParams {
            ind_left: 72.0,
            ind_hanging: 72.0,
            ..Default::default()
        };
        let items = [
            text_item("1.", 12.0),
            InlineItem::Tab,
            text_item("Item", 30.0),
        ];
        assert_widths(&tab_widths_by_line(&items, &params)[0], &[60.0]);

        // An explicit stop before the indent still comes first.
        let params = LineBreakParams {
            tab_stops: vec![stop(36.0, TabAlign::Left)],
            ..params
        };
        assert_widths(&tab_widths_by_line(&items, &params)[0], &[24.0]);
    }

    #[test]
    fn a_tab_with_no_default_stop_left_moves_to_the_next_line() {
        let params = LineBreakParams {
            available_width: 432.0,
            ..Default::default()
        };
        let widths = tab_widths_by_line(
            &[
                text_item("x", 423.5),
                InlineItem::Tab,
                text_item("12", 18.0),
            ],
            &params,
        );
        assert_eq!(widths.len(), 2);
        assert_widths(&widths[0], &[]);
        assert_widths(&widths[1], &[36.0]);
    }

    #[test]
    fn stops_past_the_right_margin_follow_the_compatibility_mode() {
        let items = [text_item("T", 13.0), InlineItem::Tab, text_item("12", 18.0)];
        let params = |align, clamp, ind_right| LineBreakParams {
            available_width: 432.0,
            ind_right,
            tab_stops: vec![stop(500.0, align)],
            clamp_tabs_past_margin: clamp,
            ..Default::default()
        };
        // Word 2010 keeps the stop, Word 2013 ends the text at the margin,
        // or at the right indent when there is one.
        let widths = tab_widths_by_line(&items, &params(TabAlign::Right, false, 0.0));
        assert_widths(&widths[0], &[500.0 - 31.0]);
        let widths = tab_widths_by_line(&items, &params(TabAlign::Right, true, 0.0));
        assert_widths(&widths[0], &[432.0 - 31.0]);
        let widths = tab_widths_by_line(&items, &params(TabAlign::Right, true, 100.0));
        assert_widths(&widths[0], &[332.0 - 31.0]);

        // A left stop: Word 2010 keeps the text after it on the line, past
        // the margin. Word 2013 moves the tab to a line of its own, where it
        // reaches the end of the line, and the text to the line after.
        let long = [
            text_item("T", 13.0),
            InlineItem::Tab,
            text_item("aa ", 20.0),
            text_item("bb", 20.0),
        ];
        let widths = tab_widths_by_line(&long, &params(TabAlign::Left, false, 0.0));
        assert_eq!(widths.len(), 1);
        assert_widths(&widths[0], &[487.0]);
        let widths = tab_widths_by_line(&long, &params(TabAlign::Left, true, 0.0));
        assert_eq!(widths.len(), 3);
        assert_widths(&widths[0], &[]);
        assert_widths(&widths[1], &[432.0]);
        assert_widths(&widths[2], &[]);
        // So does a left stop exactly at the end of the line.
        let at_end = LineBreakParams {
            tab_stops: vec![stop(432.0, TabAlign::Left)],
            ..params(TabAlign::Left, true, 0.0)
        };
        assert_eq!(tab_widths_by_line(&long, &at_end).len(), 3);

        // The spaces that end right-aligned text that wraps run past the
        // stop, so the last word ends on it.
        let mut fm = deterministic_font_manager();
        let word = shaped_text_segment(&mut fm, "word ", 0.0);
        let bare = fm
            .shape_text(word.font_id, "word", word.font_size)
            .unwrap()
            .width;
        let mut wrapped = vec![text_item("A", 10.0), InlineItem::Tab];
        wrapped.extend((0..40).map(|_| InlineItem::Text(word.clone())));
        let lines = break_into_lines(
            &wrapped,
            &LineBreakParams {
                available_width: 432.0,
                tab_stops: vec![stop(432.0, TabAlign::Right)],
                clamp_tabs_past_margin: true,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        // The final space now has its own hanging item and is not a word.
        let words = lines[0].items.len() - 2 - lines[0].hanging_space_counts().1;
        let tab = tab_widths(&lines[0])[0];
        let end = 10.0 + tab + (words - 1) as f64 * word.width + bare;
        assert!(
            (end - 432.0).abs() < 0.01,
            "{words} words, tab {tab}, {} {bare}, end {end}",
            word.width
        );

        // A stop inside the margin but past the right indent keeps its place,
        // and the text after it may run to the margin.
        let params = LineBreakParams {
            available_width: 432.0,
            ind_right: 100.0,
            tab_stops: vec![stop(400.0, TabAlign::Left)],
            ..Default::default()
        };
        let widths = tab_widths_by_line(&items, &params);
        assert_eq!(widths.len(), 1);
        assert_widths(&widths[0], &[387.0]);
    }

    #[test]
    fn text_after_a_centre_stop_is_pushed_back_inside_the_margin() {
        let items = [
            text_item("T", 13.0),
            InlineItem::Tab,
            text_item("CENTERED", 66.6),
        ];
        let params = |pos, clamp| LineBreakParams {
            available_width: 432.0,
            tab_stops: vec![stop(pos, TabAlign::Center)],
            clamp_tabs_past_margin: clamp,
            ..Default::default()
        };
        for clamp in [false, true] {
            let widths = tab_widths_by_line(&items, &params(420.0, clamp));
            assert_widths(&widths[0], &[432.0 - 13.0 - 66.6]);
        }
        // Word 2010 keeps a stop at the margin as it is.
        let widths = tab_widths_by_line(&items, &params(432.0, false));
        assert_widths(&widths[0], &[432.0 - 13.0 - 33.3]);
        let widths = tab_widths_by_line(&items, &params(432.0, true));
        assert_widths(&widths[0], &[432.0 - 13.0 - 66.6]);
    }

    #[test]
    fn the_eleven_line_tests_pass_with_owned_types() {
        assert!(LineBreakParams::default().wrap);
        empty_paragraph_gets_one_line();
        single_word_fits_one_line();
        words_wrap_to_multiple_lines();
        forced_line_break();
        line_height_exact();
        line_height_auto();
        first_line_indent();
        hanging_indent();
        tab_stop_resolution();
        default_tab_stops();
        tab_stop_with_dot_leader();
    }

    #[test]
    fn line_spacing_variants_preserve_existing_height_rules() {
        let height = |line_spacing| {
            compute_line_height(
                10.0,
                3.0,
                2.0,
                11.0,
                &LineBreakParams {
                    line_spacing,
                    ..Default::default()
                },
            )
        };

        assert!((height(LineSpacing::Single) - 15.0).abs() < 0.01);
        assert!((height(LineSpacing::Multiple(1.5)) - 16.5).abs() < 0.01);
        assert!((height(LineSpacing::Exact(8.25)) - 8.25).abs() < 0.01);
        assert!((height(LineSpacing::AtLeast(8.25)) - 15.0).abs() < 0.01);
        assert!((height(LineSpacing::AtLeast(18.5)) - 18.5).abs() < 0.01);
    }

    #[test]
    fn mixed_font_line_uses_tallest_full_natural_advance() {
        let fm = deterministic_font_manager();
        let mut first = make_text_segment("first", 20.0);
        first.ascent = 10.0;
        first.descent = 2.0;
        first.line_gap = 4.0;
        let mut second = make_text_segment("second", 20.0);
        second.ascent = 8.0;
        second.descent = 5.0;
        second.line_gap = 1.0;

        let lines = break_into_lines(
            &[InlineItem::Text(first), InlineItem::Text(second)],
            &LineBreakParams::default(),
            &fm,
        )
        .expect("lay out mixed-font line");

        assert_eq!(lines.len(), 1);
        assert!((lines[0].ascent - 10.0).abs() < 0.01);
        assert!((lines[0].descent - 5.0).abs() < 0.01);
        assert!((lines[0].line_gap - 1.0).abs() < 0.01);
        assert!((lines[0].height - 16.0).abs() < 0.01);
        assert!((lines[0].baseline_offset() - 10.5).abs() < 0.01);
    }

    #[test]
    fn multiple_spacing_uses_largest_text_point_size_on_each_line() {
        let fm = deterministic_font_manager();
        let mut first = make_text_segment("first", 20.0);
        first.font_size = 12.0;
        first.line_gap = 4.0;
        let mut second = make_text_segment("second", 20.0);
        second.font_size = 20.0;
        second.line_gap = 1.0;

        let lines = break_into_lines(
            &[InlineItem::Text(first), InlineItem::Text(second)],
            &LineBreakParams {
                line_spacing: LineSpacing::Multiple(1.25),
                ..LineBreakParams::default()
            },
            &fm,
        )
        .expect("lay out percentage-spaced mixed-size line");

        assert_eq!(lines.len(), 1);
        assert!((lines[0].height - 25.0).abs() < 0.01);
    }

    #[test]
    fn positive_leading_is_split_and_below_natural_exact_spacing_is_not_clamped() {
        let positive = LayoutLine {
            items: Vec::new(),
            width: 0.0,
            ascent: 10.0,
            descent: 3.0,
            line_gap: 5.0,
            height: 18.0,
            indent_left: 0.0,
            available_width: 100.0,
            is_last: true,
            forced_break_after: None,
        };
        let below_natural = LayoutLine {
            height: 8.0,
            ..positive.clone()
        };

        assert!((positive.baseline_offset() - 12.5).abs() < 0.01);
        assert!((below_natural.height - 8.0).abs() < 0.01);
        assert!((below_natural.baseline_offset() - 10.0).abs() < 0.01);
    }

    #[test]
    fn zero_gap_and_empty_segment_preserve_natural_height_rules() {
        let fm = deterministic_font_manager();
        let zero_gap = make_text_segment("zero", 20.0);
        let mut empty = make_text_segment("", 0.0);
        empty.line_gap = 4.0;

        let zero_gap_line = break_into_lines(
            &[InlineItem::Text(zero_gap)],
            &LineBreakParams::default(),
            &fm,
        )
        .expect("lay out zero-gap line");
        let empty_line =
            break_into_lines(&[InlineItem::Text(empty)], &LineBreakParams::default(), &fm)
                .expect("lay out styled empty line");

        assert!((zero_gap_line[0].height - 13.0).abs() < 0.01);
        assert!((empty_line[0].height - 17.0).abs() < 0.01);
    }

    #[test]
    fn wrap_false_only_breaks_on_an_explicit_break() {
        let fm = deterministic_font_manager();
        let params = LineBreakParams {
            available_width: 100.0,
            wrap: false,
            ..Default::default()
        };

        for forced_break in [
            InlineItem::LineBreak,
            InlineItem::PageBreak,
            InlineItem::ColumnBreak,
        ] {
            let items = vec![
                InlineItem::Text(make_text_segment("one", 80.0)),
                InlineItem::Text(make_text_segment("two", 80.0)),
                forced_break,
                InlineItem::Text(make_text_segment("three", 80.0)),
                InlineItem::Text(make_text_segment("four", 80.0)),
            ];
            let lines = break_into_lines(&items, &params, &fm).unwrap();

            assert_eq!(lines.len(), 2);
            assert!((lines[0].width - 160.0).abs() < 0.01);
            assert!((lines[1].width - 160.0).abs() < 0.01);
        }
    }

    #[test]
    fn staged_image_types_use_media_id_instead_of_embed_id() {
        let media_id = crate::MediaId::from_bytes(b"image");
        let item = inline_to_line_item(&InlineItem::Image {
            width: 10.0,
            height: 20.0,
            media_id,
        });
        let LineItem::Image {
            media_id: actual, ..
        } = item
        else {
            panic!("image should remain an image");
        };
        assert_eq!(actual, media_id);
    }

    #[test]
    fn group_inline_item_breaks_and_positions_like_an_image() {
        use crate::{GroupElement, PositionedElement, Transform};

        let group = GroupElement {
            transform: Transform::IDENTITY,
            clip: None,
            opacity: 1.0,
            effects: Vec::new(),
            children: vec![PositionedElement::FilledRect {
                rect: crate::Rect {
                    x: 2.0,
                    y: 3.0,
                    width: 4.0,
                    height: 5.0,
                },
                color: crate::Color::BLACK,
            }],
        };
        let items = vec![InlineItem::Group {
            width: 80.0,
            height: 40.0,
            baseline: None,
            group: group.clone(),
        }];
        let lines = break_into_lines(
            &items,
            &LineBreakParams {
                available_width: 80.0,
                ..Default::default()
            },
            &deterministic_font_manager(),
        )
        .expect("group line breaking");

        assert_eq!(lines.len(), 1);
        assert_eq!(lines[0].width, 80.0);
        assert_eq!(lines[0].height, 40.0);
        let LineItem::Group {
            width,
            height,
            group: actual,
            ..
        } = &lines[0].items[0]
        else {
            panic!("inline group should remain a group line item");
        };
        assert_eq!((*width, *height), (80.0, 40.0));
        assert_eq!(actual, &group);

        // Equal opaque values must retain distinct producer slots through the
        // actual flush and bidi permutation, including an opaque Figure.
        let fm = deterministic_font_manager();
        let opaque = InlineItem::Group {
            width: 8.0,
            height: 12.0,
            baseline: Some(9.0),
            group: group.clone(),
        };
        let figure = InlineItem::Figure {
            item: Box::new(opaque.clone()),
            alternate_text: "same".into(),
            structure_id: None,
        };
        let input = vec![opaque.clone(), opaque, figure];
        for width in [100.0, 10.0] {
            let params = LineBreakParams {
                available_width: width,
                ..Default::default()
            };
            for direction in [
                None,
                Some(TextDirection::LeftToRight),
                Some(TextDirection::RightToLeft),
            ] {
                let expected = match direction {
                    None => break_into_lines(&input, &params, &fm).unwrap(),
                    Some(direction) => {
                        break_multilingual_into_lines(&input, &params, &fm, direction).unwrap()
                    }
                };
                let (actual, origins) =
                    break_into_lines_with_opaque_origins(&input, &params, &fm, direction).unwrap();
                assert_eq!(
                    format!("{actual:?}"),
                    format!("{expected:?}"),
                    "origin capture must preserve the existing pipeline"
                );
                if width == 100.0 {
                    let order = origins.iter().map(|(_, _, slot)| *slot).collect::<Vec<_>>();
                    assert_eq!(
                        order,
                        if direction == Some(TextDirection::RightToLeft) {
                            vec![2, 1, 0]
                        } else {
                            vec![0, 1, 2]
                        }
                    );
                }
                let mut slots = origins.iter().map(|(_, _, slot)| *slot).collect::<Vec<_>>();
                slots.sort_unstable();
                assert_eq!(slots, vec![0, 1, 2]);
                for (line, item, slot) in origins {
                    assert_eq!(
                        matches!(actual[line].items[item], LineItem::Figure { .. }),
                        slot == 2
                    );
                }
            }
        }
        let figure_image = InlineItem::Figure {
            item: Box::new(InlineItem::Image {
                width: 5.0,
                height: 6.0,
                media_id: crate::MediaId(7),
            }),
            alternate_text: "image".into(),
            structure_id: None,
        };
        let tabbed = vec![
            input[0].clone(),
            InlineItem::Tab,
            figure_image,
            InlineItem::LineBreak,
            input[1].clone(),
        ];
        let params = LineBreakParams {
            available_width: 50.0,
            tab_stops: vec![TabStop {
                pos_pt: 20.0,
                align: TabAlign::Right,
                leader: Some(TabLeader::Dot),
            }],
            ..Default::default()
        };
        for direction in [None, Some(TextDirection::RightToLeft)] {
            let (actual, origins) =
                break_into_lines_with_opaque_origins(&tabbed, &params, &fm, direction).unwrap();
            let expected = match direction {
                None => break_into_lines(&tabbed, &params, &fm).unwrap(),
                Some(direction) => {
                    break_multilingual_into_lines(&tabbed, &params, &fm, direction).unwrap()
                }
            };
            assert_eq!(format!("{actual:?}"), format!("{expected:?}"));
            let mut slots = origins
                .into_iter()
                .map(|(_, _, slot)| slot)
                .collect::<Vec<_>>();
            slots.sort_unstable();
            assert_eq!(slots, vec![0, 2, 4]);
        }
        let (empty, origins) =
            break_into_lines_with_opaque_origins(&[], &LineBreakParams::default(), &fm, None)
                .unwrap();
        assert_eq!(empty.len(), 1);
        assert!(origins.is_empty());
        let mut zero = input[0].clone();
        if let InlineItem::Group {
            width,
            height,
            baseline,
            ..
        } = &mut zero
        {
            *width = 0.0;
            *height = 0.0;
            *baseline = Some(0.0);
        }
        let (_, origins) = break_into_lines_with_opaque_origins(
            &[zero],
            &LineBreakParams::default(),
            &fm,
            Some(TextDirection::Auto),
        )
        .unwrap();
        assert_eq!(origins, vec![(0, 0, 0)]);
    }

    #[test]
    fn baseline_aware_inline_groups_contribute_exact_ascent_and_descent() {
        use crate::{GroupElement, Transform};

        let group = GroupElement {
            transform: Transform::IDENTITY,
            clip: None,
            opacity: 1.0,
            effects: Vec::new(),
            children: Vec::new(),
        };
        let lines = break_into_lines(
            &[
                InlineItem::Group {
                    width: 20.0,
                    height: 18.0,
                    baseline: None,
                    group: group.clone(),
                },
                InlineItem::Group {
                    width: 20.0,
                    height: 18.0,
                    baseline: Some(11.0),
                    group,
                },
            ],
            &LineBreakParams {
                available_width: 100.0,
                ..Default::default()
            },
            &deterministic_font_manager(),
        )
        .expect("group line breaking");

        assert_eq!(lines.len(), 1);
        assert_eq!(lines[0].ascent, 18.0);
        assert_eq!(lines[0].descent, 7.0);
        let LineItem::Group {
            baseline: Some(baseline),
            ..
        } = &lines[0].items[1]
        else {
            panic!("baseline should survive line breaking");
        };
        assert_eq!(*baseline, 11.0);
    }

    #[test]
    fn group_baselines_are_normalized_before_pagination() {
        use crate::{GroupElement, Transform};

        for (height, baseline, expected) in [
            (18.0, Some(-4.0), Some(0.0)),
            (18.0, Some(30.0), Some(18.0)),
            (18.0, Some(f64::NAN), None),
            (-18.0, Some(4.0), Some(0.0)),
            (f64::NAN, Some(4.0), None),
        ] {
            let item = InlineItem::Group {
                width: 20.0,
                height,
                baseline,
                group: GroupElement {
                    transform: Transform::IDENTITY,
                    clip: None,
                    opacity: 1.0,
                    effects: Vec::new(),
                    children: Vec::new(),
                },
            };
            let LineItem::Group { baseline, .. } = inline_to_line_item(&item) else {
                panic!("inline group should remain a group line item");
            };
            assert_eq!(baseline, expected);
        }
    }

    #[test]
    fn fx486_leading_left_tab_preserves_word_space_fit() {
        let mut fm = deterministic_font_manager();
        let line_text = "alpha bravo charlie delta echo foxtrot golf hotel india ";
        let seg = shaped_text_segment(&mut fm, line_text, 0.0);
        let sp_width = shaped_text_segment(&mut fm, " ", 0.0).width;
        let trailing = shaped_text_segment(&mut fm, "NEXTLINE", 0.0);
        let pre = shaped_text_segment(&mut fm, "pre", 0.0);
        let marker = shaped_text_segment(&mut fm, "1.", 0.0);
        // Leading left tab advances to 36pt; text needs ~10% compression across 8 inter-word spaces.
        let tab_stop = 36.0;
        let available_width = tab_stop + (seg.width - sp_width) - 8.0 * sp_width * 0.10;
        let params = LineBreakParams {
            available_width,
            jc: Some(Align::Justify),
            clamp_tabs_past_margin: true,
            tab_stops: vec![TabStop {
                pos_pt: tab_stop,
                align: TabAlign::Left,
                leader: None,
            }],
            ..Default::default()
        };

        let first_text = |lines: Vec<LayoutLine>| -> String {
            lines[0]
                .items
                .iter()
                .filter_map(|item| match item {
                    LineItem::Text(t) => Some(t.text.as_str()),
                    _ => None,
                })
                .collect()
        };

        let word_lines = |items: &[InlineItem], p: &LineBreakParams| {
            break_into_lines_with_opaque_origins(items, p, &fm, None)
                .unwrap()
                .0
        };

        let lines = word_lines(
            &[
                InlineItem::Tab,
                InlineItem::Text(seg.clone()),
                InlineItem::Text(trailing.clone()),
            ],
            &params,
        );
        let line1 = first_text(lines);
        assert!(
            line1.contains("india"),
            "line 1 should keep 'india' after leading left tab, got: {line1:?}"
        );

        // Consecutive leading left tabs also preserve WordSpaceFit.
        let mut two_tab_params = params.clone();
        two_tab_params.available_width = 72.0 + (seg.width - sp_width) - 8.0 * sp_width * 0.10;
        two_tab_params.tab_stops = vec![
            TabStop {
                pos_pt: 36.0,
                align: TabAlign::Left,
                leader: None,
            },
            TabStop {
                pos_pt: 72.0,
                align: TabAlign::Left,
                leader: None,
            },
        ];
        let two_tab_lines = word_lines(
            &[
                InlineItem::Tab,
                InlineItem::Tab,
                InlineItem::Text(seg.clone()),
                InlineItem::Text(trailing.clone()),
            ],
            &two_tab_params,
        );
        assert!(
            first_text(two_tab_lines).contains("india"),
            "consecutive leading left tabs must preserve WordSpaceFit"
        );

        // Leading list marker + leading left tab also preserves WordSpaceFit.
        let marker_lines = word_lines(
            &[
                InlineItem::Marker(marker),
                InlineItem::Tab,
                InlineItem::Text(seg.clone()),
                InlineItem::Text(trailing.clone()),
            ],
            &params,
        );
        assert!(
            first_text(marker_lines).contains("india"),
            "leading marker + left tab must preserve WordSpaceFit"
        );

        // Negative control 0: neutral break_into_lines keeps WordSpaceFit disabled.
        let neutral_lines = break_into_lines(
            &[
                InlineItem::Tab,
                InlineItem::Text(seg.clone()),
                InlineItem::Text(trailing.clone()),
            ],
            &params,
            &fm,
        )
        .unwrap();
        let neutral_line1 = first_text(neutral_lines);
        assert!(
            !neutral_line1.contains("india"),
            "neutral break_into_lines must not compress, got: {neutral_line1:?}"
        );

        // Negative control 1: mid-line tab disables compression.
        let mid_lines = word_lines(
            &[
                InlineItem::Text(pre),
                InlineItem::Tab,
                InlineItem::Text(seg.clone()),
                InlineItem::Text(trailing.clone()),
            ],
            &params,
        );
        let mid_line1 = first_text(mid_lines);
        assert!(
            !mid_line1.contains("india"),
            "mid-line tab must keep WordSpaceFit disabled, got: {mid_line1:?}"
        );

        // Negative control 2: leading right/center/decimal tab disables compression
        // even when available_width overflows by 20% (inside WORD_SPACE_REDUCTION=25%).
        for align in [TabAlign::Right, TabAlign::Center, TabAlign::Decimal] {
            let mut non_left = params.clone();
            non_left.available_width = (seg.width - sp_width) - 8.0 * sp_width * 0.20;
            non_left.tab_stops = vec![TabStop {
                pos_pt: tab_stop,
                align,
                leader: None,
            }];
            let non_left_lines = word_lines(
                &[
                    InlineItem::Tab,
                    InlineItem::Text(seg.clone()),
                    InlineItem::Text(trailing.clone()),
                ],
                &non_left,
            );
            let first = first_text(non_left_lines);
            assert!(
                !first.contains("india"),
                "leading {align:?} tab must not compress, got: {first:?}"
            );
        }

        // Negative control 3: non-justified alignment disables compression.
        let mut left_params = params.clone();
        left_params.jc = Some(Align::Start);
        let left_lines = word_lines(
            &[
                InlineItem::Tab,
                InlineItem::Text(seg.clone()),
                InlineItem::Text(trailing.clone()),
            ],
            &left_params,
        );
        let left_first = first_text(left_lines);
        assert!(
            !left_first.contains("india"),
            "left-aligned leading tab must not compress, got: {left_first:?}"
        );

        // Negative control 4: legacy compatMode (clamp_tabs_past_margin=false) disables compression.
        let mut legacy_params = params;
        legacy_params.clamp_tabs_past_margin = false;
        let legacy_lines = word_lines(
            &[
                InlineItem::Tab,
                InlineItem::Text(seg),
                InlineItem::Text(trailing),
            ],
            &legacy_params,
        );
        let legacy_first = first_text(legacy_lines);
        assert!(
            !legacy_first.contains("india"),
            "legacy compatMode leading tab must not compress, got: {legacy_first:?}"
        );
    }

    #[test]
    fn fx489_word_justified_decision_boundary_enforces_two_to_one_expansion_penalty() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let font_id = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let font_size = 11.0;

        let shape_seg = |text: &str| {
            let shaped = fm.shape_text(font_id, text, font_size).unwrap();
            let metrics = fm.metrics(font_id, font_size).unwrap();
            TextSegment {
                text: text.to_owned(),
                direction: TextDirection::LeftToRight,
                source: None,
                font_id,
                font_size,
                glyph_ids: shaped.glyph_ids,
                advances: shaped.advances,
                width: shaped.width,
                ascent: metrics.ascent,
                descent: metrics.descent,
                line_gap: metrics.line_gap,
                color: Color::BLACK,
                bold: false,
                italic: false,
                underline: None,
                underline_color: None,
                strike: false,
                dstrike: false,
                highlight: None,
                char_border: None,
                horizontal_scale: None,
                baseline_offset: 0.0,
                hyperlink_url: None,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
            }
        };

        let sp_width = shape_seg(" ").width;
        let first_text = |lines: Vec<LayoutLine>| -> String {
            lines[0]
                .items
                .iter()
                .filter_map(|item| match item {
                    LineItem::Text(t) => Some(t.text.as_str()),
                    _ => None,
                })
                .collect()
        };

        // 1. e/c < 2.0 wraps even when compress is well inside the 25% cap.
        // Prefix has 16 inter-word spaces (prev_fit.width = 16 * sp), next word "a"
        // adds 1 space (fit.width = 17 * sp). Choose limit so compress = 14% and
        // expand_without < 1.95 * compress: Word wraps.
        let prefix =
            "one two three four six seven eight nine ten one two three four six seven eight nine";
        let short_word = "a";
        let prefix_w = shape_seg(prefix).width;
        let with_short_w = shape_seg(&format!("{prefix} {short_word}")).width;
        let target_compress = 0.14;
        let limit_wrap = with_short_w - target_compress * (17.0 * sp_width);
        let shortfall_wrap = limit_wrap - prefix_w;
        let expand_wrap = shortfall_wrap / (16.0 * sp_width);
        assert!(
            expand_wrap > 0.0 && expand_wrap < 1.95 * target_compress,
            "sanity: expected e/c < 1.95, got expand={expand_wrap}, compress={target_compress}"
        );
        let wrap_params = LineBreakParams {
            available_width: limit_wrap,
            jc: Some(Align::Justify),
            clamp_tabs_past_margin: true,
            ..Default::default()
        };
        let wrap_seg = shape_seg(&format!("{prefix} {short_word} tail"));
        let (wrap_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(wrap_seg)],
            &wrap_params,
            &fm,
            None,
        )
        .unwrap();
        let wrap_line1 = first_text(wrap_lines);
        assert!(
            !wrap_line1.ends_with(" a") && !wrap_line1.ends_with(" a "),
            "e/c < 2.0 must wrap rather than compress, got: {wrap_line1:?}"
        );

        // 2. Same compress (~14%), longer word so expand_without > 2.1 * compress:
        // Word compresses to fit.
        let long_word = "boundaryword";
        let with_long_w = shape_seg(&format!("{prefix} {long_word}")).width;
        let limit_fit = with_long_w - target_compress * (17.0 * sp_width);
        let shortfall_fit = limit_fit - prefix_w;
        let expand_fit = shortfall_fit / (16.0 * sp_width);
        assert!(
            expand_fit > 2.1 * target_compress,
            "sanity: expected e/c > 2.1, got expand={expand_fit}, compress={target_compress}"
        );
        let fit_params = LineBreakParams {
            available_width: limit_fit,
            jc: Some(Align::Justify),
            clamp_tabs_past_margin: true,
            ..Default::default()
        };
        let fit_seg = shape_seg(&format!("{prefix} {long_word} tail"));
        let (fit_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(fit_seg.clone())],
            &fit_params,
            &fm,
            None,
        )
        .unwrap();
        assert!(
            first_text(fit_lines).contains(long_word),
            "e/c >= 2.0 within 25% cap must compress to fit"
        );

        // 3. Single-word prefix (prev_fit.width == 0) fits within the 25% cap.
        let one_prefix = "AlphaBravo";
        let second_word = "word";
        let pair_w = shape_seg(&format!("{one_prefix} {second_word}")).width;
        let single_params = LineBreakParams {
            available_width: pair_w - 0.20 * sp_width,
            jc: Some(Align::Justify),
            clamp_tabs_past_margin: true,
            ..Default::default()
        };
        let single_seg = shape_seg(&format!("{one_prefix} {second_word} next"));
        let (single_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(single_seg)],
            &single_params,
            &fm,
            None,
        )
        .unwrap();
        assert!(
            first_text(single_lines).contains(second_word),
            "single-word prefix with compress <= 25% must fit"
        );

        // 4. Compression above 25% still wraps even when e/c is very high.
        let over_cap_params = LineBreakParams {
            available_width: pair_w - 0.30 * sp_width,
            jc: Some(Align::Justify),
            clamp_tabs_past_margin: true,
            ..Default::default()
        };
        let over_cap_seg = shape_seg(&format!("{one_prefix} {second_word} next"));
        let (over_cap_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(over_cap_seg)],
            &over_cap_params,
            &fm,
            None,
        )
        .unwrap();
        assert!(
            !first_text(over_cap_lines).contains(second_word),
            "compression above 25% must still wrap"
        );

        // 5. Neutral break_into_lines remains uncompressed.
        let neutral_lines =
            break_into_lines(&[InlineItem::Text(fit_seg)], &fit_params, &fm).unwrap();
        assert!(
            !first_text(neutral_lines).contains(long_word),
            "neutral break_into_lines must never compress"
        );
    }

    #[test]
    fn fx500_adjacent_runs_mid_word_stay_together_across_line_wrap() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let font_id = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let size = 12.0;
        let shape_seg = |text: &str| {
            let shaped = fm.shape_text(font_id, text, size).unwrap();
            let metrics = fm.metrics(font_id, size).unwrap();
            TextSegment {
                text: text.to_string(),
                direction: TextDirection::LeftToRight,
                source: None,
                font_id,
                font_size: size,
                glyph_ids: shaped.glyph_ids,
                advances: shaped.advances,
                width: shaped.width,
                ascent: metrics.ascent,
                descent: metrics.descent,
                line_gap: metrics.line_gap,
                color: Color::BLACK,
                bold: false,
                italic: false,
                underline: None,
                underline_color: None,
                strike: false,
                dstrike: false,
                highlight: None,
                char_border: None,
                horizontal_scale: None,
                baseline_offset: 0.0,
                hyperlink_url: None,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
            }
        };
        let line_texts = |lines: &[LayoutLine]| -> Vec<String> {
            lines
                .iter()
                .map(|line| {
                    line.items
                        .iter()
                        .filter_map(|item| match item {
                            LineItem::Text(seg) => Some(seg.text.as_str()),
                            LineItem::MultilingualText(span) => Some(span.text()),
                            _ => None,
                        })
                        .collect::<String>()
                })
                .collect()
        };

        // 1. Mid-word split ("The app" + "lication") keeps "application" intact.
        let fit_w = shape_seg("The app").width + 4.0;
        let params = LineBreakParams {
            available_width: fit_w,
            ..Default::default()
        };
        let split_lines = break_into_lines(
            &[
                InlineItem::Text(shape_seg("The app")),
                InlineItem::Text(shape_seg("lication")),
            ],
            &params,
            &fm,
        )
        .unwrap();
        let texts = line_texts(&split_lines);
        assert_eq!(
            texts,
            vec!["The ".to_string(), "application".to_string()],
            "mid-word run split must wrap as one whole word"
        );

        // 2. Word + period split ("The word" + ".") keeps the period attached.
        let word_w = shape_seg("The word").width + 0.5;
        let punct_lines = break_into_lines(
            &[
                InlineItem::Text(shape_seg("The word")),
                InlineItem::Text(shape_seg(".")),
            ],
            &LineBreakParams {
                available_width: word_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&punct_lines),
            vec!["The ".to_string(), "word.".to_string()],
            "punctuation in a following run must stay attached to its word"
        );

        // 3. Space at end of run ("The " + "application") still breaks at the space.
        let space_lines = break_into_lines(
            &[
                InlineItem::Text(shape_seg("The ")),
                InlineItem::Text(shape_seg("application")),
            ],
            &params,
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&space_lines),
            vec!["The ".to_string(), "application".to_string()]
        );

        // 4. Medial hyphen at end of run ("re-" + "run" and "0000-" + "0002") still breaks.
        let hyphen_w = shape_seg("re-").width + 2.0;
        let hyphen_lines = break_into_lines(
            &[
                InlineItem::Text(shape_seg("re-")),
                InlineItem::Text(shape_seg("run")),
            ],
            &LineBreakParams {
                available_width: hyphen_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&hyphen_lines),
            vec!["re-".to_string(), "run".to_string()]
        );

        let digit_hyphen_w = shape_seg("0000-").width + 2.0;
        let digit_hyphen_lines = break_into_lines(
            &[
                InlineItem::Text(shape_seg("0000-")),
                InlineItem::Text(shape_seg("0002")),
            ],
            &LineBreakParams {
                available_width: digit_hyphen_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&digit_hyphen_lines),
            vec!["0000-".to_string(), "0002".to_string()]
        );

        // 5. Three-run splits ("The ap" + "pl" + "ication", "re" + "-" + "run", "0000" + "-" + "0002").
        let three_run = break_into_lines(
            &[
                InlineItem::Text(shape_seg("The ap")),
                InlineItem::Text(shape_seg("pl")),
                InlineItem::Text(shape_seg("ication")),
            ],
            &params,
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&three_run),
            vec!["The ".to_string(), "application".to_string()]
        );
        let three_hyphen = break_into_lines(
            &[
                InlineItem::Text(shape_seg("re")),
                InlineItem::Text(shape_seg("-")),
                InlineItem::Text(shape_seg("run")),
            ],
            &LineBreakParams {
                available_width: hyphen_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&three_hyphen),
            vec!["re-".to_string(), "run".to_string()]
        );
        let three_digit_hyphen = break_into_lines(
            &[
                InlineItem::Text(shape_seg("0000")),
                InlineItem::Text(shape_seg("-")),
                InlineItem::Text(shape_seg("0002")),
            ],
            &LineBreakParams {
                available_width: digit_hyphen_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&three_digit_hyphen),
            vec!["0000-".to_string(), "0002".to_string()]
        );

        // 6. Split trailing spaces across runs must split the preceding space
        // so both spaces hang and ink width stays within available_width (D1).
        let split_space_w = shape_seg("Prefix The").width + 0.5;
        let split_space_lines = break_into_lines(
            &[
                InlineItem::Text(shape_seg("Prefix The ")),
                InlineItem::Text(shape_seg(" word")),
            ],
            &LineBreakParams {
                available_width: split_space_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&split_space_lines),
            vec!["Prefix The  ".to_string(), "word".to_string()]
        );
        assert_eq!(split_space_lines[0].hanging_space_counts(), (0, 2));
        let ink_count = split_space_lines[0].items.len() - 2;
        let ink_width: f64 = split_space_lines[0].items[..ink_count]
            .iter()
            .map(|item| match item {
                LineItem::Text(seg) => seg.width,
                _ => 0.0,
            })
            .sum();
        assert!(
            ink_width <= split_space_w + 0.01,
            "ink width {ink_width} must not exceed available width {split_space_w}"
        );

        // 7. Empty text runs between word halves must not split the word (D2).
        let empty_mid = break_into_lines(
            &[
                InlineItem::Text(shape_seg("The app")),
                InlineItem::Text(shape_seg("")),
                InlineItem::Text(shape_seg("lication")),
            ],
            &params,
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&empty_mid),
            vec!["The ".to_string(), "application".to_string()]
        );

        // 8. HyphenatedText across runs must not break mid-word without a hyphen
        // or orphan trailing punctuation, while still hyphenating before space (D3).
        let hyph_split = break_into_lines(
            &[
                InlineItem::HyphenatedText {
                    segment: shape_seg("The app"),
                    language: "en-US".to_string(),
                },
                InlineItem::HyphenatedText {
                    segment: shape_seg("lication"),
                    language: "en-US".to_string(),
                },
            ],
            &params,
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&hyph_split),
            vec!["The ".to_string(), "application".to_string()]
        );
        let hyph_punct_w = shape_seg("The application").width + 0.5;
        let hyph_punct = break_into_lines(
            &[
                InlineItem::HyphenatedText {
                    segment: shape_seg("The application"),
                    language: "en-US".to_string(),
                },
                InlineItem::Text(shape_seg(".")),
            ],
            &LineBreakParams {
                available_width: hyph_punct_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&hyph_punct),
            vec!["The ".to_string(), "application.".to_string()]
        );
        let hyph_space_w = shape_seg("The appli-").width + 2.0;
        let hyph_space = break_into_lines(
            &[
                InlineItem::HyphenatedText {
                    segment: shape_seg("The application"),
                    language: "en-US".to_string(),
                },
                InlineItem::Text(shape_seg(" next")),
            ],
            &LineBreakParams {
                available_width: hyph_space_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert!(
            line_texts(&hyph_space)[0].ends_with('-'),
            "hyphenatable word followed by space run must still hyphenate, got {:?}",
            line_texts(&hyph_space)
        );

        // 9. Inline Group/Image/Marker boundaries keep exact opaque origins.
        let group_item = InlineItem::Group {
            width: 24.0,
            height: 12.0,
            baseline: Some(10.0),
            group: GroupElement {
                transform: crate::Transform::IDENTITY,
                clip: None,
                opacity: 1.0,
                effects: Vec::new(),
                children: Vec::new(),
            },
        };
        let (opaque_lines, origins) = break_into_lines_with_opaque_origins(
            &[
                InlineItem::Text(shape_seg("The app")),
                InlineItem::Text(shape_seg("lication")),
                group_item,
                InlineItem::Text(shape_seg(".")),
            ],
            &LineBreakParams {
                available_width: shape_seg("The application").width + 10.0,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(opaque_lines.len(), 2);
        assert_eq!(origins.len(), 1);
        assert_eq!(
            origins[0].0, 1,
            "group must wrap onto line 1 with its period"
        );
        assert_eq!(origins[0].2, 2, "group input_slot must remain 2");
        assert!(matches!(
            opaque_lines[origins[0].0].items[origins[0].1],
            LineItem::Group { .. }
        ));

        // 10. Non-legacy MultilingualText after legacy text (break, mid-word, space).
        let make_rich = |text: &str, break_after: bool| {
            let base = shape_seg(text);
            let n = base.glyph_ids.len();
            let x_advances = base.advances.clone();
            let clusters = if n == 0 {
                Vec::new()
            } else {
                vec![crate::font::GlyphCluster {
                    glyph_start: 0,
                    glyph_end: n as u32,
                    char_start: 0,
                    char_end: text.chars().count() as u32,
                }]
            };
            MultilingualTextSegment::new(
                base,
                0,
                None,
                crate::font::TextScript::Latin,
                TextDirection::LeftToRight,
                0,
                x_advances,
                vec![0.0; n],
                vec![0.0; n],
                vec![0.0; n],
                clusters,
                break_after,
            )
            .unwrap()
        };
        let rich_after_space = break_into_lines(
            &[
                InlineItem::Text(shape_seg("The ")),
                InlineItem::MultilingualText(make_rich("application", true)),
            ],
            &params,
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&rich_after_space),
            vec!["The ".to_string(), "application".to_string()]
        );
        let rich_mid_word = break_into_lines(
            &[
                InlineItem::Text(shape_seg("The app")),
                InlineItem::MultilingualText(make_rich("lication", true)),
            ],
            &params,
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&rich_mid_word),
            vec!["The ".to_string(), "application".to_string()]
        );
        let rich_space_after_legacy = break_into_lines(
            &[
                InlineItem::Text(shape_seg("Prefix The ")),
                InlineItem::MultilingualText(make_rich(" ", true)),
                InlineItem::Text(shape_seg("word")),
            ],
            &LineBreakParams {
                available_width: split_space_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&rich_space_after_legacy),
            vec!["Prefix The ".to_string(), " word".to_string()]
        );
        assert_eq!(rich_space_after_legacy[0].hanging_space_counts(), (0, 1));

        // 10b. Legacy text followed by non-legacy NBSP stays attached (S1).
        let rich_nbsp = break_into_lines(
            &[
                InlineItem::Text(shape_seg("The 100")),
                InlineItem::MultilingualText(make_rich("\u{00A0}km", true)),
            ],
            &LineBreakParams {
                available_width: shape_seg("The 100").width + 2.0,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&rich_nbsp),
            vec!["The ".to_string(), "100\u{00A0}km".to_string()]
        );

        // 10c. Non-legacy hyphenating MultilingualText word (break_after=false)
        // followed by a space span keeps Liang hyphenation active, while
        // followed by punctuation keeps the punctuation attached (D1/S2).
        let rich_hyph_space = break_into_lines(
            &[
                InlineItem::MultilingualText(make_rich("The ", true)),
                InlineItem::MultilingualText(
                    make_rich("application", false).with_hyphenation_language(Some("en-US".into())),
                ),
                InlineItem::MultilingualText(make_rich(" ", true)),
                InlineItem::MultilingualText(make_rich("next", true)),
            ],
            &LineBreakParams {
                available_width: hyph_space_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert!(
            line_texts(&rich_hyph_space)[0].ends_with('-'),
            "non-legacy hyphenating word followed by space span must still hyphenate, got {:?}",
            line_texts(&rich_hyph_space)
        );
        let rich_hyph_punct = break_into_lines(
            &[
                InlineItem::MultilingualText(make_rich("The ", true)),
                InlineItem::MultilingualText(
                    make_rich("application", false).with_hyphenation_language(Some("en-US".into())),
                ),
                InlineItem::MultilingualText(make_rich(".", true)),
            ],
            &LineBreakParams {
                available_width: hyph_punct_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&rich_hyph_punct),
            vec!["The ".to_string(), "application.".to_string()]
        );

        // 10d. Leading empty non-legacy MultilingualText must not suppress
        // hyphenation on the following non-legacy word (Pass 3 S1).
        let rich_leading_empty_hyph = break_into_lines(
            &[
                InlineItem::MultilingualText(make_rich("", false)),
                InlineItem::MultilingualText(
                    make_rich("application", false).with_hyphenation_language(Some("en-US".into())),
                ),
                InlineItem::MultilingualText(make_rich(" ", true)),
                InlineItem::MultilingualText(make_rich("next", true)),
            ],
            &LineBreakParams {
                available_width: shape_seg("appli-").width + 2.0,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert!(
            line_texts(&rich_leading_empty_hyph)[0].ends_with('-'),
            "leading empty non-legacy span must not suppress hyphenation, got {:?}",
            line_texts(&rich_leading_empty_hyph)
        );

        // 10e. Non-hyphenatable opening punctuation with hyphenation enabled
        // must preserve UAX 14 LB14 (OP SP* x) across space runs (Pass 3 D1).
        let lb14_w = shape_seg("See ( ").width + 1.0;
        let legacy_lb14 = break_into_lines(
            &[
                InlineItem::HyphenatedText {
                    segment: shape_seg("See ("),
                    language: "en-US".to_string(),
                },
                InlineItem::Text(shape_seg(" ")),
                InlineItem::Text(shape_seg("world")),
            ],
            &LineBreakParams {
                available_width: lb14_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&legacy_lb14),
            vec!["See ".to_string(), "( world".to_string()],
            "non-hyphenatable '(' must not flush before space and break LB14"
        );
        let rich_lb14 = break_into_lines(
            &[
                InlineItem::MultilingualText(make_rich("See ", true)),
                InlineItem::MultilingualText(
                    make_rich("(", false).with_hyphenation_language(Some("en-US".into())),
                ),
                InlineItem::MultilingualText(make_rich(" ", false)),
                InlineItem::MultilingualText(make_rich("world", true)),
            ],
            &LineBreakParams {
                available_width: lb14_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&rich_lb14),
            vec!["See ".to_string(), "( world".to_string()],
            "non-legacy '(' with hyphenation must keep LB14 attachment before space"
        );

        // 11. End-to-end NBSP, leading minus, multi-byte UTF-8, Latin-to-CJK,
        // and multi-character UAX 14 left contexts (LB14 OP SP*, LB8 ZW SP*, LB9 CM).
        let nbsp_lines = break_into_lines(
            &[
                InlineItem::Text(shape_seg("The 100")),
                InlineItem::Text(shape_seg("\u{00A0}km")),
            ],
            &LineBreakParams {
                available_width: shape_seg("The 100").width + 2.0,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&nbsp_lines),
            vec!["The ".to_string(), "100\u{00A0}km".to_string()]
        );
        let minus_lines = break_into_lines(
            &[
                InlineItem::Text(shape_seg("The -")),
                InlineItem::Text(shape_seg("500")),
            ],
            &LineBreakParams {
                available_width: shape_seg("The -").width + 2.0,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&minus_lines),
            vec!["The ".to_string(), "-500".to_string()]
        );
        let utf8_lines = break_into_lines(
            &[
                InlineItem::Text(shape_seg("The caf")),
                InlineItem::Text(shape_seg("é")),
            ],
            &LineBreakParams {
                available_width: shape_seg("The caf").width + 1.0,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&utf8_lines),
            vec!["The ".to_string(), "café".to_string()]
        );
        assert_eq!(
            legacy_cross_run_break(&[InlineItem::Text(shape_seg("abc"))], '中', false),
            Some(true)
        );
        assert_eq!(
            legacy_cross_run_break(&[InlineItem::Text(shape_seg("(  "))], 'w', false),
            Some(false),
            "UAX 14 LB14 OP SP* must forbid breaking after spaces following '('"
        );
        assert_eq!(
            legacy_cross_run_break(&[InlineItem::Text(shape_seg("\u{200B}  "))], '.', false),
            Some(true),
            "UAX 14 LB8 ZW SP* must allow breaking before '.'"
        );
        assert_eq!(
            legacy_cross_run_break(
                &[InlineItem::Text(shape_seg("(\u{0301}\u{0302}"))],
                '中',
                false
            ),
            Some(false),
            "UAX 14 LB9/LB14 must keep combining marks attached to '('"
        );

        // 12. Legacy-shaping MultilingualText with hyphenation across runs (S2).
        let legacy_app = shape_seg("The app");
        let legacy_lication = shape_seg("lication");
        let legacy_application = shape_seg("The application");
        let legacy_next = shape_seg(" next");
        let to_legacy_multi = |fm: &mut FontManager, seg: TextSegment| {
            fm.shape_paragraph_with_kerning(
                vec![(seg, None)],
                TextDirection::LeftToRight,
                false,
                &[false],
                true,
            )
            .unwrap()
            .into_iter()
            .map(|span| {
                InlineItem::MultilingualText(span.with_hyphenation_language(Some("en-US".into())))
            })
            .collect::<Vec<_>>()
        };
        let mut legacy_multi_split = to_legacy_multi(&mut fm, legacy_app);
        legacy_multi_split.extend(to_legacy_multi(&mut fm, legacy_lication));
        let legacy_multi_split_lines = break_into_lines(&legacy_multi_split, &params, &fm).unwrap();
        assert_eq!(
            line_texts(&legacy_multi_split_lines),
            vec!["The ".to_string(), "application".to_string()]
        );
        let mut legacy_multi_space = to_legacy_multi(&mut fm, legacy_application);
        legacy_multi_space.push(InlineItem::Text(legacy_next));
        let legacy_multi_space_lines = break_into_lines(
            &legacy_multi_space,
            &LineBreakParams {
                available_width: hyph_space_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert!(
            line_texts(&legacy_multi_space_lines)[0].ends_with('-'),
            "legacy MultilingualText followed by space run must still hyphenate, got {:?}",
            line_texts(&legacy_multi_space_lines)
        );
    }

    #[test]
    fn fx508_space_before_punctuation_and_overlong_uninterrupted_span_wrapping() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let font_id = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let size = 12.0;
        let shape_seg = |text: &str| {
            let shaped = fm.shape_text(font_id, text, size).unwrap();
            let metrics = fm.metrics(font_id, size).unwrap();
            TextSegment {
                text: text.to_string(),
                direction: TextDirection::LeftToRight,
                source: Some(SourceSpan {
                    node: crate::SourceNodeId::new(7).unwrap(),
                    char_start: 0,
                    char_end: text.chars().count() as u32,
                }),
                font_id,
                font_size: size,
                glyph_ids: shaped.glyph_ids,
                advances: shaped.advances,
                width: shaped.width,
                ascent: metrics.ascent,
                descent: metrics.descent,
                line_gap: metrics.line_gap,
                color: Color::BLACK,
                bold: false,
                italic: false,
                underline: None,
                underline_color: None,
                strike: false,
                dstrike: false,
                highlight: None,
                char_border: None,
                horizontal_scale: None,
                baseline_offset: 0.0,
                hyperlink_url: None,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
            }
        };
        let line_texts = |lines: &[LayoutLine]| -> Vec<String> {
            lines
                .iter()
                .map(|line| {
                    line.items
                        .iter()
                        .filter_map(|item| match item {
                            LineItem::Text(seg) => Some(seg.text.as_str()),
                            LineItem::MultilingualText(span) => Some(span.text()),
                            _ => None,
                        })
                        .collect::<String>()
                })
                .collect()
        };

        // 1. Word mode breaks after ASCII space before LB13 punctuation ('/', '.', ')', '!'),
        // while preserving UAX 14 LB7 (ZWSP), LB14 (OP SP* x '/'), LB15 (QU SP* x '('),
        // LB17 (B2 SP* x B2), WJ, consecutive spaces, and neutral break_into_lines LB13.
        assert_eq!(
            legacy_cross_run_break(&[InlineItem::Text(shape_seg("w:ins   "))], '/', true),
            Some(true)
        );
        assert_eq!(
            legacy_cross_run_break(&[InlineItem::Text(shape_seg("w:ins   "))], '/', false),
            Some(false),
            "neutral mode must keep strict UAX 14 LB13"
        );
        assert_eq!(
            legacy_cross_run_break(&[InlineItem::Text(shape_seg("WYSIWYG   "))], '.', true),
            Some(true)
        );
        assert_eq!(
            legacy_cross_run_break(&[InlineItem::Text(shape_seg("underline   "))], ')', true),
            Some(true)
        );
        assert_eq!(
            legacy_cross_run_break(&[InlineItem::Text(shape_seg("hello "))], '\u{200B}', true),
            Some(false),
            "UAX 14 LB7 must forbid breaking before ZWSP even in Word mode"
        );
        assert_eq!(
            legacy_cross_run_break(&[InlineItem::Text(shape_seg("(  "))], '/', true),
            Some(false),
            "UAX 14 LB14 OP SP* must forbid breaking before '/' after '('"
        );
        assert_eq!(
            legacy_cross_run_break(&[InlineItem::Text(shape_seg("(  "))], ')', true),
            Some(false)
        );
        assert_eq!(
            legacy_cross_run_break(&[InlineItem::Text(shape_seg("\" "))], '(', true),
            Some(false),
            "UAX 14 LB15 QU SP* x OP must remain intact"
        );
        assert_eq!(
            legacy_cross_run_break(
                &[InlineItem::Text(shape_seg("\u{2014} "))],
                '\u{2014}',
                true
            ),
            Some(false),
            "UAX 14 LB17 B2 SP* x B2 must remain intact"
        );
        assert_eq!(
            legacy_cross_run_break(&[InlineItem::Text(shape_seg("hello "))], '\u{2060}', true),
            Some(false)
        );
        assert_eq!(
            legacy_cross_run_break(&[InlineItem::Text(shape_seg("hello "))], ' ', true),
            Some(false)
        );

        let slash_w = shape_seg("write w:ins").width + 1.0;
        let (slash_lines, _) = break_into_lines_with_opaque_origins(
            &[
                InlineItem::Text(shape_seg("write ")),
                InlineItem::Text(shape_seg("w:ins   ")),
                InlineItem::Text(shape_seg("/   ")),
                InlineItem::Text(shape_seg("w:del")),
            ],
            &LineBreakParams {
                available_width: slash_w,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(
            line_texts(&slash_lines),
            vec!["write w:ins   ".to_string(), "/   w:del".to_string()],
            "cross-run spaces before '/' must allow breaking after w:ins"
        );

        // Single-run equivalent must break identically in Word mode, while neutral
        // break_into_lines preserves UAX 14 LB13 (keeping "w:ins   /" together).
        let (single_slash_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(shape_seg("write w:ins   /   w:del"))],
            &LineBreakParams {
                available_width: slash_w,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(line_texts(&single_slash_lines), line_texts(&slash_lines));
        let neutral_slash_lines = break_into_lines(
            &[InlineItem::Text(shape_seg("write w:ins   /   w:del"))],
            &LineBreakParams {
                available_width: slash_w,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(
            line_texts(&neutral_slash_lines),
            vec![
                "write ".to_string(),
                "w:ins   /   ".to_string(),
                "w:del".to_string(),
            ],
            "neutral break_into_lines must preserve UAX 14 LB13"
        );

        // Intra-run ZWSP after space must not break before U+200B.
        let (zwsp_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(shape_seg("hello \u{200B}world"))],
            &LineBreakParams {
                available_width: shape_seg("hello").width + 0.5,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert!(
            !line_texts(&zwsp_lines)[1].starts_with('\u{200B}'),
            "LB7 must keep U+200B attached before breaking: {:?}",
            line_texts(&zwsp_lines)
        );

        // 2. Overlong single-run dot leader wraps across multiple lines within limit.
        let dots = ".".repeat(120);
        let dot_limit = shape_seg(&".".repeat(35)).width + 0.5;
        let (dot_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(shape_seg(&dots))],
            &LineBreakParams {
                available_width: dot_limit,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert!(
            dot_lines.len() >= 4,
            "120 dots at 35-dot width must wrap into >= 4 lines, got {}",
            dot_lines.len()
        );
        assert_eq!(line_texts(&dot_lines).concat(), dots);
        for line in &dot_lines {
            assert!(
                line.width <= dot_limit + 0.02,
                "wrapped dot line {} exceeded limit {}",
                line.width,
                dot_limit
            );
        }

        // 3. Cross-run overlong word ("GDP" + "Block") in a narrow cell wraps character-by-character
        // and preserves contiguous source spans.
        let narrow_w = shape_seg("GDPB").width + 0.5;
        let (cell_lines, _) = break_into_lines_with_opaque_origins(
            &[
                InlineItem::Text(shape_seg("GDP")),
                InlineItem::Text(shape_seg("Block")),
            ],
            &LineBreakParams {
                available_width: narrow_w,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(
            line_texts(&cell_lines),
            vec!["GDPB".to_string(), "lock".to_string()],
            "cross-run overlong cell word must wrap at exact fitting character"
        );
        let second_seg = match &cell_lines[1].items[0] {
            LineItem::Text(seg) => seg,
            other => panic!("expected Text segment, got {other:?}"),
        };
        assert_eq!(
            second_seg.source,
            Some(SourceSpan {
                node: crate::SourceNodeId::new(7).unwrap(),
                char_start: 1,
                char_end: 5,
            })
        );

        // 4. Ultra-narrow limit (< 1 glyph width) terminates at 1 grapheme cluster per line,
        // keeps trailing hanging spaces attached (no blank space-only line), keeps combining
        // marks attached, and never emits a zero-char remainder line for trailing empty runs.
        let (tiny_lines, _) = break_into_lines_with_opaque_origins(
            &[
                InlineItem::Text(shape_seg("ABCD")),
                InlineItem::Text(shape_seg("")),
            ],
            &LineBreakParams {
                available_width: 0.5,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(line_texts(&tiny_lines), vec!["A", "B", "C", "D"]);

        let (hang_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(shape_seg("W next"))],
            &LineBreakParams {
                available_width: 2.0,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(
            line_texts(&hang_lines),
            vec!["W ", "n", "e", "x", "t"],
            "trailing hanging space must not split onto a spurious blank line"
        );

        let (cluster_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(shape_seg("e\u{0301}x"))],
            &LineBreakParams {
                available_width: 0.5,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(
            line_texts(&cluster_lines),
            vec!["e\u{0301}", "x"],
            "combining mark must stay attached to its base character"
        );

        // Field / note segments must never be character-split.
        let mut field_seg = shape_seg("OVERLONGFIELD");
        field_seg.field_kind = Some(FieldKind::Page);
        let (field_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(field_seg)],
            &LineBreakParams {
                available_width: 10.0,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(line_texts(&field_lines), vec!["OVERLONGFIELD"]);

        // Hyphenated overlong fallback on a narrow first line preserves remaining
        // hyphenation break points for wider continuation lines (S2).
        let hyph_word = shape_seg("internationalization");
        let narrow_first = shape_seg("in").width + 0.5;
        let cont_w = shape_seg("ternation-").width + 1.0;
        let (hyph_fallback_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::HyphenatedText {
                segment: hyph_word,
                language: "en-US".to_owned(),
            }],
            &LineBreakParams {
                available_width: cont_w,
                ind_first_line: cont_w - narrow_first,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert!(
            hyph_fallback_lines.len() >= 3 && line_texts(&hyph_fallback_lines)[1].ends_with('-'),
            "continuation line after overlong first-line split must still hyphenate: {:?}",
            line_texts(&hyph_fallback_lines)
        );

        // Interior empty run between non-empty runs must not abort overlong wrapping (D1).
        let (interior_empty_lines, _) = break_into_lines_with_opaque_origins(
            &[
                InlineItem::Text(shape_seg("GDP")),
                InlineItem::Text(shape_seg("")),
                InlineItem::Text(shape_seg("Block")),
            ],
            &LineBreakParams {
                available_width: narrow_w,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(
            line_texts(&interior_empty_lines),
            vec!["GDPB".to_string(), "lock".to_string()],
            "interior empty run must not prevent overlong character wrapping"
        );

        // 5. Float-narrowed sliver must NOT character-split (paginator clears below obstacle).
        let (sliver_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(shape_seg("UnbreakableWord"))],
            &LineBreakParams {
                available_width: 200.0,
                line_prefix_widths: vec![170.0],
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(line_texts(&sliver_lines), vec!["UnbreakableWord"]);

        // 6. wrap=false and neutral break_into_lines remain unsplit.
        let (nowrap_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(shape_seg(&dots))],
            &LineBreakParams {
                available_width: dot_limit,
                wrap: false,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(nowrap_lines.len(), 1);
        let neutral_lines = break_into_lines(
            &[InlineItem::Text(shape_seg(&dots))],
            &LineBreakParams {
                available_width: dot_limit,
                ..Default::default()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(neutral_lines.len(), 1);

        // 7. Legacy-shaped MultilingualText wraps cleanly via direct slicing (S1/S3),
        // while complex-shaped MultilingualText stays unsplit.
        let legacy_dots_seg = shape_seg(&dots);
        let complex_token_seg = shape_seg("UninterruptedComplexToken");
        let legacy_multi: Vec<InlineItem> = fm
            .shape_paragraph_with_kerning(
                vec![(legacy_dots_seg, None)],
                TextDirection::LeftToRight,
                false,
                &[false],
                true,
            )
            .unwrap()
            .into_iter()
            .map(InlineItem::MultilingualText)
            .collect();
        assert!(can_slice_item_directly(&legacy_multi[0]));
        let (legacy_multi_lines, _) = break_into_lines_with_opaque_origins(
            &legacy_multi,
            &LineBreakParams {
                available_width: dot_limit,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert!(
            legacy_multi_lines.len() >= 4 && line_texts(&legacy_multi_lines).concat() == dots,
            "legacy MultilingualText overlong dots must wrap cleanly: {:?}",
            line_texts(&legacy_multi_lines)
        );

        let complex_multi: Vec<InlineItem> = fm
            .shape_multilingual_paragraph(
                vec![(complex_token_seg, None)],
                TextDirection::LeftToRight,
                false,
            )
            .unwrap()
            .into_iter()
            .map(InlineItem::MultilingualText)
            .collect();
        let (complex_lines, _) = break_into_lines_with_opaque_origins(
            &complex_multi,
            &LineBreakParams {
                available_width: 20.0,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(
            line_texts(&complex_lines),
            vec!["UninterruptedComplexToken".to_string()],
            "non-legacy MultilingualText must not be character-split"
        );
    }

    #[test]
    fn fx517_positional_tab_aligns_against_margin_and_indent_with_leader_and_wrap() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let params = LineBreakParams {
            available_width: 400.0,
            ind_left: 40.0,
            ind_right: 20.0,
            ..Default::default()
        };

        // Right-aligned positional tab relative to margin (400 pt) with dot leader.
        let left = shaped_text_segment(&mut fm, "Left", 0.0);
        let right = shaped_text_segment(&mut fm, "Right", 0.0);
        let right_w = right.width;
        let items = [
            InlineItem::Text(left.clone()),
            InlineItem::PositionalTab {
                align: TabAlign::Right,
                relative_to_margin: true,
                leader: Some(TabLeader::Dot),
            },
            InlineItem::Text(right.clone()),
        ];
        let lines = break_into_lines(&items, &params, &fm).unwrap();
        assert_eq!(lines.len(), 1);
        let LineItem::Tab {
            width,
            leader,
            align,
            ..
        } = &lines[0].items[1]
        else {
            panic!("expected resolved tab item");
        };
        assert_eq!(*align, TabAlign::Right);
        assert!(leader.is_some(), "dot leader must be shaped");
        // Line starts at ind_left (40), ends at margin (400): 40 + left.width + width + right_w == 400.
        assert!(
            (40.0 + left.width + width + right_w - 400.0).abs() < 0.25,
            "margin-right ptab must align right text flush with 400pt margin"
        );

        // Center-aligned positional tab relative to indent ([40, 380] -> center 210).
        let mid = shaped_text_segment(&mut fm, "Mid", 0.0);
        let mid_w = mid.width;
        let center_items = [
            InlineItem::PositionalTab {
                align: TabAlign::Center,
                relative_to_margin: false,
                leader: None,
            },
            InlineItem::Text(mid),
        ];
        let center_lines = break_into_lines(&center_items, &params, &fm).unwrap();
        assert_eq!(center_lines.len(), 1);
        let LineItem::Tab { width: cw, .. } = &center_lines[0].items[0] else {
            panic!("expected center tab");
        };
        assert!(
            (40.0 + cw + mid_w * 0.5 - 210.0).abs() < 0.25,
            "indent-center ptab must center at (40+380)/2 = 210pt"
        );

        // When cursor is already past the positional stop, ptab wraps to a new line
        // and centers the following text on line 2 at the margin center (200pt).
        let wide = shaped_text_segment(&mut fm, &"W".repeat(45), 0.0);
        let wrap_items = [
            InlineItem::Text(wide),
            InlineItem::PositionalTab {
                align: TabAlign::Center,
                relative_to_margin: true,
                leader: None,
            },
            InlineItem::Text(right.clone()),
        ];
        let wrapped = break_into_lines(&wrap_items, &params, &fm).unwrap();
        assert_eq!(
            wrapped.len(),
            2,
            "ptab past its target position must wrap to the next line"
        );
        let LineItem::Tab { width: l2_w, .. } = &wrapped[1].items[0] else {
            panic!("expected wrapped ptab on line 2");
        };
        assert!(
            (40.0 + l2_w + right_w * 0.5 - 200.0).abs() < 0.25,
            "wrapped margin-center ptab must center at 200pt on line 2"
        );

        // Signed negative ind_left and Left alignment: indent range is [-20, 380],
        // so indent-center is 180pt and indent-left starts at -20pt.
        let neg_params = LineBreakParams {
            available_width: 400.0,
            ind_left: -20.0,
            ind_right: 20.0,
            ..Default::default()
        };
        let neg_center = break_into_lines(
            &[
                InlineItem::PositionalTab {
                    align: TabAlign::Center,
                    relative_to_margin: false,
                    leader: None,
                },
                InlineItem::Text(right.clone()),
            ],
            &neg_params,
            &fm,
        )
        .unwrap();
        assert_eq!(neg_center.len(), 1);
        let LineItem::Tab { width: nc_w, .. } = &neg_center[0].items[0] else {
            panic!("expected negative-indent center tab");
        };
        assert!(
            (-20.0 + nc_w + right_w * 0.5 - 180.0).abs() < 0.25,
            "signed negative ind_left=-20 must center indent ptab at (-20+380)/2 = 180pt"
        );
        let neg_left = break_into_lines(
            &[
                InlineItem::PositionalTab {
                    align: TabAlign::Left,
                    relative_to_margin: false,
                    leader: None,
                },
                InlineItem::Text(right),
            ],
            &neg_params,
            &fm,
        )
        .unwrap();
        assert_eq!(neg_left.len(), 1);
        let LineItem::Tab {
            width: nl_w,
            align: nl_align,
            ..
        } = &neg_left[0].items[0]
        else {
            panic!("expected left positional tab");
        };
        assert_eq!(*nl_align, TabAlign::Left);
        assert!(
            nl_w.abs() < 0.25,
            "left indent ptab at line start (-20pt) must stay at -20pt (width 0), got {nl_w}"
        );
    }

    #[test]
    fn fx530_break_overlong_words_false_preserves_unbreakable_word_width() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let font_id = fm.resolve_font(None, false, false).unwrap();
        let shaped = fm.shape_text(font_id, "Unbreakable word", 10.0).unwrap();
        let metrics = fm.metrics(font_id, 10.0).unwrap();
        let seg = TextSegment {
            text: "Unbreakable word".to_owned(),
            direction: TextDirection::Auto,
            source: None,
            font_id,
            font_size: 10.0,
            glyph_ids: shaped.glyph_ids,
            advances: shaped.advances,
            width: shaped.width,
            ascent: metrics.ascent,
            descent: metrics.descent,
            line_gap: metrics.line_gap,
            color: Color::BLACK,
            bold: false,
            italic: false,
            underline: None,
            underline_color: None,
            strike: false,
            dstrike: false,
            highlight: None,
            char_border: None,
            horizontal_scale: None,
            baseline_offset: 0.0,
            hyperlink_url: None,
            field_kind: None,
            field_source: None,
            note: None,
            note_reference_source: None,
        };
        let word_w = fm.shape_text(font_id, "Unbreakable", 10.0).unwrap().width;

        // With break_overlong_words=false at 1.0pt (autofit minimum trial),
        // whitespace still breaks between words while "Unbreakable" stays whole.
        let min_params = LineBreakParams {
            available_width: 1.0,
            break_overlong_words: false,
            ..Default::default()
        };
        let (min_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(seg.clone())],
            &min_params,
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(min_lines.len(), 2, "must break only at whitespace");
        assert!(
            min_lines[0].width >= word_w - 0.1,
            "longest line must keep full word width >= {word_w:.2}, got {:.2}",
            min_lines[0].width
        );
        let LineItem::Text(first_seg) = &min_lines[0].items[0] else {
            panic!("expected text line item");
        };
        assert_eq!(first_seg.text.trim_end(), "Unbreakable");

        // Negative control: break_overlong_words=true splits character-by-character.
        let split_params = LineBreakParams {
            available_width: 1.0,
            break_overlong_words: true,
            ..Default::default()
        };
        let (split_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(seg.clone())],
            &split_params,
            &fm,
            None,
        )
        .unwrap();
        assert!(
            split_lines.len() > 10 && split_lines[0].width < word_w * 0.3,
            "default break_overlong_words=true must split overlong word into single-glyph lines"
        );

        // Hyphenated path (BreakableSegment::Hyphenated): break_overlong_words=false
        // keeps the unbreakable token intact when no hyphenation point fits 1.0pt,
        // while break_overlong_words=true splits character-by-character.
        let hyph_item = InlineItem::HyphenatedText {
            segment: seg,
            language: "en-US".to_owned(),
        };
        let (hyph_min, _) = break_into_lines_with_opaque_origins(
            std::slice::from_ref(&hyph_item),
            &min_params,
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(
            hyph_min.len(),
            2,
            "hyphenated path must keep word intact at 1pt when break_overlong_words=false"
        );
        assert!(
            hyph_min[0].width >= word_w - 0.1,
            "hyphenated line 0 must keep full word width >= {word_w:.2}, got {:.2}",
            hyph_min[0].width
        );
        let (hyph_split, _) =
            break_into_lines_with_opaque_origins(&[hyph_item], &split_params, &fm, None).unwrap();
        assert!(
            hyph_split.len() > 10 && hyph_split[0].width < word_w * 0.3,
            "hyphenated path with break_overlong_words=true must split overlong word"
        );
    }

    #[test]
    fn fx532_line_break_clear_records_forced_break_kind() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let font_id = fm.resolve_font(None, false, false).unwrap();
        let make_text = |s: &str| {
            let shaped = fm.shape_text(font_id, s, 12.0).unwrap();
            let metrics = fm.metrics(font_id, 12.0).unwrap();
            InlineItem::Text(TextSegment {
                text: s.to_owned(),
                direction: TextDirection::Auto,
                source: None,
                font_id,
                font_size: 12.0,
                glyph_ids: shaped.glyph_ids,
                advances: shaped.advances,
                width: shaped.width,
                ascent: metrics.ascent,
                descent: metrics.descent,
                line_gap: metrics.line_gap,
                color: Color::BLACK,
                bold: false,
                italic: false,
                underline: None,
                underline_color: None,
                strike: false,
                dstrike: false,
                highlight: None,
                char_border: None,
                horizontal_scale: None,
                baseline_offset: 0.0,
                hyperlink_url: None,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
            })
        };
        let params = LineBreakParams {
            available_width: 200.0,
            jc: Some(Align::Justify),
            ..LineBreakParams::default()
        };
        for clear in [BreakClear::Left, BreakClear::Right, BreakClear::All] {
            let items = vec![
                make_text("Before clear"),
                InlineItem::LineBreakClear(clear),
                make_text("After"),
            ];
            let lines = break_into_lines(&items, &params, &fm).unwrap();
            assert_eq!(lines.len(), 2);
            assert_eq!(
                lines[0].forced_break_after,
                Some(ForcedBreakKind::LineClear(clear))
            );
            assert!(
                lines[0].is_last,
                "clearing text-wrapping break must mark the preceding line as non-justified (is_last)"
            );
            assert_eq!(lines[1].forced_break_after, None);
        }
        // Negative control: plain Shift+Enter LineBreak keeps is_last = false so justified lines stretch.
        let plain_items = vec![
            make_text("Before plain"),
            InlineItem::LineBreak,
            make_text("After"),
        ];
        let plain_lines = break_into_lines(&plain_items, &params, &fm).unwrap();
        assert_eq!(plain_lines.len(), 2);
        assert_eq!(
            plain_lines[0].forced_break_after,
            Some(ForcedBreakKind::Line)
        );
        assert!(!plain_lines[0].is_last);
    }

    #[test]
    fn fx533_rtl_first_line_and_hanging_indents_preserve_visual_left_indent() {
        let mut fm = deterministic_font_manager();
        let items = vec![InlineItem::Text(shaped_text_segment(&mut fm, "Alpha", 0.0))];

        let first_line_rtl = LineBreakParams {
            available_width: 400.0,
            ind_left: 20.0,
            ind_right: 10.0,
            ind_first_line: 36.0,
            rtl_indents: true,
            ..LineBreakParams::default()
        };
        let (rtl_lines, _) = break_into_lines_with_opaque_origins(
            &items,
            &first_line_rtl,
            &fm,
            Some(TextDirection::RightToLeft),
        )
        .unwrap();
        assert!((rtl_lines[0].indent_left - 20.0).abs() < 0.01);
        assert!((rtl_lines[0].available_width - 334.0).abs() < 0.01);

        // Negative control: inferred RTL (rtl_indents = false) keeps left-side firstLine indent.
        let first_line_inferred = LineBreakParams {
            rtl_indents: false,
            ..first_line_rtl.clone()
        };
        let (inferred_lines, _) = break_into_lines_with_opaque_origins(
            &items,
            &first_line_inferred,
            &fm,
            Some(TextDirection::RightToLeft),
        )
        .unwrap();
        assert!((inferred_lines[0].indent_left - 56.0).abs() < 0.01);
        assert!((inferred_lines[0].available_width - 334.0).abs() < 0.01);

        let hanging_rtl = LineBreakParams {
            available_width: 400.0,
            ind_left: 50.0,
            ind_right: 10.0,
            ind_hanging: 30.0,
            rtl_indents: true,
            ..LineBreakParams::default()
        };
        let (rtl_hang, _) = break_into_lines_with_opaque_origins(
            &items,
            &hanging_rtl,
            &fm,
            Some(TextDirection::RightToLeft),
        )
        .unwrap();
        assert!((rtl_hang[0].indent_left - 50.0).abs() < 0.01);
        assert!((rtl_hang[0].available_width - 370.0).abs() < 0.01);

        let hanging_ltr = LineBreakParams {
            rtl_indents: false,
            ..hanging_rtl
        };
        let (ltr_hang, _) = break_into_lines_with_opaque_origins(
            &items,
            &hanging_ltr,
            &fm,
            Some(TextDirection::LeftToRight),
        )
        .unwrap();
        assert!((ltr_hang[0].indent_left - 20.0).abs() < 0.01);
        assert!((ltr_hang[0].available_width - 370.0).abs() < 0.01);
    }

    #[test]
    fn fx538_trailing_default_tab_at_right_margin_stays_on_line_without_phantom_break() {
        let mut fm = deterministic_font_manager();
        let params = LineBreakParams {
            available_width: 468.0, // exact multiple: 13 * 36.0pt
            default_tab_interval_pt: 36.0,
            clamp_tabs_past_margin: true,
            ..Default::default()
        };

        // 1. Label + 12 default tabs land at exact 468.0pt right margin -> stays on 1 line.
        let mut exact = vec![text_item("Name:", 40.0)];
        for _ in 0..12 {
            exact.push(InlineItem::Tab);
        }
        let lines = break_into_lines(&exact, &params, &fm).unwrap();
        assert_eq!(
            lines.len(),
            1,
            "trailing default tab landing at exact 468pt right margin must not spawn a blank line"
        );

        // 2. Trailing shaped space after the final margin-reaching tab also stays on 1 line.
        let mut with_space = exact.clone();
        with_space.push(InlineItem::Text(shaped_text_segment(&mut fm, " ", 0.0)));
        let lines_space = break_into_lines(&with_space, &params, &fm).unwrap();
        assert_eq!(
            lines_space.len(),
            1,
            "trailing space after margin-reaching default tab must not spawn a blank line"
        );

        // 3. One MORE tab pushes past 468.0pt (to 504.0pt) -> wraps to line 2.
        let mut past = exact.clone();
        past.push(InlineItem::Tab);
        let lines_past = break_into_lines(&past, &params, &fm).unwrap();
        assert_eq!(
            lines_past.len(),
            2,
            "extra default tab past right margin must still wrap to line 2"
        );

        // 4. Non-whitespace text after the margin-reaching tab wraps to line 2.
        let mut with_text = exact.clone();
        with_text.push(text_item("Next", 25.0));
        let lines_text = break_into_lines(&with_text, &params, &fm).unwrap();
        assert_eq!(
            lines_text.len(),
            2,
            "non-whitespace text after margin-reaching default tab must wrap to line 2"
        );

        // 5. Non-hanging NBSP (`\u{00A0}`) after the margin-reaching default tab is
        //    non-hanging content, so the tab wraps together with it instead of stranding.
        let mut with_nbsp = exact;
        with_nbsp.push(InlineItem::Text(shaped_text_segment(
            &mut fm, "\u{00A0}", 0.0,
        )));
        let lines_nbsp = break_into_lines(&with_nbsp, &params, &fm).unwrap();
        assert_eq!(
            lines_nbsp.len(),
            2,
            "trailing NBSP after margin-reaching default tab must wrap with the tab"
        );
        assert!(
            matches!(lines_nbsp[1].items.first(), Some(LineItem::Tab { .. })),
            "line 2 must start with the wrapped tab before the NBSP"
        );

        // 6. Clamped explicit left stop past the right margin still wraps when trailing
        //    or repeated (explicit stops are never collapsed as trailing default tabs).
        let explicit_params = LineBreakParams {
            available_width: 468.0,
            default_tab_interval_pt: 36.0,
            clamp_tabs_past_margin: true,
            tab_stops: vec![TabStop {
                pos_pt: 500.0,
                align: TabAlign::Left,
                leader: Some(TabLeader::None),
            }],
            ..Default::default()
        };
        let explicit_trailing = vec![text_item("Name:", 40.0), InlineItem::Tab, InlineItem::Tab];
        let lines_explicit = break_into_lines(&explicit_trailing, &explicit_params, &fm).unwrap();
        assert!(
            lines_explicit.len() >= 2,
            "clamped explicit left tab past margin must keep wrapping"
        );

        // 7. Explicit left stop at `available_width` with following text wraps to 3 lines.
        let explicit_at_margin = LineBreakParams {
            available_width: 468.0,
            default_tab_interval_pt: 36.0,
            clamp_tabs_past_margin: true,
            tab_stops: vec![TabStop {
                pos_pt: 468.0,
                align: TabAlign::Left,
                leader: Some(TabLeader::None),
            }],
            ..Default::default()
        };
        let lines_three = break_into_lines(
            &[
                text_item("Name:", 40.0),
                InlineItem::Tab,
                text_item("Next", 25.0),
            ],
            &explicit_at_margin,
            &fm,
        )
        .unwrap();
        assert_eq!(
            lines_three.len(),
            3,
            "explicit left stop at available_width with following text must produce 3 lines"
        );
    }

    #[test]
    fn fx539_styled_tab_preserves_decoration_through_left_and_right_tabs() {
        let mut fm = deterministic_font_manager();
        let font_id = fm.resolve_font(Some("Carlito"), false, false).unwrap();
        let dec = TabDecoration {
            font_id,
            font_size: 11.0,
            ascent: 8.5,
            descent: 2.5,
            color: Color::from_hex("112233"),
            underline: Some(Underline::Single),
            underline_color: None,
            strike: false,
            dstrike: false,
            baseline_offset: 0.0,
        };
        let params = LineBreakParams {
            available_width: 400.0,
            tab_stops: vec![
                TabStop {
                    pos_pt: 150.0,
                    align: TabAlign::Left,
                    leader: None,
                },
                TabStop {
                    pos_pt: 380.0,
                    align: TabAlign::Right,
                    leader: None,
                },
            ],
            ..Default::default()
        };
        let items = vec![
            text_item("Name:", 35.0),
            InlineItem::StyledTab(dec),
            text_item("Date:", 30.0),
            InlineItem::StyledTab(dec),
            text_item("2026", 25.0),
        ];
        let lines = break_into_lines(&items, &params, &fm).unwrap();
        assert_eq!(lines.len(), 1);
        let tabs: Vec<_> = lines[0]
            .items
            .iter()
            .filter_map(|item| match item {
                LineItem::Tab {
                    width,
                    align,
                    decoration,
                    ..
                } => Some((*width, *align, *decoration)),
                _ => None,
            })
            .collect();
        assert_eq!(tabs.len(), 2);
        assert_eq!(tabs[0].1, TabAlign::Left);
        assert!(tabs[0].0 > 100.0);
        assert_eq!(tabs[0].2, Some(dec));
        assert_eq!(tabs[1].1, TabAlign::Right);
        assert!(tabs[1].0 > 100.0);
        assert_eq!(tabs[1].2, Some(dec));

        // Trailing styled default tab landing at exact right margin stays on 1 line
        // with its TabDecoration preserved.
        let trailing_params = LineBreakParams {
            available_width: 468.0,
            default_tab_interval_pt: 36.0,
            clamp_tabs_past_margin: true,
            ..Default::default()
        };
        let mut trailing_items = vec![text_item("Name:", 40.0)];
        for _ in 0..12 {
            trailing_items.push(InlineItem::StyledTab(dec));
        }
        let trailing_lines = break_into_lines(&trailing_items, &trailing_params, &fm).unwrap();
        assert_eq!(trailing_lines.len(), 1);
        let Some(LineItem::Tab { decoration, .. }) = trailing_lines[0].items.last() else {
            panic!("expected trailing styled tab on line 1");
        };
        assert_eq!(*decoration, Some(dec));
    }

    #[test]
    fn fx554_multi_word_horizontal_scale_preserves_scaled_width_and_wrapping() {
        let mut fm = FontManager::new_deterministic().expect("bundled fonts");
        let font_id = fm.resolve_font(None, false, false).expect("default font");
        let metrics = fm.metrics(font_id, 12.0).expect("metrics");
        let text = "Hello world today";
        let base_shaped = fm.shape_text(font_id, text, 12.0).expect("shape");

        let make_seg = |scale: Option<f64>| {
            let sx = scale.unwrap_or(1.0);
            TextSegment {
                text: text.to_owned(),
                direction: TextDirection::LeftToRight,
                source: None,
                font_id,
                font_size: 12.0,
                glyph_ids: base_shaped.glyph_ids.clone(),
                advances: base_shaped.advances.iter().map(|a| a * sx).collect(),
                width: base_shaped.width * sx,
                ascent: metrics.ascent,
                descent: metrics.descent,
                line_gap: 0.0,
                color: Color::BLACK,
                bold: false,
                italic: false,
                underline: None,
                underline_color: None,
                strike: false,
                dstrike: false,
                highlight: None,
                char_border: None,
                horizontal_scale: scale,
                baseline_offset: 0.0,
                hyperlink_url: None,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
            }
        };

        let params = LineBreakParams {
            available_width: 600.0,
            ..Default::default()
        };
        let line_width = |scale: Option<f64>| -> f64 {
            let lines = break_into_lines(&[InlineItem::Text(make_seg(scale))], &params, &fm)
                .expect("break");
            assert_eq!(lines.len(), 1);
            lines[0].items.iter().map(LineItem::width).sum()
        };

        let w100 = line_width(None);
        let w50 = line_width(Some(0.5));
        let w200 = line_width(Some(2.0));
        assert!(
            (w50 - w100 * 0.5).abs() < 0.25,
            "multi-word 50% horizontal scale must halve width (not collapse to 0): w100={w100} w50={w50}"
        );
        assert!(
            (w200 - w100 * 2.0).abs() < 0.25,
            "multi-word 200% horizontal scale must double width (not triple): w100={w100} w200={w200}"
        );
    }

    #[test]
    fn fx557_list_tab_replaces_hanging_stop_without_leaking_to_body_tabs() {
        let mut fm = FontManager::new_deterministic().expect("fm");
        let font_id = fm.resolve_font(None, false, false).expect("font");
        let make_seg = |text: &str| -> TextSegment {
            let shaped = fm.shape_text(font_id, text, 12.0).expect("shape");
            let metrics = fm.metrics(font_id, 12.0).expect("metrics");
            TextSegment {
                text: text.to_owned(),
                direction: TextDirection::LeftToRight,
                source: None,
                font_id,
                font_size: 12.0,
                glyph_ids: shaped.glyph_ids,
                advances: shaped.advances,
                width: shaped.width,
                ascent: metrics.ascent,
                descent: metrics.descent,
                line_gap: 0.0,
                color: Color::BLACK,
                bold: false,
                italic: false,
                underline: None,
                underline_color: None,
                strike: false,
                dstrike: false,
                highlight: None,
                char_border: None,
                horizontal_scale: None,
                baseline_offset: 0.0,
                hyperlink_url: None,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
            }
        };

        // 1. list_tab_stop (54pt) > ind_left (36pt): ListTab jumps to 54pt (replacing
        //    the implicit 36pt hanging stop), while a subsequent body Tab does not see 54pt.
        let params = LineBreakParams {
            available_width: 468.0,
            ind_left: 36.0,
            ind_hanging: 18.0,
            default_tab_interval_pt: 36.0,
            ..Default::default()
        };
        let marker = make_seg("1.");
        let body_a = make_seg("A");
        let body_b = make_seg("B");
        let lines = break_into_lines(
            &[
                InlineItem::Marker(marker.clone()),
                InlineItem::ListTab {
                    stop_pt: Some(54.0),
                    decoration: None,
                },
                InlineItem::Text(body_a.clone()),
                InlineItem::Tab,
                InlineItem::Text(body_b),
            ],
            &params,
            &fm,
        )
        .expect("break");
        assert_eq!(lines.len(), 1);
        let tab_widths: Vec<f64> = lines[0]
            .items
            .iter()
            .filter_map(|item| match item {
                LineItem::Tab { width, .. } => Some(*width),
                _ => None,
            })
            .collect();
        assert_eq!(tab_widths.len(), 2);
        // Line 0 starts at ind_left - ind_hanging = 18pt; marker + ListTab reaches 54pt.
        let expected_list_tab = 54.0 - (18.0 + marker.width);
        assert!(
            (tab_widths[0] - expected_list_tab).abs() < 0.05,
            "ListTab must jump to list_tab_stop=54pt (width={expected_list_tab:.2}), got {:.2}",
            tab_widths[0]
        );
        // Body Tab after A starts at 54 + body_a.width and jumps to next default stop (72pt).
        let expected_body_tab = 72.0 - (54.0 + body_a.width);
        assert!(
            (tab_widths[1] - expected_body_tab).abs() < 0.05,
            "Body Tab must ignore list_tab_stop and jump to 72pt (width={expected_body_tab:.2}), got {:.2}",
            tab_widths[1]
        );

        // 2. list_tab_stop (30pt) < ind_left (36pt) and > x (~27pt): ListTab lands at 30pt,
        //    while body InlineItem::Tab without ListTab still uses hanging ind_left=36pt.
        let near_lines = break_into_lines(
            &[
                InlineItem::Marker(marker.clone()),
                InlineItem::ListTab {
                    stop_pt: Some(30.0),
                    decoration: None,
                },
                InlineItem::Text(make_seg("X")),
            ],
            &params,
            &fm,
        )
        .expect("break near");
        let near_tab = near_lines[0]
            .items
            .iter()
            .find_map(|item| match item {
                LineItem::Tab { width, .. } => Some(*width),
                _ => None,
            })
            .expect("near list tab");
        assert!(
            (18.0 + marker.width + near_tab - 30.0).abs() < 0.05,
            "ListTab with pos < ind_left must land at 30pt, got {:.2}",
            18.0 + marker.width + near_tab
        );

        // 3. list_tab_stop <= x (20pt <= 27pt): skipped and falls through to default 36pt.
        let passed_lines = break_into_lines(
            &[
                InlineItem::Marker(marker.clone()),
                InlineItem::ListTab {
                    stop_pt: Some(20.0),
                    decoration: None,
                },
                InlineItem::Text(make_seg("X")),
            ],
            &params,
            &fm,
        )
        .expect("break passed");
        let passed_tab = passed_lines[0]
            .items
            .iter()
            .find_map(|item| match item {
                LineItem::Tab { width, .. } => Some(*width),
                _ => None,
            })
            .expect("passed list tab");
        assert!(
            (18.0 + marker.width + passed_tab - 36.0).abs() < 0.05,
            "ListTab with pos <= x must fall through to default 36pt stop, got {:.2}",
            18.0 + marker.width + passed_tab
        );

        // 4. ListTab with TabDecoration carries that decoration into LineItem::Tab.
        let dec = TabDecoration {
            font_id: marker.font_id,
            font_size: marker.font_size,
            ascent: marker.ascent,
            descent: marker.descent,
            color: Color::BLACK,
            underline: Some(Underline::Single),
            underline_color: None,
            strike: false,
            dstrike: false,
            baseline_offset: 0.0,
        };
        let dec_lines = break_into_lines(
            &[
                InlineItem::Marker(marker.clone()),
                InlineItem::ListTab {
                    stop_pt: Some(54.0),
                    decoration: Some(dec),
                },
                InlineItem::Text(make_seg("Decorated")),
            ],
            &params,
            &fm,
        )
        .expect("break decorated list tab");
        let emitted_dec = dec_lines[0].items.iter().find_map(|item| match item {
            LineItem::Tab { decoration, .. } => *decoration,
            _ => None,
        });
        assert_eq!(
            emitted_dec,
            Some(dec),
            "ListTab must preserve its TabDecoration on the laid-out LineItem::Tab"
        );

        let body_only_lines = break_into_lines(
            &[
                InlineItem::Text(make_seg("A")),
                InlineItem::Tab,
                InlineItem::Text(make_seg("B")),
            ],
            &params,
            &fm,
        )
        .expect("break body only");
        let body_only_tab = body_only_lines[0]
            .items
            .iter()
            .find_map(|item| match item {
                LineItem::Tab { width, .. } => Some(*width),
                _ => None,
            })
            .expect("body tab");
        assert!(
            (18.0 + body_a.width + body_only_tab - 36.0).abs() < 0.05,
            "ordinary body Tab must NOT see list_tab_stop=27pt and must jump to hanging ind_left=36pt, got {:.2}",
            18.0 + body_a.width + body_only_tab
        );
    }

    #[test]
    fn fx570_wp_justification_compresses_uniformly_within_word_cap() {
        let mut fm = FontManager::new_deterministic().expect("fm");
        let font_id = fm
            .resolve_font(Some("Courier New"), false, false)
            .expect("mono font");
        let make_seg = |text: &str| -> TextSegment {
            let shaped = fm.shape_text(font_id, text, 12.0).expect("shape");
            let metrics = fm.metrics(font_id, 12.0).expect("metrics");
            TextSegment {
                text: text.to_owned(),
                direction: TextDirection::LeftToRight,
                source: None,
                font_id,
                font_size: 12.0,
                glyph_ids: shaped.glyph_ids,
                advances: shaped.advances,
                width: shaped.width,
                ascent: metrics.ascent,
                descent: metrics.descent,
                line_gap: 0.0,
                color: Color::BLACK,
                bold: false,
                italic: false,
                underline: None,
                underline_color: None,
                strike: false,
                dstrike: false,
                highlight: None,
                char_border: None,
                horizontal_scale: None,
                baseline_offset: 0.0,
                hyperlink_url: None,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
            }
        };

        // 66 visible chars + trailing space + next word on 468pt line (~7.28pt overage <= 20.04pt cap).
        let line1_text = "THROUGH COMPTROLLER.  (a)  The commissioners court of a county may ";
        let seg1 = make_seg(line1_text);
        let seg2 = make_seg("authorize");
        let items = [
            InlineItem::Text(seg1.clone()),
            InlineItem::Text(seg2.clone()),
        ];

        let wp_params = LineBreakParams {
            available_width: 468.0,
            jc: Some(Align::Justify),
            clamp_tabs_past_margin: false,
            wp_justification: true,
            ..Default::default()
        };
        let (wp_lines, _) =
            break_into_lines_with_opaque_origins(&items, &wp_params, &fm, None).expect("wp");
        let first_text: String = wp_lines[0]
            .items
            .iter()
            .filter_map(|it| match it {
                LineItem::Text(t) => Some(t.text.as_str()),
                _ => None,
            })
            .collect();
        assert!(
            first_text.trim_end().ends_with("may"),
            "wpJustification must keep 'may' on line 1, got: {first_text:?}"
        );
        let (hang_start, hang_end) = wp_lines[0].hanging_space_counts();
        let visible_items = &wp_lines[0].items[hang_start..wp_lines[0].items.len() - hang_end];
        let visible_width: f64 = visible_items.iter().map(|it| it.width()).sum();
        assert!(
            (visible_width - 468.0).abs() < 0.05,
            "compressed visible line width must equal 468.0pt, got {visible_width:.3}"
        );
        let first_glyph_adv = match &visible_items[0] {
            LineItem::Text(t) => t.advances[0],
            _ => panic!("expected text item"),
        };
        assert!(
            first_glyph_adv < seg1.advances[0] - 0.05,
            "wpJustification must compress letter glyphs uniformly, got {first_glyph_adv:.3} vs natural {:.3}",
            seg1.advances[0]
        );

        // Negative control 1: wp_justification=false wraps 'may' onto line 2.
        let no_wp_params = LineBreakParams {
            wp_justification: false,
            ..wp_params.clone()
        };
        let (no_wp_lines, _) =
            break_into_lines_with_opaque_origins(&items, &no_wp_params, &fm, None).expect("no wp");
        let no_wp_first: String = no_wp_lines[0]
            .items
            .iter()
            .filter_map(|it| match it {
                LineItem::Text(t) => Some(t.text.as_str()),
                _ => None,
            })
            .collect();
        assert!(
            !no_wp_first.trim_end().ends_with("may"),
            "without wpJustification, 'may' must wrap onto line 2, got: {no_wp_first:?}"
        );

        // Negative control 2: overage > 1.67 * em (26.5pt > 20.04pt) wraps on a 600pt line even though < 5%.
        let wide_fit = format!("{} BBBBB ", "A".repeat(80));
        let wide_over = format!("{} BBBBBB ", "A".repeat(80));
        let wide_params = LineBreakParams {
            available_width: 600.0,
            ..wp_params.clone()
        };
        let (fit_lines, _) = break_into_lines_with_opaque_origins(
            &[
                InlineItem::Text(make_seg(&wide_fit)),
                InlineItem::Text(seg2.clone()),
            ],
            &wide_params,
            &fm,
            None,
        )
        .expect("wide fit");
        let fit_l1: String = fit_lines[0]
            .items
            .iter()
            .filter_map(|it| match it {
                LineItem::Text(t) => Some(t.text.as_str()),
                _ => None,
            })
            .collect();
        assert!(
            fit_l1.contains("BBBBB"),
            "86 chars (+19.3pt <= 20.04pt) must fit on 600pt line, got {fit_l1:?}"
        );
        let (over_lines, _) = break_into_lines_with_opaque_origins(
            &[
                InlineItem::Text(make_seg(&wide_over)),
                InlineItem::Text(seg2.clone()),
            ],
            &wide_params,
            &fm,
            None,
        )
        .expect("wide over");
        let over_l1: String = over_lines[0]
            .items
            .iter()
            .filter_map(|it| match it {
                LineItem::Text(t) => Some(t.text.as_str()),
                _ => None,
            })
            .collect();
        assert!(
            !over_l1.contains("BBBBBB"),
            "87 chars (+26.5pt > 20.04pt) must wrap on 600pt line, got {over_l1:?}"
        );

        // Negative control 3: narrow 324pt line enforces 5% cap (16.2pt < 20.04pt).
        let narrow_fit = format!("{} BB ", "A".repeat(44)); // 47 chars = 338.4pt (+14.4pt <= 16.2pt)
        let narrow_over = format!("{} BBB ", "A".repeat(44)); // 48 chars = 345.6pt (+21.6pt > 16.2pt)
        let narrow_params = LineBreakParams {
            available_width: 324.0,
            ..wp_params.clone()
        };
        let (nf_lines, _) = break_into_lines_with_opaque_origins(
            &[
                InlineItem::Text(make_seg(&narrow_fit)),
                InlineItem::Text(seg2.clone()),
            ],
            &narrow_params,
            &fm,
            None,
        )
        .expect("narrow fit");
        let nf_l1: String = nf_lines[0]
            .items
            .iter()
            .filter_map(|it| match it {
                LineItem::Text(t) => Some(t.text.as_str()),
                _ => None,
            })
            .collect();
        assert!(
            nf_l1.contains("BB"),
            "narrow line +14.4pt <= 16.2pt must fit: {nf_l1:?}"
        );
        let (no_lines, _) = break_into_lines_with_opaque_origins(
            &[
                InlineItem::Text(make_seg(&narrow_over)),
                InlineItem::Text(seg2.clone()),
            ],
            &narrow_params,
            &fm,
            None,
        )
        .expect("narrow over");
        let no_l1: String = no_lines[0]
            .items
            .iter()
            .filter_map(|it| match it {
                LineItem::Text(t) => Some(t.text.as_str()),
                _ => None,
            })
            .collect();
        assert!(
            !no_l1.contains("BBB"),
            "narrow line +21.6pt > 16.2pt 5% cap must wrap: {no_l1:?}"
        );

        // Control 4 (F-X588): final justified line within WP cap compresses uniformly;
        // final justified line exceeding WP cap still wraps onto line 2.
        let (last_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(make_seg(line1_text.trim_end()))],
            &wp_params,
            &fm,
            None,
        )
        .expect("last line");
        assert_eq!(
            last_lines.len(),
            1,
            "final justified line within WP cap must compress onto 1 line"
        );
        let (last_hs, last_he) = last_lines[0].hanging_space_counts();
        let last_vis: f64 = last_lines[0].items[last_hs..last_lines[0].items.len() - last_he]
            .iter()
            .map(|it| it.width())
            .sum();
        assert!(
            (last_vis - 468.0).abs() < 0.05,
            "compressed final justified line width must equal 468.0pt, got {last_vis:.3}"
        );
        let over_final_text = format!("{} overcap", line1_text.trim_end());
        let (last_over_lines, _) = break_into_lines_with_opaque_origins(
            &[InlineItem::Text(make_seg(&over_final_text))],
            &wp_params,
            &fm,
            None,
        )
        .expect("last line over cap");
        assert_eq!(
            last_over_lines.len(),
            2,
            "final justified line exceeding WP cap must wrap onto line 2"
        );
        // D2: line ending in a forced break (<w:br/>) skips wp compression and must wrap rather than overflow.
        let (br_lines, _) = break_into_lines_with_opaque_origins(
            &[
                InlineItem::Text(make_seg(line1_text.trim_end())),
                InlineItem::LineBreak,
                InlineItem::Text(seg2.clone()),
            ],
            &wp_params,
            &fm,
            None,
        )
        .expect("forced break line");
        assert!(
            br_lines.len() >= 3,
            "overflowing justified line before forced break must wrap instead of overflowing line.limit, got {} lines",
            br_lines.len()
        );
        let (br_hs, br_he) = br_lines[0].hanging_space_counts();
        let br_vis: f64 = br_lines[0].items[br_hs..br_lines[0].items.len() - br_he]
            .iter()
            .map(|it| it.width())
            .sum();
        assert!(
            br_vis <= 468.01,
            "line before forced break must not exceed 468.0pt limit, got {br_vis:.3}"
        );

        // Negative control 5: left-aligned paragraph does not compress.
        let left_params = LineBreakParams {
            jc: Some(Align::Start),
            ..wp_params.clone()
        };
        let (left_lines, _) =
            break_into_lines_with_opaque_origins(&items, &left_params, &fm, None).expect("left");
        let left_first: String = left_lines[0]
            .items
            .iter()
            .filter_map(|it| match it {
                LineItem::Text(t) => Some(t.text.as_str()),
                _ => None,
            })
            .collect();
        assert!(
            !left_first.trim_end().ends_with("may"),
            "Align::Start must not trigger wpJustification compression, got {left_first:?}"
        );

        // 6. MultilingualText path + WordSpaceFit mutual exclusion (clamp_tabs_past_margin=true):
        //    uniform glyph compression applies to MultilingualText while leaving trailing hanging
        //    spaces unscaled, and overrides space-only WordSpaceFit.
        let make_ml = |text: &str, dir: TextDirection, bidi_level: u8| -> MultilingualTextSegment {
            let mut base = make_seg(text);
            base.direction = dir;
            let n = base.glyph_ids.len();
            let advances = base.advances.clone();
            let clusters: Vec<GlyphCluster> = (0..n)
                .map(|i| {
                    let c = if dir == TextDirection::RightToLeft {
                        n - 1 - i
                    } else {
                        i
                    };
                    GlyphCluster {
                        glyph_start: i as u32,
                        glyph_end: (i + 1) as u32,
                        char_start: c as u32,
                        char_end: (c + 1) as u32,
                    }
                })
                .collect();
            MultilingualTextSegment::new(
                base,
                0,
                None,
                crate::font::TextScript::Latin,
                dir,
                bidi_level,
                advances,
                vec![0.0; n],
                vec![0.0; n],
                vec![0.0; n],
                clusters,
                true,
            )
            .expect("multilingual segment")
        };
        let ml_head = make_ml(
            "THROUGH COMPTROLLER.  (a)  The commissioners court of a county ",
            TextDirection::LeftToRight,
            0,
        );
        let ml_tail = make_ml("may ", TextDirection::LeftToRight, 0);
        let ml_next = make_ml("authorize", TextDirection::LeftToRight, 0);
        let ml_natural_adv0 = ml_head.x_advances()[0];
        let ml_natural_space = *ml_tail.x_advances().last().unwrap();
        let modern_wp_params = LineBreakParams {
            clamp_tabs_past_margin: true,
            ..wp_params.clone()
        };
        let (ml_lines, _) = break_into_lines_with_opaque_origins(
            &[
                InlineItem::MultilingualText(ml_head),
                InlineItem::MultilingualText(ml_tail),
                InlineItem::MultilingualText(ml_next),
            ],
            &modern_wp_params,
            &fm,
            Some(TextDirection::LeftToRight),
        )
        .expect("multilingual wp");
        let ml_first: String = ml_lines[0]
            .items
            .iter()
            .filter_map(|it| match it {
                LineItem::MultilingualText(s) => Some(s.text()),
                _ => None,
            })
            .collect();
        assert!(
            ml_first.trim_end().ends_with("may"),
            "MultilingualText wpJustification must keep 'may' on line 1, got {ml_first:?}"
        );
        let LineItem::MultilingualText(first_span) = &ml_lines[0].items[0] else {
            panic!("expected MultilingualText item");
        };
        assert!(
            first_span.x_advances()[0] < ml_natural_adv0 - 0.05,
            "MultilingualText wpJustification must compress non-space glyphs even with clamp_tabs_past_margin=true"
        );
        let last_span = ml_lines[0]
            .items
            .iter()
            .rev()
            .find_map(|it| match it {
                LineItem::MultilingualText(s) => Some(s),
                _ => None,
            })
            .expect("trailing multilingual span");
        assert!(
            (*last_span.x_advances().last().unwrap() - ml_natural_space).abs() < 1e-4,
            "trailing hanging space must stay unscaled on compressed MultilingualText line"
        );
        let ml_total_w: f64 = ml_lines[0].items.iter().map(|it| it.width()).sum();
        let ml_vis_w = ml_total_w - ml_natural_space;
        assert!(
            (ml_vis_w - 468.0).abs() < 0.05,
            "MultilingualText compressed visible width (excluding unscaled trailing space) must equal 468.0pt, got {ml_vis_w:.3}"
        );

        // 7. RTL negative control: base_direction=RightToLeft must not trigger wpJustification.
        let rtl_head = make_ml(
            "THROUGH COMPTROLLER.  (a)  The commissioners court of a county ",
            TextDirection::RightToLeft,
            1,
        );
        let rtl_tail = make_ml("may ", TextDirection::RightToLeft, 1);
        let rtl_next = make_ml("authorize", TextDirection::RightToLeft, 1);
        let (rtl_lines, _) = break_into_lines_with_opaque_origins(
            &[
                InlineItem::MultilingualText(rtl_head),
                InlineItem::MultilingualText(rtl_tail),
                InlineItem::MultilingualText(rtl_next),
            ],
            &wp_params,
            &fm,
            Some(TextDirection::RightToLeft),
        )
        .expect("rtl wp");
        let rtl_first: String = rtl_lines[0]
            .items
            .iter()
            .filter_map(|it| match it {
                LineItem::MultilingualText(s) => Some(s.text()),
                _ => None,
            })
            .collect();
        assert!(
            !rtl_first.contains("may"),
            "RTL paragraphs must not trigger wpJustification compression, got {rtl_first:?}"
        );

        // 8. Mid-line left tab keeps pre-tab text and tab stop fixed while compressing only post-tab text;
        //    right-aligned tab disables wpJustification compression.
        let prefix = make_seg("Sec. 1.");
        let post_tab = make_seg("The commissioners court of a county may approve the ");
        let tab_params = LineBreakParams {
            available_width: 430.0,
            tab_stops: vec![TabStop {
                pos_pt: 72.0,
                align: TabAlign::Left,
                leader: None,
            }],
            ..wp_params.clone()
        };
        let (tab_lines, _) = break_into_lines_with_opaque_origins(
            &[
                InlineItem::Text(prefix.clone()),
                InlineItem::Tab,
                InlineItem::Text(post_tab.clone()),
                InlineItem::Text(seg2.clone()),
            ],
            &tab_params,
            &fm,
            None,
        )
        .expect("tab wp");
        let tab_idx = tab_lines[0]
            .items
            .iter()
            .position(|it| matches!(it, LineItem::Tab { .. }))
            .expect("expected left tab");
        let pre_tab_w: f64 = tab_lines[0].items[..tab_idx]
            .iter()
            .map(|it| it.width())
            .sum();
        assert!(
            (pre_tab_w - prefix.width).abs() < 1e-4,
            "pre-tab text must stay unscaled to preserve tab-stop alignment: got {:.4} vs {:.4}",
            pre_tab_w,
            prefix.width
        );
        let tab_l1_tab_w = match &tab_lines[0].items[tab_idx] {
            LineItem::Tab { width, .. } => *width,
            _ => unreachable!(),
        };
        assert!(
            (pre_tab_w + tab_l1_tab_w - 72.0).abs() < 1e-4,
            "post-tab text must still start at 72.0pt, got {:.4}",
            pre_tab_w + tab_l1_tab_w
        );
        let post_tab_text: String = tab_lines[0].items[tab_idx + 1..]
            .iter()
            .filter_map(|it| match it {
                LineItem::Text(t) => Some(t.text.as_str()),
                _ => None,
            })
            .collect();
        assert!(
            post_tab_text.trim_end().ends_with("the"),
            "post-tab text within 5% of remaining 358pt slot must compress to fit, got {post_tab_text:?}"
        );
        let first_post_adv = match &tab_lines[0].items[tab_idx + 1] {
            LineItem::Text(t) => t.advances[0],
            _ => panic!("expected post-tab text item"),
        };
        assert!(
            first_post_adv < post_tab.advances[0] - 0.05,
            "post-tab text must actually compress on 430pt line, got {first_post_adv:.3} vs natural {:.3}",
            post_tab.advances[0]
        );
        let (ths, the) = tab_lines[0].hanging_space_counts();
        let tab_vis_w: f64 = tab_lines[0].items[ths..tab_lines[0].items.len() - the]
            .iter()
            .map(|it| it.width())
            .sum();
        assert!(
            (tab_vis_w - 430.0).abs() < 0.05,
            "compressed post-tab visible width must equal 430.0pt, got {tab_vis_w:.3}"
        );

        let right_tab_params = LineBreakParams {
            available_width: 415.0,
            tab_stops: vec![TabStop {
                pos_pt: 415.0,
                align: TabAlign::Right,
                leader: None,
            }],
            ..wp_params.clone()
        };
        let (rtab_lines, _) = break_into_lines_with_opaque_origins(
            &[
                InlineItem::Text(prefix),
                InlineItem::Tab,
                InlineItem::Text(post_tab),
                InlineItem::Text(seg2.clone()),
            ],
            &right_tab_params,
            &fm,
            None,
        )
        .expect("right tab wp");
        let rtab_l1: String = rtab_lines[0]
            .items
            .iter()
            .filter_map(|it| match it {
                LineItem::Text(t) => Some(t.text.as_str()),
                _ => None,
            })
            .collect();
        assert!(
            !rtab_l1.trim_end().ends_with("the"),
            "non-Left final tab must disable wpJustification compression, got {rtab_l1:?}"
        );

        // 9. Fixed-width inline image consuming 460pt of 468pt line: scalable_limit is 8pt
        //    (5% cap = 0.4pt), so "Hi " (overage ~13.6pt, below old 20.04pt full-line cap)
        //    must wrap off line 1 rather than crushing past 5% of scalable width.
        let wide_img = InlineItem::Image {
            width: 460.0,
            height: 12.0,
            media_id: MediaId(1),
        };
        let (img_lines, _) = break_into_lines_with_opaque_origins(
            &[
                wide_img,
                InlineItem::Text(make_seg(" ")),
                InlineItem::Text(make_seg("Hi ")),
                InlineItem::Text(seg2),
            ],
            &wp_params,
            &fm,
            None,
        )
        .expect("image cap wp");
        let img_l1_text: String = img_lines[0]
            .items
            .iter()
            .filter_map(|it| match it {
                LineItem::Text(t) => Some(t.text.as_str()),
                _ => None,
            })
            .collect();
        assert!(
            !img_l1_text.contains("Hi"),
            "'Hi' after 460pt image on 468pt line must wrap off line 1 (13.6pt > 0.4pt scalable cap), got line 1: {img_l1_text:?}"
        );
    }

    #[test]
    fn fx574_empty_list_tab_past_margin_does_not_wrap_blank_line() {
        let mut fm = deterministic_font_manager();
        let make_seg = |fm: &mut FontManager, text: &str| shaped_text_segment(fm, text, 0.0);
        let params = LineBreakParams {
            available_width: 24.9,
            ind_left: 45.0,
            ind_hanging: 18.0,
            clamp_tabs_past_margin: true,
            ..Default::default()
        };
        // 1. Empty numbered paragraph (marker + ListTab only) stays on 1 line.
        let empty_items = [
            InlineItem::Marker(make_seg(&mut fm, "1.")),
            InlineItem::ListTab {
                stop_pt: None,
                decoration: None,
            },
        ];
        let (empty_lines, _) =
            break_into_lines_with_opaque_origins(&empty_items, &params, &fm, None)
                .expect("empty list tab");
        assert_eq!(
            empty_lines.len(),
            1,
            "empty ListTab past margin must stay on 1 line, got {} lines",
            empty_lines.len()
        );

        // 2. Negative control: ListTab followed by non-whitespace text still wraps.
        let text_items = [
            InlineItem::Marker(make_seg(&mut fm, "3.")),
            InlineItem::ListTab {
                stop_pt: None,
                decoration: None,
            },
            InlineItem::Text(make_seg(&mut fm, "X")),
        ];
        let (text_lines, _) = break_into_lines_with_opaque_origins(&text_items, &params, &fm, None)
            .expect("text after list tab");
        assert!(
            text_lines.len() >= 2,
            "non-empty ListTab past margin with following text must still wrap, got {} lines",
            text_lines.len()
        );

        // 3. S1: Wide marker exceeding ind_left falls through to default 36pt stop (> margin);
        //    skipping wrap must clamp tab.stop to line.start + line.limit so width does not overrun.
        let wide_marker_params = LineBreakParams {
            available_width: 50.0,
            ind_left: 10.0,
            ind_hanging: 10.0,
            clamp_tabs_past_margin: true,
            ..Default::default()
        };
        let wide_marker = make_seg(&mut fm, "12.");
        assert!(
            wide_marker.width > 36.0 && wide_marker.width < 50.0,
            "expected 30pt '12.' marker between 36pt and 50pt so default tab falls through to 72pt, got {:.2}",
            wide_marker.width
        );
        let wide_items = [
            InlineItem::Marker(wide_marker),
            InlineItem::ListTab {
                stop_pt: None,
                decoration: None,
            },
        ];
        let (wide_lines, _) =
            break_into_lines_with_opaque_origins(&wide_items, &wide_marker_params, &fm, None)
                .expect("wide marker empty list tab");
        assert_eq!(wide_lines.len(), 1);
        assert!(
            wide_lines[0].width <= wide_marker_params.available_width + 0.01,
            "clamped empty ListTab must not inflate line width past available_width=50pt, got {:.2}",
            wide_lines[0].width
        );
    }

    #[test]
    fn fx575_word_left_tab_overflow_wraps_before_tab_and_splits_after_leading_tab() {
        let mut fm = deterministic_font_manager();
        let make_seg = |fm: &mut FontManager, text: &str| {
            let mut seg = shaped_text_segment(fm, text, 0.0);
            let shaped = fm.shape_text(seg.font_id, text, 11.0).unwrap();
            let metrics = fm.metrics(seg.font_id, 11.0).unwrap();
            seg.font_size = 11.0;
            seg.glyph_ids = shaped.glyph_ids;
            seg.advances = shaped.advances;
            seg.width = shaped.width;
            seg.ascent = metrics.ascent;
            seg.descent = metrics.descent;
            seg.line_gap = metrics.line_gap;
            seg
        };
        let line_text = |line: &LayoutLine| -> String {
            line.items
                .iter()
                .filter_map(|item| match item {
                    LineItem::Text(seg) | LineItem::Marker(seg) => Some(seg.text.as_str()),
                    LineItem::MultilingualText(seg) => Some(seg.text()),
                    _ => None,
                })
                .collect()
        };
        let params = LineBreakParams {
            available_width: 451.3,
            tab_stops: vec![stop(396.0, TabAlign::Left)],
            break_overlong_words: true,
            clamp_tabs_past_margin: true,
            ..Default::default()
        };

        // 1. c5 Case 1: <tab><tab>2001-2006 wraps BEFORE the second tab so line 2
        //    starts with the second tab jumping to explicit stop 396pt.
        let items_c1 = [
            InlineItem::Tab,
            InlineItem::Tab,
            InlineItem::Text(make_seg(&mut fm, "2001-2006")),
        ];
        let (lines_c1, _) =
            break_into_lines_with_opaque_origins(&items_c1, &params, &fm, None).expect("c5 case 1");
        assert_eq!(
            lines_c1.len(),
            2,
            "expected blank tabbed line + tabbed word"
        );
        assert_widths(&tab_widths(&lines_c1[0]), &[396.0]);
        assert_widths(&tab_widths(&lines_c1[1]), &[396.0]);
        assert_eq!(line_text(&lines_c1[1]), "2001-2006");

        // 2. c5 Case 2: Hello<tab><tab>2001-2006 puts Hello on line 1 and
        //    <tab>2001-2006 at 396pt on line 2.
        let items_c2 = [
            InlineItem::Text(make_seg(&mut fm, "Hello")),
            InlineItem::Tab,
            InlineItem::Tab,
            InlineItem::Text(make_seg(&mut fm, "2001-2006")),
        ];
        let (lines_c2, _) =
            break_into_lines_with_opaque_origins(&items_c2, &params, &fm, None).expect("c5 case 2");
        assert_eq!(lines_c2.len(), 2);
        assert_eq!(line_text(&lines_c2[0]), "Hello");
        assert_widths(&tab_widths(&lines_c2[1]), &[396.0]);
        assert_eq!(line_text(&lines_c2[1]), "2001-2006");

        // 3. c5 Case 5: <tab><tab>OK fits at 432pt on 1 line.
        let items_c5 = [
            InlineItem::Tab,
            InlineItem::Tab,
            InlineItem::Text(make_seg(&mut fm, "OK")),
        ];
        let (lines_c5, _) =
            break_into_lines_with_opaque_origins(&items_c5, &params, &fm, None).expect("c5 case 5");
        assert_eq!(lines_c5.len(), 1);
        assert_widths(&tab_widths(&lines_c5[0]), &[396.0, 36.0]);
        assert_eq!(line_text(&lines_c5[0]), "OK");

        // 4. c5b Case B4: <tab><tab>A 2001-2006 keeps A at 432pt and wraps
        //    2001-2006 to x=0 on line 2 (no tab on line 2).
        let items_b4 = [
            InlineItem::Tab,
            InlineItem::Tab,
            InlineItem::Text(make_seg(&mut fm, "A 2001-2006")),
        ];
        let (lines_b4, _) =
            break_into_lines_with_opaque_origins(&items_b4, &params, &fm, None).expect("c5b b4");
        assert_eq!(lines_b4.len(), 2);
        assert_eq!(line_text(&lines_b4[0]).trim(), "A");
        assert!(tab_widths(&lines_b4[1]).is_empty());
        assert_eq!(line_text(&lines_b4[1]), "2001-2006");

        // 5. c5 Case 3 & 6 + c5b Case B1: single leading tab + overflowing word
        //    character-wraps right after the tab on that line.
        let near_edge_params = LineBreakParams {
            tab_stops: vec![stop(440.0, TabAlign::Left)],
            ..params.clone()
        };
        let items_b1 = [
            InlineItem::Text(make_seg(&mut fm, "Hello")),
            InlineItem::Tab,
            InlineItem::Text(make_seg(&mut fm, "2001-2006")),
        ];
        let (lines_b1, _) =
            break_into_lines_with_opaque_origins(&items_b1, &near_edge_params, &fm, None)
                .expect("c5b b1");
        assert_eq!(lines_b1.len(), 3, "Hello | <tab>20 | 01-2006");
        assert_eq!(line_text(&lines_b1[0]), "Hello");
        assert_widths(&tab_widths(&lines_b1[1]), &[440.0]);
        assert!(
            !line_text(&lines_b1[1]).is_empty(),
            "leading tab line must character-wrap prefix instead of leaving blank tab line"
        );
        assert_eq!(
            format!("{}{}", line_text(&lines_b1[1]), line_text(&lines_b1[2])),
            "2001-2006"
        );

        // 6. D2: Explicit left tab stop past ind_right expands line limit up to
        //    tab.reach (available_width); fitting text after the stop stays on 1 line,
        //    while text exceeding available_width still wraps before the tab.
        let past_ind_right = LineBreakParams {
            available_width: 450.0,
            ind_right: 100.0,
            tab_stops: vec![stop(380.0, TabAlign::Left)],
            break_overlong_words: true,
            clamp_tabs_past_margin: true,
            ..Default::default()
        };
        let fit_items = [
            InlineItem::Text(make_seg(&mut fm, "Hello")),
            InlineItem::Tab,
            InlineItem::Text(make_seg(&mut fm, "OK")),
        ];
        let (fit_lines, _) =
            break_into_lines_with_opaque_origins(&fit_items, &past_ind_right, &fm, None)
                .expect("tab past ind_right fit");
        assert_eq!(
            fit_lines.len(),
            1,
            "OK fits within tab.reach=450pt after tab@380pt despite ind_right=100pt"
        );
        assert_eq!(line_text(&fit_lines[0]), "HelloOK");

        let overflow_items = [
            InlineItem::Text(make_seg(&mut fm, "Hello")),
            InlineItem::Tab,
            InlineItem::Text(make_seg(&mut fm, "OVERFLOW_PAST_450_MARGIN")),
        ];
        let (overflow_lines, _) =
            break_into_lines_with_opaque_origins(&overflow_items, &past_ind_right, &fm, None)
                .expect("tab past ind_right overflow");
        assert!(
            overflow_lines.len() >= 2 && line_text(&overflow_lines[0]) == "Hello",
            "word exceeding tab.reach=450pt must still wrap before the tab"
        );

        // 7. S2: Zero-width empty text run between <tab> and the following word
        //    must not disable next_overflows_after_tab or leading-tab character-wrap.
        let items_empty_gap = [
            InlineItem::Tab,
            InlineItem::Tab,
            InlineItem::Text(make_seg(&mut fm, "")),
            InlineItem::Text(make_seg(&mut fm, "2001-2006")),
        ];
        let (empty_gap_lines, _) =
            break_into_lines_with_opaque_origins(&items_empty_gap, &params, &fm, None)
                .expect("empty run between tab and word");
        assert_eq!(empty_gap_lines.len(), 2);
        assert_widths(&tab_widths(&empty_gap_lines[1]), &[396.0]);
        assert_eq!(line_text(&empty_gap_lines[1]), "2001-2006");

        let items_leading_empty_gap = [
            InlineItem::Tab,
            InlineItem::Text(make_seg(&mut fm, "")),
            InlineItem::Text(make_seg(&mut fm, "2001-2006")),
        ];
        let (leading_gap_lines, _) = break_into_lines_with_opaque_origins(
            &items_leading_empty_gap,
            &near_edge_params,
            &fm,
            None,
        )
        .expect("empty run after leading tab");
        assert_eq!(leading_gap_lines.len(), 2);
        assert_widths(&tab_widths(&leading_gap_lines[0]), &[440.0]);
        assert!(
            !line_text(&leading_gap_lines[0]).is_empty(),
            "zero-width empty run must not clear leading_non_list_tab"
        );

        // 8. D3 negative control: before-margin ListTab followed by overflowing word
        //    does NOT wrap before ListTab (marker and ListTab stay on line 1).
        let list_tab_params = LineBreakParams {
            available_width: 451.3,
            ind_left: 36.0,
            ind_hanging: 36.0,
            break_overlong_words: true,
            clamp_tabs_past_margin: true,
            ..Default::default()
        };
        let list_items = [
            InlineItem::Marker(make_seg(&mut fm, "1.")),
            InlineItem::ListTab {
                stop_pt: Some(432.0),
                decoration: None,
            },
            InlineItem::Text(make_seg(&mut fm, "2001-2006")),
        ];
        let (list_lines, _) =
            break_into_lines_with_opaque_origins(&list_items, &list_tab_params, &fm, None)
                .expect("before-margin list tab negative control");
        assert_eq!(list_lines.len(), 2);
        assert_eq!(line_text(&list_lines[0]), "1.");
        assert!(
            !tab_widths(&list_lines[0]).is_empty(),
            "ListTab must remain attached to its marker on line 1"
        );
        assert!(
            tab_widths(&list_lines[1]).is_empty(),
            "ListTab must not move onto line 2"
        );
        assert_eq!(line_text(&list_lines[1]), "2001-2006");

        // 9. D3 Hyphenated paths: fitting hyphenation stays after tab on line 1;
        //    non-fitting hyphenation wraps before tab; single leading tab + non-fitting
        //    hyphenated word character-wraps right after the tab.
        {
            let hyph_fit_params = LineBreakParams {
                available_width: 451.3,
                tab_stops: vec![stop(396.0, TabAlign::Left)],
                break_overlong_words: true,
                clamp_tabs_past_margin: true,
                ..Default::default()
            };
            let hyph_fit = [
                InlineItem::Text(make_seg(&mut fm, "Hello")),
                InlineItem::Tab,
                InlineItem::HyphenatedText {
                    segment: make_seg(&mut fm, "internationalization"),
                    language: "en-US".to_owned(),
                },
            ];
            let (hyph_fit_lines, _) =
                break_into_lines_with_opaque_origins(&hyph_fit, &hyph_fit_params, &fm, None)
                    .expect("hyphenated word fitting after tab");
            assert!(
                line_text(&hyph_fit_lines[0]).starts_with("Hello")
                    && line_text(&hyph_fit_lines[0]).ends_with('-'),
                "fitting hyphenation after tab must stay on line 1, got {:?}",
                line_text(&hyph_fit_lines[0])
            );

            let hyph_wrap_params = LineBreakParams {
                available_width: 442.0,
                tab_stops: vec![stop(396.0, TabAlign::Left)],
                break_overlong_words: true,
                clamp_tabs_past_margin: true,
                ..Default::default()
            };
            let hyph_wrap = [
                InlineItem::Tab,
                InlineItem::Tab,
                InlineItem::HyphenatedText {
                    segment: make_seg(&mut fm, "representation"),
                    language: "en-US".to_owned(),
                },
            ];
            let (hyph_wrap_lines, _) =
                break_into_lines_with_opaque_origins(&hyph_wrap, &hyph_wrap_params, &fm, None)
                    .expect("hyphenated word wrapping before tab");
            assert!(hyph_wrap_lines.len() >= 2);
            assert_widths(&tab_widths(&hyph_wrap_lines[0]), &[396.0]);
            assert_widths(&tab_widths(&hyph_wrap_lines[1]), &[396.0]);
            assert!(
                line_text(&hyph_wrap_lines[1]).starts_with("rep"),
                "non-fitting hyphenated word must wrap with its tab to 396pt on line 2, got {:?}",
                line_text(&hyph_wrap_lines[1])
            );

            let hyph_lead_params = LineBreakParams {
                available_width: 450.0,
                tab_stops: vec![stop(440.0, TabAlign::Left)],
                break_overlong_words: true,
                clamp_tabs_past_margin: true,
                ..Default::default()
            };
            let hyph_lead = [
                InlineItem::Tab,
                InlineItem::HyphenatedText {
                    segment: make_seg(&mut fm, "representation"),
                    language: "en-US".to_owned(),
                },
            ];
            let (hyph_lead_lines, _) =
                break_into_lines_with_opaque_origins(&hyph_lead, &hyph_lead_params, &fm, None)
                    .expect("leading tab hyphenated character split");
            assert_eq!(hyph_lead_lines.len(), 2);
            assert_widths(&tab_widths(&hyph_lead_lines[0]), &[440.0]);
            assert!(
                !line_text(&hyph_lead_lines[0]).is_empty(),
                "single leading tab + non-fitting hyphenated word must character-wrap after tab"
            );
            assert_eq!(
                format!(
                    "{}{}",
                    line_text(&hyph_lead_lines[0]),
                    line_text(&hyph_lead_lines[1])
                ),
                "representation"
            );
        }
    }

    #[test]
    fn fx577_rtl_tabs_use_logical_start_and_hanging_right_indent() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let font_id = fm
            .resolve_font(Some("Times New Roman"), false, false)
            .unwrap();
        let make_seg = |fm: &mut FontManager, text: &str| -> InlineItem {
            let shaped = fm.shape_text(font_id, text, 12.0).unwrap();
            let metrics = fm.metrics(font_id, 12.0).unwrap();
            InlineItem::Text(TextSegment {
                text: text.to_owned(),
                direction: TextDirection::RightToLeft,
                source: None,
                font_id,
                font_size: 12.0,
                glyph_ids: shaped.glyph_ids,
                advances: shaped.advances,
                width: shaped.width,
                ascent: metrics.ascent,
                descent: metrics.descent,
                line_gap: 0.0,
                color: Color::BLACK,
                bold: false,
                italic: false,
                underline: None,
                underline_color: None,
                strike: false,
                dstrike: false,
                highlight: None,
                char_border: None,
                horizontal_scale: None,
                baseline_offset: 0.0,
                hyperlink_url: None,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
            })
        };

        // Mirrors Mac Word control s992-fx577-c4 Line 4:
        // <w:bidi/>, ind_right=36pt (w:left=720), ind_hanging=18pt (w:hanging=360),
        // explicit tab left pos=144pt (2880), text A\tB\tC.
        let params = LineBreakParams {
            available_width: 468.0,
            ind_left: 0.0,
            ind_right: 36.0,
            ind_hanging: 18.0,
            rtl_indents: true,
            jc: Some(Align::End),
            tab_stops: vec![
                TabStop {
                    pos_pt: 144.0,
                    align: TabAlign::Left,
                    leader: None,
                },
                TabStop {
                    pos_pt: 360.0,
                    align: TabAlign::Right,
                    leader: None,
                },
            ],
            ..Default::default()
        };
        let a = make_seg(&mut fm, "A");
        let b = make_seg(&mut fm, "B");
        let c = make_seg(&mut fm, "C");
        let a_w = inline_item_width(&a);
        let b_w = inline_item_width(&b);
        let items = vec![a, InlineItem::Tab, b, InlineItem::Tab, c];
        let lines = break_multilingual_into_lines(&items, &params, &fm, TextDirection::RightToLeft)
            .unwrap();
        assert_eq!(lines.len(), 1);
        let tabs: Vec<f64> = lines[0]
            .items
            .iter()
            .filter_map(|item| match item {
                LineItem::Tab { width, .. } => Some(*width),
                _ => None,
            })
            .collect();
        // In RTL visual order, tabs are reversed: tab2 (B -> 144pt stop) then tab1 (A -> 36pt hanging stop).
        assert_eq!(tabs.len(), 2);
        let expected_tab1 = 18.0 - a_w; // 36 - 18 - a_w
        let expected_tab2 = (144.0 - 36.0) - b_w; // 108 - b_w
        assert!(
            (tabs[1] - expected_tab1).abs() < 0.05 && (tabs[0] - expected_tab2).abs() < 0.05,
            "RTL tabs must hit hanging stop at 36pt ({expected_tab1:.2}) and explicit stop at 144pt ({expected_tab2:.2}), got {tabs:?}"
        );

        // RTL `<w:ptab>` relative to indent resolves right edge against `available_width - ind_left`
        // starting from `ind_right` (36pt).
        let ptab_items = vec![
            make_seg(&mut fm, "A"),
            InlineItem::PositionalTab {
                align: TabAlign::Right,
                relative_to_margin: false,
                leader: None,
            },
            make_seg(&mut fm, "Z"),
        ];
        let ptab_lines =
            break_multilingual_into_lines(&ptab_items, &params, &fm, TextDirection::RightToLeft)
                .unwrap();
        assert_eq!(ptab_lines.len(), 1);
        assert!(
            (ptab_lines[0].width - 450.0).abs() < 0.1,
            "RTL indent-relative ptab right must fill the 450pt line measure (468 - 18), got {}",
            ptab_lines[0].width
        );

        // LTR negative control: `rtl_indents: false` keeps tab origin at `ind_left - ind_hanging`
        // and hanging tab stop at `ind_left`.
        let ltr_params = LineBreakParams {
            available_width: 468.0,
            ind_left: 36.0,
            ind_right: 0.0,
            ind_hanging: 18.0,
            rtl_indents: false,
            tab_stops: vec![TabStop {
                pos_pt: 144.0,
                align: TabAlign::Left,
                leader: None,
            }],
            ..Default::default()
        };
        let ltr_items = vec![
            make_seg(&mut fm, "A"),
            InlineItem::Tab,
            make_seg(&mut fm, "B"),
            InlineItem::Tab,
            make_seg(&mut fm, "C"),
        ];
        let ltr_lines = break_into_lines(&ltr_items, &ltr_params, &fm).unwrap();
        let ltr_tabs: Vec<f64> = ltr_lines[0]
            .items
            .iter()
            .filter_map(|item| match item {
                LineItem::Tab { width, .. } => Some(*width),
                _ => None,
            })
            .collect();
        assert_eq!(ltr_tabs.len(), 2);
        assert!(
            (ltr_tabs[0] - expected_tab1).abs() < 0.05
                && (ltr_tabs[1] - expected_tab2).abs() < 0.05,
            "LTR hanging/explicit tabs must stay anchored at ind_left=36pt and 144pt, got {ltr_tabs:?}"
        );
    }

    #[test]
    fn fx586_ea_autospace_de_and_dn() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let cjk_fid = fm
            .resolve_font(Some("Noto Sans CJK SC"), false, false)
            .unwrap();
        let lat_fid = fm.resolve_font(Some("Arial"), false, false).unwrap();
        let make_seg = |fm: &FontManager, fid: FontId, text: &str, sz: f64| {
            let shaped = fm.shape_text(fid, text, sz).unwrap();
            let metrics = fm.metrics(fid, sz).unwrap();
            InlineItem::Text(TextSegment {
                text: text.to_owned(),
                direction: TextDirection::LeftToRight,
                source: None,
                font_id: fid,
                font_size: sz,
                glyph_ids: shaped.glyph_ids,
                advances: shaped.advances,
                width: shaped.width,
                ascent: metrics.ascent,
                descent: metrics.descent,
                line_gap: metrics.line_gap,
                color: Color::BLACK,
                bold: false,
                italic: false,
                underline: None,
                underline_color: None,
                strike: false,
                dstrike: false,
                highlight: None,
                char_border: None,
                horizontal_scale: None,
                baseline_offset: 0.0,
                hyperlink_url: None,
                field_kind: None,
                field_source: None,
                note: None,
                note_reference_source: None,
            })
        };

        // 1. Cross-item CJK <-> Latin and CJK <-> Digit at 12pt inserts exact 3.0pt (0.25em) each side.
        let items = vec![
            make_seg(&fm, cjk_fid, "中文", 12.0),
            make_seg(&fm, lat_fid, "ABC", 12.0),
            make_seg(&fm, cjk_fid, "中文", 12.0),
            make_seg(&fm, lat_fid, "123", 12.0),
            make_seg(&fm, cjk_fid, "中文", 12.0),
        ];
        let base_params = LineBreakParams {
            available_width: 468.0,
            auto_space_de: false,
            auto_space_dn: false,
            ..Default::default()
        };
        let off_w = break_into_lines(&items, &base_params, &fm).unwrap()[0].width;
        let both_w = break_into_lines(
            &items,
            &LineBreakParams {
                auto_space_de: true,
                auto_space_dn: true,
                ..base_params.clone()
            },
            &fm,
        )
        .unwrap()[0]
            .width;
        let de_only_w = break_into_lines(
            &items,
            &LineBreakParams {
                auto_space_de: true,
                auto_space_dn: false,
                ..base_params.clone()
            },
            &fm,
        )
        .unwrap()[0]
            .width;
        let dn_only_w = break_into_lines(
            &items,
            &LineBreakParams {
                auto_space_de: false,
                auto_space_dn: true,
                ..base_params.clone()
            },
            &fm,
        )
        .unwrap()[0]
            .width;

        assert!(
            ((both_w - off_w) - 12.0).abs() < 1e-6,
            "4 transitions (文->A, C->中, 文->1, 3->中) at 12pt must add 4*3.0=12.0pt, got {:.4}",
            both_w - off_w
        );
        assert!(
            ((de_only_w - off_w) - 6.0).abs() < 1e-6,
            "autoSpaceDE only must add 2*3.0=6.0pt, got {:.4}",
            de_only_w - off_w
        );
        assert!(
            ((dn_only_w - off_w) - 6.0).abs() < 1e-6,
            "autoSpaceDN only must add 2*3.0=6.0pt, got {:.4}",
            dn_only_w - off_w
        );

        // 2. Negative controls: CJK punctuation and ASCII punctuation insert zero auto-space.
        let punct_items = vec![
            make_seg(&fm, cjk_fid, "，", 12.0),
            make_seg(&fm, lat_fid, "ABC", 12.0),
            make_seg(&fm, cjk_fid, "。", 12.0),
            make_seg(&fm, lat_fid, "123", 12.0),
            make_seg(&fm, cjk_fid, "中文", 12.0),
            make_seg(&fm, lat_fid, ".", 12.0),
            make_seg(&fm, lat_fid, "ABC", 12.0),
        ];
        // Only "3->中" in the middle triggers DN (+3.0pt); all punctuation transitions add 0.
        let p_off = break_into_lines(&punct_items, &base_params, &fm).unwrap()[0].width;
        let p_on = break_into_lines(
            &punct_items,
            &LineBreakParams {
                auto_space_de: true,
                auto_space_dn: true,
                ..base_params.clone()
            },
            &fm,
        )
        .unwrap()[0]
            .width;
        assert!(
            ((p_on - p_off) - 3.0).abs() < 1e-6,
            "punctuation must not trigger autoSpaceDE/DN (expected +3.0pt only from 3->中), got {:.4}",
            p_on - p_off
        );

        // 3. Line wrap at CJK|Latin boundary must NOT append a phantom trailing gap on line 1.
        let pair = vec![
            make_seg(&fm, cjk_fid, "中文", 12.0),
            make_seg(&fm, lat_fid, "ABCDEF", 12.0),
        ];
        let cjk_natural_w = inline_item_width(&pair[0]);
        let wrapped = break_into_lines(
            &pair,
            &LineBreakParams {
                available_width: cjk_natural_w + 1.0,
                auto_space_de: true,
                auto_space_dn: true,
                ..base_params.clone()
            },
            &fm,
        )
        .unwrap();
        assert_eq!(wrapped.len(), 2, "ABCDEF must wrap to line 2");
        assert!(
            (wrapped[0].width - cjk_natural_w).abs() < 1e-6,
            "line 1 ending in CJK before wrapped Latin must not carry trailing autoSpace gap ({:.4} vs {:.4})",
            wrapped[0].width,
            cjk_natural_w
        );

        // 4. D6: Differing EA (16pt) vs Latin (10pt) font sizes must use 0.25 * ea_font_size = 4.0pt.
        let diff_sz_items = vec![
            make_seg(&fm, cjk_fid, "中文", 16.0),
            make_seg(&fm, lat_fid, "AB", 10.0),
        ];
        let diff_off = break_into_lines(&diff_sz_items, &base_params, &fm).unwrap()[0].width;
        let diff_on = break_into_lines(
            &diff_sz_items,
            &LineBreakParams {
                auto_space_de: true,
                ..base_params.clone()
            },
            &fm,
        )
        .unwrap()[0]
            .width;
        assert!(
            ((diff_on - diff_off) - 4.0).abs() < 1e-6,
            "16pt EA + 10pt Latin must add 0.25*16=4.0pt, got {:.4}",
            diff_on - diff_off
        );

        // 5. D6 & N1: Hiragana, Katakana (excluding U+30A0/U+30FB punctuation), Hangul, Bopomofo.
        assert_eq!(ea_auto_space_gap('あ', 'A', 12.0, 12.0, true, true), 3.0);
        assert_eq!(ea_auto_space_gap('ア', '1', 12.0, 12.0, true, true), 3.0);
        assert_eq!(ea_auto_space_gap('한', 'Z', 12.0, 12.0, true, true), 3.0);
        assert_eq!(ea_auto_space_gap('ㄅ', '9', 12.0, 12.0, true, true), 3.0);
        assert_eq!(
            ea_auto_space_gap('\u{30A0}', 'A', 12.0, 12.0, true, true),
            0.0
        );
        assert_eq!(
            ea_auto_space_gap('\u{30FB}', 'A', 12.0, 12.0, true, true),
            0.0
        );

        // 6. D3 & D6: Intra-item TextSegment and MultilingualTextSegment apply_intra_item_ea_auto_spacing
        //    mutate glyph advances and preserve width == sum(advances), while non-1:1 TextSegment
        //    leaves width == sum(advances) intact.
        let mut intra_text = inline_to_line_item(&make_seg(&fm, cjk_fid, "中文A1", 12.0));
        let before_w = intra_text.width();
        let added = apply_intra_item_ea_auto_spacing(&mut intra_text, true, true);
        assert!(
            (added - 3.0).abs() < 1e-6,
            "文->A adds 3.0pt, got {added:.4}"
        );
        if let LineItem::Text(ref seg) = intra_text {
            let sum_adv: f64 = seg.advances.iter().sum();
            assert!((seg.width - (before_w + 3.0)).abs() < 1e-6);
            assert!(
                (seg.width - sum_adv).abs() < 1e-6,
                "TextSegment width must equal advances sum ({:.4} vs {:.4})",
                seg.width,
                sum_adv
            );
        } else {
            panic!("expected Text");
        }
        // Non-1:1 TextSegment (e.g. ligature) must NOT inflate width without updating advances.
        let mut non_one_to_one = inline_to_line_item(&make_seg(&fm, cjk_fid, "中文A", 12.0));
        if let LineItem::Text(ref mut seg) = non_one_to_one {
            seg.advances.pop();
            seg.width = seg.advances.iter().sum();
        }
        let non_before = non_one_to_one.width();
        assert_eq!(
            apply_intra_item_ea_auto_spacing(&mut non_one_to_one, true, true),
            0.0
        );
        assert_eq!(non_one_to_one.width(), non_before);

        // Intra-item MultilingualTextSegment exercises cluster lookup + add_glyph_advance.
        let ml_base = match make_seg(&fm, cjk_fid, "中文A", 12.0) {
            InlineItem::Text(seg) => seg,
            _ => unreachable!(),
        };
        let ml_adv = ml_base.advances.clone();
        let ml_len = ml_adv.len();
        let ml_clusters: Vec<GlyphCluster> = (0..ml_len as u32)
            .map(|i| GlyphCluster {
                glyph_start: i,
                glyph_end: i + 1,
                char_start: i,
                char_end: i + 1,
            })
            .collect();
        let shaped_ml = MultilingualTextSegment::new(
            ml_base,
            0,
            None,
            crate::font::TextScript::Han,
            TextDirection::LeftToRight,
            0,
            ml_adv,
            vec![0.0; ml_len],
            vec![0.0; ml_len],
            vec![0.0; ml_len],
            ml_clusters,
            false,
        )
        .unwrap();
        let mut ml_item = LineItem::MultilingualText(shaped_ml);
        let ml_before = ml_item.width();
        let ml_added = apply_intra_item_ea_auto_spacing(&mut ml_item, true, true);
        assert!(
            (ml_added - 3.0).abs() < 1e-6,
            "MultilingualText intra-item 文->A must add 3.0pt, got {ml_added:.4}"
        );
        if let LineItem::MultilingualText(ref span) = ml_item {
            let sum_adv: f64 = span.x_advances().iter().sum();
            assert!((span.width() - (ml_before + 3.0)).abs() < 1e-6);
            assert!((span.width() - sum_adv).abs() < 1e-6);
        }

        // 7. D4: Decimal tab with intra-item EA-digit transition before '.' places '.' at the stop.
        let dec_seg = make_seg(&fm, cjk_fid, "中文12.5", 12.0);
        let dec_items = vec![InlineItem::Tab, dec_seg.clone()];
        let dec_stop = 200.0;
        let dec_params = LineBreakParams {
            available_width: 468.0,
            tab_stops: vec![TabStop {
                pos_pt: dec_stop,
                align: TabAlign::Decimal,
                leader: None,
            }],
            auto_space_de: true,
            auto_space_dn: true,
            ..base_params
        };
        let dec_line = break_into_lines(&dec_items, &dec_params, &fm).unwrap();
        let mut x = 0.0;
        let mut dot_x = None;
        for item in &dec_line[0].items {
            match item {
                LineItem::Tab { width, .. } => x += *width,
                LineItem::Text(seg) => {
                    for (idx, ch) in seg.text.chars().enumerate() {
                        if ch == '.' {
                            dot_x = Some(x);
                            break;
                        }
                        x += seg.advances[idx];
                    }
                }
                _ => x += item.width(),
            }
        }
        assert!(
            (dot_x.expect("decimal point") - dec_stop).abs() < 0.05,
            "D4 decimal tab must place '.' at stop={dec_stop}, got {:?}",
            dot_x
        );

        // 8. D4 cross-item: split-run "12" + "元" after a decimal tab aligns end of "12" at dec_stop,
        //    matching single-run "12元" (digit->EA boundary_gap must not enter tab.aligned).
        let seg_12 = make_seg(&fm, lat_fid, "12", 12.0);
        let natural_12_w = inline_item_width(&seg_12);
        let split_dec = vec![InlineItem::Tab, seg_12, make_seg(&fm, cjk_fid, "元", 12.0)];
        let single_dec = vec![InlineItem::Tab, make_seg(&fm, cjk_fid, "12元", 12.0)];
        let split_line = break_into_lines(&split_dec, &dec_params, &fm).unwrap();
        let single_line = break_into_lines(&single_dec, &dec_params, &fm).unwrap();
        let tab_width_of = |line: &LayoutLine| match line.items[0] {
            LineItem::Tab { width, .. } => width,
            _ => panic!("expected leading Tab"),
        };
        let split_digits_end = tab_width_of(&split_line[0]) + natural_12_w;
        assert!(
            (split_digits_end - dec_stop).abs() < 0.05,
            "split-run 12 + 元 must place end of '12' at dec_stop={dec_stop}, got {split_digits_end:.3}"
        );
        let single_digits_natural = fm.shape_text(cjk_fid, "12", 12.0).unwrap().width;
        let single_digits_end = tab_width_of(&single_line[0]) + single_digits_natural;
        assert!(
            (single_digits_end - dec_stop).abs() < 0.05,
            "single-run 12元 must place end of '12' at dec_stop={dec_stop}, got {single_digits_end:.3}"
        );
        // Verify '元' itself begins at dec_stop + 3.0pt in split-run (autoSpaceDN gap preserved).
        let split_yuan_x = tab_width_of(&split_line[0]) + split_line[0].items[1].width();
        assert!(
            (split_yuan_x - (dec_stop + 3.0)).abs() < 0.05,
            "split-run '元' must start at dec_stop + 3.0pt, got {split_yuan_x:.3}"
        );

        // 9. S2 discriminating tests:
        //    (a) next_overflows_after_tab: in word_mode (`break_into_lines_with_opaque_origins`),
        //        left tab + unbroken EA/Latin token ("Aぁ", kept together by UAX#14 AL x CJ) whose
        //        natural width fits at tab_stop=36pt but EA auto-space (+3.0pt) pushes past
        //        line.limit wraps the tab itself onto line 2.
        let tok_unbroken = make_seg(&fm, cjk_fid, "Aぁ", 12.0);
        let raw_tok_w = inline_item_width(&tok_unbroken);
        // On line 1 (ind_first_line=36pt), "X" starts at 36pt so the default tab hits 72pt.
        // On line 2 (indent 0pt), the default tab hits 36pt so tab+Aぁ fits cleanly on line 2.
        let tab_limit = 72.0 + raw_tok_w + 1.0; // fits without +3.0pt EA gap, overflows with it
        let tab_items = vec![
            make_seg(&fm, lat_fid, "X", 12.0),
            InlineItem::Tab,
            tok_unbroken,
        ];
        let (tab_off, _) = break_into_lines_with_opaque_origins(
            &tab_items,
            &LineBreakParams {
                available_width: tab_limit,
                ind_first_line: 36.0,
                auto_space_de: false,
                auto_space_dn: false,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        let (tab_on, _) = break_into_lines_with_opaque_origins(
            &tab_items,
            &LineBreakParams {
                available_width: tab_limit,
                ind_first_line: 36.0,
                auto_space_de: true,
                auto_space_dn: true,
                ..Default::default()
            },
            &fm,
            None,
        )
        .unwrap();
        assert_eq!(
            tab_off.len(),
            1,
            "without autoSpaceDE, tab+Aぁ fits on line 1"
        );
        assert_eq!(
            tab_on.len(),
            2,
            "with autoSpaceDE, tab+Aぁ overflows to line 2"
        );
        assert_eq!(
            tab_on[0].items.len(),
            1,
            "next_overflows_after_tab must move the Tab itself off line 1, got {:?}",
            tab_on[0].items.len()
        );
        assert!(
            matches!(tab_on[1].items[0], LineItem::Tab { .. }),
            "line 2 must start with the wrapped Tab item"
        );

        //    (b) split_overlong_segment: tight limit between natural width and EA-expanded width
        //        must split before the overflowing cluster rather than exceeding limit.
        let overlong = make_seg(&fm, cjk_fid, "中AB", 12.0);
        let over_limit = inline_item_width(&overlong) + 1.0;
        let (over_prefix, _) = split_overlong_segment(
            std::slice::from_ref(&overlong),
            over_limit,
            &fm,
            (true, true),
        )
        .unwrap()
        .expect("EA-expanded overlong segment must split before exceeding limit");
        let over_prefix_w = items_width_with_ea(&over_prefix, true, true);
        assert!(
            over_prefix_w <= over_limit + 0.01,
            "split_overlong_segment prefix ({over_prefix_w:.3}) must not exceed limit ({over_limit:.3})"
        );

        //    (c) fitting_hyphenation: hyphenated prefix after preceding EA char accounts for +3.0pt
        //        EA->Latin boundary gap.
        let hyp_seg = make_seg(&fm, lat_fid, "abcdef", 12.0);
        let hyp_prefix = make_seg(&fm, lat_fid, "abc-", 12.0);
        let hyp_limit = inline_item_width(&hyp_prefix) + 1.0; // fits at prev_end=None, overflows with +3.0pt EA gap
        assert!(
            fitting_hyphenation(&hyp_seg, &[3], 0.0, hyp_limit, &fm, None, (true, true))
                .unwrap()
                .is_some(),
            "without preceding EA char, 'abc-' fits in hyp_limit"
        );
        assert!(
            fitting_hyphenation(
                &hyp_seg,
                &[3],
                0.0,
                hyp_limit,
                &fm,
                Some(('中', 12.0)),
                (true, true),
            )
            .unwrap()
            .is_none(),
            "with preceding 12pt EA char (+3.0pt boundary gap), 'abc-' must not claim to fit in hyp_limit"
        );
    }
}
