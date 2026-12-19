//! Paragraph — a block-level container for runs of text.

use rdocx_oxml::borders::{CT_BorderEdge, CT_PBdr, CT_TabStop, CT_Tabs};
use rdocx_oxml::document::CT_SectPr;
use rdocx_oxml::math::OfficeMath;
use rdocx_oxml::properties::{CT_FramePr, CT_PPr, CT_RPr, CT_Shd};
use rdocx_oxml::ruby::CT_Ruby;
use rdocx_oxml::shared::{
    ST_Border, ST_Jc, ST_PageOrientation, ST_SectionType, ST_TabJc, ST_TabLeader, ST_Underline,
};
use rdocx_oxml::text::{
    AcceptedRunPath, AcceptedRunPathSegment, BreakType, CT_P, CT_R, CommentRangeMarker,
    HyperlinkSpan, RunContent, hyperlink_revision_index,
};
use rdocx_oxml::units::{HalfPoint, Twips};

use crate::run::{Run, RunRef};
use crate::table::TableConditionalFormatting;
use crate::{ContentControlRef, Length, RevisionRef};

/// Descriptive current coordinates of one ruby annotation inside a paragraph.
///
/// `content_index` is the typed `CT_R::content` slot, not the enumeration index
/// of [`RunRef::items`], which interleaves raw XML items. Coordinates are
/// descriptive only and are invalidated by structural edits.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RubyPosition {
    pub run_path: AcceptedRunPath,
    pub content_index: usize,
}

fn direct_ruby_position(paragraph: &CT_P, ruby_index: usize) -> Option<RubyPosition> {
    let mut seen = 0usize;
    for (run_index, run) in paragraph.runs.iter().enumerate() {
        for (content_index, content) in run.content.iter().enumerate() {
            if matches!(content, RunContent::Ruby(_)) {
                if seen == ruby_index {
                    let run_path = paragraph
                        .accepted_run_paths()
                        .into_iter()
                        .find(|path| path.segments() == [AcceptedRunPathSegment::Run(run_index)])?;
                    return Some(RubyPosition {
                        run_path,
                        content_index,
                    });
                }
                seen += 1;
            }
        }
    }
    None
}

/// Paragraph alignment options.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Alignment {
    Left,
    Center,
    Right,
    Justify,
}

/// One direct child of a paragraph, in source order.
#[non_exhaustive]
pub enum ParagraphItemRef<'a> {
    /// A direct run.
    Run(RunRef<'a>),
    /// A hyperlink and its direct children.
    Hyperlink(HyperlinkRef<'a>),
    /// An inline or display OfficeMath equation.
    Equation(&'a OfficeMath),
    /// A paragraph-level content control.
    ContentControl(ContentControlRef<'a>),
    /// A tracked insertion, deletion, or move.
    Revision(RevisionRef<'a>),
    /// The start of a comment range.
    CommentRangeStart {
        /// The comment ID.
        id: i32,
        /// Whether the marker wraps content instead of being empty.
        has_child_content: bool,
    },
    /// The end of a comment range.
    CommentRangeEnd {
        /// The comment ID.
        id: i32,
        /// Whether the marker wraps content instead of being empty.
        has_child_content: bool,
    },
    /// The start of a bookmark.
    BookmarkStart {
        /// The bookmark ID, when present.
        id: Option<i32>,
        /// The bookmark name, when present.
        name: Option<&'a str>,
        /// Whether the marker wraps content instead of being empty.
        has_child_content: bool,
    },
    /// The end of a bookmark.
    BookmarkEnd {
        /// The bookmark ID, when present.
        id: Option<i32>,
        /// Whether the marker wraps content instead of being empty.
        has_child_content: bool,
    },
    /// A preserved paragraph child that rdocx does not model.
    UnsupportedXml(&'a [u8]),
}

/// One direct child within a hyperlink, in source order.
#[non_exhaustive]
pub enum HyperlinkItemRef<'a> {
    /// A run in the hyperlink.
    Run(RunRef<'a>),
    /// A tracked insertion, deletion, or move in the hyperlink.
    Revision(RevisionRef<'a>),
    /// A preserved hyperlink child that rdocx does not model.
    UnsupportedXml(&'a [u8]),
}

/// An immutable paragraph-level hyperlink.
#[derive(Clone, Copy)]
pub struct HyperlinkRef<'a> {
    paragraph: &'a CT_P,
    index: usize,
}

impl<'a> HyperlinkRef<'a> {
    fn inner(&self) -> &'a HyperlinkSpan {
        &self.paragraph.hyperlinks[self.index]
    }

    /// The relationship ID for this hyperlink, when it has an external target.
    pub fn relationship_id(&self) -> Option<&'a str> {
        self.inner().rel_id.as_deref()
    }

    /// The bookmark anchor for this hyperlink, when it has an internal target.
    pub fn anchor(&self) -> Option<&'a str> {
        self.inner().anchor.as_deref()
    }

    /// The optional hyperlink tooltip.
    pub fn tooltip(&self) -> Option<&'a str> {
        self.inner().tooltip.as_deref()
    }

    /// The optional location in the hyperlink target document.
    pub fn doc_location(&self) -> Option<&'a str> {
        self.inner().doc_location.as_deref()
    }

    /// Whether the hyperlink retains attributes outside the modeled reader API.
    pub fn has_unmodeled_semantic_attributes(&self) -> bool {
        self.inner()
            .extra_attributes
            .iter()
            .any(|(name, _)| name != "xmlns" && !name.starts_with("xmlns:"))
    }

    /// Get the combined text of the hyperlink runs.
    pub fn text(&self) -> String {
        let hyperlink = self.inner();
        self.paragraph.runs[hyperlink.run_start..hyperlink.run_end]
            .iter()
            .map(CT_R::text)
            .collect()
    }

    /// Iterate over hyperlink children in source order.
    pub fn items(&self) -> impl Iterator<Item = HyperlinkItemRef<'a>> {
        let hyperlink = self.inner();
        let mut items = Vec::new();
        for relative_index in 0..=hyperlink.run_end - hyperlink.run_start {
            let run_index = hyperlink.run_start + relative_index;
            let revisions = self
                .paragraph
                .revisions
                .iter()
                .filter(|(at, slot, _)| {
                    *at == run_index && hyperlink_revision_index(*slot) == Some(self.index)
                })
                .map(|(_, _, revision)| revision)
                .collect::<Vec<_>>();
            for revision_index in 0..=revisions.len() {
                items.extend(
                    hyperlink
                        .extra_xml
                        .iter()
                        .filter(|(at, before, _)| {
                            *at == relative_index
                                && (*before).min(revisions.len()) == revision_index
                        })
                        .map(|(_, _, raw)| HyperlinkItemRef::UnsupportedXml(raw.as_slice())),
                );
                if let Some(revision) = revisions.get(revision_index) {
                    items.push(HyperlinkItemRef::Revision(RevisionRef { inner: revision }));
                }
            }
            if relative_index < hyperlink.run_end - hyperlink.run_start {
                items.push(HyperlinkItemRef::Run(RunRef {
                    inner: &self.paragraph.runs[run_index],
                }));
            }
        }
        items.into_iter()
    }
}

impl Alignment {
    pub(crate) fn to_st_jc(self) -> ST_Jc {
        match self {
            Alignment::Left => ST_Jc::Left,
            Alignment::Center => ST_Jc::Center,
            Alignment::Right => ST_Jc::Right,
            Alignment::Justify => ST_Jc::Both,
        }
    }

    fn from_st_jc(jc: ST_Jc) -> Self {
        match jc {
            ST_Jc::Center => Alignment::Center,
            ST_Jc::Right | ST_Jc::End => Alignment::Right,
            ST_Jc::Both | ST_Jc::Distribute => Alignment::Justify,
            _ => Alignment::Left,
        }
    }
}

/// Border style for paragraph borders.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BorderStyle {
    None,
    Single,
    Thick,
    Double,
    Dotted,
    Dashed,
    DotDash,
    Wave,
}

impl BorderStyle {
    /// Convert to the OXML `ST_Border` type. Visible to the table module,
    /// which builds cell borders from the same enum.
    pub(crate) fn to_st(self) -> ST_Border {
        match self {
            Self::None => ST_Border::None,
            Self::Single => ST_Border::Single,
            Self::Thick => ST_Border::Thick,
            Self::Double => ST_Border::Double,
            Self::Dotted => ST_Border::Dotted,
            Self::Dashed => ST_Border::Dashed,
            Self::DotDash => ST_Border::DotDash,
            Self::Wave => ST_Border::Wave,
        }
    }
}

/// An immutable paragraph border edge.
#[derive(Debug, Clone, Copy)]
pub struct ParagraphBorderRef<'a> {
    inner: &'a CT_BorderEdge,
}

impl ParagraphBorderRef<'_> {
    /// The OOXML border style name.
    pub fn style(self) -> &'static str {
        self.inner.val.to_str()
    }

    /// Border width in eighths of a point.
    pub fn size_eighths_pt(self) -> Option<u32> {
        self.inner.sz
    }

    /// Space between the border and content in points.
    pub fn space_points(self) -> Option<u32> {
        self.inner.space
    }

    /// Border color, normally a six-digit RGB hex value or `auto`.
    pub fn color(&self) -> Option<&str> {
        self.inner.color.as_deref()
    }
}

/// Tab stop alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TabAlignment {
    Left,
    Center,
    Right,
    Decimal,
    Bar,
    Clear,
    Num,
    List,
    Start,
    End,
}

impl TabAlignment {
    fn to_st(self) -> ST_TabJc {
        match self {
            Self::Left => ST_TabJc::Left,
            Self::Center => ST_TabJc::Center,
            Self::Right => ST_TabJc::Right,
            Self::Decimal => ST_TabJc::Decimal,
            Self::Bar => ST_TabJc::Bar,
            Self::Clear => ST_TabJc::Clear,
            Self::Num => ST_TabJc::Num,
            Self::List => ST_TabJc::List,
            Self::Start => ST_TabJc::Start,
            Self::End => ST_TabJc::End,
        }
    }

    fn from_st(value: ST_TabJc) -> Option<Self> {
        match value {
            ST_TabJc::Left => Some(Self::Left),
            ST_TabJc::Center => Some(Self::Center),
            ST_TabJc::Right => Some(Self::Right),
            ST_TabJc::Decimal => Some(Self::Decimal),
            ST_TabJc::Bar => Some(Self::Bar),
            ST_TabJc::Clear => Some(Self::Clear),
            ST_TabJc::Num => Some(Self::Num),
            ST_TabJc::List => Some(Self::List),
            ST_TabJc::Start => Some(Self::Start),
            ST_TabJc::End => Some(Self::End),
        }
    }
}

/// Tab leader character.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TabLeader {
    None,
    Dot,
    Hyphen,
    Underscore,
    Heavy,
    MiddleDot,
}

impl TabLeader {
    fn to_st(self) -> ST_TabLeader {
        match self {
            Self::None => ST_TabLeader::None,
            Self::Dot => ST_TabLeader::Dot,
            Self::Hyphen => ST_TabLeader::Hyphen,
            Self::Underscore => ST_TabLeader::Underscore,
            Self::Heavy => ST_TabLeader::Heavy,
            Self::MiddleDot => ST_TabLeader::MiddleDot,
        }
    }

    fn from_st(value: ST_TabLeader) -> Option<Self> {
        match value {
            ST_TabLeader::None => Some(Self::None),
            ST_TabLeader::Dot => Some(Self::Dot),
            ST_TabLeader::Hyphen => Some(Self::Hyphen),
            ST_TabLeader::Underscore => Some(Self::Underscore),
            ST_TabLeader::Heavy => Some(Self::Heavy),
            ST_TabLeader::MiddleDot => Some(Self::MiddleDot),
        }
    }
}

/// One edge in the paragraph border model.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ParagraphBorderEdge {
    /// The top edge.
    Top,
    /// The bottom edge.
    Bottom,
    /// The left edge.
    Left,
    /// The right edge.
    Right,
    /// The edge drawn between consecutive paragraphs that share a border.
    Between,
    /// The bar edge drawn beside the paragraph.
    Bar,
}

/// Text flow written to `w:textDirection` for a paragraph.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ParagraphTextDirection {
    /// Horizontal text from left to right, with lines from top to bottom.
    LeftToRightTopToBottom,
    /// Vertical text from top to bottom, with lines from right to left.
    TopToBottomRightToLeft,
    /// Vertical text from bottom to top, with lines from left to right.
    BottomToTopLeftToRight,
    /// Vertically oriented left-to-right text with top-to-bottom lines.
    LeftToRightTopToBottomVertical,
    /// Vertically oriented top-to-bottom text with right-to-left lines.
    TopToBottomRightToLeftVertical,
    /// Vertically oriented top-to-bottom text with left-to-right lines.
    TopToBottomLeftToRightVertical,
}

impl ParagraphTextDirection {
    fn from_str(value: &str) -> Option<Self> {
        match value {
            "lrTb" => Some(Self::LeftToRightTopToBottom),
            "tbRl" => Some(Self::TopToBottomRightToLeft),
            "btLr" => Some(Self::BottomToTopLeftToRight),
            "lrTbV" => Some(Self::LeftToRightTopToBottomVertical),
            "tbRlV" => Some(Self::TopToBottomRightToLeftVertical),
            "tbLrV" => Some(Self::TopToBottomLeftToRightVertical),
            _ => None,
        }
    }

    fn to_str(self) -> &'static str {
        match self {
            Self::LeftToRightTopToBottom => "lrTb",
            Self::TopToBottomRightToLeft => "tbRl",
            Self::BottomToTopLeftToRight => "btLr",
            Self::LeftToRightTopToBottomVertical => "lrTbV",
            Self::TopToBottomRightToLeftVertical => "tbRlV",
            Self::TopToBottomLeftToRightVertical => "tbLrV",
        }
    }
}

/// Vertical alignment of characters on a line, written to `w:textAlignment`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ParagraphTextAlignment {
    /// Align to the top of the line.
    Top,
    /// Centre on the line.
    Center,
    /// Align to the baseline.
    Baseline,
    /// Align to the bottom of the line.
    Bottom,
    /// Let the consumer choose.
    Auto,
}

impl ParagraphTextAlignment {
    fn from_str(value: &str) -> Option<Self> {
        match value {
            "top" => Some(Self::Top),
            "center" => Some(Self::Center),
            "baseline" => Some(Self::Baseline),
            "bottom" => Some(Self::Bottom),
            "auto" => Some(Self::Auto),
            _ => None,
        }
    }

    fn to_str(self) -> &'static str {
        match self {
            Self::Top => "top",
            Self::Center => "center",
            Self::Baseline => "baseline",
            Self::Bottom => "bottom",
            Self::Auto => "auto",
        }
    }
}

/// Which lines a text box tightens against, written to `w:textboxTightWrap`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TextboxTightWrap {
    /// Wrap against the full text box width.
    None,
    /// Wrap tightly against every line.
    AllLines,
    /// Wrap tightly against the first and last line only.
    FirstAndLastLine,
    /// Wrap tightly against the first line only.
    FirstLineOnly,
    /// Wrap tightly against the last line only.
    LastLineOnly,
}

impl TextboxTightWrap {
    fn from_str(value: &str) -> Option<Self> {
        match value {
            "none" => Some(Self::None),
            "allLines" => Some(Self::AllLines),
            "firstAndLastLine" => Some(Self::FirstAndLastLine),
            "firstLineOnly" => Some(Self::FirstLineOnly),
            "lastLineOnly" => Some(Self::LastLineOnly),
            _ => None,
        }
    }

    fn to_str(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::AllLines => "allLines",
            Self::FirstAndLastLine => "firstAndLastLine",
            Self::FirstLineOnly => "firstLineOnly",
            Self::LastLineOnly => "lastLineOnly",
        }
    }
}

/// Drop cap placement for a text frame.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DropCap {
    /// The frame is not a drop cap.
    None,
    /// The drop cap sits inside the text margin.
    Drop,
    /// The drop cap sits in the margin.
    Margin,
}

impl DropCap {
    fn from_str(value: &str) -> Option<Self> {
        match value {
            "none" => Some(Self::None),
            "drop" => Some(Self::Drop),
            "margin" => Some(Self::Margin),
            _ => None,
        }
    }

    fn to_str(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::Drop => "drop",
            Self::Margin => "margin",
        }
    }
}

/// How surrounding text wraps around a text frame.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FrameWrap {
    /// Let the consumer choose.
    Auto,
    /// Never place text beside the frame.
    NotBeside,
    /// Wrap around the frame rectangle.
    Around,
    /// Wrap tightly against the frame.
    Tight,
    /// Wrap through the frame.
    Through,
    /// Do not wrap text around the frame.
    None,
}

impl FrameWrap {
    fn from_str(value: &str) -> Option<Self> {
        match value {
            "auto" => Some(Self::Auto),
            "notBeside" => Some(Self::NotBeside),
            "around" => Some(Self::Around),
            "tight" => Some(Self::Tight),
            "through" => Some(Self::Through),
            "none" => Some(Self::None),
            _ => None,
        }
    }

    fn to_str(self) -> &'static str {
        match self {
            Self::Auto => "auto",
            Self::NotBeside => "notBeside",
            Self::Around => "around",
            Self::Tight => "tight",
            Self::Through => "through",
            Self::None => "none",
        }
    }
}

/// What a text frame position is measured from.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FrameAnchor {
    /// Measured from the page margin.
    Margin,
    /// Measured from the page edge.
    Page,
    /// Measured from the surrounding text.
    Text,
}

impl FrameAnchor {
    fn from_str(value: &str) -> Option<Self> {
        match value {
            "margin" => Some(Self::Margin),
            "page" => Some(Self::Page),
            "text" => Some(Self::Text),
            _ => None,
        }
    }

    fn to_str(self) -> &'static str {
        match self {
            Self::Margin => "margin",
            Self::Page => "page",
            Self::Text => "text",
        }
    }
}

/// Text frame placement for a paragraph, the checked mirror of `w:framePr`.
///
/// Relative alignment (`w:xAlign`, `w:yAlign`), the height rule (`w:hRule`) and
/// any producer attribute are not mirrored. Writing a frame through this type
/// leaves whatever the document already stored for them in place.
#[derive(Debug, Clone, Copy, Default, PartialEq)]
pub struct ParagraphFrame {
    /// Frame width.
    pub width: Option<Length>,
    /// Frame height.
    pub height: Option<Length>,
    /// Horizontal distance from the surrounding text.
    pub horizontal_space: Option<Length>,
    /// Vertical distance from the surrounding text.
    pub vertical_space: Option<Length>,
    /// Absolute horizontal position from the horizontal anchor.
    pub horizontal_position: Option<Length>,
    /// Absolute vertical position from the vertical anchor.
    pub vertical_position: Option<Length>,
    /// What the horizontal position is measured from.
    pub horizontal_anchor: Option<FrameAnchor>,
    /// What the vertical position is measured from.
    pub vertical_anchor: Option<FrameAnchor>,
    /// How surrounding text wraps around the frame.
    pub wrap: Option<FrameWrap>,
    /// Drop cap placement.
    pub drop_cap: Option<DropCap>,
    /// Drop cap height in lines.
    pub drop_cap_lines: Option<u32>,
    /// Whether the frame stays with the paragraph it anchors.
    pub anchor_lock: Option<bool>,
}

impl ParagraphFrame {
    fn from_ct(frame: &CT_FramePr) -> Self {
        ParagraphFrame {
            width: frame.w.map(|twips| Length::twips(twips.0)),
            height: frame.h.map(|twips| Length::twips(twips.0)),
            horizontal_space: frame.h_space.map(|twips| Length::twips(twips.0)),
            vertical_space: frame.v_space.map(|twips| Length::twips(twips.0)),
            horizontal_position: frame.x.map(|twips| Length::twips(twips.0)),
            vertical_position: frame.y.map(|twips| Length::twips(twips.0)),
            horizontal_anchor: frame.h_anchor.as_deref().and_then(FrameAnchor::from_str),
            vertical_anchor: frame.v_anchor.as_deref().and_then(FrameAnchor::from_str),
            wrap: frame.wrap.as_deref().and_then(FrameWrap::from_str),
            drop_cap: frame.drop_cap.as_deref().and_then(DropCap::from_str),
            drop_cap_lines: frame.lines,
            anchor_lock: frame.anchor_lock,
        }
    }

    fn apply_to(self, frame: &mut CT_FramePr) {
        frame.w = self.width.map(Length::as_twips);
        frame.h = self.height.map(Length::as_twips);
        frame.h_space = self.horizontal_space.map(Length::as_twips);
        frame.v_space = self.vertical_space.map(Length::as_twips);
        frame.x = self.horizontal_position.map(Length::as_twips);
        frame.y = self.vertical_position.map(Length::as_twips);
        frame.h_anchor = self
            .horizontal_anchor
            .map(|anchor| anchor.to_str().to_owned());
        frame.v_anchor = self
            .vertical_anchor
            .map(|anchor| anchor.to_str().to_owned());
        frame.wrap = self.wrap.map(|wrap| wrap.to_str().to_owned());
        frame.drop_cap = self.drop_cap.map(|drop_cap| drop_cap.to_str().to_owned());
        frame.lines = self.drop_cap_lines;
        frame.anchor_lock = self.anchor_lock;
    }
}

/// An immutable tab stop.
#[derive(Debug, Clone, Copy)]
pub struct TabStopRef<'a> {
    inner: &'a CT_TabStop,
    source: Option<&'a [u8]>,
}

impl TabStopRef<'_> {
    /// Checked direct token projection, distinguishing unsupported source from absence.
    pub fn checked_values(self) -> crate::Result<(TabAlignment, Option<TabLeader>)> {
        let (alignment, leader) = match (self.source, self.inner.source_occurrence) {
            (Some(source), Some(occurrence)) => CT_Tabs::source_tokens(source, occurrence)?,
            _ => (self.inner.val, self.inner.leader),
        };
        let alignment = TabAlignment::from_st(alignment)
            .ok_or_else(|| crate::Error::Other("unsupported tab alignment".to_owned()))?;
        Ok((alignment, leader.and_then(TabLeader::from_st)))
    }

    /// Legacy modeled alignment projection. Use `checked_values` to reject
    /// unsupported imported source tokens instead of exposing their parser fallback.
    pub fn alignment(self) -> Option<TabAlignment> {
        TabAlignment::from_st(self.inner.val)
    }

    /// The tab stop position from the leading text margin.
    pub fn position(self) -> Length {
        Length::twips(self.inner.pos.0)
    }

    /// Legacy modeled leader projection. Use `checked_values` to distinguish
    /// an absent leader from an unsupported imported token.
    pub fn leader(self) -> Option<TabLeader> {
        self.inner.leader.and_then(TabLeader::from_st)
    }
}

/// A mutable handle on the paragraph mark's own run properties.
///
/// The paragraph mark is the pilcrow at the end of a paragraph. Its formatting
/// lives in `w:pPr/w:rPr` and is what Word applies to the mark itself.
pub struct ParagraphMark<'a> {
    inner: &'a mut CT_RPr,
}

impl ParagraphMark<'_> {
    /// Set bold formatting on the paragraph mark.
    pub fn bold(mut self, val: bool) -> Self {
        self.set_bold(val);
        self
    }

    /// Set bold formatting on the paragraph mark in place.
    pub fn set_bold(&mut self, val: bool) {
        self.set_bold_value(Some(val));
    }

    /// Set or clear direct bold formatting on the paragraph mark.
    pub fn set_bold_value(&mut self, val: Option<bool>) {
        self.inner.bold = val;
        self.inner.bold_cs = val;
    }

    /// Set italic formatting on the paragraph mark.
    pub fn italic(mut self, val: bool) -> Self {
        self.set_italic(val);
        self
    }

    /// Set italic formatting on the paragraph mark in place.
    pub fn set_italic(&mut self, val: bool) {
        self.set_italic_value(Some(val));
    }

    /// Set or clear direct italic formatting on the paragraph mark.
    pub fn set_italic_value(&mut self, val: Option<bool>) {
        self.inner.italic = val;
        self.inner.italic_cs = val;
    }

    /// Set underline formatting on the paragraph mark.
    pub fn underline(mut self, val: bool) -> Self {
        self.set_underline(val);
        self
    }

    /// Set underline formatting on the paragraph mark in place.
    pub fn set_underline(&mut self, val: bool) {
        self.set_underline_value(Some(val));
    }

    /// Set or clear direct underline formatting on the paragraph mark.
    pub fn set_underline_value(&mut self, val: Option<bool>) {
        self.inner.underline = val.map(|val| {
            if val {
                ST_Underline::Single
            } else {
                ST_Underline::None
            }
        });
    }

    /// Set strikethrough formatting on the paragraph mark.
    pub fn strike(mut self, val: bool) -> Self {
        self.set_strike(val);
        self
    }

    /// Set strikethrough formatting on the paragraph mark in place.
    pub fn set_strike(&mut self, val: bool) {
        self.set_strike_value(Some(val));
    }

    /// Set or clear direct strikethrough formatting on the paragraph mark.
    pub fn set_strike_value(&mut self, val: Option<bool>) {
        self.inner.strike = val;
    }

    /// Set the paragraph mark font size in points.
    pub fn size(mut self, pt: f64) -> Self {
        self.set_size(pt);
        self
    }

    /// Set the paragraph mark font size in points in place.
    pub fn set_size(&mut self, pt: f64) {
        self.set_size_value(Some(pt));
    }

    /// Set or clear the direct paragraph mark font size.
    pub fn set_size_value(&mut self, pt: Option<f64>) {
        let half_points = pt.map(HalfPoint::from_pt);
        self.inner.sz = half_points;
        self.inner.sz_cs = half_points;
    }

    /// Set the paragraph mark font name.
    pub fn font(mut self, name: &str) -> Self {
        self.set_font(name);
        self
    }

    /// Set the paragraph mark font name in place.
    pub fn set_font(&mut self, name: &str) {
        self.set_font_value(Some(name));
    }

    /// Set or clear the direct paragraph mark font name.
    pub fn set_font_value(&mut self, name: Option<&str>) {
        self.inner.font_ascii = name.map(str::to_owned);
        self.inner.font_hansi = name.map(str::to_owned);
        self.inner.font_east_asia = name.map(str::to_owned);
        self.inner.font_cs = name.map(str::to_owned);
    }

    /// Set the paragraph mark color as a hex string, e.g. "FF0000".
    pub fn color(mut self, hex: &str) -> Self {
        self.set_color(hex);
        self
    }

    /// Set the paragraph mark color in place.
    pub fn set_color(&mut self, hex: &str) {
        self.set_color_value(Some(hex));
    }

    /// Set or clear the direct paragraph mark color.
    pub fn set_color_value(&mut self, hex: Option<&str>) {
        self.inner.color = hex.map(str::to_owned);
    }
}

/// An immutable view of the paragraph mark's own run properties.
#[derive(Debug, Clone, Copy)]
pub struct ParagraphMarkRef<'a> {
    inner: Option<&'a CT_RPr>,
}

impl ParagraphMarkRef<'_> {
    /// Whether the paragraph carries any direct mark formatting.
    pub fn is_present(&self) -> bool {
        self.inner.is_some()
    }

    /// Direct bold formatting on the paragraph mark.
    pub fn bold_value(&self) -> Option<bool> {
        self.inner.and_then(|rpr| rpr.bold)
    }

    /// Direct italic formatting on the paragraph mark.
    pub fn italic_value(&self) -> Option<bool> {
        self.inner.and_then(|rpr| rpr.italic)
    }

    /// Direct underline formatting on the paragraph mark.
    pub fn underline_value(&self) -> Option<bool> {
        self.inner
            .and_then(|rpr| rpr.underline)
            .map(|underline| underline != ST_Underline::None)
    }

    /// Direct strikethrough formatting on the paragraph mark.
    pub fn strike_value(&self) -> Option<bool> {
        self.inner.and_then(|rpr| rpr.strike)
    }

    /// The direct paragraph mark font size in points.
    pub fn size(&self) -> Option<f64> {
        self.inner.and_then(|rpr| rpr.sz).map(HalfPoint::to_pt)
    }

    /// The direct paragraph mark font name.
    pub fn font_name(&self) -> Option<&str> {
        self.inner.and_then(|rpr| rpr.font_ascii.as_deref())
    }

    /// The direct paragraph mark color.
    pub fn color(&self) -> Option<&str> {
        self.inner.and_then(|rpr| rpr.color.as_deref())
    }
}

/// The `w:line` value, in 240ths of a line, that `w:lineRule="auto"` stores
/// for a line multiple.
///
/// A multiple equal to `n / 240.0` for an `n` inside the signed 32-bit range
/// writes `n`, including when the raw product is one ulp away from `n`. Any
/// other multiple truncates toward zero. A value outside that domain saturates
/// the same way a bare cast does, and NaN becomes zero.
#[doc(hidden)]
pub fn auto_line_spacing(multiple: f64) -> Twips {
    let scaled = multiple * 240.0;
    let nearest = scaled.round();
    if nearest >= i32::MIN as f64 && nearest <= i32::MAX as f64 && nearest / 240.0 == multiple {
        Twips(nearest as i32)
    } else {
        Twips(scaled as i32)
    }
}

/// A mutable reference to a paragraph in a document.
pub struct Paragraph<'a> {
    pub(crate) inner: ParagraphStorage<'a>,
}

pub(crate) enum ParagraphStorage<'a> {
    Borrowed(&'a mut CT_P),
    Observed(&'a mut rdocx_oxml::document::NamespaceEditedParagraph),
    Control(Option<rdocx_oxml::document::ParagraphCowEdit<'a>>),
}

impl ParagraphStorage<'_> {
    fn runs_mut(&mut self) -> &mut Vec<CT_R> {
        match self {
            Self::Observed(paragraph) => paragraph.runs_mut(),
            other => &mut other.runs,
        }
    }

    fn borders_mut(&mut self) -> &mut Option<Box<CT_PBdr>> {
        match self {
            Self::Observed(paragraph) => paragraph.borders_mut(),
            other => &mut other.properties.get_or_insert_default().borders,
        }
    }

    fn install_tabs(
        &mut self,
        mut candidate: CT_PPr,
        forced: Option<usize>,
    ) -> rdocx_oxml::Result<()> {
        match self {
            Self::Observed(paragraph) => paragraph.replace_tabs(candidate.tabs, forced),
            other => {
                candidate.refresh_tabs_source(forced)?;
                other.properties = Some(candidate);
                Ok(())
            }
        }
    }

    fn replace_accepted_run(
        &mut self,
        path: &AcceptedRunPath,
        replacement: CT_R,
    ) -> rdocx_oxml::Result<bool> {
        match self {
            Self::Borrowed(paragraph) => paragraph.replace_accepted_run(path, replacement),
            Self::Observed(paragraph) => paragraph
                .untracked_paragraph_mut()
                .replace_accepted_run(path, replacement),
            Self::Control(guard) => guard
                .as_mut()
                .expect("live paragraph edit")
                .replace_accepted_run(path, replacement),
        }
    }
    fn remove_accepted_run(&mut self, path: &AcceptedRunPath) -> rdocx_oxml::Result<()> {
        match self {
            Self::Borrowed(paragraph) => paragraph.remove_accepted_run(path),
            Self::Observed(paragraph) => paragraph
                .untracked_paragraph_mut()
                .remove_accepted_run(path),
            Self::Control(guard) => guard
                .as_mut()
                .expect("live paragraph edit")
                .remove_accepted_run(path),
        }
    }
    fn insert_bookmark_start(&mut self, index: usize, id: i32, name: &str) -> bool {
        match self {
            Self::Borrowed(paragraph) => paragraph.insert_bookmark_start(index, id, name),
            Self::Observed(paragraph) => paragraph
                .untracked_paragraph_mut()
                .insert_bookmark_start(index, id, name),
            Self::Control(guard) => guard
                .as_mut()
                .expect("live paragraph edit")
                .insert_bookmark_start(index, id, name),
        }
    }
    fn insert_bookmark_end(&mut self, index: usize, id: i32) -> bool {
        match self {
            Self::Borrowed(paragraph) => paragraph.insert_bookmark_end(index, id),
            Self::Observed(paragraph) => paragraph
                .untracked_paragraph_mut()
                .insert_bookmark_end(index, id),
            Self::Control(guard) => guard
                .as_mut()
                .expect("live paragraph edit")
                .insert_bookmark_end(index, id),
        }
    }
}
impl std::ops::Deref for ParagraphStorage<'_> {
    type Target = CT_P;
    fn deref(&self) -> &CT_P {
        match self {
            Self::Borrowed(paragraph) => paragraph,
            Self::Observed(paragraph) => paragraph.paragraph(),
            Self::Control(guard) => guard.as_ref().expect("live paragraph edit").paragraph(),
        }
    }
}
impl std::ops::DerefMut for ParagraphStorage<'_> {
    fn deref_mut(&mut self) -> &mut CT_P {
        match self {
            Self::Borrowed(paragraph) => paragraph,
            Self::Observed(paragraph) => paragraph.untracked_paragraph_mut(),
            Self::Control(guard) => guard
                .as_mut()
                .expect("live paragraph edit")
                .untracked_paragraph_mut(),
        }
    }
}
impl Drop for Paragraph<'_> {
    fn drop(&mut self) {
        if let ParagraphStorage::Control(edit) = &mut self.inner {
            drop(edit.take());
        }
    }
}

impl<'a> Paragraph<'a> {
    /// Edit a paragraph built by [`crate::Document::detached_text_paragraph`]
    /// before it is placed.
    #[doc(hidden)]
    pub fn detached(inner: &'a mut CT_P) -> Self {
        Self {
            inner: ParagraphStorage::Borrowed(inner),
        }
    }

    /// Get the combined text of all runs, with the text of the runs inside
    /// smart tags, inline custom XML elements and simple fields.
    pub fn text(&self) -> String {
        self.inner.accepted_text()
    }

    /// Replace the paragraph content with one run holding `text`, as
    /// python-docx's `Paragraph.text` setter does.
    ///
    /// The paragraph keeps its properties (`w:pPr`), with its paragraph mark
    /// formatting and any section break, and the attributes of `w:p` itself.
    /// Every run, hyperlink, field, picture, content control, tracked change
    /// and other inline child is replaced by one run without direct
    /// formatting. A tab becomes `w:tab` and a line feed or a carriage return
    /// becomes `w:br`, as in python-docx. Empty text leaves no run, like
    /// [`crate::Document::add_paragraph`] with empty text.
    ///
    /// The paragraph keeps comment ranges and bookmarks, and retains
    /// permission ranges in admitted inline owners. Their starts move before
    /// the new run, their ends after it, and each comment reference follows
    /// in its own run. A range inside the paragraph then covers the new text,
    /// and one that crosses the paragraph edge keeps its far end. When a
    /// permission endpoint participates, the replacement must preserve the
    /// paragraph's checked endpoint sequence.
    ///
    /// The edit also rejects a paragraph whose field
    /// characters and field code do not balance within it, such as one
    /// paragraph of a table of contents, or a paragraph holding only one end
    /// of a tracked move range or a custom XML revision range. When
    /// both ends of such a range are in the paragraph, both go with the
    /// tracked change they mark. On error the paragraph is unchanged.
    pub fn set_text(&mut self, text: &str) -> crate::Result<()> {
        let mut source_xml = Vec::new();
        self.inner
            .to_xml(&mut quick_xml::Writer::new(&mut source_xml))?;
        let anchors = RangeAnchors::scan(&source_xml)?;
        let mut paragraph = CT_P::new();
        paragraph.properties = self.inner.properties.clone();
        paragraph.extra_xml = self
            .inner
            .extra_xml
            .iter()
            .filter(|(position, raw)| CT_P::raw_is_root_attributes(*position, raw))
            .cloned()
            .collect();
        if !text.is_empty() {
            let mut inner = CT_R::new("");
            inner.content.clear();
            let mut run = Run { inner: &mut inner };
            let mut pending = String::new();
            for character in text.chars() {
                if !matches!(character, '\t' | '\n' | '\r') {
                    pending.push(character);
                    continue;
                }
                if !pending.is_empty() {
                    run.add_text(&pending);
                    pending.clear();
                }
                if character == '\t' {
                    run.add_tab();
                } else {
                    run.add_break(crate::BreakKind::Line);
                }
            }
            if !pending.is_empty() {
                run.add_text(&pending);
            }
            paragraph.runs.push(inner);
        }

        let end = paragraph.runs.len();
        for id in &anchors.comment_starts {
            paragraph.comment_ranges.push(CommentRangeMarker::Start {
                id: *id,
                run_index: 0,
                raw_before: 0,
                has_child_content: false,
            });
        }
        for (id, name) in &anchors.bookmark_starts {
            if !paragraph.insert_bookmark_start(0, *id, name) {
                return Err(crate::Error::Other(format!(
                    "bookmark {name} could not be kept in the paragraph"
                )));
            }
        }
        for raw in &anchors.permission_starts {
            paragraph.extra_xml.push((0, raw.clone()));
        }
        for id in &anchors.bookmark_ends {
            if !paragraph.insert_bookmark_end(end, *id) {
                return Err(crate::Error::Other(format!(
                    "bookmark end {id} could not be kept in the paragraph"
                )));
            }
        }
        for raw in &anchors.permission_ends {
            paragraph.extra_xml.push((end, raw.clone()));
        }
        let raw_before = paragraph
            .extra_xml
            .iter()
            .filter(|(position, _)| *position == end)
            .count();
        for id in &anchors.comment_ends {
            paragraph.comment_ranges.push(CommentRangeMarker::End {
                id: *id,
                run_index: end,
                raw_before,
                has_child_content: false,
            });
        }
        for id in &anchors.comment_references {
            let mut reference = CT_R::new("");
            reference.content = vec![RunContent::CommentReference {
                id: *id,
                raw_before: 0,
            }];
            paragraph.runs.push(reference);
        }
        if !anchors.permission_starts.is_empty() || !anchors.permission_ends.is_empty() {
            let mut replacement_xml = Vec::new();
            paragraph.to_xml(&mut quick_xml::Writer::new(&mut replacement_xml))?;
            crate::comments::require_same_checked_endpoint_order(&source_xml, &replacement_xml)?;
        }
        if let ParagraphStorage::Observed(owner) = &mut self.inner {
            owner.replace_content_preserving_properties(paragraph);
        } else {
            *self.inner = paragraph;
        }
        Ok(())
    }

    /// Iterate over typed equations in paragraph source order.
    pub fn equations(&self) -> impl Iterator<Item = &OfficeMath> {
        self.inner.equations.iter().map(|(_, _, equation)| equation)
    }

    /// Get an equation by equation index.
    pub fn equation(&self, index: usize) -> Option<&OfficeMath> {
        self.inner
            .equations
            .get(index)
            .map(|(_, _, equation)| equation)
    }

    /// Get a mutable equation by equation index.
    pub fn equation_mut(&mut self, index: usize) -> Option<&mut OfficeMath> {
        self.inner.equations.get(index)?;
        self.inner
            .equations
            .get_mut(index)
            .map(|(_, _, equation)| equation)
    }

    /// Append an inline or display equation at the final run boundary.
    pub fn add_equation(&mut self, equation: OfficeMath) -> crate::Result<()> {
        let run_index = self.inner.runs.len();
        let raw_before = self
            .inner
            .extra_xml
            .iter()
            .filter(|(position, _)| *position == run_index)
            .count();
        let raw = equation.to_xml()?;
        self.inner.extra_xml.push((run_index, raw));
        self.inner.equations.push((run_index, raw_before, equation));
        Ok(())
    }

    /// Append a footnote reference run (`<w:footnoteReference w:id="..."/>`).
    /// The footnote content itself is added via `Document::add_footnote`.
    pub fn add_footnote_ref(&mut self, id: i32) {
        use rdocx_oxml::text::{CT_R, RunContent};
        let mut r = CT_R::new("");
        r.content = vec![RunContent::FootnoteRef {
            id,
            custom_mark: None,
        }];
        self.inner.runs_mut().push(r);
    }

    /// Add a run with the given text and return a mutable reference for chaining.
    pub fn add_run(&mut self, text: &str) -> Run<'_> {
        self.inner.runs_mut().push(CT_R::new(text));
        Run {
            inner: self.inner.runs_mut().last_mut().unwrap(),
        }
    }

    /// Add a ruby phonetic guide in its own run and return its direct-ruby
    /// ordinal in this paragraph.
    ///
    /// The base text lives inside `w:rubyBase` owned by the new run, so
    /// [`Self::text`] returns it once in reading order while the phonetic text
    /// stays in `w:rt` and is excluded from ordinary text extraction. Use
    /// [`Self::ruby_mut`] to set explicit geometry in `w:rubyPr`.
    pub fn add_ruby(&mut self, base: &str, phonetic: &str) -> usize {
        let mut run = CT_R::new("");
        run.content = vec![RunContent::Ruby(CT_Ruby::from_parts(
            None,
            vec![CT_R::new(phonetic)],
            vec![CT_R::new(base)],
        ))];
        self.inner.runs_mut().push(run);
        self.rubies().count() - 1
    }

    /// Iterate over the paragraph's direct run-owned ruby annotations in
    /// run/content order.
    pub fn rubies(&self) -> impl Iterator<Item = &CT_Ruby> {
        self.inner.runs.iter().flat_map(|run| {
            run.content.iter().filter_map(|content| match content {
                RunContent::Ruby(ruby) => Some(ruby),
                _ => None,
            })
        })
    }

    /// Get one direct ruby annotation by ordinal.
    pub fn ruby(&self, index: usize) -> Option<&CT_Ruby> {
        self.rubies().nth(index)
    }

    /// Get one direct ruby annotation mutably by ordinal.
    pub fn ruby_mut(&mut self, index: usize) -> Option<&mut CT_Ruby> {
        self.ruby(index)?;
        self.inner
            .runs
            .iter_mut()
            .flat_map(|run| {
                run.content.iter_mut().filter_map(|content| match content {
                    RunContent::Ruby(ruby) => Some(ruby),
                    _ => None,
                })
            })
            .nth(index)
    }

    /// Descriptive coordinates of the `ruby_index`-th direct ruby annotation.
    pub fn ruby_position(&self, ruby_index: usize) -> Option<RubyPosition> {
        direct_ruby_position(&self.inner, ruby_index)
    }

    /// Split one base run inside the ruby located at `position` at a Unicode
    /// scalar offset of its literal text.
    ///
    /// Validates the path, ruby slot, base index, and offset on a cloned
    /// candidate run and commits atomically on success. Zero and end return a
    /// base-run boundary without splitting; an interior offset inserts one base
    /// run while preserving annotation runs and neighboring items.
    pub fn split_ruby_base_run(
        &mut self,
        position: &RubyPosition,
        base_index: usize,
        literal_offset: usize,
    ) -> crate::Result<usize> {
        let Some(run) = self.inner.accepted_run(&position.run_path) else {
            return Err(crate::Error::Other(
                "ruby position does not name an accepted run in this paragraph".into(),
            ));
        };
        let Some(RunContent::Ruby(original)) = run.content.get(position.content_index) else {
            return Err(crate::Error::Other(format!(
                "content slot {} is not a ruby annotation",
                position.content_index
            )));
        };
        let original_count = original.base_runs().len();
        let mut candidate = run.clone();
        let boundary = candidate
            .split_ruby_base_run(position.content_index, base_index, literal_offset)
            .map_err(|error| crate::Error::Other(error.to_string()))?;
        if !position
            .run_path
            .segments()
            .iter()
            .any(|segment| matches!(segment, AcceptedRunPathSegment::Revision(_)))
            && matches!(&candidate.content[position.content_index],RunContent::Ruby(after) if after.base_runs().len()==original_count)
        {
            return Ok(boundary);
        }
        if !self
            .inner
            .replace_accepted_run(&position.run_path, candidate)?
        {
            return Err(crate::Error::Other(
                "ruby owner run disappeared before commit".into(),
            ));
        }
        Ok(boundary)
    }

    /// Add a run that clones the paragraph mark's direct run properties.
    pub fn add_run_inheriting_mark(&mut self, text: &str) -> Run<'_> {
        let properties = self
            .inner
            .properties
            .as_ref()
            .and_then(|properties| properties.rpr.clone());
        let mut run = CT_R::new(text);
        run.properties = properties;
        self.inner.runs_mut().push(run);
        Run {
            inner: self.inner.runs_mut().last_mut().unwrap(),
        }
    }

    /// Add a line break in its own run.
    pub fn add_line_break(&mut self) {
        let mut run = CT_R::new("");
        run.content = vec![RunContent::Break(BreakType::Line)];
        self.inner.runs_mut().push(run);
    }

    /// Add a tab in its own run.
    pub(crate) fn add_tab(&mut self) {
        let mut run = CT_R::new("");
        run.content = vec![RunContent::Tab];
        self.inner.runs_mut().push(run);
    }

    /// Append an inline picture run using an existing document relationship.
    pub(crate) fn add_picture(&mut self, rel_id: &str, width: Length, height: Length) -> &mut CT_R {
        use rdocx_oxml::drawing::{CT_Drawing, CT_Inline};

        let inline = CT_Inline::new(rel_id, width.to_emu(), height.to_emu());
        let drawing = CT_Drawing::inline(inline);
        let mut run = CT_R::new("");
        run.content = vec![RunContent::Drawing(drawing)];
        self.inner.runs_mut().push(run);
        self.inner
            .runs
            .last_mut()
            .expect("picture run was appended")
    }

    /// Add a run wrapped in an external hyperlink relationship.
    ///
    /// Obtain `relationship_id` from
    /// [`crate::Document::add_hyperlink_relationship`]. Returning the run
    /// allows the hyperlink text to receive the same direct formatting as any
    /// other run.
    pub fn add_hyperlink(&mut self, text: &str, relationship_id: &str) -> Run<'_> {
        self.add_hyperlink_with_tooltip(text, relationship_id, None)
            .expect("an absent tooltip contains no invalid XML characters")
    }

    /// Add a hyperlink run and optionally set its user-facing hover tooltip.
    pub fn add_hyperlink_with_tooltip(
        &mut self,
        text: &str,
        relationship_id: &str,
        tooltip: Option<&str>,
    ) -> crate::Result<Run<'_>> {
        if let Some(tooltip) = tooltip {
            oxml_core::xml::reject_non_xml_characters("hyperlink tooltip", tooltip)?;
        }
        let run_start = self.inner.runs.len();
        let mut run = CT_R::new(text);
        run.properties = Some(rdocx_oxml::properties::CT_RPr {
            style_id: Some("Hyperlink".into()),
            ..Default::default()
        });
        self.inner.runs_mut().push(run);
        self.inner.hyperlinks.push(HyperlinkSpan {
            rel_id: Some(relationship_id.to_string()),
            anchor: None,
            tooltip: tooltip.map(str::to_owned),
            doc_location: None,
            run_start,
            run_end: run_start + 1,
            extra_attributes: Vec::new(),
            extra_xml: Vec::new(),
            preserved_raw_before: None,
        });
        Ok(Run {
            inner: self.inner.runs_mut().last_mut().unwrap(),
        })
    }

    /// Add a run wrapped in a hyperlink to bookmark `anchor` of the same
    /// document (`w:hyperlink w:anchor`), with an optional hover tooltip.
    ///
    /// No relationship is written, so the link stays inside the document.
    /// Checked document authoring validates the destination bookmark.
    pub fn add_internal_hyperlink(
        &mut self,
        text: &str,
        anchor: &str,
        tooltip: Option<&str>,
    ) -> Run<'_> {
        let run_start = self.inner.runs.len();
        let mut run = CT_R::new(text);
        run.properties = Some(rdocx_oxml::properties::CT_RPr {
            style_id: Some("Hyperlink".into()),
            ..Default::default()
        });
        self.inner.runs_mut().push(run);
        self.inner.hyperlinks.push(HyperlinkSpan {
            rel_id: None,
            anchor: Some(anchor.to_owned()),
            tooltip: tooltip.map(str::to_owned),
            doc_location: None,
            run_start,
            run_end: run_start + 1,
            extra_attributes: Vec::new(),
            extra_xml: Vec::new(),
            preserved_raw_before: None,
        });
        Run {
            inner: self.inner.runs_mut().last_mut().unwrap(),
        }
    }

    /// Insert a `<w:bookmarkStart w:id="..." w:name="..."/>` marker at the current run position.
    pub fn add_bookmark_start(&mut self, id: u32, name: &str) -> crate::Result<&mut Self> {
        if name.is_empty() {
            return Err(crate::Error::Other(
                "bookmark name must not be empty".to_owned(),
            ));
        }
        oxml_core::xml::reject_non_xml_characters("bookmark name", name)?;
        let id = i32::try_from(id)
            .map_err(|_| crate::Error::Other(format!("bookmark id {id} exceeds i32::MAX")))?;
        let run_index = self.inner.runs.len();
        if !self.inner.insert_bookmark_start(run_index, id, name) {
            return Err(crate::Error::Other(format!(
                "could not insert bookmarkStart id={id} name={name:?}"
            )));
        }
        Ok(self)
    }

    /// Insert a `<w:bookmarkEnd w:id="..."/>` marker at the current run position.
    pub fn add_bookmark_end(&mut self, id: u32) -> crate::Result<&mut Self> {
        let id = i32::try_from(id)
            .map_err(|_| crate::Error::Other(format!("bookmark id {id} exceeds i32::MAX")))?;
        let run_index = self.inner.runs.len();
        if !self.inner.insert_bookmark_end(run_index, id) {
            return Err(crate::Error::Other(format!(
                "could not insert bookmarkEnd id={id}"
            )));
        }
        Ok(self)
    }

    /// Append a `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` field start run.
    pub fn add_field_char_begin(&mut self) -> &mut Self {
        let run_index = self.inner.runs.len();
        self.inner.extra_xml.push((
            run_index,
            br#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#.to_vec(),
        ));
        self
    }

    /// Append a `<w:r><w:instrText xml:space="preserve">...</w:instrText></w:r>` field instruction run.
    pub fn add_field_instr(&mut self, instruction: &str) -> crate::Result<&mut Self> {
        oxml_core::xml::reject_non_xml_characters("field instruction", instruction)?;
        let escaped = quick_xml::escape::escape(instruction);
        let run_index = self.inner.runs.len();
        self.inner.extra_xml.push((
            run_index,
            format!(r#"<w:r><w:instrText xml:space="preserve">{escaped}</w:instrText></w:r>"#)
                .into_bytes(),
        ));
        Ok(self)
    }

    /// Append a `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` field separator run.
    pub fn add_field_char_separate(&mut self) -> &mut Self {
        let run_index = self.inner.runs.len();
        self.inner.extra_xml.push((
            run_index,
            br#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#.to_vec(),
        ));
        self
    }

    /// Append a `<w:r><w:fldChar w:fldCharType="end"/></w:r>` field end run.
    pub fn add_field_char_end(&mut self) -> &mut Self {
        let run_index = self.inner.runs.len();
        self.inner.extra_xml.push((
            run_index,
            br#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#.to_vec(),
        ));
        self
    }

    /// Get the number of runs in this paragraph.
    pub fn run_count(&self) -> usize {
        self.inner.accepted_run_paths().len()
    }

    /// Get an immutable accepted-view run by index.
    pub fn run(&self, index: usize) -> Option<RunRef<'_>> {
        let path = self.inner.accepted_run_paths().get(index)?.clone();
        self.inner.accepted_run(&path).map(|inner| RunRef { inner })
    }

    /// Get a direct mutable run when the accepted index is not nested.
    ///
    /// Use [`Self::edit_run`] for a run inside a tracked insertion or inline
    /// content control.
    pub fn run_mut(&mut self, index: usize) -> Option<Run<'_>> {
        let path = self.inner.accepted_run_paths().get(index)?.clone();
        let [AcceptedRunPathSegment::Run(direct)] = path.segments() else {
            return None;
        };
        self.inner.runs.get_mut(*direct).map(|inner| Run { inner })
    }

    /// Return the recursive source path for one accepted-view run.
    #[doc(hidden)]
    pub fn run_path(&self, index: usize) -> Option<AcceptedRunPath> {
        self.inner.accepted_run_paths().get(index).cloned()
    }

    /// Apply one checked edit to an accepted-view run at its recursive owner.
    #[doc(hidden)]
    pub fn edit_run(
        &mut self,
        path: &AcceptedRunPath,
        edit: impl FnOnce(&mut Run<'_>),
    ) -> crate::Result<()> {
        let mut replacement = self
            .inner
            .accepted_run(path)
            .cloned()
            .ok_or_else(|| crate::Error::Other("accepted run path is stale".to_owned()))?;
        edit(&mut Run {
            inner: &mut replacement,
        });
        if self.inner.replace_accepted_run(path, replacement)? {
            Ok(())
        } else {
            Err(crate::Error::Other("accepted run path is stale".to_owned()))
        }
    }

    /// Split the run at `run_index` at a Unicode scalar offset of its literal
    /// text.
    ///
    /// The run keeps the text before `offset`, and a new run at
    /// `run_index + 1` receives the rest with the same properties, inside the
    /// same hyperlink. Zero returns the boundary before the run and the literal
    /// text length returns the boundary after it without changing the paragraph.
    /// Non-text children have zero width. A comment or bookmark range can then
    /// start or end at the returned boundary. On error the paragraph is
    /// unchanged.
    pub fn split_run(&mut self, run_index: usize, offset: usize) -> crate::Result<usize> {
        let mut paragraph = self.inner.clone();
        let path = paragraph
            .accepted_run_paths()
            .get(run_index)
            .cloned()
            .ok_or_else(|| crate::Error::Other("run index out of range".to_owned()))?;
        let unchanged_boundary = paragraph.accepted_run(&path).is_some_and(|run| {
            offset == 0
                || offset
                    == run
                        .content
                        .iter()
                        .map(|item| match item {
                            RunContent::Text(text) | RunContent::DeletedText(text) => {
                                text.text.chars().count()
                            }
                            _ => 0,
                        })
                        .sum::<usize>()
        });
        let boundary = paragraph
            .split_accepted_run(&path, run_index, offset)
            .map_err(|error| crate::Error::Other(error.to_string()))?;
        if !unchanged_boundary {
            *self.inner = paragraph;
        }
        Ok(boundary)
    }

    /// Remove the run at `run_index`, counted as [`Self::run`] counts runs.
    ///
    /// Comment ranges, bookmarks, permission ranges and the other markers
    /// next to the run stay where they are. A run inside a hyperlink, an
    /// inline content control or a tracked insertion is removed inside it. A
    /// hyperlink or a tracked insertion left with nothing in it is removed
    /// too, while a content control stays with its properties, empty, as Word
    /// keeps it to show its placeholder. A run that holds a comment, footnote
    /// or endnote reference, part of a complex field whose other parts are in
    /// other runs, or part of a tracked move destination is refused, since
    /// the note, the field or the move would lose its balance. A
    /// field whose parts are all in the paragraph is one run, removed whole.
    /// On error the paragraph is unchanged.
    pub fn remove_run(&mut self, run_index: usize) -> crate::Result<()> {
        let run_paths = self.inner.accepted_run_paths();
        let path = run_paths.get(run_index).ok_or_else(|| {
            crate::Error::Other(format!(
                "run index {run_index} is out of range for a paragraph with {} runs",
                run_paths.len()
            ))
        })?;
        self.inner.remove_accepted_run(path).map_err(|error| {
            let reason = match error {
                rdocx_oxml::OxmlError::InvalidValue(reason) => reason,
                other => other.to_string(),
            };
            crate::Error::Other(format!("run {run_index} cannot be removed: {reason}"))
        })
    }

    /// Get an iterator over immutable run references.
    pub fn runs(&self) -> impl Iterator<Item = RunRef<'_>> {
        self.inner
            .accepted_bookmark_runs()
            .into_iter()
            .map(|inner| RunRef { inner })
    }

    /// Set the paragraph alignment.
    pub fn alignment(mut self, align: Alignment) -> Self {
        self.set_alignment(align);
        self
    }

    /// Set the paragraph alignment in place.
    pub fn set_alignment(&mut self, align: Alignment) {
        self.set_alignment_value(Some(align));
    }

    /// Set or clear direct paragraph alignment.
    pub fn set_alignment_value(&mut self, align: Option<Alignment>) {
        if let ParagraphStorage::Observed(owner) = &mut self.inner {
            owner.set_alignment_value(align.map(Alignment::to_st_jc));
            return;
        }
        if let ParagraphStorage::Control(edit) = &mut self.inner {
            edit.as_mut()
                .expect("live paragraph edit")
                .set_alignment_value(align.map(Alignment::to_st_jc));
            return;
        }
        if align.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.jc.is_none())
        {
            return;
        }
        self.ensure_ppr().jc = align.map(Alignment::to_st_jc);
    }

    /// Set the paragraph style by ID.
    pub fn style(mut self, style_id: &str) -> Self {
        self.set_style(style_id);
        self
    }

    /// Set the paragraph style by ID in place.
    pub fn set_style(&mut self, style_id: &str) {
        self.ensure_ppr().style_id = Some(style_id.to_string());
    }

    /// Set or clear the paragraph style ID in place.
    pub fn set_style_value(&mut self, style_id: Option<&str>) {
        if style_id.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.style_id.is_none())
        {
            return;
        }
        self.ensure_ppr().style_id = style_id.map(str::to_owned);
    }

    /// Attach this paragraph to a list definition as a list item.
    ///
    /// `num_id` comes from [`crate::Document::add_list_definition`] (or the
    /// shared definitions behind `add_bullet_list_item` /
    /// `add_numbered_list_item`); `level` is the 0-based indentation level.
    pub fn numbering(mut self, num_id: u32, level: u32) -> Self {
        let _ = self.set_numbering(num_id, level);
        self
    }

    /// Attach this paragraph to a list definition in place.
    ///
    /// Returns `false` without mutation when `level` is outside Word's
    /// supported range of 0 through 8.
    pub fn set_numbering(&mut self, num_id: u32, level: u32) -> bool {
        self.set_numbering_value(Some((num_id, level)))
    }

    /// Set or clear this paragraph's list numbering.
    ///
    /// Returns `false` without mutation for an out-of-range level.
    pub fn set_numbering_value(&mut self, numbering: Option<(u32, u32)>) -> bool {
        if numbering.is_some_and(|(_, level)| level > 8) {
            return false;
        }
        if numbering.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.num_id.is_none() && ppr.num_ilvl.is_none())
        {
            return true;
        }
        let ppr = self.ensure_ppr();
        ppr.num_id = numbering.map(|(num_id, _)| num_id);
        ppr.num_ilvl = numbering.map(|(_, level)| level);
        true
    }

    /// Set space before the paragraph.
    pub fn space_before(mut self, length: Length) -> Self {
        self.set_space_before(length);
        self
    }

    /// Set space before the paragraph in place.
    pub fn set_space_before(&mut self, length: Length) {
        self.set_space_before_value(Some(length));
    }

    /// Set or clear direct space before the paragraph.
    pub fn set_space_before_value(&mut self, length: Option<Length>) {
        if length.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.space_before.is_none())
        {
            return;
        }
        self.ensure_ppr().space_before = length.map(Length::as_twips);
    }

    /// Set space after the paragraph.
    pub fn space_after(mut self, length: Length) -> Self {
        self.set_space_after(length);
        self
    }

    /// Set space after the paragraph in place.
    pub fn set_space_after(&mut self, length: Length) {
        self.set_space_after_value(Some(length));
    }

    /// Set or clear direct space after the paragraph.
    pub fn set_space_after_value(&mut self, length: Option<Length>) {
        if length.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.space_after.is_none())
        {
            return;
        }
        self.ensure_ppr().space_after = length.map(Length::as_twips);
    }

    /// Set left indentation.
    pub fn indent_left(mut self, length: Length) -> Self {
        self.set_indent_left(length);
        self
    }

    /// Set left indentation in place.
    pub fn set_indent_left(&mut self, length: Length) {
        self.set_indent_left_value(Some(length));
    }

    /// Set or clear direct left indentation.
    pub fn set_indent_left_value(&mut self, length: Option<Length>) {
        if length.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.ind_left.is_none())
        {
            return;
        }
        self.ensure_ppr().ind_left = length.map(Length::as_twips);
    }

    /// Set right indentation.
    pub fn indent_right(mut self, length: Length) -> Self {
        self.set_indent_right(length);
        self
    }

    /// Set right indentation in place.
    pub fn set_indent_right(&mut self, length: Length) {
        self.set_indent_right_value(Some(length));
    }

    /// Set or clear direct right indentation.
    pub fn set_indent_right_value(&mut self, length: Option<Length>) {
        if length.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.ind_right.is_none())
        {
            return;
        }
        self.ensure_ppr().ind_right = length.map(Length::as_twips);
    }

    /// Set first line indent.
    pub fn first_line_indent(mut self, length: Length) -> Self {
        self.set_first_line_indent(length);
        self
    }

    /// Set first line indent in place.
    pub fn set_first_line_indent(&mut self, length: Length) {
        self.ensure_ppr().ind_first_line = Some(length.as_twips());
    }

    /// Set or clear the signed first-line indentation.
    ///
    /// Negative values are stored as a positive hanging indentation.
    pub fn set_signed_first_line_indent_value(&mut self, length: Option<Length>) {
        if length.is_none() && self.inner.properties.is_none() {
            return;
        }
        let ppr = self.ensure_ppr();
        match length.map(Length::to_twips) {
            Some(twips) if twips < 0 => {
                ppr.ind_first_line = None;
                ppr.ind_hanging = Some(Twips(twips.saturating_abs()));
            }
            Some(twips) => {
                ppr.ind_first_line = Some(Twips(twips));
                ppr.ind_hanging = None;
            }
            None => {
                ppr.ind_first_line = None;
                ppr.ind_hanging = None;
            }
        }
    }

    /// Set hanging indent.
    pub fn hanging_indent(mut self, length: Length) -> Self {
        self.set_hanging_indent(length);
        self
    }

    /// Set hanging indent in place.
    pub fn set_hanging_indent(&mut self, length: Length) {
        self.ensure_ppr().ind_hanging = Some(length.as_twips());
    }

    /// Set keep with next paragraph.
    pub fn keep_with_next(mut self, val: bool) -> Self {
        self.set_keep_with_next(val);
        self
    }

    /// Set keep with next paragraph in place.
    pub fn set_keep_with_next(&mut self, val: bool) {
        self.set_keep_with_next_value(Some(val));
    }

    /// Set or clear direct keep-with-next formatting.
    pub fn set_keep_with_next_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.keep_next.is_none())
        {
            return;
        }
        self.ensure_ppr().keep_next = val;
    }

    /// Set keep lines together.
    pub fn keep_together(mut self, val: bool) -> Self {
        self.set_keep_together(val);
        self
    }

    /// Set keep lines together in place.
    pub fn set_keep_together(&mut self, val: bool) {
        self.set_keep_together_value(Some(val));
    }

    /// Set or clear direct keep-together formatting.
    pub fn set_keep_together_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.keep_lines.is_none())
        {
            return;
        }
        self.ensure_ppr().keep_lines = val;
    }

    /// Set page break before.
    pub fn page_break_before(mut self, val: bool) -> Self {
        self.set_page_break_before(val);
        self
    }

    /// Set page break before in place.
    pub fn set_page_break_before(&mut self, val: bool) {
        self.set_page_break_before_value(Some(val));
    }

    /// Set or clear direct page-break-before formatting.
    pub fn set_page_break_before_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.page_break_before.is_none())
        {
            return;
        }
        self.ensure_ppr().page_break_before = val;
    }

    /// Set widow/orphan control.
    pub fn widow_control(mut self, val: bool) -> Self {
        self.set_widow_control(val);
        self
    }

    /// Set widow/orphan control in place.
    pub fn set_widow_control(&mut self, val: bool) {
        self.set_widow_control_value(Some(val));
    }

    /// Set or clear direct widow-control formatting.
    pub fn set_widow_control_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.widow_control.is_none())
        {
            return;
        }
        self.ensure_ppr().widow_control = val;
    }

    /// Set line spacing in points with "exact" rule.
    pub fn line_spacing(mut self, pt: f64) -> Self {
        self.set_line_spacing(pt);
        self
    }

    /// Set exact line spacing in place.
    pub fn set_line_spacing(&mut self, pt: f64) {
        let ppr = self.ensure_ppr();
        ppr.line_spacing = Some(Twips::from_pt(pt));
        ppr.line_rule = Some("exact".to_string());
    }

    pub(crate) fn set_line_spacing_at_least(&mut self, pt: f64) {
        let ppr = self.ensure_ppr();
        ppr.line_spacing = Some(Twips::from_pt(pt));
        ppr.line_rule = Some("atLeast".to_string());
    }

    /// Clear direct line spacing.
    pub fn clear_line_spacing(&mut self) {
        if self
            .inner
            .properties
            .as_ref()
            .is_none_or(|ppr| ppr.line_spacing.is_none() && ppr.line_rule.is_none())
        {
            return;
        }
        if let Some(ppr) = self.inner.properties.as_mut() {
            ppr.line_spacing = None;
            ppr.line_rule = None;
        }
    }

    /// Set line spacing with a multiplier (1.0 = single, 1.5, 2.0 = double, etc.).
    pub fn line_spacing_multiple(mut self, multiple: f64) -> Self {
        self.set_line_spacing_multiple(multiple);
        self
    }

    /// Set multiplied line spacing in place, converted by [`auto_line_spacing`].
    ///
    /// Writing the stored multiple back when `w:lineRule` is absent keeps that
    /// absence. A different multiple writes the auto rule.
    pub fn set_line_spacing_multiple(&mut self, multiple: f64) {
        let twips = auto_line_spacing(multiple);
        let ppr = self.ensure_ppr();
        if ppr.line_spacing == Some(twips) && ppr.line_rule.is_none() {
            return;
        }
        // In "auto" mode, line spacing is in 240ths of a line (240 = single)
        ppr.line_spacing = Some(twips);
        ppr.line_rule = Some("auto".to_string());
    }

    /// Set a background/shading fill color (hex string, e.g. "FFFF00").
    pub fn shading(mut self, fill_color: &str) -> Self {
        self.set_shading(fill_color);
        self
    }

    /// Set a background/shading fill color in place.
    pub fn set_shading(&mut self, fill_color: &str) {
        self.ensure_ppr().shading = Some(Box::new(CT_Shd {
            val: "clear".to_string(),
            color: Some("auto".to_string()),
            fill: Some(fill_color.to_string()),
            ..Default::default()
        }));
    }

    /// Add a border to all sides.
    pub fn border_all(mut self, style: BorderStyle, size_eighths_pt: u32, color: &str) -> Self {
        self.set_border_all(style, size_eighths_pt, color);
        self
    }

    /// Add a border to all sides in place.
    pub fn set_border_all(&mut self, style: BorderStyle, size_eighths_pt: u32, color: &str) {
        let edge = CT_BorderEdge {
            val: style.to_st(),
            sz: Some(size_eighths_pt),
            space: Some(1),
            color: Some(color.to_string()),
            extra_attributes: Vec::new(),
            source_xml: None,
        };
        *self.inner.borders_mut() = Some(Box::new(CT_PBdr {
            top: Some(edge.clone()),
            bottom: Some(edge.clone()),
            left: Some(edge.clone()),
            right: Some(edge),
            between: None,
            bar: None,
        }));
    }

    /// Add a bottom border only.
    pub fn border_bottom(mut self, style: BorderStyle, size_eighths_pt: u32, color: &str) -> Self {
        self.set_border_bottom(style, size_eighths_pt, color);
        self
    }

    /// Add a bottom border with an explicit content gap in points.
    pub fn border_bottom_with_space(
        mut self,
        style: BorderStyle,
        size_eighths_pt: u32,
        space_points: u32,
        color: &str,
    ) -> Self {
        self.set_border_bottom_with_space(style, size_eighths_pt, space_points, color);
        self
    }

    /// Add a bottom border in place.
    pub fn set_border_bottom(&mut self, style: BorderStyle, size_eighths_pt: u32, color: &str) {
        self.set_border_bottom_with_space(style, size_eighths_pt, 1, color);
    }

    /// Add a bottom border with an explicit content gap in points in place.
    pub fn set_border_bottom_with_space(
        &mut self,
        style: BorderStyle,
        size_eighths_pt: u32,
        space_points: u32,
        color: &str,
    ) {
        let edge = CT_BorderEdge {
            val: style.to_st(),
            sz: Some(size_eighths_pt),
            space: Some(space_points),
            color: Some(color.to_string()),
            extra_attributes: Vec::new(),
            source_xml: None,
        };
        let borders = self
            .inner
            .borders_mut()
            .get_or_insert_with(|| Box::new(CT_PBdr::default()));
        borders.bottom = Some(edge);
    }

    /// Add a left border only (with default 4 pt content gap).
    pub fn border_left(mut self, style: BorderStyle, size_eighths_pt: u32, color: &str) -> Self {
        self.set_border_left(style, size_eighths_pt, color);
        self
    }

    /// Add a left border with an explicit content gap in points.
    pub fn border_left_with_space(
        mut self,
        style: BorderStyle,
        size_eighths_pt: u32,
        space_points: u32,
        color: &str,
    ) -> Self {
        self.set_border_left_with_space(style, size_eighths_pt, space_points, color);
        self
    }

    /// Add a left border in place (with default 4 pt content gap).
    pub fn set_border_left(&mut self, style: BorderStyle, size_eighths_pt: u32, color: &str) {
        self.set_border_left_with_space(style, size_eighths_pt, 4, color);
    }

    /// Add a left border with an explicit content gap in points in place,
    /// preserving any existing top, bottom, right, between or bar edges.
    pub fn set_border_left_with_space(
        &mut self,
        style: BorderStyle,
        size_eighths_pt: u32,
        space_points: u32,
        color: &str,
    ) {
        let edge = CT_BorderEdge {
            val: style.to_st(),
            sz: Some(size_eighths_pt),
            space: Some(space_points),
            color: Some(color.to_string()),
            extra_attributes: Vec::new(),
            source_xml: None,
        };
        let borders = self
            .inner
            .borders_mut()
            .get_or_insert_with(|| Box::new(CT_PBdr::default()));
        borders.left = Some(edge);
    }

    /// Add a tab stop.
    pub fn add_tab_stop(mut self, alignment: TabAlignment, position: Length) -> Self {
        self.set_add_tab_stop(alignment, position);
        self
    }

    /// Add a tab stop in place.
    pub fn set_add_tab_stop(&mut self, alignment: TabAlignment, position: Length) {
        let tabs = self
            .ensure_ppr()
            .tabs
            .get_or_insert_with(|| CT_Tabs { tabs: Vec::new() });
        tabs.tabs.push(CT_TabStop {
            val: alignment.to_st(),
            pos: position.as_twips(),
            leader: None,
            source_occurrence: None,
        });
    }

    /// Add a tab stop with a leader character.
    pub fn add_tab_stop_with_leader(
        mut self,
        alignment: TabAlignment,
        position: Length,
        leader: TabLeader,
    ) -> Self {
        self.set_add_tab_stop_with_leader(alignment, position, leader);
        self
    }

    /// Add a tab stop with a leader character in place.
    pub fn set_add_tab_stop_with_leader(
        &mut self,
        alignment: TabAlignment,
        position: Length,
        leader: TabLeader,
    ) {
        let tabs = self
            .ensure_ppr()
            .tabs
            .get_or_insert_with(|| CT_Tabs { tabs: Vec::new() });
        tabs.tabs.push(CT_TabStop {
            val: alignment.to_st(),
            pos: position.as_twips(),
            leader: Some(leader.to_st()),
            source_occurrence: None,
        });
    }

    /// Set outline level (0–9, used for TOC generation).
    pub fn outline_level(mut self, level: u32) -> Self {
        self.set_outline_level(level);
        self
    }

    /// Set outline level in place.
    ///
    /// A level above 9 leaves the paragraph unchanged. See
    /// [`Self::set_outline_level_value`].
    pub fn set_outline_level(&mut self, level: u32) {
        let _ = self.set_outline_level_value(Some(level));
    }

    /// Add a section break after this paragraph.
    ///
    /// This creates a `<w:sectPr>` inside the paragraph's properties,
    /// ending the current section at this paragraph.
    pub fn section_break(mut self, break_type: SectionBreak) -> Self {
        self.set_section_break(break_type);
        self
    }

    /// Add a section break after this paragraph in place.
    pub fn set_section_break(&mut self, break_type: SectionBreak) {
        let sect = self.ensure_sect_pr();
        sect.section_type = Some(break_type.to_st());
    }

    /// Set the section ending at this paragraph to landscape orientation.
    ///
    /// Sets page dimensions to 11" x 8.5" (US Letter landscape).
    /// Must be combined with `section_break()` to create a section break.
    pub fn section_landscape(mut self) -> Self {
        self.set_section_landscape();
        self
    }

    /// Set the section ending at this paragraph to landscape in place.
    pub fn set_section_landscape(&mut self) {
        let sect = self.ensure_sect_pr();
        sect.orientation = Some(ST_PageOrientation::Landscape);
        sect.page_width = Some(Twips(15840)); // 11"
        sect.page_height = Some(Twips(12240)); // 8.5"
    }

    /// Set the section ending at this paragraph to landscape orientation with
    /// explicit page dimensions (for example A4 landscape: 297 mm x 210 mm).
    pub fn section_landscape_with_size(mut self, width: Length, height: Length) -> Self {
        self.set_section_landscape_with_size(width, height);
        self
    }

    /// Set the section ending at this paragraph to landscape orientation with
    /// explicit page dimensions in place.
    pub fn set_section_landscape_with_size(&mut self, width: Length, height: Length) {
        let sect = self.ensure_sect_pr();
        sect.orientation = Some(ST_PageOrientation::Landscape);
        sect.page_width = Some(width.as_twips());
        sect.page_height = Some(height.as_twips());
    }

    /// Set the section ending at this paragraph to portrait orientation.
    ///
    /// Sets page dimensions to 8.5" x 11" (US Letter portrait).
    /// Must be combined with `section_break()` to create a section break.
    pub fn section_portrait(mut self) -> Self {
        self.set_section_portrait();
        self
    }

    /// Set the section ending at this paragraph to portrait in place.
    pub fn set_section_portrait(&mut self) {
        let sect = self.ensure_sect_pr();
        sect.orientation = Some(ST_PageOrientation::Portrait);
        sect.page_width = Some(Twips(12240)); // 8.5"
        sect.page_height = Some(Twips(15840)); // 11"
    }

    /// Set custom page dimensions for the section ending at this paragraph.
    pub fn section_page_size(mut self, width: crate::Length, height: crate::Length) -> Self {
        self.set_section_page_size(width, height);
        self
    }

    /// Set custom page dimensions for the section in place.
    pub fn set_section_page_size(&mut self, width: crate::Length, height: crate::Length) {
        let sect = self.ensure_sect_pr();
        sect.page_width = Some(width.as_twips());
        sect.page_height = Some(height.as_twips());
    }

    /// Set logical leading-edge indentation.
    pub fn indent_start(mut self, length: Length) -> Self {
        self.set_indent_start(length);
        self
    }

    /// Set logical leading-edge indentation in place.
    pub fn set_indent_start(&mut self, length: Length) {
        self.set_indent_start_value(Some(length));
    }

    /// Set or clear direct logical leading-edge indentation.
    pub fn set_indent_start_value(&mut self, length: Option<Length>) {
        if length.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.ind_start.is_none())
        {
            return;
        }
        self.ensure_ppr().ind_start = length.map(Length::as_twips);
    }

    /// Set logical trailing-edge indentation.
    pub fn indent_end(mut self, length: Length) -> Self {
        self.set_indent_end(length);
        self
    }

    /// Set logical trailing-edge indentation in place.
    pub fn set_indent_end(&mut self, length: Length) {
        self.set_indent_end_value(Some(length));
    }

    /// Set or clear direct logical trailing-edge indentation.
    pub fn set_indent_end_value(&mut self, length: Option<Length>) {
        if length.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.ind_end.is_none())
        {
            return;
        }
        self.ensure_ppr().ind_end = length.map(Length::as_twips);
    }

    /// Set or clear the direct hanging indentation.
    pub fn set_hanging_indent_value(&mut self, length: Option<Length>) {
        if length.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.ind_hanging.is_none())
        {
            return;
        }
        self.ensure_ppr().ind_hanging = length.map(Length::as_twips);
    }

    /// Swap inside and outside indentation on facing pages.
    pub fn mirror_indents(mut self, val: bool) -> Self {
        self.set_mirror_indents(val);
        self
    }

    /// Swap inside and outside indentation on facing pages in place.
    pub fn set_mirror_indents(&mut self, val: bool) {
        self.set_mirror_indents_value(Some(val));
    }

    /// Set or clear direct mirrored indentation.
    pub fn set_mirror_indents_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.mirror_indents.is_none())
        {
            return;
        }
        self.ensure_ppr().mirror_indents = val;
    }

    /// Adjust the right indentation for a document grid.
    pub fn adjust_right_indent(mut self, val: bool) -> Self {
        self.set_adjust_right_indent(val);
        self
    }

    /// Adjust the right indentation for a document grid in place.
    pub fn set_adjust_right_indent(&mut self, val: bool) {
        self.set_adjust_right_indent_value(Some(val));
    }

    /// Set or clear the direct document-grid right indentation adjustment.
    pub fn set_adjust_right_indent_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.adjust_right_ind.is_none())
        {
            return;
        }
        self.ensure_ppr().adjust_right_ind = val;
    }

    // The seven East Asian paragraph toggles. Each takes the `Option` form
    // alone, because a three-state toggle needs nothing else to create, read,
    // change and remove it, and this paragraph handle is already large.

    /// Set or clear direct `w:kinsoku`, East Asian line-breaking rules.
    pub fn set_kinsoku_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.kinsoku.is_none())
        {
            return;
        }
        self.ensure_ppr().kinsoku = val;
    }

    /// Set or clear direct `w:wordWrap`, breaking a Latin word only at a break opportunity.
    pub fn set_word_wrap_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.word_wrap.is_none())
        {
            return;
        }
        self.ensure_ppr().word_wrap = val;
    }

    /// Set or clear direct `w:overflowPunct`, letting trailing punctuation hang past the measure.
    pub fn set_overflow_punct_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.overflow_punct.is_none())
        {
            return;
        }
        self.ensure_ppr().overflow_punct = val;
    }

    /// Set or clear direct `w:topLinePunct`, compressing punctuation at the start of a line.
    pub fn set_top_line_punct_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.top_line_punct.is_none())
        {
            return;
        }
        self.ensure_ppr().top_line_punct = val;
    }

    /// Set or clear direct `w:autoSpaceDE`, automatic spacing between East Asian and Latin text.
    pub fn set_auto_space_de_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.auto_space_de.is_none())
        {
            return;
        }
        self.ensure_ppr().auto_space_de = val;
    }

    /// Set or clear direct `w:autoSpaceDN`, automatic spacing between East Asian text and digits.
    pub fn set_auto_space_dn_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.auto_space_dn.is_none())
        {
            return;
        }
        self.ensure_ppr().auto_space_dn = val;
    }

    /// Set or clear direct `w:snapToGrid`, snapping line advance to the section character grid.
    pub fn set_snap_to_grid_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.snap_to_grid.is_none())
        {
            return;
        }
        self.ensure_ppr().snap_to_grid = val;
    }

    /// Let the consumer choose the space before the paragraph.
    pub fn space_before_auto(mut self, val: bool) -> Self {
        self.set_space_before_auto(val);
        self
    }

    /// Let the consumer choose the space before the paragraph in place.
    pub fn set_space_before_auto(&mut self, val: bool) {
        self.set_space_before_auto_value(Some(val));
    }

    /// Set or clear direct automatic spacing before the paragraph.
    pub fn set_space_before_auto_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.before_autospacing.is_none())
        {
            return;
        }
        self.ensure_ppr().before_autospacing = val;
    }

    /// Let the consumer choose the space after the paragraph.
    pub fn space_after_auto(mut self, val: bool) -> Self {
        self.set_space_after_auto(val);
        self
    }

    /// Let the consumer choose the space after the paragraph in place.
    pub fn set_space_after_auto(&mut self, val: bool) {
        self.set_space_after_auto_value(Some(val));
    }

    /// Set or clear direct automatic spacing after the paragraph.
    pub fn set_space_after_auto_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.after_autospacing.is_none())
        {
            return;
        }
        self.ensure_ppr().after_autospacing = val;
    }

    /// Drop the spacing between paragraphs that share this paragraph's style.
    pub fn contextual_spacing(mut self, val: bool) -> Self {
        self.set_contextual_spacing(val);
        self
    }

    /// Drop the spacing between paragraphs of the same style in place.
    pub fn set_contextual_spacing(&mut self, val: bool) {
        self.set_contextual_spacing_value(Some(val));
    }

    /// Set or clear direct contextual spacing.
    pub fn set_contextual_spacing_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.contextual_spacing.is_none())
        {
            return;
        }
        self.ensure_ppr().contextual_spacing = val;
    }

    /// Set one paragraph border edge, leaving the other edges alone.
    pub fn border(
        mut self,
        edge: ParagraphBorderEdge,
        style: BorderStyle,
        size_eighths_pt: u32,
        color: &str,
    ) -> Self {
        self.set_border(edge, style, size_eighths_pt, color);
        self
    }

    /// Set one paragraph border edge in place.
    pub fn set_border(
        &mut self,
        edge: ParagraphBorderEdge,
        style: BorderStyle,
        size_eighths_pt: u32,
        color: &str,
    ) {
        self.set_border_value(edge, Some((style, size_eighths_pt, color)));
    }

    /// Set or remove one paragraph border edge.
    ///
    /// Removing the last edge removes the `w:pBdr` element with it. An edge
    /// that already exists keeps the attributes this crate does not model.
    pub fn set_border_value(
        &mut self,
        edge: ParagraphBorderEdge,
        border: Option<(BorderStyle, u32, &str)>,
    ) {
        if border.is_none() && self.inner.properties.is_none() {
            return;
        }
        let borders = self
            .inner
            .borders_mut()
            .get_or_insert_with(|| Box::new(CT_PBdr::default()));
        let slot = match edge {
            ParagraphBorderEdge::Top => &mut borders.top,
            ParagraphBorderEdge::Bottom => &mut borders.bottom,
            ParagraphBorderEdge::Left => &mut borders.left,
            ParagraphBorderEdge::Right => &mut borders.right,
            ParagraphBorderEdge::Between => &mut borders.between,
            ParagraphBorderEdge::Bar => &mut borders.bar,
        };
        match border {
            Some((style, size_eighths_pt, color)) => {
                let existing = slot.get_or_insert_with(|| CT_BorderEdge {
                    val: style.to_st(),
                    sz: None,
                    space: Some(1),
                    color: None,
                    extra_attributes: Vec::new(),
                    source_xml: None,
                });
                existing.val = style.to_st();
                existing.sz = Some(size_eighths_pt);
                existing.color = Some(color.to_owned());
            }
            None => *slot = None,
        }
        if borders.is_empty() {
            *self.inner.borders_mut() = None;
        }
    }

    /// Remove every direct paragraph border edge.
    pub fn clear_borders(&mut self) {
        if self
            .inner
            .properties
            .as_ref()
            .is_none_or(|ppr| ppr.borders.is_none())
        {
            return;
        }
        *self.inner.borders_mut() = None;
    }

    /// Set a shading pattern with its own foreground and background colors.
    pub fn shading_pattern(mut self, pattern: &str, fill_color: &str, color: &str) -> Self {
        self.set_shading_pattern(pattern, fill_color, color);
        self
    }

    /// Set a shading pattern in place.
    pub fn set_shading_pattern(&mut self, pattern: &str, fill_color: &str, color: &str) {
        self.set_shading_value(Some((pattern, fill_color, color)));
    }

    /// Set or remove the direct paragraph shading.
    pub fn set_shading_value(&mut self, shading: Option<(&str, &str, &str)>) {
        if shading.is_none() && self.inner.properties.is_none() {
            return;
        }
        match shading {
            Some((pattern, fill_color, color)) => {
                let existing = self
                    .ensure_ppr()
                    .shading
                    .get_or_insert_with(Default::default);
                existing.val = pattern.to_owned();
                existing.fill = Some(fill_color.to_owned());
                existing.color = Some(color.to_owned());
                existing.theme_color = None;
                existing.theme_tint = None;
                existing.theme_shade = None;
                existing.theme_fill = None;
                existing.theme_fill_tint = None;
                existing.theme_fill_shade = None;
            }
            None => self.ensure_ppr().shading = None,
        }
    }

    /// Set or clear only the direct shading fill, retaining imported pattern and foreground.
    pub fn set_shading_fill_value(&mut self, fill: Option<&str>) {
        if fill.is_none() && self.inner.properties.is_none() {
            return;
        }
        match fill {
            Some(fill) => {
                let shading = self
                    .ensure_ppr()
                    .shading
                    .get_or_insert_with(Default::default);
                shading.fill = Some(fill.to_owned());
                shading.theme_fill = None;
                shading.theme_fill_tint = None;
                shading.theme_fill_shade = None;
            }
            None => self.ensure_ppr().shading = None,
        }
    }

    /// Insert a checked tab before the first greater position, preserving equal positions.
    pub fn try_add_tab_stop(
        &mut self,
        alignment: TabAlignment,
        position: Length,
        leader: Option<TabLeader>,
    ) -> crate::Result<usize> {
        let position = i32::try_from(position.to_emu() / 635)
            .map(Twips)
            .map_err(|_| {
                crate::Error::Other("tab position exceeds signed twip range".to_owned())
            })?;
        let mut candidate = self.inner.properties.clone().unwrap_or_default();
        let tabs = candidate
            .tabs
            .get_or_insert_with(|| CT_Tabs { tabs: Vec::new() });
        let index = tabs
            .tabs
            .iter()
            .position(|tab| tab.pos.0 > position.0)
            .unwrap_or(tabs.tabs.len());
        tabs.tabs.insert(
            index,
            CT_TabStop {
                val: alignment.to_st(),
                pos: position,
                leader: leader.map(TabLeader::to_st),
                source_occurrence: None,
            },
        );
        self.inner.install_tabs(candidate, None)?;
        Ok(index)
    }

    /// Get one tab stop by index, or `None` when the index is out of range.
    pub fn tab_stop(&self, index: usize) -> Option<TabStopRef<'_>> {
        let properties = self.inner.properties.as_ref()?;
        properties
            .tabs
            .as_ref()?
            .tabs
            .get(index)
            .map(|inner| TabStopRef {
                inner,
                source: properties.tab_source(),
            })
    }

    /// Replace one tab stop by index.
    ///
    /// Returns `false` without mutation when the index is out of range.
    pub fn set_tab_stop(
        &mut self,
        index: usize,
        alignment: TabAlignment,
        position: Length,
        leader: Option<TabLeader>,
    ) -> bool {
        self.try_set_tab_stop(index, alignment, position, leader)
            .unwrap_or(false)
    }

    /// Replace one source occurrence after validating its signed schema position.
    pub fn try_set_tab_stop(
        &mut self,
        index: usize,
        alignment: TabAlignment,
        position: Length,
        leader: Option<TabLeader>,
    ) -> crate::Result<bool> {
        let position = i32::try_from(position.to_emu() / 635)
            .map(Twips)
            .map_err(|_| {
                crate::Error::Other("tab position exceeds signed twip range".to_owned())
            })?;
        let Some(properties) = self.inner.properties.as_ref() else {
            return Ok(false);
        };
        let mut candidate = properties.clone();
        let Some(tab) = candidate
            .tabs
            .as_mut()
            .and_then(|tabs| tabs.tabs.get_mut(index))
        else {
            return Ok(false);
        };
        let occurrence = tab.source_occurrence;
        tab.val = alignment.to_st();
        tab.pos = position;
        tab.leader = leader.map(TabLeader::to_st);
        self.inner.install_tabs(candidate, occurrence)?;
        Ok(true)
    }

    /// Remove one tab stop by index, keeping the order of the rest.
    ///
    /// Returns `false` without mutation when the index is out of range.
    pub fn remove_tab_stop(&mut self, index: usize) -> bool {
        self.try_remove_tab_stop(index).unwrap_or(false)
    }

    /// Remove one source occurrence without reordering remaining or foreign nodes.
    pub fn try_remove_tab_stop(&mut self, index: usize) -> crate::Result<bool> {
        let Some(properties) = self.inner.properties.as_ref() else {
            return Ok(false);
        };
        let mut candidate = properties.clone();
        let Some(tabs) = candidate.tabs.as_mut() else {
            return Ok(false);
        };
        if index >= tabs.tabs.len() {
            return Ok(false);
        }
        tabs.tabs.remove(index);
        if tabs.tabs.is_empty() {
            candidate.tabs = None;
        }
        self.inner.install_tabs(candidate, None)?;
        Ok(true)
    }

    /// Remove every direct tab stop, preserving opaque tabs-container content.
    pub fn clear_tab_stops(&mut self) {
        let _ = self.try_clear_tab_stops();
    }

    /// Clear direct tabs after source merge succeeds, with absent clear a no-op.
    pub fn try_clear_tab_stops(&mut self) -> crate::Result<()> {
        let Some(properties) = self.inner.properties.as_ref() else {
            return Ok(());
        };
        if properties.tabs.is_none() {
            return Ok(());
        }
        let mut candidate = properties.clone();
        candidate.tabs = None;
        self.inner.install_tabs(candidate, None)?;
        Ok(())
    }

    /// Suppress line numbering for this paragraph.
    pub fn suppress_line_numbers(mut self, val: bool) -> Self {
        self.set_suppress_line_numbers(val);
        self
    }

    /// Suppress line numbering for this paragraph in place.
    pub fn set_suppress_line_numbers(&mut self, val: bool) {
        self.set_suppress_line_numbers_value(Some(val));
    }

    /// Set or clear direct line-number suppression.
    pub fn set_suppress_line_numbers_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.suppress_line_numbers.is_none())
        {
            return;
        }
        self.ensure_ppr().suppress_line_numbers = val;
    }

    /// Suppress automatic hyphenation for this paragraph.
    pub fn suppress_auto_hyphens(mut self, val: bool) -> Self {
        self.set_suppress_auto_hyphens(val);
        self
    }

    /// Suppress automatic hyphenation for this paragraph in place.
    pub fn set_suppress_auto_hyphens(&mut self, val: bool) {
        self.set_suppress_auto_hyphens_value(Some(val));
    }

    /// Set or clear direct automatic-hyphenation suppression.
    pub fn set_suppress_auto_hyphens_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.suppress_auto_hyphens.is_none())
        {
            return;
        }
        self.ensure_ppr().suppress_auto_hyphens = val;
    }

    /// Place this paragraph in a text frame.
    pub fn frame(mut self, frame: ParagraphFrame) -> Self {
        self.set_frame(frame);
        self
    }

    /// Place this paragraph in a text frame in place.
    pub fn set_frame(&mut self, frame: ParagraphFrame) {
        self.set_frame_value(Some(frame));
    }

    /// Set or remove the direct text frame.
    pub fn set_frame_value(&mut self, frame: Option<ParagraphFrame>) {
        if frame.is_none() && self.inner.properties.is_none() {
            return;
        }
        let ppr = self.ensure_ppr();
        match frame {
            Some(frame) => frame.apply_to(
                ppr.frame
                    .get_or_insert_with(|| Box::new(CT_FramePr::default())),
            ),
            None => ppr.frame = None,
        }
    }

    /// Suppress overlap with a neighbouring frame.
    pub fn suppress_overlap(mut self, val: bool) -> Self {
        self.set_suppress_overlap(val);
        self
    }

    /// Suppress overlap with a neighbouring frame in place.
    pub fn set_suppress_overlap(&mut self, val: bool) {
        self.set_suppress_overlap_value(Some(val));
    }

    /// Set or clear direct frame overlap suppression.
    pub fn set_suppress_overlap_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.suppress_overlap.is_none())
        {
            return;
        }
        self.ensure_ppr().suppress_overlap = val;
    }

    /// Set which lines a surrounding text box wraps tightly against.
    pub fn textbox_tight_wrap(mut self, wrap: TextboxTightWrap) -> Self {
        self.set_textbox_tight_wrap(wrap);
        self
    }

    /// Set the text box tight wrap mode in place.
    pub fn set_textbox_tight_wrap(&mut self, wrap: TextboxTightWrap) {
        self.set_textbox_tight_wrap_value(Some(wrap));
    }

    /// Set or clear the direct text box tight wrap mode.
    pub fn set_textbox_tight_wrap_value(&mut self, wrap: Option<TextboxTightWrap>) {
        if wrap.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.textbox_tight_wrap.is_none())
        {
            return;
        }
        self.ensure_ppr().textbox_tight_wrap = wrap.map(|wrap| wrap.to_str().to_owned());
    }

    /// Set or clear the direct outline level.
    ///
    /// Returns `false` without mutation above level 9, because Word writes 0
    /// through 8 for heading levels and 9 for body text.
    pub fn set_outline_level_value(&mut self, level: Option<u32>) -> bool {
        if level.is_some_and(|level| level > 9) {
            return false;
        }
        if level.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.outline_lvl.is_none())
        {
            return true;
        }
        self.ensure_ppr().outline_lvl = level;
        true
    }

    /// Set the paragraph base direction to right to left.
    pub fn right_to_left(mut self, val: bool) -> Self {
        self.set_right_to_left(val);
        self
    }

    /// Set the paragraph base direction in place.
    pub fn set_right_to_left(&mut self, val: bool) {
        self.set_right_to_left_value(Some(val));
    }

    /// Set or clear the direct paragraph base direction.
    pub fn set_right_to_left_value(&mut self, val: Option<bool>) {
        if val.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.bidi.is_none())
        {
            return;
        }
        self.ensure_ppr().bidi = val;
    }

    /// Set the paragraph text flow.
    pub fn text_direction(mut self, direction: ParagraphTextDirection) -> Self {
        self.set_text_direction(direction);
        self
    }

    /// Set the paragraph text flow in place.
    pub fn set_text_direction(&mut self, direction: ParagraphTextDirection) {
        self.set_text_direction_value(Some(direction));
    }

    /// Set or clear the direct paragraph text flow.
    pub fn set_text_direction_value(&mut self, direction: Option<ParagraphTextDirection>) {
        if direction.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.text_direction.is_none())
        {
            return;
        }
        self.ensure_ppr().text_direction = direction.map(|direction| direction.to_str().to_owned());
    }

    /// Set the vertical alignment of characters on a line.
    pub fn text_alignment(mut self, alignment: ParagraphTextAlignment) -> Self {
        self.set_text_alignment(alignment);
        self
    }

    /// Set the vertical alignment of characters on a line in place.
    pub fn set_text_alignment(&mut self, alignment: ParagraphTextAlignment) {
        self.set_text_alignment_value(Some(alignment));
    }

    /// Set or clear the direct vertical character alignment.
    pub fn set_text_alignment_value(&mut self, alignment: Option<ParagraphTextAlignment>) {
        if alignment.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.text_alignment.is_none())
        {
            return;
        }
        self.ensure_ppr().text_alignment = alignment.map(|alignment| alignment.to_str().to_owned());
    }

    /// Set or clear the web settings division this paragraph belongs to.
    pub fn set_div_id_value(&mut self, div_id: Option<u32>) {
        if div_id.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.div_id.is_none())
        {
            return;
        }
        self.ensure_ppr().div_id = div_id;
    }

    /// Set or clear the conditional table-style regions this paragraph selects.
    ///
    /// A paragraph, a row and a cell all select regions through the same
    /// shape. A bit set on any of them selects the region for the cell.
    pub fn set_conditional_formatting(&mut self, regions: Option<TableConditionalFormatting>) {
        if regions.is_none()
            && self
                .inner
                .properties
                .as_ref()
                .is_none_or(|ppr| ppr.cnf_style.is_none())
        {
            return;
        }
        self.ensure_ppr().cnf_style = regions.map(|regions| regions.to_value());
    }

    /// Edit the formatting of the paragraph mark itself.
    pub fn mark(&mut self) -> ParagraphMark<'_> {
        ParagraphMark {
            inner: self.ensure_ppr().rpr.get_or_insert_with(CT_RPr::default),
        }
    }

    /// Remove every direct paragraph mark property.
    pub fn clear_mark(&mut self) {
        if self
            .inner
            .properties
            .as_ref()
            .is_none_or(|ppr| ppr.rpr.is_none())
        {
            return;
        }
        if let Some(ppr) = self.inner.properties.as_mut() {
            ppr.rpr = None;
        }
    }

    fn ensure_ppr(&mut self) -> &mut CT_PPr {
        self.inner.properties.get_or_insert_with(CT_PPr::default)
    }

    fn ensure_sect_pr(&mut self) -> &mut CT_SectPr {
        let ppr = self.ensure_ppr();
        ppr.sect_pr.get_or_insert_with(CT_SectPr::default_letter)
    }
}

/// The comment and bookmark boundaries and the qualified permission endpoints
/// that [`Paragraph::set_text`] carries over from one paragraph.
///
/// Each list keeps source order without repeats, since a text box written
/// once as an `mc:AlternateContent` choice and once as its fallback holds its
/// markers twice. Permission markers are kept as their source XML.
#[derive(Default)]
struct RangeAnchors {
    comment_starts: Vec<i32>,
    comment_ends: Vec<i32>,
    comment_references: Vec<i32>,
    bookmark_starts: Vec<(i32, String)>,
    bookmark_ends: Vec<i32>,
    permission_starts: Vec<Vec<u8>>,
    permission_ends: Vec<Vec<u8>>,
}

/// Tracked-change range markers that [`Paragraph::set_text`] drops with the
/// change they mark, which it can do only when both ends are in the paragraph.
const PAIRED_RANGES: [&str; 6] = [
    "moveFromRange",
    "moveToRange",
    "customXmlInsRange",
    "customXmlDelRange",
    "customXmlMoveFromRange",
    "customXmlMoveToRange",
];

impl RangeAnchors {
    /// Collect the boundaries from the serialized paragraph, and reject a
    /// paragraph holding part of a field or of a tracked range whose rest lies
    /// in another paragraph.
    ///
    /// Elements are matched on their local name and their attributes on the
    /// element's own prefix, because a preserved subtree does not always carry
    /// the binding that named its prefix.
    fn scan(xml: &[u8]) -> crate::Result<Self> {
        let spans_paragraphs = || {
            crate::Error::Other(
                "the paragraph holds part of a field that spans several paragraphs".to_owned(),
            )
        };
        let mut reader = quick_xml::NsReader::from_reader(xml);
        let mut writer_scope = quick_xml::events::BytesStart::new("paragraph-writer");
        writer_scope.push_attribute(("xmlns:w", rdocx_oxml::namespace::W_NS));
        reader.resolver_mut().push(&writer_scope).map_err(|error| {
            crate::Error::Other(format!("invalid paragraph marker namespace frame: {error}"))
        })?;
        let mut permission_path = Vec::<(Vec<u8>, bool)>::new();
        let mut anchors = Self::default();
        // One entry per open field, true once its separator has been seen.
        let mut fields: Vec<bool> = Vec::new();
        let mut ranges: Vec<(&str, bool, Option<String>)> = Vec::new();
        let mut buffer = Vec::new();
        let mut skipped = Vec::new();
        loop {
            let before = reader.buffer_position() as usize;
            let (element, empty, word) = match reader.read_resolved_event_into(&mut buffer) {
                Ok((namespace, quick_xml::events::Event::Start(element))) => (
                    element,
                    false,
                    matches!(namespace, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == rdocx_oxml::namespace::W_NS.as_bytes()),
                ),
                Ok((namespace, quick_xml::events::Event::Empty(element))) => (
                    element,
                    true,
                    matches!(namespace, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == rdocx_oxml::namespace::W_NS.as_bytes()),
                ),
                Ok((_, quick_xml::events::Event::End(_))) => {
                    permission_path.pop();
                    buffer.clear();
                    continue;
                }
                Ok((_, quick_xml::events::Event::Eof)) => break,
                Ok(_) => {
                    buffer.clear();
                    continue;
                }
                Err(error) => {
                    return Err(crate::Error::Other(format!(
                        "paragraph anchor scan failed: {error}"
                    )));
                }
            };
            let prefix = element.name().prefix().map(|prefix| prefix.into_inner());
            let attribute = |local: &[u8]| {
                element.attributes().flatten().find_map(|attribute| {
                    (attribute.key.local_name().as_ref() == local
                        && attribute.key.prefix().map(|prefix| prefix.into_inner()) == prefix)
                        .then(|| {
                            attribute
                                .decoded_and_normalized_value(
                                    quick_xml::XmlVersion::Implicit1_0,
                                    element.decoder(),
                                )
                                .ok()
                                .map(|value| value.into_owned())
                        })
                        .flatten()
                })
            };
            let id = attribute(b"id").and_then(|value| value.parse::<i32>().ok());
            let push = |list: &mut Vec<i32>| {
                if let Some(id) = id
                    && !list.contains(&id)
                {
                    list.push(id);
                }
            };
            let local = element.local_name().as_ref().to_vec();
            let word_for_permission =
                crate::comments::permission_inline_word(&reader, &element, word)?;
            let permission_owned = permission_path.last().map_or(
                word_for_permission && local == b"p",
                |(parent, owned)| {
                    *owned
                        && crate::comments::permission_inline_child(
                            parent,
                            &local,
                            word_for_permission,
                        )
                },
            );
            if !empty && !matches!(local.as_slice(), b"permStart" | b"permEnd") {
                permission_path.push((local.clone(), permission_owned));
            }
            match local.as_slice() {
                b"commentRangeStart" => push(&mut anchors.comment_starts),
                b"commentRangeEnd" => push(&mut anchors.comment_ends),
                b"commentReference" => push(&mut anchors.comment_references),
                b"bookmarkEnd" => push(&mut anchors.bookmark_ends),
                b"bookmarkStart" => {
                    if let (Some(id), Some(name)) = (id, attribute(b"name"))
                        && !anchors
                            .bookmark_starts
                            .iter()
                            .any(|(known, _)| *known == id)
                    {
                        anchors.bookmark_starts.push((id, name));
                    }
                }
                b"permStart" | b"permEnd" => {
                    if !empty {
                        reader
                            .read_to_end_into(element.name(), &mut skipped)
                            .map_err(|error| {
                                crate::Error::Other(format!(
                                    "paragraph anchor scan failed: {error}"
                                ))
                            })?;
                        skipped.clear();
                    }
                    if permission_owned {
                        let raw = xml[before..reader.buffer_position() as usize].to_vec();
                        let list = if local == b"permStart" {
                            &mut anchors.permission_starts
                        } else {
                            &mut anchors.permission_ends
                        };
                        if !list.contains(&raw) {
                            list.push(raw);
                        }
                    }
                }
                b"fldChar" => match attribute(b"fldCharType").as_deref() {
                    Some("begin") => fields.push(false),
                    Some("separate") => {
                        *fields.last_mut().ok_or_else(spans_paragraphs)? = true;
                    }
                    Some("end") => {
                        fields.pop().ok_or_else(spans_paragraphs)?;
                    }
                    _ => {}
                },
                b"instrText" | b"delInstrText" if fields.is_empty() => {
                    return Err(spans_paragraphs());
                }
                _ => {
                    let name = String::from_utf8_lossy(&local);
                    let range = PAIRED_RANGES.iter().find_map(|family| {
                        let end = name.strip_prefix(family)?;
                        matches!(end, "Start" | "End").then_some((*family, end == "Start"))
                    });
                    if let Some((family, start)) = range {
                        ranges.push((family, start, attribute(b"id")));
                    }
                }
            }
            buffer.clear();
        }
        if !fields.is_empty() {
            return Err(spans_paragraphs());
        }
        for family in PAIRED_RANGES {
            let ids = |start: bool| {
                ranges
                    .iter()
                    .filter(|(known, is_start, _)| *known == family && *is_start == start)
                    .map(|(_, _, id)| id)
                    .collect::<std::collections::BTreeSet<_>>()
            };
            if ids(true) != ids(false) {
                return Err(crate::Error::Other(format!(
                    "the paragraph holds one end of a w:{family} range whose other end lies \
                     in another paragraph"
                )));
            }
        }
        Ok(anchors)
    }
}

/// Section break type.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SectionBreak {
    /// Start a new section on the next page.
    NextPage,
    /// Start a new section on the same page (continuous).
    Continuous,
    /// Start a new section on the next even-numbered page.
    EvenPage,
    /// Start a new section on the next odd-numbered page.
    OddPage,
}

impl SectionBreak {
    fn to_st(self) -> ST_SectionType {
        match self {
            SectionBreak::NextPage => ST_SectionType::NextPage,
            SectionBreak::Continuous => ST_SectionType::Continuous,
            SectionBreak::EvenPage => ST_SectionType::EvenPage,
            SectionBreak::OddPage => ST_SectionType::OddPage,
        }
    }
}

/// An immutable reference to a paragraph.
pub struct ParagraphRef<'a> {
    pub(crate) inner: &'a CT_P,
}

impl<'a> ParagraphRef<'a> {
    /// Get the combined text of all runs, with the text of the runs inside
    /// smart tags, inline custom XML elements and simple fields.
    pub fn text(&self) -> String {
        self.inner.accepted_text()
    }

    /// Iterate over typed equations in paragraph source order.
    pub fn equations(&self) -> impl Iterator<Item = &'a OfficeMath> {
        self.inner.equations.iter().map(|(_, _, equation)| equation)
    }

    /// Get an equation by equation index.
    pub fn equation(&self, index: usize) -> Option<&'a OfficeMath> {
        self.inner
            .equations
            .get(index)
            .map(|(_, _, equation)| equation)
    }

    /// Iterate over direct paragraph items in source order.
    ///
    /// Unlike [`Self::runs`], this retains hyperlinks, content controls,
    /// revisions, comment ranges, bookmarks, and preserved unmodelled XML.
    pub fn items(&self) -> impl Iterator<Item = ParagraphItemRef<'_>> {
        let mut items = Vec::new();
        let mut run_index = 0;
        while run_index <= self.inner.runs.len() {
            let extras = self
                .inner
                .extra_xml
                .iter()
                .filter(|(at, _)| *at == run_index)
                .map(|(_, raw)| raw)
                .collect::<Vec<_>>();
            for raw_index in 0..=extras.len() {
                let markers = self
                    .inner
                    .comment_ranges
                    .iter()
                    .filter(|marker| match marker {
                        CommentRangeMarker::Start {
                            run_index: at,
                            raw_before,
                            ..
                        }
                        | CommentRangeMarker::End {
                            run_index: at,
                            raw_before,
                            ..
                        } => *at == run_index && (*raw_before).min(extras.len()) == raw_index,
                    })
                    .collect::<Vec<_>>();
                for marker_index in 0..=markers.len() {
                    items.extend(
                        self.inner
                            .content_controls
                            .iter()
                            .filter(|(at, raw_before, markers_before, _)| {
                                *at == run_index
                                    && (*raw_before).min(extras.len()) == raw_index
                                    && (*markers_before).min(markers.len()) == marker_index
                            })
                            .map(|(_, _, _, control)| {
                                ParagraphItemRef::ContentControl(ContentControlRef {
                                    inner: control,
                                })
                            }),
                    );
                    if let Some(marker) = markers.get(marker_index) {
                        items.push(match marker {
                            CommentRangeMarker::Start {
                                id,
                                has_child_content,
                                ..
                            } => ParagraphItemRef::CommentRangeStart {
                                id: *id,
                                has_child_content: *has_child_content,
                            },
                            CommentRangeMarker::End {
                                id,
                                has_child_content,
                                ..
                            } => ParagraphItemRef::CommentRangeEnd {
                                id: *id,
                                has_child_content: *has_child_content,
                            },
                        });
                    }
                }
                if let Some(raw) = extras.get(raw_index) {
                    let equation = self
                        .inner
                        .equations
                        .iter()
                        .find_map(|(at, slot, equation)| {
                            (*at == run_index && *slot == raw_index).then_some(equation)
                        });
                    let revision = self
                        .inner
                        .revisions
                        .iter()
                        .find_map(|(at, slot, revision)| {
                            (*at == run_index
                                && hyperlink_revision_index(*slot).is_none()
                                && *slot == raw_index)
                                .then_some(revision)
                        });
                    let bookmark = self.inner.bookmark_markers.iter().find(|bookmark| {
                        bookmark.run_index() == run_index && bookmark.raw_before() == raw_index
                    });
                    let empty_hyperlink =
                        self.inner.hyperlinks.iter().enumerate().find(|(_, link)| {
                            link.run_start == run_index
                                && link.run_end == run_index
                                && link.preserved_raw_before == Some(raw_index)
                        });
                    items.push(if let Some(equation) = equation {
                        ParagraphItemRef::Equation(equation)
                    } else if let Some(revision) = revision {
                        ParagraphItemRef::Revision(RevisionRef { inner: revision })
                    } else if let Some(bookmark) = bookmark {
                        if bookmark.is_start() {
                            ParagraphItemRef::BookmarkStart {
                                id: bookmark.id(),
                                name: bookmark.name(),
                                has_child_content: bookmark.has_child_content(),
                            }
                        } else {
                            ParagraphItemRef::BookmarkEnd {
                                id: bookmark.id(),
                                has_child_content: bookmark.has_child_content(),
                            }
                        }
                    } else if let Some((index, _)) = empty_hyperlink {
                        ParagraphItemRef::Hyperlink(HyperlinkRef {
                            paragraph: self.inner,
                            index,
                        })
                    } else {
                        ParagraphItemRef::UnsupportedXml(raw.as_slice())
                    });
                }
            }

            if run_index == self.inner.runs.len() {
                break;
            }
            if let Some((index, hyperlink)) =
                self.inner
                    .hyperlinks
                    .iter()
                    .enumerate()
                    .find(|(_, hyperlink)| {
                        hyperlink.run_start == run_index && hyperlink.run_end > run_index
                    })
            {
                items.push(ParagraphItemRef::Hyperlink(HyperlinkRef {
                    paragraph: self.inner,
                    index,
                }));
                run_index = hyperlink.run_end;
            } else {
                items.push(ParagraphItemRef::Run(RunRef {
                    inner: &self.inner.runs[run_index],
                }));
                run_index += 1;
            }
        }
        items.into_iter()
    }

    /// Get the number of runs in this paragraph.
    pub fn run_count(&self) -> usize {
        self.inner.accepted_run_paths().len()
    }

    /// Get an immutable accepted-view run by index.
    pub fn run(&self, index: usize) -> Option<RunRef<'_>> {
        let path = self.inner.accepted_run_paths().get(index)?.clone();
        self.inner.accepted_run(&path).map(|inner| RunRef { inner })
    }

    /// Return the recursive source path for one accepted-view run.
    #[doc(hidden)]
    pub fn run_path(&self, index: usize) -> Option<AcceptedRunPath> {
        self.inner.accepted_run_paths().get(index).cloned()
    }

    /// Get the paragraph style ID, if set.
    pub fn style_id(&self) -> Option<&str> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.style_id.as_deref())
    }

    /// Check if a page break is set before this paragraph.
    pub fn is_page_break_before(&self) -> bool {
        self.page_break_before_value().unwrap_or(false)
    }

    /// Get direct keep-with-next formatting without collapsing inheritance.
    pub fn keep_with_next_value(&self) -> Option<bool> {
        self.inner.properties.as_ref().and_then(|ppr| ppr.keep_next)
    }

    /// Get direct keep-together formatting without collapsing inheritance.
    pub fn keep_together_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.keep_lines)
    }

    /// Get direct page-break-before formatting without collapsing inheritance.
    pub fn page_break_before_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.page_break_before)
    }

    /// Get direct widow-control formatting without collapsing inheritance.
    pub fn widow_control_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.widow_control)
    }

    /// Line spacing as a multiplier of single spacing (1.0, 1.5, 2.0…)
    /// when the spacing rule is "auto" (the w:line value counts 240ths of
    /// a line). Returns None when unset or when the rule is exact/atLeast
    /// point spacing.
    pub fn line_spacing_multiple(&self) -> Option<f64> {
        let ppr = self.inner.properties.as_ref()?;
        let line = ppr.line_spacing?;
        match ppr.line_rule.as_deref() {
            None | Some("auto") => Some(line.0 as f64 / 240.0),
            _ => None,
        }
    }

    /// Get exact or at-least line spacing as a length.
    pub fn line_spacing(&self) -> Option<Length> {
        let ppr = self.inner.properties.as_ref()?;
        let line = ppr.line_spacing?;
        match ppr.line_rule.as_deref() {
            Some("exact") | Some("atLeast") => Some(Length::twips(line.0)),
            _ => None,
        }
    }

    /// Hyperlink spans in this paragraph as (run_start, run_end, rel_id).
    /// Resolve rel_id to a URL with `Document::hyperlink_url`.
    pub fn hyperlink_spans(&self) -> Vec<(usize, usize, Option<&str>)> {
        self.inner
            .hyperlinks
            .iter()
            .map(|h| (h.run_start, h.run_end, h.rel_id.as_deref()))
            .collect()
    }

    /// Get list numbering as (num_id, level) if this paragraph is a list
    /// item. Resolve bullet-vs-numbered via `Document::numbering_is_bullet`.
    pub fn numbering(&self) -> Option<(u32, u32)> {
        let ppr = self.inner.properties.as_ref()?;
        Some((ppr.num_id?, ppr.num_ilvl.unwrap_or(0)))
    }

    /// Get the alignment, if set.
    pub fn alignment(&self) -> Option<Alignment> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.jc)
            .map(Alignment::from_st_jc)
    }

    /// Get direct space before the paragraph.
    pub fn space_before(&self) -> Option<Length> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.space_before)
            .map(|twips| Length::twips(twips.0))
    }

    /// Get direct space after the paragraph.
    pub fn space_after(&self) -> Option<Length> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.space_after)
            .map(|twips| Length::twips(twips.0))
    }

    /// Get direct left indentation.
    pub fn indent_left(&self) -> Option<Length> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.ind_left)
            .map(|twips| Length::twips(twips.0))
    }

    /// Get direct right indentation.
    pub fn indent_right(&self) -> Option<Length> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.ind_right)
            .map(|twips| Length::twips(twips.0))
    }

    /// Get signed first-line indentation, negative for hanging indentation.
    pub fn first_line_indent(&self) -> Option<Length> {
        let ppr = self.inner.properties.as_ref()?;
        if let Some(twips) = ppr.ind_first_line {
            return Some(Length::twips(twips.0));
        }
        ppr.ind_hanging
            .map(|twips| Length::twips(twips.0.saturating_neg()))
    }

    /// Get an iterator over immutable accepted-view run references, the runs
    /// that [`Self::run`] indexes, including those inside inline content
    /// controls and tracked insertions.
    pub fn runs(&self) -> impl Iterator<Item = RunRef<'_>> {
        self.inner
            .accepted_bookmark_runs()
            .into_iter()
            .map(|inner| RunRef { inner })
    }

    /// Iterate over the paragraph's direct run-owned ruby annotations in
    /// run/content order.
    pub fn rubies(&self) -> impl Iterator<Item = &CT_Ruby> {
        self.inner.runs.iter().flat_map(|run| {
            run.content.iter().filter_map(|content| match content {
                RunContent::Ruby(ruby) => Some(ruby),
                _ => None,
            })
        })
    }

    /// Get one direct ruby annotation by ordinal.
    pub fn ruby(&self, index: usize) -> Option<&CT_Ruby> {
        self.rubies().nth(index)
    }

    /// Descriptive coordinates of the `ruby_index`-th direct ruby annotation.
    pub fn ruby_position(&self, ruby_index: usize) -> Option<RubyPosition> {
        direct_ruby_position(self.inner, ruby_index)
    }

    /// Check if paragraph has borders.
    pub fn has_borders(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.borders.as_ref())
            .map(|b| !b.is_empty())
            .unwrap_or(false)
    }

    /// Get the direct bottom border, if present.
    pub fn bottom_border(&self) -> Option<ParagraphBorderRef<'_>> {
        self.inner
            .properties
            .as_ref()?
            .borders
            .as_ref()?
            .bottom
            .as_ref()
            .map(|inner| ParagraphBorderRef { inner })
    }

    /// Count direct paragraph border edges.
    pub fn border_count(&self) -> usize {
        let Some(borders) = self
            .inner
            .properties
            .as_ref()
            .and_then(|properties| properties.borders.as_ref())
        else {
            return 0;
        };

        [
            borders.top.as_ref(),
            borders.bottom.as_ref(),
            borders.left.as_ref(),
            borders.right.as_ref(),
            borders.between.as_ref(),
            borders.bar.as_ref(),
        ]
        .into_iter()
        .flatten()
        .count()
    }

    /// Get the number of tab stops defined.
    pub fn tab_stop_count(&self) -> usize {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.tabs.as_ref())
            .map(|t| t.tabs.len())
            .unwrap_or(0)
    }

    /// Get the shading fill color, if set.
    pub fn shading_fill(&self) -> Option<&str> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.shading.as_ref())
            .and_then(|shd| shd.fill.as_deref())
    }

    /// Get the shading pattern, if set.
    pub fn shading_pattern(&self) -> Option<&str> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.shading.as_ref())
            .map(|shd| shd.val.as_str())
    }

    /// Get the shading foreground color, if set.
    pub fn shading_color(&self) -> Option<&str> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.shading.as_ref())
            .and_then(|shd| shd.color.as_deref())
    }

    /// Get direct logical leading-edge indentation.
    pub fn indent_start(&self) -> Option<Length> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.ind_start)
            .map(|twips| Length::twips(twips.0))
    }

    /// Get direct logical trailing-edge indentation.
    pub fn indent_end(&self) -> Option<Length> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.ind_end)
            .map(|twips| Length::twips(twips.0))
    }

    /// Get direct hanging indentation as a positive length.
    pub fn hanging_indent(&self) -> Option<Length> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.ind_hanging)
            .map(|twips| Length::twips(twips.0))
    }

    /// Get direct mirrored indentation without collapsing inheritance.
    pub fn mirror_indents_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.mirror_indents)
    }

    /// Get the direct document-grid right indentation adjustment.
    pub fn adjust_right_indent_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.adjust_right_ind)
    }

    /// Get direct `w:kinsoku`, East Asian line-breaking rules.
    pub fn kinsoku_value(&self) -> Option<bool> {
        self.inner.properties.as_ref().and_then(|ppr| ppr.kinsoku)
    }

    /// Get direct `w:wordWrap`, breaking a Latin word only at a break opportunity.
    pub fn word_wrap_value(&self) -> Option<bool> {
        self.inner.properties.as_ref().and_then(|ppr| ppr.word_wrap)
    }

    /// Get direct `w:overflowPunct`, letting trailing punctuation hang past the measure.
    pub fn overflow_punct_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.overflow_punct)
    }

    /// Get direct `w:topLinePunct`, compressing punctuation at the start of a line.
    pub fn top_line_punct_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.top_line_punct)
    }

    /// Get direct `w:autoSpaceDE`, automatic spacing between East Asian and Latin text.
    pub fn auto_space_de_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.auto_space_de)
    }

    /// Get direct `w:autoSpaceDN`, automatic spacing between East Asian text and digits.
    pub fn auto_space_dn_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.auto_space_dn)
    }

    /// Get direct `w:snapToGrid`, snapping line advance to the section character grid.
    pub fn snap_to_grid_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.snap_to_grid)
    }

    /// Get direct automatic spacing before the paragraph.
    pub fn space_before_auto_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.before_autospacing)
    }

    /// Get direct automatic spacing after the paragraph.
    pub fn space_after_auto_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.after_autospacing)
    }

    /// Get direct contextual spacing without collapsing inheritance.
    pub fn contextual_spacing_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.contextual_spacing)
    }

    /// Get the direct outline level.
    pub fn outline_level(&self) -> Option<u32> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.outline_lvl)
    }

    /// Get one direct paragraph border edge, if present.
    pub fn border(&self, edge: ParagraphBorderEdge) -> Option<ParagraphBorderRef<'_>> {
        let borders = self.inner.properties.as_ref()?.borders.as_ref()?;
        let inner = match edge {
            ParagraphBorderEdge::Top => borders.top.as_ref(),
            ParagraphBorderEdge::Bottom => borders.bottom.as_ref(),
            ParagraphBorderEdge::Left => borders.left.as_ref(),
            ParagraphBorderEdge::Right => borders.right.as_ref(),
            ParagraphBorderEdge::Between => borders.between.as_ref(),
            ParagraphBorderEdge::Bar => borders.bar.as_ref(),
        }?;
        Some(ParagraphBorderRef { inner })
    }

    /// Get one tab stop by index, or `None` when the index is out of range.
    pub fn tab_stop(&self, index: usize) -> Option<TabStopRef<'_>> {
        let properties = self.inner.properties.as_ref()?;
        properties
            .tabs
            .as_ref()?
            .tabs
            .get(index)
            .map(|inner| TabStopRef {
                inner,
                source: properties.tab_source(),
            })
    }

    /// Get direct line-number suppression without collapsing inheritance.
    pub fn suppress_line_numbers_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.suppress_line_numbers)
    }

    /// Get direct automatic-hyphenation suppression.
    pub fn suppress_auto_hyphens_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.suppress_auto_hyphens)
    }

    /// Get the direct text frame placement, if present.
    pub fn frame(&self) -> Option<ParagraphFrame> {
        self.inner
            .properties
            .as_ref()?
            .frame
            .as_deref()
            .map(ParagraphFrame::from_ct)
    }

    /// Get direct frame overlap suppression.
    pub fn suppress_overlap_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|ppr| ppr.suppress_overlap)
    }

    /// Get the direct text box tight wrap mode.
    ///
    /// A token outside the modeled set reads as `None`.
    pub fn textbox_tight_wrap(&self) -> Option<TextboxTightWrap> {
        self.inner
            .properties
            .as_ref()?
            .textbox_tight_wrap
            .as_deref()
            .and_then(TextboxTightWrap::from_str)
    }

    /// Get the direct paragraph base direction.
    pub fn right_to_left_value(&self) -> Option<bool> {
        self.inner.properties.as_ref().and_then(|ppr| ppr.bidi)
    }

    /// Get the direct paragraph text flow.
    ///
    /// A token outside the modeled set reads as `None`.
    pub fn text_direction(&self) -> Option<ParagraphTextDirection> {
        self.inner
            .properties
            .as_ref()?
            .text_direction
            .as_deref()
            .and_then(ParagraphTextDirection::from_str)
    }

    /// Get the direct vertical character alignment.
    ///
    /// A token outside the modeled set reads as `None`.
    pub fn text_alignment(&self) -> Option<ParagraphTextAlignment> {
        self.inner
            .properties
            .as_ref()?
            .text_alignment
            .as_deref()
            .and_then(ParagraphTextAlignment::from_str)
    }

    /// Get the web settings division this paragraph belongs to.
    pub fn div_id(&self) -> Option<u32> {
        self.inner.properties.as_ref().and_then(|ppr| ppr.div_id)
    }

    /// Get the conditional table-style regions this paragraph selects.
    pub fn conditional_formatting(&self) -> Option<TableConditionalFormatting> {
        self.inner
            .properties
            .as_ref()?
            .cnf_style
            .as_deref()
            .and_then(TableConditionalFormatting::from_value)
    }

    /// Read the formatting of the paragraph mark itself.
    pub fn mark(&self) -> ParagraphMarkRef<'_> {
        ParagraphMarkRef {
            inner: self
                .inner
                .properties
                .as_ref()
                .and_then(|ppr| ppr.rpr.as_ref()),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn fx200_tabs_preserve_unknown_tokens_foreign_children_duplicates_and_order() {
        let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let opaque = "<f:payload xmlns:f='urn:foreign' q='&#65;'> preserve </f:payload>";
        let input = format!(
            "<w:pPr><q:tabs xmlns:q='{word}' xmlns:f='urn:foreign' f:root='retained'><q:tab q:val='start' q:pos='720' f:tag='first'>{opaque}</q:tab><!--between--><q:tab q:val='end' q:pos='720'/><q:tab q:val='futureAlignment' q:pos='1440' q:leader='futureLeader'/><q:tab xmlns:q='urn:foreign' q:val='right' q:pos='99'/></q:tabs></w:pPr><w:r><w:t>tabs</w:t></w:r>"
        );
        let mut inner = fragment(&input);
        let original = serialized(&inner);
        let properties = inner.properties.as_ref().unwrap();
        assert_eq!(
            properties
                .tabs
                .as_ref()
                .unwrap()
                .tabs
                .iter()
                .map(|tab| tab.pos.0)
                .collect::<Vec<_>>(),
            [720, 720, 1440]
        );
        assert_eq!(
            ParagraphRef { inner: &inner }
                .tab_stop(0)
                .unwrap()
                .checked_values()
                .unwrap(),
            (TabAlignment::Start, None)
        );
        assert_eq!(
            ParagraphRef { inner: &inner }
                .tab_stop(1)
                .unwrap()
                .checked_values()
                .unwrap(),
            (TabAlignment::End, None)
        );
        assert!(
            ParagraphRef { inner: &inner }
                .tab_stop(2)
                .unwrap()
                .checked_values()
                .is_err()
        );
        assert_eq!(
            serialized(&inner),
            original,
            "reads must not promote unsupported source"
        );
        let index = Paragraph::detached(&mut inner)
            .try_add_tab_stop(
                TabAlignment::List,
                Length::twips(360),
                Some(TabLeader::MiddleDot),
            )
            .unwrap();
        assert_eq!(index, 0);
        let saved = serialized(&inner);
        assert!(saved.contains("futureAlignment") && saved.contains("futureLeader"));
        assert!(saved.contains(opaque) && saved.contains("<!--between-->"));
        assert!(saved.contains("f:root=\"retained\"") || saved.contains("f:root='retained'"));
        let mut reopened = reopened_fragment(&saved);
        assert_eq!(
            reopened
                .properties
                .as_ref()
                .unwrap()
                .tabs
                .as_ref()
                .unwrap()
                .tabs
                .iter()
                .map(|tab| tab.pos.0)
                .collect::<Vec<_>>(),
            [360, 720, 720, 1440]
        );
        assert!(
            ParagraphRef { inner: &reopened }
                .tab_stop(3)
                .unwrap()
                .checked_values()
                .is_err()
        );
        // Explicitly assigning Left must replace an unknown token whose legacy model fallback is Left.
        assert!(
            Paragraph::detached(&mut reopened)
                .try_set_tab_stop(3, TabAlignment::Left, Length::twips(1440), None)
                .unwrap()
        );
        assert_eq!(
            ParagraphRef { inner: &reopened }
                .tab_stop(3)
                .unwrap()
                .checked_values()
                .unwrap(),
            (TabAlignment::Left, None)
        );
        let known = serialized(&reopened);
        assert!(!known.contains("futureAlignment") && !known.contains("futureLeader"));
        assert!(known.contains(opaque));
        assert!(
            Paragraph::detached(&mut reopened)
                .try_remove_tab_stop(1)
                .unwrap()
        );
        assert_eq!(
            reopened
                .properties
                .as_ref()
                .unwrap()
                .tabs
                .as_ref()
                .unwrap()
                .tabs
                .iter()
                .map(|tab| tab.pos.0)
                .collect::<Vec<_>>(),
            [360, 720, 1440]
        );
        Paragraph::detached(&mut reopened)
            .try_clear_tab_stops()
            .unwrap();
        let cleared = serialized(&reopened);
        assert!(cleared.contains("urn:foreign") && cleared.contains("<!--between-->"));
        assert!(!cleared.contains("futureAlignment"));
        let twice = reopened_fragment(&cleared);
        assert!(
            twice
                .properties
                .as_ref()
                .unwrap()
                .tabs
                .as_ref()
                .is_none_or(|tabs| tabs.tabs.is_empty())
        );
        assert_eq!(serialized(&twice), cleared);
    }

    #[test]
    fn fx200_tab_edits_preserve_child_namespace_and_opaque_attribute_bytes() {
        let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let container_attribute = " f:root = '&#x41;&#65;'";
        let child_attributes = " q:keep='&#65;' f:keep = '&#x42;'";
        let opaque = "<f:payload q='&#65;'/>";
        let foreign = "<q:tab xmlns:q='urn:foreign' q:val='right' q:pos='99'/>";
        let input = format!(
            "<w:pPr><q:tabs xmlns:q='{word}' xmlns:f='urn:foreign'{container_attribute}><p:tab xmlns:p='{word}' xmlns:q='urn:foreign'{child_attributes} p:val='left' p:pos='720' p:leader='dot'>{opaque}</p:tab><q:tab q:val='end' q:pos='720'/><q:tab q:val='futureAlignment' q:pos='1440' q:leader='futureLeader'/>{foreign}</q:tabs></w:pPr><w:r><w:t>owned child control</w:t></w:r>"
        );
        let mut inner = fragment(&input);
        let source = serialized(&inner);
        assert!(source.contains(container_attribute));
        assert!(source.contains(child_attributes));
        assert_eq!(
            ParagraphRef { inner: &inner }
                .tab_stop(0)
                .unwrap()
                .checked_values()
                .unwrap(),
            (TabAlignment::Left, Some(TabLeader::Dot))
        );
        assert_eq!(
            inner
                .properties
                .as_ref()
                .unwrap()
                .tabs
                .as_ref()
                .unwrap()
                .tabs
                .len(),
            3
        );
        assert_eq!(
            Paragraph::detached(&mut inner)
                .try_add_tab_stop(TabAlignment::Center, Length::twips(360), None)
                .unwrap(),
            0
        );
        let saved = serialized(&inner);
        for raw in [container_attribute, child_attributes, opaque, foreign] {
            assert!(
                saved.contains(raw),
                "lost exact source slice {raw}: {saved}"
            );
        }
        assert!(saved.contains("<p:tab ") && saved.contains("xmlns:q='urn:foreign'"));
        let mut reader = quick_xml::NsReader::from_reader(saved.as_bytes());
        let mut buffer = Vec::new();
        let mut seen_owned_child = false;
        loop {
            match reader.read_event_into(&mut buffer).unwrap() {
                quick_xml::events::Event::Start(ref element)
                | quick_xml::events::Event::Empty(ref element)
                    if element.name().as_ref() == b"p:tab" =>
                {
                    assert_eq!(
                        reader.resolver().resolve_element(element.name()).0,
                        quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(
                            word.as_bytes()
                        ))
                    );
                    for attribute in element.attributes() {
                        let attribute = attribute.unwrap();
                        if attribute.key.as_ref() == b"q:keep" {
                            assert_eq!(
                                reader.resolver().resolve_attribute(attribute.key).0,
                                quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(
                                    b"urn:foreign"
                                ))
                            );
                            assert_eq!(attribute.value.as_ref(), b"&#65;");
                        }
                    }
                    seen_owned_child = true;
                }
                quick_xml::events::Event::Eof => break,
                _ => {}
            }
            buffer.clear();
        }
        assert!(seen_owned_child);
        let mut reopened = reopened_fragment(&saved);
        assert_eq!(
            reopened
                .properties
                .as_ref()
                .unwrap()
                .tabs
                .as_ref()
                .unwrap()
                .tabs
                .iter()
                .map(|tab| tab.pos.0)
                .collect::<Vec<_>>(),
            [360, 720, 720, 1440]
        );
        assert_eq!(
            ParagraphRef { inner: &reopened }
                .tab_stop(1)
                .unwrap()
                .checked_values()
                .unwrap(),
            (TabAlignment::Left, Some(TabLeader::Dot))
        );
        assert!(
            ParagraphRef { inner: &reopened }
                .tab_stop(3)
                .unwrap()
                .checked_values()
                .is_err()
        );
        assert!(
            Paragraph::detached(&mut reopened)
                .try_set_tab_stop(
                    1,
                    TabAlignment::Right,
                    Length::twips(900),
                    Some(TabLeader::Hyphen)
                )
                .unwrap()
        );
        let edited = serialized(&reopened);
        for raw in [container_attribute, child_attributes, opaque, foreign] {
            assert!(
                edited.contains(raw),
                "lost exact source slice {raw}: {edited}"
            );
        }
        let mut restored = reopened_fragment(&edited);
        assert_eq!(
            restored
                .properties
                .as_ref()
                .unwrap()
                .tabs
                .as_ref()
                .unwrap()
                .tabs
                .iter()
                .map(|tab| tab.pos.0)
                .collect::<Vec<_>>(),
            [360, 900, 720, 1440]
        );
        assert_eq!(
            ParagraphRef { inner: &restored }
                .tab_stop(1)
                .unwrap()
                .checked_values()
                .unwrap(),
            (TabAlignment::Right, Some(TabLeader::Hyphen))
        );
        assert_eq!(
            ParagraphRef { inner: &restored }
                .tab_stop(2)
                .unwrap()
                .checked_values()
                .unwrap(),
            (TabAlignment::End, None)
        );
        assert!(
            Paragraph::detached(&mut restored)
                .try_remove_tab_stop(0)
                .unwrap()
        );
        let removed = serialized(&restored);
        assert!(removed.contains(child_attributes) && removed.contains(container_attribute));
        assert_eq!(
            reopened_fragment(&removed)
                .properties
                .as_ref()
                .unwrap()
                .tabs
                .as_ref()
                .unwrap()
                .tabs
                .len(),
            3
        );
    }

    #[test]
    fn fx200_default_namespace_tab_keeps_owned_attributes_and_foreign_payload() {
        let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let foreign_attribute = " f:keep = '&#65;'";
        let opaque = "<f:payload q='&#x42;'/>";
        let foreign_child = "<tab xmlns='urn:foreign' q:val='right' q:pos='99'/>";
        let input = format!(
            "<w:pPr><q:tabs xmlns:q='{word}' xmlns:f='urn:foreign'><tab xmlns='{word}'{foreign_attribute} q:val='left' q:pos='720'>{opaque}</tab>{foreign_child}</q:tabs></w:pPr><w:r><w:t>default namespace control</w:t></w:r>"
        );
        let mut inner = fragment(&input);
        assert_eq!(
            inner
                .properties
                .as_ref()
                .unwrap()
                .tabs
                .as_ref()
                .unwrap()
                .tabs
                .len(),
            1
        );
        assert_eq!(
            ParagraphRef { inner: &inner }
                .tab_stop(0)
                .unwrap()
                .checked_values()
                .unwrap(),
            (TabAlignment::Left, None)
        );
        assert_eq!(
            Paragraph::detached(&mut inner)
                .try_add_tab_stop(TabAlignment::Center, Length::twips(360), None)
                .unwrap(),
            0
        );
        let saved = serialized(&inner);
        assert!(!saved.contains('\0'));
        for raw in [foreign_attribute, opaque, foreign_child] {
            assert!(
                saved.contains(raw),
                "lost exact source slice {raw}: {saved}"
            );
        }
        assert!(saved.contains(&format!("<tab xmlns='{word}'")));
        let mut reopened = reopened_fragment(&saved);
        assert_eq!(
            reopened
                .properties
                .as_ref()
                .unwrap()
                .tabs
                .as_ref()
                .unwrap()
                .tabs
                .iter()
                .map(|tab| tab.pos.0)
                .collect::<Vec<_>>(),
            [360, 720]
        );
        assert_eq!(
            ParagraphRef { inner: &reopened }
                .tab_stop(1)
                .unwrap()
                .checked_values()
                .unwrap(),
            (TabAlignment::Left, None)
        );
        assert!(
            Paragraph::detached(&mut reopened)
                .try_set_tab_stop(
                    1,
                    TabAlignment::Right,
                    Length::twips(900),
                    Some(TabLeader::Dot)
                )
                .unwrap()
        );
        let replaced = serialized(&reopened);
        assert!(!replaced.contains('\0'));
        for raw in [foreign_attribute, opaque, foreign_child] {
            assert!(
                replaced.contains(raw),
                "lost exact source slice {raw}: {replaced}"
            );
        }
        let mut reader = quick_xml::NsReader::from_reader(replaced.as_bytes());
        let mut buffer = Vec::new();
        let mut found = false;
        loop {
            match reader.read_event_into(&mut buffer).unwrap() {
                quick_xml::events::Event::Start(ref element)
                    if element.name().as_ref() == b"tab" =>
                {
                    assert_eq!(
                        reader.resolver().resolve_element(element.name()).0,
                        quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(
                            word.as_bytes()
                        ))
                    );
                    for attribute in element.attributes() {
                        let attribute = attribute.unwrap();
                        if attribute.key.as_ref() == b"q:val" || attribute.key.as_ref() == b"q:pos"
                        {
                            assert_eq!(
                                reader.resolver().resolve_attribute(attribute.key).0,
                                quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(
                                    word.as_bytes()
                                ))
                            );
                        }
                        if attribute.key.as_ref() == b"f:keep" {
                            assert_eq!(
                                reader.resolver().resolve_attribute(attribute.key).0,
                                quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(
                                    b"urn:foreign"
                                ))
                            );
                        }
                    }
                    found = true;
                }
                quick_xml::events::Event::Eof => break,
                _ => {}
            }
            buffer.clear();
        }
        assert!(found);
        let restored = reopened_fragment(&replaced);
        assert_eq!(
            restored
                .properties
                .as_ref()
                .unwrap()
                .tabs
                .as_ref()
                .unwrap()
                .tabs
                .iter()
                .map(|tab| tab.pos.0)
                .collect::<Vec<_>>(),
            [360, 900]
        );
        assert_eq!(
            ParagraphRef { inner: &restored }
                .tab_stop(1)
                .unwrap()
                .checked_values()
                .unwrap(),
            (TabAlignment::Right, Some(TabLeader::Dot))
        );
        assert_eq!(serialized(&restored), replaced);
    }

    #[test]
    fn fx200_tab_position_validation_and_absent_clear_are_atomic() {
        let mut inner = fragment("<w:r><w:t>no properties</w:t></w:r>");
        let before = serialized(&inner);
        Paragraph::detached(&mut inner)
            .try_clear_tab_stops()
            .unwrap();
        assert!(inner.properties.is_none());
        assert!(
            Paragraph::detached(&mut inner)
                .try_add_tab_stop(TabAlignment::Left, Length::emu(i64::MAX), None)
                .is_err()
        );
        assert_eq!(serialized(&inner), before);
        Paragraph::detached(&mut inner)
            .try_add_tab_stop(TabAlignment::Bar, Length::emu(-636), Some(TabLeader::Heavy))
            .unwrap();
        assert_eq!(
            inner
                .properties
                .as_ref()
                .unwrap()
                .tabs
                .as_ref()
                .unwrap()
                .tabs[0]
                .pos,
            Twips(-1)
        );
        let before = serialized(&inner);
        assert!(
            Paragraph::detached(&mut inner)
                .try_set_tab_stop(0, TabAlignment::Right, Length::emu(i64::MIN), None)
                .is_err()
        );
        assert!(
            !Paragraph::detached(&mut inner)
                .try_remove_tab_stop(5)
                .unwrap()
        );
        assert_eq!(serialized(&inner), before);
    }

    #[test]
    fn fx200_shading_fill_edit_preserves_pattern_foreground_and_foreign_attributes() {
        let mut inner = fragment(
            r#"<w:pPr><w:shd w:val="diagStripe" w:fill="112233" w:themeFill="accent1" w:themeFillTint="33" w:color="445566" w:themeColor="accent2" xmlns:f="urn:foreign" f:keep="retained"/></w:pPr>"#,
        );
        let original = inner
            .properties
            .as_ref()
            .unwrap()
            .shading
            .as_ref()
            .unwrap()
            .clone();
        Paragraph::detached(&mut inner).set_shading_fill_value(Some("A1B2C3"));
        let shading = inner.properties.as_ref().unwrap().shading.as_ref().unwrap();
        assert_eq!(shading.val, original.val);
        assert_eq!(shading.color, original.color);
        assert_eq!(shading.theme_color, original.theme_color);
        assert_eq!(shading.extra_attributes, original.extra_attributes);
        assert_eq!(shading.fill.as_deref(), Some("A1B2C3"));
        assert_eq!(shading.theme_fill, None);
        assert_eq!(shading.theme_fill_tint, None);
        let saved = serialized(&inner);
        let reopened = reopened_fragment(&saved);
        assert_eq!(
            reopened.properties.as_ref().unwrap().shading,
            inner.properties.as_ref().unwrap().shading
        );
        Paragraph::detached(&mut inner).set_shading_fill_value(None);
        assert!(inner.properties.as_ref().unwrap().shading.is_none());
    }

    #[test]
    fn fx200_paragraph_border_edit_preserves_existing_gap_and_foreign_attributes() {
        let mut inner = fragment(
            r#"<w:pPr><w:pBdr><w:top w:val="single" w:sz="8" w:space="7" w:color="112233" xmlns:foreign="urn:fx200:border" foreign:keep="retained"/></w:pBdr></w:pPr><w:r><w:t>border control</w:t></w:r>"#,
        );
        let prior = inner.properties.as_ref().unwrap().borders.as_ref().unwrap();
        let original_attributes = prior.top.as_ref().unwrap().extra_attributes.clone();
        assert!(
            !original_attributes.is_empty(),
            "fixture must retain foreign attributes"
        );
        assert_eq!(prior.top.as_ref().unwrap().space, Some(7));

        Paragraph::detached(&mut inner).set_border_value(
            ParagraphBorderEdge::Top,
            Some((BorderStyle::Double, 16, "A1B2C3")),
        );

        let border = inner.properties.as_ref().unwrap().borders.as_ref().unwrap();
        let top = border.top.as_ref().unwrap();
        assert_eq!(top.val, ST_Border::Double);
        assert_eq!(top.sz, Some(16));
        assert_eq!(top.color.as_deref(), Some("A1B2C3"));
        assert_eq!(top.extra_attributes, original_attributes);
        assert_eq!(
            top.space,
            Some(7),
            "named fields must not overwrite the existing gap"
        );
        let reopened = reopened_fragment(&serialized(&inner));
        assert_eq!(reopened.text(), "border control");
        assert_eq!(
            reopened
                .properties
                .as_ref()
                .unwrap()
                .borders
                .as_ref()
                .unwrap()
                .top
                .as_ref()
                .unwrap()
                .space,
            Some(7)
        );
    }

    #[test]
    fn fx200_paragraph_shading_edit_preserves_foreign_attributes() {
        let mut inner = fragment(
            r#"<w:pPr><w:shd w:val="diagStripe" w:fill="112233" w:color="445566" xmlns:foreign="urn:fx200:shading" foreign:keep="retained"/></w:pPr><w:r><w:t>shading control</w:t></w:r>"#,
        );
        let prior = inner.properties.as_ref().unwrap().shading.as_ref().unwrap();
        let original_attributes = prior.extra_attributes.clone();
        assert!(
            !original_attributes.is_empty(),
            "fixture must retain foreign attributes"
        );
        assert_eq!(prior.val, "diagStripe");
        assert_eq!(prior.color.as_deref(), Some("445566"));

        Paragraph::detached(&mut inner).set_shading_value(Some(("diagStripe", "A1B2C3", "445566")));

        let shading = inner.properties.as_ref().unwrap().shading.as_ref().unwrap();
        assert_eq!(shading.fill.as_deref(), Some("A1B2C3"));
        assert_eq!(shading.val, "diagStripe");
        assert_eq!(shading.color.as_deref(), Some("445566"));
        assert_eq!(shading.extra_attributes, original_attributes);
        let reopened = reopened_fragment(&serialized(&inner));
        assert_eq!(reopened.text(), "shading control");
        assert_eq!(
            reopened
                .properties
                .as_ref()
                .unwrap()
                .shading
                .as_ref()
                .unwrap()
                .extra_attributes,
            original_attributes
        );
    }

    #[test]
    fn hyperlink_reader_exposes_modeled_and_unmodeled_attributes() {
        let mut paragraph = CT_P::new();
        paragraph.add_run("linked");
        paragraph.hyperlinks.push(HyperlinkSpan {
            rel_id: Some("rId1".to_owned()),
            anchor: None,
            tooltip: Some("Open link".to_owned()),
            doc_location: Some("section-two".to_owned()),
            run_start: 0,
            run_end: 1,
            extra_attributes: vec![("w:history".to_owned(), "1".to_owned())],
            extra_xml: Vec::new(),
            preserved_raw_before: None,
        });
        let hyperlink = HyperlinkRef {
            paragraph: &paragraph,
            index: 0,
        };

        assert_eq!(hyperlink.tooltip(), Some("Open link"));
        assert_eq!(hyperlink.doc_location(), Some("section-two"));
        assert!(hyperlink.has_unmodeled_semantic_attributes());
    }

    #[test]
    fn bottom_border_accepts_an_explicit_content_gap() {
        let mut inner = CT_P::new();
        let mut paragraph = Paragraph::detached(&mut inner);
        paragraph.set_border_bottom_with_space(BorderStyle::Single, 14, 6, "auto");

        drop(paragraph);
        let paragraph = ParagraphRef { inner: &inner };
        let border = paragraph.bottom_border().expect("bottom border");
        assert_eq!(border.style(), "single");
        assert_eq!(border.size_eighths_pt(), Some(14));
        assert_eq!(border.space_points(), Some(6));
        assert_eq!(border.color(), Some("auto"));
    }

    const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    fn fragment(children: &str) -> CT_P {
        CT_P::from_xml_fragment(format!(r#"<w:p xmlns:w="{W}">{children}</w:p>"#).as_bytes())
            .unwrap()
    }

    fn serialized(paragraph: &CT_P) -> String {
        let mut xml = Vec::new();
        paragraph
            .to_xml(&mut quick_xml::Writer::new(&mut xml))
            .unwrap();
        String::from_utf8(xml).unwrap()
    }

    // CT_P::to_xml writes a nested paragraph whose Word prefix is normally
    // supplied by document.xml. Supply that owning context for standalone reopen.
    fn reopened_fragment(xml: &str) -> CT_P {
        assert!(xml.starts_with("<w:p>") || xml.starts_with("<w:p ") || xml.starts_with("<w:p/"));
        let mut reader = quick_xml::Reader::from_str(xml);
        let root = match reader.read_event().unwrap() {
            quick_xml::events::Event::Start(root) | quick_xml::events::Event::Empty(root) => root,
            event => panic!("expected serialized paragraph root, got {event:?}"),
        };
        assert!(
            root.attributes()
                .all(|attribute| { attribute.unwrap().key.as_ref() != b"xmlns:w" })
        );
        let mut standalone = xml.to_owned();
        standalone.insert_str(4, &format!(r#" xmlns:w="{W}""#));
        CT_P::from_xml_fragment(standalone.as_bytes()).unwrap()
    }

    #[test]
    fn set_text_keeps_properties_and_moves_every_anchor_to_the_new_run() {
        let mut inner = fragment(concat!(
            r#"<w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="center"/></w:pPr>"#,
            r#"<w:bookmarkStart w:id="1" w:name="_Toc1"/>"#,
            r#"<w:hyperlink w:anchor="x"><w:commentRangeStart w:id="7"/>"#,
            r#"<w:r><w:rPr><w:b/></w:rPr><w:t>old</w:t></w:r></w:hyperlink>"#,
            r#"<w:r><w:t xml:space="preserve"> text</w:t></w:r>"#,
            r#"<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>"#,
            r#"<w:bookmarkEnd w:id="1"/><w:proofErr w:type="spellStart"/>"#,
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
            r#"<w:r><w:instrText> PAGE </w:instrText></w:r>"#,
            r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
            r#"<w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
        ));
        let mut paragraph = Paragraph::detached(&mut inner);

        paragraph.set_text("new\ttext\nline").unwrap();

        assert_eq!(paragraph.text(), "new\ttext\nline");
        assert_eq!(paragraph.run_count(), 2);
        drop(paragraph);
        let xml = serialized(&inner);
        let children = xml
            .split_once("</w:pPr>")
            .and_then(|(_, rest)| rest.strip_suffix("</w:p>"))
            .unwrap();
        assert_eq!(
            children,
            concat!(
                r#"<w:commentRangeStart w:id="7"/><w:bookmarkStart w:id="1" w:name="_Toc1"/>"#,
                r#"<w:r><w:t>new</w:t><w:tab/><w:t>text</w:t><w:br/><w:t>line</w:t></w:r>"#,
                r#"<w:bookmarkEnd w:id="1"/><w:commentRangeEnd w:id="7"/>"#,
                r#"<w:r><w:commentReference w:id="7"/></w:r>"#,
            )
        );
        assert!(xml.contains(r#"<w:pStyle w:val="Heading1"/><w:jc w:val="center"/>"#));
        assert!(inner.hyperlinks.is_empty());
    }

    #[test]
    fn set_text_with_empty_text_leaves_no_run_and_a_carriage_return_breaks() {
        let mut inner = fragment(r#"<w:r><w:t>old</w:t></w:r>"#);
        let mut paragraph = Paragraph::detached(&mut inner);
        paragraph.set_text("").unwrap();
        assert_eq!(paragraph.run_count(), 0);
        drop(paragraph);
        assert_eq!(serialized(&inner), "<w:p/>");

        let mut paragraph = Paragraph::detached(&mut inner);
        paragraph.set_text(" a\r\nb ").unwrap();
        assert_eq!(paragraph.text(), " a\n\nb ");
        drop(paragraph);
        assert_eq!(
            serialized(&inner),
            concat!(
                r#"<w:p><w:r><w:t xml:space="preserve"> a</w:t><w:br/><w:br/>"#,
                r#"<w:t xml:space="preserve">b </w:t></w:r></w:p>"#,
            )
        );
    }

    #[test]
    fn set_text_rejects_one_end_of_a_field_that_spans_paragraphs() {
        for children in [
            concat!(
                r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
                r#"<w:r><w:instrText> TOC \o "1-3" </w:instrText></w:r>"#,
                r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Entry</w:t></w:r>"#,
            ),
            r#"<w:r><w:t>Entry</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            concat!(
                r#"<w:r><w:instrText> \h </w:instrText></w:r>"#,
                r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Entry</w:t></w:r>"#,
            ),
            r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Entry</w:t></w:r>"#,
            r#"<w:r><w:instrText> \z </w:instrText></w:r>"#,
            concat!(
                r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
                r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
            ),
        ] {
            let mut inner = fragment(children);
            let before = serialized(&inner);

            let error = Paragraph::detached(&mut inner)
                .set_text("replaced")
                .unwrap_err();

            assert!(error.to_string().contains("field"), "{error}");
            assert_eq!(serialized(&inner), before);
        }
    }

    #[test]
    fn set_text_keeps_permission_ranges_and_drops_only_paired_revision_ranges() {
        let mut inner = fragment(concat!(
            r#"<w:permStart w:id="5" w:edGrp="everyone"/><w:r><w:t>open</w:t></w:r>"#,
            r#"<w:permEnd w:id="4"/>"#,
            r#"<w:moveFromRangeStart w:id="8" w:author="Ada" w:name="move1"/>"#,
            r#"<w:moveFrom w:id="9" w:author="Ada"><w:r><w:t>moved</w:t></w:r></w:moveFrom>"#,
            r#"<w:moveFromRangeEnd w:id="8"/>"#,
        ));
        let mut paragraph = Paragraph::detached(&mut inner);

        paragraph.set_text("typed").unwrap();
        drop(paragraph);

        let xml = serialized(&inner);
        let children = xml
            .strip_prefix("<w:p>")
            .and_then(|rest| rest.strip_suffix("</w:p>"))
            .unwrap();
        assert_eq!(
            children,
            concat!(
                r#"<w:permStart w:id="5" w:edGrp="everyone"/>"#,
                r#"<w:r><w:t>typed</w:t></w:r><w:permEnd w:id="4"/>"#,
            )
        );

        for children in [
            r#"<w:moveToRangeStart w:id="3" w:author="Ada" w:name="move1"/><w:r><w:t>a</w:t></w:r>"#,
            r#"<w:r><w:t>a</w:t></w:r><w:moveFromRangeEnd w:id="3"/>"#,
            r#"<w:customXmlInsRangeStart w:id="6" w:author="Ada"/><w:r><w:t>a</w:t></w:r>"#,
        ] {
            let mut inner = fragment(children);
            let before = serialized(&inner);

            let error = Paragraph::detached(&mut inner)
                .set_text("replaced")
                .unwrap_err();

            assert!(error.to_string().contains("range"), "{error}");
            assert_eq!(serialized(&inner), before);
        }
    }

    #[test]
    fn set_text_keeps_comments_and_bookmarks_through_a_package_round_trip() {
        use crate::{RunPosition, RunRange};

        let position = |body_index, run_index| RunPosition {
            body_index,
            run_index,
        };
        let mut document = crate::Document::new();
        document.add_paragraph("Review ").add_run("this sentence.");
        document.add_paragraph("Second paragraph.");
        let range = |start, end| RunRange { start, end };
        document
            .add_comment(range(position(0, 1), position(0, 2)), "Ada", None, "inside")
            .unwrap();
        document
            .add_comment(range(position(0, 1), position(1, 1)), "Ada", None, "across")
            .unwrap();
        document
            .add_bookmark("target", range(position(0, 0), position(0, 2)))
            .unwrap();

        document
            .paragraph_mut(0)
            .unwrap()
            .set_text("Rewritten")
            .unwrap();

        let reopened = crate::Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
        assert_eq!(reopened.paragraph(0).unwrap().text(), "Rewritten");
        assert_eq!(reopened.paragraph(1).unwrap().text(), "Second paragraph.");
        let comments = reopened
            .comments()
            .iter()
            .map(|comment| comment.text())
            .collect::<Vec<_>>();
        assert_eq!(comments, ["inside", "across"]);
        let bookmarks = reopened.bookmarks();
        assert_eq!(bookmarks.len(), 1);
        assert_eq!(bookmarks[0].name(), Some("target"));
        assert_eq!(bookmarks[0].issue(), None);
        assert_eq!(
            bookmarks[0].range(),
            Some(range(position(0, 0), position(0, 1)))
        );
        let body = serialized(reopened.paragraph(0).unwrap().inner);
        for anchor in [
            "commentRangeStart",
            "commentRangeEnd",
            "commentReference",
            "bookmarkStart",
            "bookmarkEnd",
        ] {
            assert!(body.contains(anchor), "{anchor} missing from {body}");
        }
    }
}
