//! Table — a block-level container for rows and cells of content.

use rdocx_oxml::borders::{CT_BorderEdge, CT_PBdr, CT_TabStop, CT_Tabs};
use rdocx_oxml::drawing::AnchorAlignH;
use rdocx_oxml::properties::{CT_PPr, CT_RPr, CT_Shd};
use rdocx_oxml::shared::ST_Jc;
use rdocx_oxml::styles::{CT_Style, CT_Styles, StyleType, TableStyleRegion};
pub use rdocx_oxml::table::VMerge;
use rdocx_oxml::table::{
    CT_Row, CT_Tbl, CT_TblBorders, CT_TblCellMar, CT_TblLook, CT_TblPPr, CT_TblPr, CT_TblWidth,
    CT_Tc, CT_TcPr, CT_TrPr, CellContent, ST_TblAnchor, ST_TblOverlap, ST_VerticalJc, ST_YAlign,
};
use rdocx_oxml::text::CT_P;

use crate::content_control::ContentControlRef;
use crate::document::{DrawingHorizontalAlignment, DrawingVerticalAlignment};
use crate::paragraph::{Paragraph, ParagraphRef};
use crate::{Error, Length, Result};

/// Vertical alignment within a table cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum VerticalAlignment {
    Top,
    Center,
    Bottom,
}

impl VerticalAlignment {
    fn to_st(self) -> ST_VerticalJc {
        match self {
            Self::Top => ST_VerticalJc::Top,
            Self::Center => ST_VerticalJc::Center,
            Self::Bottom => ST_VerticalJc::Bottom,
        }
    }

    /// Map the OOXML value onto the three alignments this facade exposes.
    ///
    /// `both` has no facade spelling and reads back as `Top`, which is how it
    /// lays out. The cell keeps its source value in `CT_TcPr`.
    fn from_st(st: ST_VerticalJc) -> Self {
        match st {
            ST_VerticalJc::Center => Self::Center,
            ST_VerticalJc::Bottom => Self::Bottom,
            ST_VerticalJc::Top | _ => Self::Top,
        }
    }
}

/// A complete table width mode.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum TableWidth {
    /// Let Word choose the table width from its content and container.
    Auto,
    /// Use an exact physical width.
    Fixed(Length),
    /// Use a percentage of the containing width, from 0 through 100.
    Percentage(f64),
}

/// The table layout algorithm written to `w:tblLayout`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TableLayout {
    /// Let Word resize columns from their content.
    AutoFit,
    /// Keep the authored grid widths fixed.
    Fixed,
}

/// What a floating table's position is measured from.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TableAnchor {
    /// The surrounding text margin.
    Margin,
    /// The page edge.
    Page,
    /// The surrounding text.
    Text,
}

impl TableAnchor {
    fn to_st(self) -> ST_TblAnchor {
        match self {
            Self::Margin => ST_TblAnchor::Margin,
            Self::Page => ST_TblAnchor::Page,
            Self::Text => ST_TblAnchor::Text,
        }
    }

    fn from_st(value: ST_TblAnchor) -> Self {
        match value {
            ST_TblAnchor::Margin => Self::Margin,
            ST_TblAnchor::Page => Self::Page,
            ST_TblAnchor::Text => Self::Text,
        }
    }
}

/// The horizontal placement of a floating table.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum TableFloatX {
    /// Align against the horizontal anchor.
    Align(DrawingHorizontalAlignment),
    /// Offset from the horizontal anchor.
    Offset(Length),
}

/// The vertical placement of a floating table.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum TableFloatY {
    /// Keep the table in the vertical flow rather than floating it.
    Inline,
    /// Align against the vertical anchor.
    Align(DrawingVerticalAlignment),
    /// Offset from the vertical anchor.
    Offset(Length),
}

/// The clearance a floating table keeps from the text that flows around it.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct TableTextDistance {
    pub top: Length,
    pub right: Length,
    pub bottom: Length,
    pub left: Length,
}

/// A complete floating table position, written to `w:tblpPr`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct TableFloatPosition {
    pub horizontal_anchor: TableAnchor,
    pub vertical_anchor: TableAnchor,
    pub horizontal: TableFloatX,
    pub vertical: TableFloatY,
    pub distance_from_text: TableTextDistance,
}

/// Whether a floating table may overlap another float.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TableOverlap {
    /// Word moves this table rather than letting it overlap.
    Never,
    /// Word allows the overlap.
    Allow,
}

impl TableOverlap {
    fn to_st(self) -> ST_TblOverlap {
        match self {
            Self::Never => ST_TblOverlap::Never,
            Self::Allow => ST_TblOverlap::Overlap,
        }
    }

    fn from_st(value: ST_TblOverlap) -> Self {
        match value {
            ST_TblOverlap::Never => Self::Never,
            ST_TblOverlap::Overlap => Self::Allow,
        }
    }
}

/// One edge in the table border model.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TableBorderEdge {
    Top,
    Bottom,
    Left,
    Right,
    InsideHorizontal,
    InsideVertical,
}

/// One edge in the cell border model.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CellBorderEdge {
    /// The top edge.
    Top,
    /// The bottom edge.
    Bottom,
    /// The left edge.
    Left,
    /// The right edge.
    Right,
    /// Horizontal edges between cells.
    InsideHorizontal,
    /// Vertical edges between cells.
    InsideVertical,
}

/// A checked row height and its Word height rule.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum RowHeight {
    /// The row may grow beyond this minimum.
    AtLeast(Length),
    /// The row uses exactly this height.
    Exact(Length),
}

/// Text flow written to `w:textDirection` for a table cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CellTextDirection {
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

impl CellTextDirection {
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

/// Direct conditional table-style regions on a row or cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct TableConditionalFormatting {
    /// Apply first-row conditional formatting.
    pub first_row: bool,
    /// Apply last-row conditional formatting.
    pub last_row: bool,
    /// Apply first-column conditional formatting.
    pub first_column: bool,
    /// Apply last-column conditional formatting.
    pub last_column: bool,
    /// Apply odd vertical-band conditional formatting.
    pub odd_vertical_band: bool,
    /// Apply even vertical-band conditional formatting.
    pub even_vertical_band: bool,
    /// Apply odd horizontal-band conditional formatting.
    pub odd_horizontal_band: bool,
    /// Apply even horizontal-band conditional formatting.
    pub even_horizontal_band: bool,
    /// Apply the first-row and last-column corner formatting.
    pub first_row_last_column: bool,
    /// Apply the first-row and first-column corner formatting.
    pub first_row_first_column: bool,
    /// Apply the last-row and last-column corner formatting.
    pub last_row_last_column: bool,
    /// Apply the last-row and first-column corner formatting.
    pub last_row_first_column: bool,
}

impl TableConditionalFormatting {
    pub(crate) fn to_value(self) -> String {
        [
            self.first_row,
            self.last_row,
            self.first_column,
            self.last_column,
            self.odd_vertical_band,
            self.even_vertical_band,
            self.odd_horizontal_band,
            self.even_horizontal_band,
            self.first_row_last_column,
            self.first_row_first_column,
            self.last_row_last_column,
            self.last_row_first_column,
        ]
        .into_iter()
        .map(|enabled| if enabled { '1' } else { '0' })
        .collect()
    }

    pub(crate) fn from_value(value: &str) -> Option<Self> {
        let bits = value.as_bytes();
        if bits.len() != 12 || bits.iter().any(|bit| !matches!(bit, b'0' | b'1')) {
            return None;
        }
        let enabled = |index: usize| bits[index] == b'1';
        Some(Self {
            first_row: enabled(0),
            last_row: enabled(1),
            first_column: enabled(2),
            last_column: enabled(3),
            odd_vertical_band: enabled(4),
            even_vertical_band: enabled(5),
            odd_horizontal_band: enabled(6),
            even_horizontal_band: enabled(7),
            first_row_last_column: enabled(8),
            first_row_first_column: enabled(9),
            last_row_last_column: enabled(10),
            last_row_first_column: enabled(11),
        })
    }
}

/// Conditional table-style regions selected by `w:tblLook`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct TableLook {
    /// Apply first-row conditional formatting.
    pub first_row: bool,
    /// Apply last-row conditional formatting.
    pub last_row: bool,
    /// Apply first-column conditional formatting.
    pub first_column: bool,
    /// Apply last-column conditional formatting.
    pub last_column: bool,
    /// Apply horizontal row banding.
    pub horizontal_banding: bool,
    /// Apply vertical column banding.
    pub vertical_banding: bool,
}

impl TableLook {
    /// The legacy `w:tblLook/@w:val` bitmask for this selection.
    ///
    /// The two banding fields are inverted, because the mask records the
    /// suppression bits `noHBand` and `noVBand`. Four uppercase hex digits is
    /// the form Word writes.
    fn to_mask(self) -> String {
        let mut mask = 0u16;
        for (enabled, bit) in [
            (self.first_row, 0x0020),
            (self.last_row, 0x0040),
            (self.first_column, 0x0080),
            (self.last_column, 0x0100),
            (!self.horizontal_banding, 0x0200),
            (!self.vertical_banding, 0x0400),
        ] {
            if enabled {
                mask |= bit;
            }
        }
        format!("{mask:04X}")
    }
}

/// Default margins applied to every table cell.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct TableCellMargins {
    /// Top cell margin.
    pub top: Option<Length>,
    /// Right cell margin.
    pub right: Option<Length>,
    /// Bottom cell margin.
    pub bottom: Option<Length>,
    /// Left cell margin.
    pub left: Option<Length>,
}

/// An immutable table border edge.
#[derive(Debug, Clone, Copy)]
pub struct TableBorderRef<'a> {
    inner: &'a CT_BorderEdge,
}

impl TableBorderRef<'_> {
    /// The OOXML border style name, including explicit `none` edges.
    pub fn style(self) -> &'static str {
        self.inner.val.to_str()
    }

    /// Border width in eighths of a point.
    pub fn size_eighths_pt(self) -> Option<u32> {
        self.inner.sz
    }

    /// Border color, normally six hexadecimal digits or `auto`.
    pub fn color(&self) -> Option<&str> {
        self.inner.color.as_deref()
    }
}

fn checked_band_size(name: &str, value: u32) -> Result<u32> {
    if value == 0 {
        return Err(Error::Other(format!("{name} must be at least one")));
    }
    Ok(value)
}

fn checked_table_twips(name: &str, value: Length) -> Result<i32> {
    if value.to_emu() < 0 {
        return Err(Error::Other(format!("table {name} cannot be negative")));
    }
    i32::try_from(value.to_emu() / 635)
        .map_err(|_| Error::Other(format!("table {name} exceeds the signed twip range")))
}

/// Check a twip measurement that Word allows to be negative.
///
/// `w:tblpX` and `w:tblpY` place a float on either side of their anchor, so
/// the nonnegative rule in [`checked_table_twips`] does not apply to them.
fn checked_table_offset_twips(name: &str, value: Length) -> Result<i32> {
    i32::try_from(value.to_emu() / 635)
        .map_err(|_| Error::Other(format!("table {name} exceeds the signed twip range")))
}

/// Validate a complete width mode before it reaches the document.
fn checked_table_width(name: &str, width: TableWidth) -> Result<CT_TblWidth> {
    Ok(match width {
        TableWidth::Auto => CT_TblWidth::auto(),
        TableWidth::Fixed(value) => CT_TblWidth::dxa(checked_table_twips(name, value)?),
        TableWidth::Percentage(percent) => {
            if !percent.is_finite() || !(0.0..=100.0).contains(&percent) {
                return Err(Error::Other(format!(
                    "table {name} percentage must be finite and between 0 and 100"
                )));
            }
            CT_TblWidth::pct((percent * 50.0) as i32)
        }
    })
}

/// Project a stored width onto the public mode, or `None` for a spelling the
/// facade does not author, such as `nil`.
fn table_width_from_ct(width: &CT_TblWidth) -> Option<TableWidth> {
    match width.width_type.as_str() {
        "auto" => Some(TableWidth::Auto),
        "dxa" => Some(TableWidth::Fixed(Length::twips(width.w))),
        "pct" => Some(TableWidth::Percentage(width.w as f64 / 50.0)),
        _ => None,
    }
}

/// Reject an empty accessible string rather than writing a blank attribute.
fn checked_table_text(name: &str, value: &str) -> Result<String> {
    if value.trim().is_empty() {
        return Err(Error::Other(format!("table {name} cannot be empty")));
    }
    Ok(value.to_owned())
}

fn float_position_to_ct(position: TableFloatPosition) -> Result<CT_TblPPr> {
    let mut resolved = CT_TblPPr {
        horz_anchor: Some(position.horizontal_anchor.to_st()),
        vert_anchor: Some(position.vertical_anchor.to_st()),
        left_from_text: Some(rdocx_oxml::Twips(checked_table_twips(
            "left distance from text",
            position.distance_from_text.left,
        )?)),
        right_from_text: Some(rdocx_oxml::Twips(checked_table_twips(
            "right distance from text",
            position.distance_from_text.right,
        )?)),
        top_from_text: Some(rdocx_oxml::Twips(checked_table_twips(
            "top distance from text",
            position.distance_from_text.top,
        )?)),
        bottom_from_text: Some(rdocx_oxml::Twips(checked_table_twips(
            "bottom distance from text",
            position.distance_from_text.bottom,
        )?)),
        ..CT_TblPPr::default()
    };
    match position.horizontal {
        TableFloatX::Align(alignment) => {
            resolved.tbl_p_x_spec = Some(AnchorAlignH::from(alignment));
        }
        TableFloatX::Offset(offset) => {
            resolved.tbl_p_x = Some(rdocx_oxml::Twips(checked_table_offset_twips(
                "horizontal float offset",
                offset,
            )?));
        }
    }
    match position.vertical {
        TableFloatY::Inline => resolved.tbl_p_y_spec = Some(ST_YAlign::Inline),
        TableFloatY::Align(alignment) => {
            resolved.tbl_p_y_spec = Some(match alignment {
                DrawingVerticalAlignment::Top => ST_YAlign::Top,
                DrawingVerticalAlignment::Center => ST_YAlign::Center,
                DrawingVerticalAlignment::Bottom => ST_YAlign::Bottom,
                DrawingVerticalAlignment::Inside => ST_YAlign::Inside,
                DrawingVerticalAlignment::Outside => ST_YAlign::Outside,
            });
        }
        TableFloatY::Offset(offset) => {
            resolved.tbl_p_y = Some(rdocx_oxml::Twips(checked_table_offset_twips(
                "vertical float offset",
                offset,
            )?));
        }
    }
    Ok(resolved)
}

/// Project a parsed `w:tblpPr` onto the public position.
///
/// An alignment spec wins over an offset, which is Word's own rule. An absent
/// anchor reads as `margin` and an absent offset reads as zero, which are
/// Word's defaults, so a partial `w:tblpPr` still reads as a complete
/// position.
fn float_position_from_ct(position: &CT_TblPPr) -> TableFloatPosition {
    let horizontal = match position.tbl_p_x_spec {
        Some(AnchorAlignH::Left) => TableFloatX::Align(DrawingHorizontalAlignment::Left),
        Some(AnchorAlignH::Center) => TableFloatX::Align(DrawingHorizontalAlignment::Center),
        Some(AnchorAlignH::Right) => TableFloatX::Align(DrawingHorizontalAlignment::Right),
        Some(AnchorAlignH::Inside) => TableFloatX::Align(DrawingHorizontalAlignment::Inside),
        Some(AnchorAlignH::Outside) => TableFloatX::Align(DrawingHorizontalAlignment::Outside),
        None => TableFloatX::Offset(Length::twips(
            position.tbl_p_x.map(|value| value.0).unwrap_or(0),
        )),
    };
    let vertical = match position.tbl_p_y_spec {
        Some(ST_YAlign::Inline) => TableFloatY::Inline,
        Some(ST_YAlign::Top) => TableFloatY::Align(DrawingVerticalAlignment::Top),
        Some(ST_YAlign::Center) => TableFloatY::Align(DrawingVerticalAlignment::Center),
        Some(ST_YAlign::Bottom) => TableFloatY::Align(DrawingVerticalAlignment::Bottom),
        Some(ST_YAlign::Inside) => TableFloatY::Align(DrawingVerticalAlignment::Inside),
        Some(ST_YAlign::Outside) => TableFloatY::Align(DrawingVerticalAlignment::Outside),
        None => TableFloatY::Offset(Length::twips(
            position.tbl_p_y.map(|value| value.0).unwrap_or(0),
        )),
    };
    let distance =
        |value: Option<rdocx_oxml::Twips>| Length::twips(value.map_or(0, |twips| twips.0));
    TableFloatPosition {
        horizontal_anchor: position
            .horz_anchor
            .map_or(TableAnchor::Margin, TableAnchor::from_st),
        vertical_anchor: position
            .vert_anchor
            .map_or(TableAnchor::Margin, TableAnchor::from_st),
        horizontal,
        vertical,
        distance_from_text: TableTextDistance {
            top: distance(position.top_from_text),
            right: distance(position.right_from_text),
            bottom: distance(position.bottom_from_text),
            left: distance(position.left_from_text),
        },
    }
}

fn checked_table_color(name: &str, value: &str) -> Result<String> {
    if value.eq_ignore_ascii_case("auto")
        || (value.len() == 6 && value.bytes().all(|byte| byte.is_ascii_hexdigit()))
    {
        Ok(value.to_owned())
    } else {
        Err(Error::Other(format!(
            "table {name} must be 'auto' or six hexadecimal digits"
        )))
    }
}

fn checked_table_border(
    style: crate::BorderStyle,
    size_eighths_pt: u32,
    color: &str,
) -> Result<CT_BorderEdge> {
    if size_eighths_pt > 96 || (style != crate::BorderStyle::None && size_eighths_pt == 0) {
        return Err(Error::Other(
            "table border width must be 1 through 96 for a visible edge, or 0 through 96 for an invisible edge"
                .to_owned(),
        ));
    }
    Ok(CT_BorderEdge {
        val: style.to_st(),
        sz: Some(size_eighths_pt),
        space: Some(0),
        color: Some(checked_table_color("border color", color)?),
        extra_attributes: Vec::new(),
        source_xml: None,
    })
}

pub(crate) fn row_cell_ranges(row: &CT_Row, grid_columns: usize) -> Result<Vec<(usize, usize)>> {
    let before = row
        .properties
        .as_ref()
        .and_then(|properties| properties.grid_before)
        .unwrap_or(0) as usize;
    let after = row
        .properties
        .as_ref()
        .and_then(|properties| properties.grid_after)
        .unwrap_or(0) as usize;
    let limit = grid_columns.checked_sub(after).ok_or_else(|| {
        Error::Other("table row grid omissions exceed the active grid".to_owned())
    })?;
    if before > limit || row.cells.is_empty() {
        return Err(Error::Other(
            "table row does not cover a valid active-grid range".to_owned(),
        ));
    }
    let mut start = before;
    let mut ranges = Vec::with_capacity(row.cells.len());
    for cell in &row.cells {
        let span = cell
            .properties
            .as_ref()
            .and_then(|properties| properties.grid_span)
            .unwrap_or(1) as usize;
        if span == 0 {
            return Err(Error::Other(
                "table cell grid span must be positive".to_owned(),
            ));
        }
        let end = start
            .checked_add(span)
            .ok_or_else(|| Error::Other("table cell grid span overflows".to_owned()))?;
        if end > limit {
            return Err(Error::Other(
                "table row cells exceed the active grid".to_owned(),
            ));
        }
        ranges.push((start, end));
        start = end;
    }
    if start != limit {
        return Err(Error::Other(
            "table row cells do not cover the active grid".to_owned(),
        ));
    }
    Ok(ranges)
}

pub(crate) fn validate_table_topology(table: &CT_Tbl) -> Result<()> {
    let grid = table
        .grid
        .as_ref()
        .filter(|grid| !grid.columns.is_empty())
        .ok_or_else(|| Error::Other("table has no active grid".to_owned()))?;
    if grid.columns.iter().any(|column| column.width.0 <= 0) {
        return Err(Error::Other(
            "table grid columns must have positive widths".to_owned(),
        ));
    }
    let grid_columns = grid.columns.len();
    let mut previous_vertical_ranges = std::collections::BTreeSet::new();
    for row in &table.rows {
        let ranges = row_cell_ranges(row, grid_columns)?;
        let mut current_vertical_ranges = std::collections::BTreeSet::new();
        for (cell, range) in row.cells.iter().zip(ranges) {
            match cell
                .properties
                .as_ref()
                .and_then(|properties| properties.v_merge.as_ref())
            {
                Some(VMerge::Restart) => {
                    current_vertical_ranges.insert(range);
                }
                Some(VMerge::Continue) => {
                    if !previous_vertical_ranges.contains(&range) {
                        return Err(Error::Other(
                            "vertical merge continuation has no matching cell above".to_owned(),
                        ));
                    }
                    current_vertical_ranges.insert(range);
                }
                None => {}
            }
        }
        previous_vertical_ranges = current_vertical_ranges;
    }
    Ok(())
}

// This is the completed merge content rule. The comparator never edits source.
fn lone_merge_paragraph_is_empty(paragraph: &CT_P) -> bool {
    let mut payload = paragraph.clone();
    payload.properties = None;
    payload
        .extra_xml
        .retain(|(position, raw)| !CT_P::raw_is_root_attributes(*position, raw));
    payload == CT_P::new()
}

// Only direct, source-free ordinary property values can be discarded by span
// growth. Exhaustive patterns force classification when these models grow.
fn ordinary_grid_shading(value: &CT_Shd) -> Option<CT_Shd> {
    let CT_Shd {
        val,
        color,
        fill,
        theme_color,
        theme_tint,
        theme_shade,
        theme_fill,
        theme_fill_tint,
        theme_fill_shade,
        extra_attributes: _,
    } = value;
    let ordinary = CT_Shd {
        val: val.clone(),
        color: color.clone(),
        fill: fill.clone(),
        theme_color: theme_color.clone(),
        theme_tint: *theme_tint,
        theme_shade: *theme_shade,
        theme_fill: theme_fill.clone(),
        theme_fill_tint: *theme_fill_tint,
        theme_fill_shade: *theme_fill_shade,
        extra_attributes: Vec::new(),
    };
    (value == &ordinary).then_some(ordinary)
}

fn ordinary_grid_border(value: &CT_BorderEdge) -> Option<CT_BorderEdge> {
    let CT_BorderEdge {
        val,
        sz,
        space,
        color,
        extra_attributes: _,
        source_xml: _,
    } = value;
    let ordinary = CT_BorderEdge {
        val: *val,
        sz: *sz,
        space: *space,
        color: color.clone(),
        extra_attributes: Vec::new(),
        source_xml: None,
    };
    (value == &ordinary).then_some(ordinary)
}

fn ordinary_grid_paragraph_borders(value: &CT_PBdr) -> Option<CT_PBdr> {
    let CT_PBdr {
        top,
        bottom,
        left,
        right,
        between,
        bar,
    } = value;
    let ordinary = CT_PBdr {
        top: top.as_ref().and_then(ordinary_grid_border),
        bottom: bottom.as_ref().and_then(ordinary_grid_border),
        left: left.as_ref().and_then(ordinary_grid_border),
        right: right.as_ref().and_then(ordinary_grid_border),
        between: between.as_ref().and_then(ordinary_grid_border),
        bar: bar.as_ref().and_then(ordinary_grid_border),
    };
    (value == &ordinary).then_some(ordinary)
}

fn ordinary_grid_tabs(value: &CT_Tabs) -> Option<CT_Tabs> {
    let CT_Tabs { tabs } = value;
    let mut ordinary = Vec::with_capacity(tabs.len());
    for stop in tabs {
        let CT_TabStop {
            val,
            pos,
            leader,
            source_occurrence,
        } = stop;
        // CT_TabStop equality deliberately ignores this physical source token.
        if source_occurrence.is_some() {
            return None;
        }
        ordinary.push(CT_TabStop {
            val: *val,
            pos: *pos,
            leader: *leader,
            source_occurrence: None,
        });
    }
    Some(CT_Tabs { tabs: ordinary })
}

fn ordinary_grid_mark_properties(value: &CT_RPr) -> Option<CT_RPr> {
    let CT_RPr {
        style_id: _,
        font_ascii,
        font_hansi,
        font_east_asia,
        font_cs,
        font_ascii_theme,
        font_hansi_theme,
        font_east_asia_theme,
        font_cs_theme,
        font_hint,
        font_extra_attributes: _,
        bold,
        bold_cs,
        italic,
        italic_cs,
        underline,
        strike,
        dstrike,
        sz,
        sz_cs,
        color,
        color_theme,
        color_theme_tint,
        color_theme_shade,
        color_extra_attributes: _,
        highlight,
        caps,
        small_caps,
        vert_align,
        spacing,
        width_scale,
        position,
        shading,
        vanish,
        outline,
        shadow,
        emboss,
        imprint,
        no_proof,
        snap_to_grid,
        web_hidden,
        kern,
        effect,
        border,
        fit_text: _,
        complex_script,
        emphasis_mark,
        east_asian_layout: _,
        spec_vanish: _,
        office_math: _,
        rtl,
        language,
        language_east_asia,
        language_bidi,
        language_extra_attributes: _,
        revision_markers: _,
        change: _,
        revision_xml: _,
        revision_xml_positions: _,
    } = value;
    let ordinary = CT_RPr {
        font_ascii: font_ascii.clone(),
        font_hansi: font_hansi.clone(),
        font_east_asia: font_east_asia.clone(),
        font_cs: font_cs.clone(),
        font_ascii_theme: font_ascii_theme.clone(),
        font_hansi_theme: font_hansi_theme.clone(),
        font_east_asia_theme: font_east_asia_theme.clone(),
        font_cs_theme: font_cs_theme.clone(),
        font_hint: font_hint.clone(),
        bold: *bold,
        bold_cs: *bold_cs,
        italic: *italic,
        italic_cs: *italic_cs,
        underline: *underline,
        strike: *strike,
        dstrike: *dstrike,
        sz: *sz,
        sz_cs: *sz_cs,
        color: color.clone(),
        color_theme: color_theme.clone(),
        color_theme_tint: *color_theme_tint,
        color_theme_shade: *color_theme_shade,
        highlight: *highlight,
        caps: *caps,
        small_caps: *small_caps,
        vert_align: vert_align.clone(),
        spacing: *spacing,
        width_scale: *width_scale,
        position: *position,
        shading: shading
            .as_deref()
            .and_then(ordinary_grid_shading)
            .map(Box::new),
        vanish: *vanish,
        outline: *outline,
        shadow: *shadow,
        emboss: *emboss,
        imprint: *imprint,
        no_proof: *no_proof,
        snap_to_grid: *snap_to_grid,
        web_hidden: *web_hidden,
        kern: *kern,
        effect: effect.clone(),
        border: border
            .as_deref()
            .and_then(ordinary_grid_border)
            .map(Box::new),
        complex_script: *complex_script,
        emphasis_mark: emphasis_mark.clone(),
        rtl: *rtl,
        language: language.clone(),
        language_east_asia: language_east_asia.clone(),
        language_bidi: language_bidi.clone(),
        ..Default::default()
    };
    (value == &ordinary).then_some(ordinary)
}

fn ordinary_grid_paragraph_properties(value: &CT_PPr) -> bool {
    let CT_PPr {
        style_id: _,
        jc,
        space_before,
        space_after,
        line_spacing,
        line_rule,
        before_autospacing,
        after_autospacing,
        ind_left,
        ind_right,
        ind_start,
        ind_end,
        ind_first_line,
        ind_hanging,
        grid_units,
        keep_next,
        keep_lines,
        page_break_before,
        widow_control,
        suppress_auto_hyphens,
        kinsoku,
        word_wrap,
        overflow_punct,
        top_line_punct,
        auto_space_de,
        auto_space_dn,
        snap_to_grid,
        bidi,
        frame: _,
        suppress_line_numbers,
        adjust_right_ind,
        contextual_spacing,
        mirror_indents,
        suppress_overlap,
        text_direction,
        text_alignment,
        textbox_tight_wrap,
        div_id: _,
        cnf_style: _,
        outline_lvl: _,
        borders,
        tabs,
        shading,
        rpr,
        num_ilvl: _,
        num_ilvl_raw: _,
        num_id: _,
        num_id_raw: _,
        num_pr_extra_attributes: _,
        num_pr_extra_xml: _,
        sect_pr: _,
        numbering_revision: _,
        numbering_revision_xml: _,
        numbering_revision_xml_positions: _,
        numbering_revision_position: _,
        change: _,
        revision_xml: _,
        revision_xml_positions: _,
    } = value;
    let ordinary = CT_PPr {
        jc: *jc,
        space_before: *space_before,
        space_after: *space_after,
        line_spacing: *line_spacing,
        line_rule: line_rule.clone(),
        before_autospacing: *before_autospacing,
        after_autospacing: *after_autospacing,
        ind_left: *ind_left,
        ind_right: *ind_right,
        ind_start: *ind_start,
        ind_end: *ind_end,
        ind_first_line: *ind_first_line,
        ind_hanging: *ind_hanging,
        grid_units: grid_units.clone(),
        keep_next: *keep_next,
        keep_lines: *keep_lines,
        page_break_before: *page_break_before,
        widow_control: *widow_control,
        suppress_auto_hyphens: *suppress_auto_hyphens,
        kinsoku: *kinsoku,
        word_wrap: *word_wrap,
        overflow_punct: *overflow_punct,
        top_line_punct: *top_line_punct,
        auto_space_de: *auto_space_de,
        auto_space_dn: *auto_space_dn,
        snap_to_grid: *snap_to_grid,
        bidi: *bidi,
        suppress_line_numbers: *suppress_line_numbers,
        adjust_right_ind: *adjust_right_ind,
        contextual_spacing: *contextual_spacing,
        mirror_indents: *mirror_indents,
        suppress_overlap: *suppress_overlap,
        text_direction: text_direction.clone(),
        text_alignment: text_alignment.clone(),
        textbox_tight_wrap: textbox_tight_wrap.clone(),
        borders: borders
            .as_deref()
            .and_then(ordinary_grid_paragraph_borders)
            .map(Box::new),
        tabs: tabs.as_ref().and_then(ordinary_grid_tabs),
        shading: shading
            .as_deref()
            .and_then(ordinary_grid_shading)
            .map(Box::new),
        rpr: rpr.as_ref().and_then(ordinary_grid_mark_properties),
        ..Default::default()
    };
    value == &ordinary
}

// The closed source proof is deliberately narrower than the typed F293 guard.
// These are actual source-owner states, not a second paragraph model.
#[derive(Clone, Copy, PartialEq, Eq)]
enum MergePprNode {
    Defaults,
    ParagraphDefault,
    Conditional,
    Paragraph,
    Mark,
    Toggle,
    Justification,
    Spacing,
    Indentation,
    Ignored,
}

fn merge_ppr_child(parent: MergePprNode, local: &[u8]) -> Option<(u8, MergePprNode)> {
    use MergePprNode::*;
    let order: &[&[u8]] = match parent {
        Defaults => &[b"rPrDefault", b"pPrDefault"],
        ParagraphDefault => &[b"pPr"],
        Conditional => &[b"pPr", b"rPr", b"tblPr", b"trPr", b"tcPr"],
        Paragraph => &[
            b"keepNext",
            b"keepLines",
            b"pageBreakBefore",
            b"widowControl",
            b"suppressLineNumbers",
            b"suppressAutoHyphens",
            b"kinsoku",
            b"wordWrap",
            b"overflowPunct",
            b"topLinePunct",
            b"autoSpaceDE",
            b"autoSpaceDN",
            b"bidi",
            b"adjustRightInd",
            b"snapToGrid",
            b"spacing",
            b"ind",
            b"contextualSpacing",
            b"mirrorIndents",
            b"suppressOverlap",
            b"jc",
            b"rPr",
        ],
        Mark => &[
            b"b",
            b"bCs",
            b"i",
            b"iCs",
            b"caps",
            b"smallCaps",
            b"strike",
            b"dstrike",
            b"outline",
            b"shadow",
            b"emboss",
            b"imprint",
            b"noProof",
            b"snapToGrid",
            b"vanish",
            b"webHidden",
            b"rtl",
            b"cs",
        ],
        _ => return None,
    };
    let rank = u8::try_from(order.iter().position(|name| *name == local)?).ok()?;
    let child = match parent {
        Defaults if local == b"pPrDefault" => ParagraphDefault,
        Defaults => Ignored,
        ParagraphDefault => Paragraph,
        Conditional if local == b"pPr" => Paragraph,
        Conditional => Ignored,
        Paragraph if local == b"rPr" => Mark,
        Paragraph if local == b"jc" => Justification,
        Paragraph if local == b"spacing" => Spacing,
        Paragraph if local == b"ind" => Indentation,
        Paragraph | Mark => Toggle,
        _ => return None,
    };
    Some((rank, child))
}

fn merge_ppr_source_attributes(
    element: &quick_xml::events::BytesStart<'_>,
    reader: &quick_xml::NsReader<&[u8]>,
    node: MergePprNode,
) -> bool {
    use MergePprNode::*;
    if node == Ignored {
        return true;
    }
    let on_off = |value: &str| matches!(value, "" | "true" | "false" | "1" | "0" | "on" | "off");
    let mut names = Vec::<Vec<u8>>::new();
    for attribute in element.attributes() {
        let Ok(attribute) = attribute else {
            return false;
        };
        let Ok(value) = attribute
            .decoded_and_normalized_value(quick_xml::XmlVersion::Implicit1_0, element.decoder())
        else {
            return false;
        };
        if attribute.key.as_ref() == b"xmlns" || attribute.key.as_ref().starts_with(b"xmlns:") {
            continue;
        }
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        if !matches!(namespace, quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(uri)) if uri == rdocx_oxml::namespace::W_NS.as_bytes())
            || names.iter().any(|name| name.as_slice() == local.as_ref())
        {
            return false;
        }
        names.push(local.as_ref().to_vec());
        let ordinary = match node {
            Toggle => local.as_ref() == b"val" && on_off(&value),
            Justification => local.as_ref() == b"val" && ST_Jc::from_str(&value).is_ok(),
            Conditional => {
                local.as_ref() == b"type" && TableStyleRegion::from_str(&value).is_some()
            }
            Spacing => match local.as_ref() {
                b"before" | b"after" | b"line" => value.parse::<i32>().is_ok(),
                b"lineRule" => matches!(value.as_ref(), "auto" | "exact" | "atLeast"),
                b"beforeAutospacing" | b"afterAutospacing" => on_off(&value),
                _ => false,
            },
            Indentation => {
                matches!(
                    local.as_ref(),
                    b"left" | b"right" | b"start" | b"end" | b"firstLine" | b"hanging"
                ) && value.parse::<i32>().is_ok()
            }
            _ => false,
        };
        if !ordinary {
            return false;
        }
    }
    !matches!(node, Justification | Conditional) || names.len() == 1
}

fn merge_context_ppr_source_is_ordinary(raw: &[u8], root: MergePprNode) -> bool {
    use MergePprNode::*;
    use quick_xml::events::Event;
    // Reuse the existing lexical checks. They grant no property semantics.
    if oxml_core::xml::validate_strict_xml_1_0(raw).is_err() {
        return false;
    }
    let root_name: &[u8] = match root {
        Paragraph => b"pPr",
        Defaults => b"docDefaults",
        Conditional => b"tblStylePr",
        _ => return false,
    };
    let mut reader = quick_xml::NsReader::from_reader(raw);
    let mut buffer = Vec::new();
    let mut stack = Vec::<(MergePprNode, Option<u8>)>::new();
    let mut seen_root = false;
    loop {
        let Ok(event) = reader.read_event_into(&mut buffer) else {
            return false;
        };
        let opens = matches!(&event, Event::Start(_));
        match event {
            Event::Start(element) | Event::Empty(element) => {
                let node = if let Some((parent, previous)) = stack.last_mut() {
                    if *parent == Ignored {
                        Ignored
                    } else {
                        let (namespace, local) = reader.resolver().resolve_element(element.name());
                        if !matches!(namespace, quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(uri)) if uri == rdocx_oxml::namespace::W_NS.as_bytes())
                        {
                            return false;
                        }
                        let Some((rank, child)) = merge_ppr_child(*parent, local.as_ref()) else {
                            return false;
                        };
                        if previous.is_some_and(|before| rank <= before) {
                            return false;
                        }
                        *previous = Some(rank);
                        child
                    }
                } else {
                    let (namespace, local) = reader.resolver().resolve_element(element.name());
                    if seen_root
                        || local.as_ref() != root_name
                        || !matches!(namespace, quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(uri)) if uri == rdocx_oxml::namespace::W_NS.as_bytes())
                    {
                        return false;
                    }
                    seen_root = true;
                    root
                };
                if !merge_ppr_source_attributes(&element, &reader, node) {
                    return false;
                }
                if opens {
                    stack.push((node, None));
                }
            }
            Event::End(_) => {
                if stack.pop().is_none() {
                    return false;
                }
            }
            Event::Text(text) => match stack.last().map(|(node, _)| *node) {
                Some(Ignored) => {}
                Some(Toggle | Justification | Spacing | Indentation) if !text.is_empty() => {
                    return false;
                }
                _ if !text
                    .iter()
                    .all(|byte| matches!(byte, b' ' | b'\t' | b'\n' | b'\r')) =>
                {
                    return false;
                }
                _ => {}
            },
            Event::Decl(_) if !seen_root => {}
            Event::Eof => return seen_root && stack.is_empty(),
            _ => return false,
        }
        buffer.clear();
    }
}

// A local-name lookalike only REFUSES permission. It never grants authority.
fn merge_extra_source_may_own_ppr(raw: &[u8]) -> bool {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_reader(raw);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(element)) => {
                if depth == 0 && element.local_name().as_ref() == b"pPr" {
                    return true;
                }
                depth += 1;
            }
            Ok(Event::Empty(element)) if depth == 0 && element.local_name().as_ref() == b"pPr" => {
                return true;
            }
            Ok(Event::End(_)) => {
                let Some(parent) = depth.checked_sub(1) else {
                    return true;
                };
                depth = parent;
            }
            Ok(Event::Text(text))
                if depth == 0
                    && !text
                        .iter()
                        .all(|byte| matches!(byte, b' ' | b'\t' | b'\n' | b'\r')) =>
            {
                return true;
            }
            Ok(Event::Eof) => return depth != 0,
            Err(_) => return true,
            _ => {}
        }
        buffer.clear();
    }
}

fn merge_style_ppr_source_is_ordinary(style: &CT_Style) -> bool {
    if style
        .extra_xml
        .iter()
        .any(|(rank, raw)| *rank == 20 || merge_extra_source_may_own_ppr(raw))
        || style
            .modeled_xml
            .iter()
            .any(|(rank, raw)| *rank != 20 && merge_extra_source_may_own_ppr(raw))
    {
        return false;
    }
    let mut owners = style.modeled_xml.iter().filter(|(rank, _)| *rank == 20);
    let first = owners.next();
    if owners.next().is_some() {
        return false;
    }
    first.is_none_or(|(_, raw)| merge_context_ppr_source_is_ordinary(raw, MergePprNode::Paragraph))
}

fn merge_style_chain_is_ordinary(id: &str, kind: StyleType, styles: &CT_Styles) -> bool {
    if id.is_empty() {
        return false;
    }
    let chain = crate::style::collect_style_chain(id, styles);
    if chain.is_empty() {
        return false;
    }
    let mut expected = Some(id);
    for style in chain {
        if expected != Some(style.style_id.as_str())
            || style.style_type != kind
            || styles
                .styles
                .iter()
                .filter(|candidate| candidate.style_id == style.style_id)
                .count()
                != 1
            || !style
                .ppr
                .as_ref()
                .is_none_or(ordinary_grid_paragraph_properties)
            || !merge_style_ppr_source_is_ordinary(style)
        {
            return false;
        }
        if kind == StyleType::Table {
            for layer in &style.conditional_table_styles {
                if layer.region.is_none()
                    || !layer
                        .paragraph_properties
                        .as_ref()
                        .is_none_or(ordinary_grid_paragraph_properties)
                    || layer
                        .extra_attributes
                        .iter()
                        .any(|(name, _)| name != "xmlns" && !name.starts_with("xmlns:"))
                    || (!layer.raw_xml.is_empty()
                        && !merge_context_ppr_source_is_ordinary(
                            &layer.raw_xml,
                            MergePprNode::Conditional,
                        ))
                {
                    return false;
                }
            }
        }
        expected = style.based_on.as_deref();
    }
    expected.is_none()
}

fn merge_default_style_is_ordinary(styles: &CT_Styles, kind: StyleType) -> bool {
    let mut defaults = styles
        .styles
        .iter()
        .filter(|style| style.style_type == kind && style.is_default);
    let first = defaults.next();
    if defaults.next().is_some() {
        return false;
    }
    first.is_none_or(|style| merge_style_chain_is_ordinary(&style.style_id, kind, styles))
}

fn ordinary_table_paragraph_context(
    properties: Option<&CT_TblPr>,
    styles: &CT_Styles,
    default_table_style: Option<&str>,
) -> bool {
    if !merge_default_style_is_ordinary(styles, StyleType::Paragraph) {
        return false;
    }
    if let Some(defaults) = &styles.doc_defaults
        && (!defaults
            .ppr
            .as_ref()
            .is_none_or(ordinary_grid_paragraph_properties)
            || defaults.source_xml.as_ref().is_some_and(|raw| {
                !merge_context_ppr_source_is_ordinary(raw, MergePprNode::Defaults)
            }))
    {
        return false;
    }
    if let Some(id) = properties.and_then(|properties| properties.style_id.as_deref()) {
        return merge_style_chain_is_ordinary(id, StyleType::Table, styles);
    }
    merge_default_style_is_ordinary(styles, StyleType::Table)
        && default_table_style
            .is_none_or(|id| merge_style_chain_is_ordinary(id, StyleType::Table, styles))
}

fn merge_paragraph_is_discardable(
    paragraph: &CT_P,
    table: &CT_Tbl,
    styles: &CT_Styles,
    default_table_style: Option<&str>,
) -> bool {
    lone_merge_paragraph_is_empty(paragraph)
        && paragraph
            .properties
            .as_ref()
            .is_none_or(ordinary_grid_paragraph_properties)
        && ordinary_table_paragraph_context(table.properties.as_ref(), styles, default_table_style)
}

fn cell_is_discardable_for_grid_edit(cell: &CT_Tc, allow_paragraph_properties: bool) -> bool {
    let empty_content = matches!(
        cell.content.as_slice(),
        [CellContent::Paragraph(paragraph)] if if allow_paragraph_properties {
            paragraph.properties.as_ref().is_none_or(ordinary_grid_paragraph_properties)
                && lone_merge_paragraph_is_empty(paragraph)
        } else {
            paragraph == &CT_P::new()
        }
    );
    let width_only = cell.properties.as_ref().is_none_or(|properties| {
        properties.grid_span.is_none()
            && properties.h_merge.is_none()
            && properties.v_merge.is_none()
            && properties.borders.is_none()
            && properties.shading.is_none()
            && properties.v_align.is_none()
            && properties.no_wrap.is_none()
            && properties.cell_margin.is_none()
            && properties.text_direction.is_none()
            && properties.cnf_style.is_none()
            && properties.extra_xml.is_empty()
    });
    empty_content && cell.extra_xml.is_empty() && width_only
}

fn empty_grid_cell(width: i32) -> CT_Tc {
    let mut cell = CT_Tc::new();
    cell.properties = Some(CT_TcPr {
        width: Some(CT_TblWidth::dxa(width)),
        ..Default::default()
    });
    cell
}

/// An empty cell with `source`'s cell formatting, for a cell that a
/// structural edit adds beside or below it.
///
/// Shading, borders, alignment, margins, wrapping, text direction and the
/// conditional-format cache are copied. Merge state is not copied. Unmodelled formatting refuses before a new
/// owner can be created, and the cell holds one empty paragraph.
fn formatted_empty_cell(source: &CT_Tc, width: Option<CT_TblWidth>) -> Result<CT_Tc> {
    if source
        .properties
        .as_ref()
        .is_some_and(|p| !p.extra_xml.is_empty())
    {
        return Err(Error::Other(
            "opaque cell formatting cannot be cloned into a new owner".into(),
        ));
    }
    let mut cell = CT_Tc::new();
    let mut properties = source.properties.clone().unwrap_or_default();
    properties.grid_span = None;
    properties.h_merge = None;
    properties.v_merge = None;
    properties.width = width;
    if properties != CT_TcPr::default() {
        cell.properties = Some(properties);
    }
    Ok(cell)
}

/// Continue the last paragraph's formatting in a newly added row or column.
/// New owners never inherit list, section or paragraph revision ownership.
fn inherited_empty_paragraph(source: &CT_Tc) -> CT_P {
    let mut paragraph = CT_P::new();
    let Some(source) = source
        .content
        .iter()
        .rev()
        .find_map(|content| match content {
            CellContent::Paragraph(paragraph) => Some(paragraph),
            _ => None,
        })
    else {
        return paragraph;
    };
    let fallback = source.runs.last().and_then(|run| run.properties.as_ref());
    let Some(mut properties) = source
        .properties
        .clone()
        .or_else(|| fallback.map(|_| rdocx_oxml::properties::CT_PPr::default()))
    else {
        return paragraph;
    };
    if properties.rpr.is_none() {
        properties.rpr = fallback.cloned();
    }
    properties.sect_pr = None;
    properties.num_ilvl = None;
    properties.num_ilvl_raw = None;
    properties.num_id = None;
    properties.num_id_raw = None;
    properties.num_pr_extra_attributes.clear();
    properties.num_pr_extra_xml.clear();
    properties.numbering_revision = None;
    properties.numbering_revision_xml.clear();
    properties.numbering_revision_xml_positions.clear();
    properties.numbering_revision_position = None;
    properties.change = None;
    // Duplicate or malformed Word properties may be preserved as raw children.
    // Qualified identity keeps foreign lookalikes and other opaque children.
    let retained = properties
        .revision_xml
        .iter()
        .enumerate()
        .filter_map(|(index, raw)| {
            let mut reader = quick_xml::NsReader::from_reader(raw.as_slice());
            let removed = loop {
                match reader.read_resolved_event() {
                    Ok((
                        namespace,
                        quick_xml::events::Event::Start(root)
                        | quick_xml::events::Event::Empty(root),
                    )) => {
                        let word = match namespace {
                            quick_xml::name::ResolveResult::Bound(uri) => uri.as_ref()
                                == b"http://schemas.openxmlformats.org/wordprocessingml/2006/main",
                            // The existing model also retains canonical w: fragments
                            // without repeating its implicit Word namespace.
                            quick_xml::name::ResolveResult::Unknown(prefix) => {
                                prefix.as_slice() == b"w"
                            }
                            _ => false,
                        };
                        break word
                            && matches!(
                                root.local_name().as_ref(),
                                b"numPr" | b"sectPr" | b"pPrChange"
                            );
                    }
                    Ok((_, quick_xml::events::Event::Eof)) | Err(_) => break false,
                    _ => {}
                }
            };
            (!removed).then_some(index)
        })
        .collect::<Vec<_>>();
    properties.revision_xml = retained
        .iter()
        .map(|index| properties.revision_xml[*index].clone())
        .collect();
    properties.revision_xml_positions = retained
        .iter()
        .filter_map(|index| properties.revision_xml_positions.get(*index).copied())
        .collect();
    paragraph.properties = Some(properties);
    paragraph
}

/// Add `amount` twips to a fixed width, never below zero, leaving `auto` and
/// percentages alone.
fn widen_fixed(width: &mut Option<CT_TblWidth>, amount: i32) -> Result<()> {
    if let Some(width) = width.as_mut().filter(|width| width.width_type == "dxa") {
        width.w = width
            .w
            .checked_add(amount)
            .ok_or_else(|| Error::Other("table width leaves the twip range".to_owned()))?;
        if width.w < 0 {
            return Err(Error::Other(
                "fixed table width cannot become negative".to_owned(),
            ));
        }
    }
    Ok(())
}

/// Grid-column edits address direct rows and direct cells only, so a row or
/// cell wrapped in a content control is refused before anything changes.
fn check_column_edit_topology(table: &CT_Tbl) -> Result<usize> {
    if !table.content_controls.is_empty()
        || table
            .rows
            .iter()
            .any(|row| !row.content_controls.is_empty())
    {
        return Err(Error::Other(
            "a table column cannot be edited while rows or cells sit in content controls"
                .to_owned(),
        ));
    }
    if table.rows.iter().flat_map(|row| &row.cells).any(|cell| {
        cell.properties
            .as_ref()
            .is_some_and(|p| p.h_merge.is_some())
    }) {
        return Err(Error::Other(
            "legacy horizontal merge topology cannot be edited".to_owned(),
        ));
    }
    validate_table_topology(table)?;
    Ok(table.grid.as_ref().map_or(0, |grid| grid.columns.len()))
}

/// Insert `cell` before direct cell `index`, choosing which side of the
/// existing boundary children owns the inserted cell.
fn insert_row_cell(row: &mut CT_Row, index: usize, cell: CT_Tc, before_boundary_children: bool) {
    for (position, _) in &mut row.extra_xml {
        if *position != usize::MAX
            && (*position > index || (before_boundary_children && *position == index))
        {
            *position += 1;
        }
    }
    for (position, _, _) in &mut row.content_controls {
        if *position != usize::MAX
            && (*position > index || (before_boundary_children && *position == index))
        {
            *position += 1;
        }
    }
    row.cells.insert(index, cell);
}

/// Remove direct cell `index`, concatenating its preceding boundary with the
/// following boundary in their serialized order.
fn remove_row_cell(row: &mut CT_Row, index: usize) {
    let left_raw_count = row
        .extra_xml
        .iter()
        .filter(|(position, _)| *position == index)
        .count();
    // Stable grouping preserves each boundary's order and puts the left group
    // before the right group even when their storage entries were interleaved.
    row.extra_xml.sort_by_key(|(position, _)| *position);
    row.content_controls
        .sort_by_key(|(position, _, _)| *position);
    for (position, _) in &mut row.extra_xml {
        if *position != usize::MAX && *position > index {
            *position -= 1;
        }
    }
    for (position, raw_before, _) in &mut row.content_controls {
        if *position == index + 1 {
            *raw_before += left_raw_count;
        }
        if *position != usize::MAX && *position > index {
            *position -= 1;
        }
    }
    row.cells.remove(index);
}

/// Remove grid column `column` from a table, keeping the grid, spans, row
/// omissions, vertical merges and fixed widths consistent.
///
/// A cell spanning the column narrows by one grid column. A cell covering
/// only that column is removed with its content. A row whose only cell would
/// disappear is refused, as is the last grid column. The table is unchanged
/// on error.
pub(crate) fn remove_grid_column(table: &mut CT_Tbl, column: usize) -> Result<()> {
    let columns = check_column_edit_topology(table)?;
    if column >= columns {
        return Err(Error::Other(format!(
            "column index {column} is out of range for a table with {columns} grid columns"
        )));
    }
    if columns == 1 {
        return Err(Error::Other(
            "a table keeps at least one column, so its only column cannot be removed".to_owned(),
        ));
    }
    let mut candidate = table.clone();
    let grid = candidate
        .grid
        .as_mut()
        .expect("the topology check found a grid");
    let width = grid.columns.remove(column).width.0;
    for row in &mut candidate.rows {
        let ranges = row_cell_ranges(row, columns)?;
        let Some(index) = ranges
            .iter()
            .position(|(start, end)| (*start..*end).contains(&column))
        else {
            // The column lies in this row's leading or trailing omission.
            let properties = row
                .properties
                .as_mut()
                .expect("a row with grid omissions has row properties");
            if column < ranges[0].0 {
                properties.grid_before = properties
                    .grid_before
                    .map(|value| value - 1)
                    .filter(|value| *value > 0);
                widen_fixed(&mut properties.width_before, -width)?;
            } else {
                properties.grid_after = properties
                    .grid_after
                    .map(|value| value - 1)
                    .filter(|value| *value > 0);
                widen_fixed(&mut properties.width_after, -width)?;
            }
            continue;
        };
        let (start, end) = ranges[index];
        if end - start > 1 {
            let cell = row.cells[index]
                .properties
                .get_or_insert_with(CT_TcPr::default);
            cell.grid_span = Some((end - start - 1) as u32).filter(|span| *span > 1);
            widen_fixed(&mut cell.width, -width)?;
        } else if row.cells.len() == 1 {
            return Err(Error::Other(
                "removing the column would leave a table row without cells".to_owned(),
            ));
        } else {
            remove_row_cell(row, index);
        }
    }
    if let Some(properties) = candidate.properties.as_mut() {
        widen_fixed(&mut properties.width, -width)?;
    }
    validate_table_topology(&candidate)?;
    *table = candidate;
    Ok(())
}

/// The rows of the vertical merge that holds the cell covering grid range
/// `range` in row `row`, top to bottom, or only `row` when that cell is not
/// vertically merged.
fn vertical_merge_rows(
    table: &CT_Tbl,
    columns: usize,
    row: usize,
    range: (usize, usize),
) -> Result<std::ops::RangeInclusive<usize>> {
    let merge_at = |row: usize| -> Result<Option<VMerge>> {
        let Some(current) = table.rows.get(row) else {
            return Ok(None);
        };
        let ranges = row_cell_ranges(current, columns)?;
        Ok(ranges
            .iter()
            .position(|candidate| *candidate == range)
            .and_then(|index| current.cells[index].properties.as_ref()?.v_merge))
    };
    if merge_at(row)?.is_none() {
        return Ok(row..=row);
    }
    let mut top = row;
    while top > 0 && merge_at(top)? == Some(VMerge::Continue) && merge_at(top - 1)?.is_some() {
        top -= 1;
    }
    let mut bottom = row;
    while merge_at(bottom + 1)? == Some(VMerge::Continue) {
        bottom += 1;
    }
    Ok(top..=bottom)
}

// ---- Mutable Table ----

/// A mutable reference to a table in a document.
pub struct Table<'a> {
    pub(crate) inner: &'a mut CT_Tbl,
    pub(crate) styles: &'a CT_Styles,
    pub(crate) default_table_style: Option<&'a str>,
}

impl<'a> Table<'a> {
    /// Append an empty row with the last row's row and cell formatting, as
    /// python-docx `Table.add_row` does, and return it.
    ///
    /// Each new cell keeps the grid span, width and cell formatting of the
    /// cell above it and holds one empty paragraph. A vertical merge does not
    /// continue into the new row. Row properties are copied without tracked
    /// row changes, and the row-level table-property exception and preserved
    /// row attributes such as `w14:paraId` are not copied. A table whose rows
    /// or cells sit in content controls is refused, as the column edits are.
    pub fn add_row(&mut self) -> Result<Row<'_>> {
        let grid_columns = check_column_edit_topology(self.inner)?;
        let last =
            self.inner.rows.last().ok_or_else(|| {
                Error::Other("a table without rows has no row to copy".to_owned())
            })?;
        if last
            .properties
            .as_ref()
            .is_some_and(|p| !p.extra_xml.is_empty())
        {
            return Err(Error::Other(
                "opaque row formatting cannot be cloned into a new owner".into(),
            ));
        }
        let mut row = CT_Row::new();
        row.properties = last.properties.clone().map(|mut properties| {
            properties.revision_markers.clear();
            properties.revision_xml.clear();
            properties.revision_xml_positions.clear();
            properties.extra_xml.clear();
            properties.moved_away = false;
            properties
        });
        for cell in &last.cells {
            let source = cell.properties.as_ref();
            let mut copy = formatted_empty_cell(cell, source.and_then(|p| p.width.clone()))?;
            copy.content = vec![CellContent::Paragraph(inherited_empty_paragraph(cell))];
            if let Some(span) = source.and_then(|properties| properties.grid_span) {
                copy.properties
                    .get_or_insert_with(CT_TcPr::default)
                    .grid_span = Some(span);
            }
            row.cells.push(copy);
        }
        // The existing grid and rows were validated above. The new cells have
        // no vertical merges, so only their coverage of the grid is new.
        row_cell_ranges(&row, grid_columns)?;
        self.inner.rows.push(row);
        Ok(Row {
            inner: self.inner.rows.last_mut().expect("the row was appended"),
            styles: self.styles,
            default_table_style: self.default_table_style,
        })
    }

    /// Insert a column before or after a referenced logical grid column.
    ///
    /// The default width and new cell formatting come from that reference.
    /// A referenced omitted column extends its omission, while a boundary
    /// inside a span widens that span. The table is unchanged on error.
    pub fn insert_column(
        &mut self,
        reference: usize,
        before: bool,
        width: Option<Length>,
    ) -> Result<()> {
        let columns = check_column_edit_topology(self.inner)?;
        if reference >= columns {
            return Err(Error::Other(format!(
                "column insertion index {reference} is out of range for a table with {columns} grid columns"
            )));
        }
        let index = reference + usize::from(!before);
        let mut candidate = self.inner.clone();
        let grid = candidate
            .grid
            .as_mut()
            .expect("the topology check found a grid");
        let width = match width {
            Some(width) => {
                let twips = checked_table_twips("column width", width)?;
                if twips == 0 {
                    return Err(Error::Other(
                        "table column width must be positive".to_owned(),
                    ));
                }
                twips
            }
            None => grid.columns[reference].width.0,
        };
        grid.columns.insert(
            index,
            rdocx_oxml::table::CT_TblGridCol {
                width: rdocx_oxml::Twips(width),
            },
        );
        for row in &mut candidate.rows {
            let ranges = row_cell_ranges(row, columns)?;
            let (first, last) = (ranges[0].0, ranges[ranges.len() - 1].1);
            if reference < first || reference >= last {
                let properties = row
                    .properties
                    .as_mut()
                    .expect("a row with grid omissions has row properties");
                if reference < first {
                    properties.grid_before = properties.grid_before.map(|value| value + 1);
                    widen_fixed(&mut properties.width_before, width)?;
                } else {
                    properties.grid_after = properties.grid_after.map(|value| value + 1);
                    widen_fixed(&mut properties.width_after, width)?;
                }
                continue;
            }
            if let Some(spanning) = ranges
                .iter()
                .position(|(start, end)| *start < index && index < *end)
            {
                let (start, end) = ranges[spanning];
                let properties = row.cells[spanning]
                    .properties
                    .get_or_insert_with(CT_TcPr::default);
                properties.grid_span = Some((end - start + 1) as u32);
                widen_fixed(&mut properties.width, width)?;
                continue;
            }
            let at = ranges
                .iter()
                .position(|(start, _)| *start == index)
                .unwrap_or(row.cells.len());
            let source = ranges
                .iter()
                .position(|(start, end)| (*start..*end).contains(&reference))
                .ok_or_else(|| Error::Other("reference column has no physical cell".into()))?;
            let mut cell = formatted_empty_cell(&row.cells[source], Some(CT_TblWidth::dxa(width)))?;
            cell.content = vec![CellContent::Paragraph(inherited_empty_paragraph(
                &row.cells[source],
            ))];
            insert_row_cell(row, at, cell, false);
        }
        if let Some(properties) = candidate.properties.as_mut() {
            widen_fixed(&mut properties.width, width)?;
        }
        validate_table_topology(&candidate)?;
        *self.inner = candidate;
        Ok(())
    }

    /// Merge a checked rectangle of whole physical cells, retaining their content.
    pub fn merge_cells(
        &mut self,
        from: (usize, usize),
        to: (usize, usize),
    ) -> Result<(usize, usize)> {
        let columns = check_column_edit_topology(self.inner)?;
        let bounds = |(row, cell): (usize, usize)| -> Result<(usize, usize)> {
            row_cell_ranges(
                self.inner
                    .rows
                    .get(row)
                    .ok_or_else(|| Error::Other("merge row is absent".into()))?,
                columns,
            )?
            .get(cell)
            .copied()
            .ok_or_else(|| Error::Other("merge cell is absent".into()))
        };
        let a = bounds(from)?;
        let b = bounds(to)?;
        let top = from.0.min(to.0);
        let bottom = from.0.max(to.0);
        let left = a.0.min(b.0);
        let right = a.1.max(b.1);
        if from == to {
            return Ok(from);
        }
        let mut selected = Vec::new();
        for row in top..=bottom {
            let ranges = row_cell_ranges(&self.inner.rows[row], columns)?;
            let first = ranges
                .iter()
                .position(|range| range.0 == left)
                .ok_or_else(|| Error::Other("merge cuts an existing cell boundary".into()))?;
            let last = ranges
                .iter()
                .position(|range| range.1 == right)
                .ok_or_else(|| Error::Other("merge cuts an existing cell boundary".into()))?;
            if first > last {
                return Err(Error::Other("merge rectangle has no cells".into()));
            }
            for (offset, cell) in self.inner.rows[row].cells[first..=last].iter().enumerate() {
                if !cell.extra_xml.is_empty()
                    || (offset > 0
                        && cell.properties.as_ref().is_some_and(|p| {
                            !p.extra_xml.is_empty()
                                || p.borders.as_ref().is_some_and(|b| !b.extra_xml.is_empty())
                        }))
                    || cell
                        .properties
                        .as_ref()
                        .is_some_and(|p| p.v_merge.is_some())
                {
                    return Err(Error::Other("merge cannot discard opaque cell metadata or existing vertical merge ownership".into()));
                }
            }
            selected.push((first, last));
        }
        let mut candidate = self.inner.clone();
        let mut content = Vec::new();
        let mut all_lone_empty = true;
        for (offset, (first, last)) in selected.iter().enumerate() {
            for cell in &candidate.rows[top + offset].cells[*first..=*last] {
                let lone_empty = match cell.content.as_slice() {
                    [CellContent::Paragraph(paragraph)] => merge_paragraph_is_discardable(
                        paragraph,
                        &candidate,
                        self.styles,
                        self.default_table_style,
                    ),
                    _ => false,
                };
                if !lone_empty {
                    all_lone_empty = false;
                    content.extend(cell.content.clone());
                }
            }
        }
        if all_lone_empty {
            content = candidate.rows[top].cells[selected[0].0].content.clone();
        }
        let width = candidate
            .grid
            .as_ref()
            .ok_or_else(|| Error::Other("merge grid is absent".into()))?
            .columns[left..right]
            .iter()
            .try_fold(0_i32, |sum, col| {
                sum.checked_add(col.width.0)
                    .ok_or_else(|| Error::Other("merged cell width overflow".into()))
            })?;
        let span =
            u32::try_from(right - left).map_err(|_| Error::Other("merge span overflow".into()))?;
        for (offset, (first, last)) in selected.iter().enumerate() {
            let row = &mut candidate.rows[top + offset];
            for index in (*first + 1..=*last).rev() {
                remove_row_cell(row, index);
            }
            let cell = &mut row.cells[*first];
            let properties = cell.properties.get_or_insert_with(CT_TcPr::default);
            properties.grid_span = (span > 1).then_some(span);
            properties.width = Some(CT_TblWidth::dxa(width));
            properties.v_merge = (bottom > top).then_some(if offset == 0 {
                VMerge::Restart
            } else {
                VMerge::Continue
            });
            cell.content = if offset == 0 {
                content.clone()
            } else {
                vec![CellContent::Paragraph(CT_P::new())]
            };
        }
        validate_table_topology(&candidate)?;
        *self.inner = candidate;
        Ok((top, selected[0].0))
    }

    /// Split a merged cell into one cell per grid column and row it covers,
    /// undoing its `w:gridSpan` and `w:vMerge`.
    ///
    /// `cell` may be any cell of a vertical merge, which splits the whole
    /// merge. Each cell of the merge keeps its content and formatting. The
    /// cells added for the spanned grid columns are empty, carry the same
    /// cell formatting and take their grid column widths. Returns how many
    /// cells the merge became, one when the cell was not merged. The table is
    /// unchanged on error.
    pub fn split_cell(&mut self, row: usize, cell: usize) -> Result<usize> {
        let columns = check_column_edit_topology(self.inner)?;
        let range = *row_cell_ranges(
            self.inner
                .rows
                .get(row)
                .ok_or_else(|| Error::Other(format!("table row {row} does not exist")))?,
            columns,
        )?
        .get(cell)
        .ok_or_else(|| Error::Other(format!("table row {row} cell {cell} does not exist")))?;
        if self.inner.rows[row].cells[cell]
            .properties
            .as_ref()
            .is_some_and(|properties| properties.h_merge.is_some())
        {
            return Err(Error::Other(
                "the cell is merged with the legacy w:hMerge, which split_cell does not undo, \
                 so remove its w:hMerge marks or rebuild the merge with a grid span first"
                    .to_owned(),
            ));
        }
        let rows = vertical_merge_rows(self.inner, columns, row, range)?;
        if rows.start() == rows.end()
            && range.1 - range.0 == 1
            && self.inner.rows[row].cells[cell]
                .properties
                .as_ref()
                .is_none_or(|p| p.v_merge.is_none())
        {
            return Ok(1);
        }
        // Each original member stays at its leftmost resulting cell. Its
        // paragraph content and producer identity are retained in place, while
        // only admitted cell formatting is copied into new empty cells.
        let mut candidate = self.inner.clone();
        let grid_widths = candidate
            .grid
            .as_ref()
            .expect("the topology check found a grid")
            .columns
            .iter()
            .map(|column| column.width.0)
            .collect::<Vec<_>>();
        let (start, end) = range;
        for row_index in rows.clone() {
            let row = &mut candidate.rows[row_index];
            let index = row_cell_ranges(row, columns)?
                .iter()
                .position(|candidate| *candidate == range)
                .expect("every row of a vertical merge has a cell over its range");
            let fixed = row.cells[index]
                .properties
                .as_ref()
                .and_then(|properties| properties.width.as_ref())
                .is_none_or(|width| width.width_type == "dxa");
            if let Some(properties) = row.cells[index].properties.as_mut() {
                properties.v_merge = None;
                properties.grid_span = None;
                if fixed {
                    properties.width = Some(CT_TblWidth::dxa(grid_widths[start]));
                }
            }
            for (offset, width) in grid_widths[start + 1..end].iter().enumerate() {
                let added =
                    formatted_empty_cell(&row.cells[index], Some(CT_TblWidth::dxa(*width)))?;
                insert_row_cell(row, index + 1 + offset, added, false);
            }
        }
        validate_table_topology(&candidate)?;
        *self.inner = candidate;
        Ok(rows.count() * (end - start))
    }

    /// Set the table style by ID.
    pub fn style(mut self, style_id: &str) -> Self {
        self.set_style(style_id);
        self
    }

    /// Set the table style by ID in place.
    pub fn set_style(&mut self, style_id: &str) {
        self.ensure_tbl_pr().style_id = Some(style_id.to_string());
    }

    /// Set the table width in twips (dxa).
    pub fn width(mut self, length: Length) -> Self {
        self.set_width(length);
        self
    }

    /// Set the table width in place.
    pub fn set_width(&mut self, length: Length) {
        self.ensure_tbl_pr().width = Some(CT_TblWidth::dxa(length.as_twips().0));
    }

    /// Set a checked auto, fixed, or percentage table width.
    ///
    /// Validation finishes before the table is changed.
    pub fn set_width_mode(&mut self, width: TableWidth) -> Result<()> {
        let width = checked_table_width("width", width)?;
        self.ensure_tbl_pr().width = Some(width);
        Ok(())
    }

    /// Set or remove the floating table position written to `w:tblpPr`.
    ///
    /// The position is validated before the table is changed, so an invalid
    /// value leaves the document bytes untouched.
    pub fn set_float_position(&mut self, position: Option<TableFloatPosition>) -> Result<()> {
        let resolved = position.map(float_position_to_ct).transpose()?;
        self.ensure_tbl_pr().float_position = resolved.map(Box::new);
        Ok(())
    }

    /// Set or remove the float overlap policy written to `w:tblOverlap`.
    pub fn set_overlap(&mut self, overlap: Option<TableOverlap>) {
        self.ensure_tbl_pr().overlap = overlap.map(TableOverlap::to_st);
    }

    /// Set or remove the bidirectional visual column order.
    pub fn set_bidi_visual(&mut self, value: Option<bool>) {
        self.ensure_tbl_pr().bidi_visual = value;
    }

    /// Set or remove the gap between adjacent cell content boxes.
    pub fn set_cell_spacing(&mut self, spacing: Option<Length>) -> Result<()> {
        let resolved = spacing
            .map(|value| checked_table_twips("cell spacing", value))
            .transpose()?;
        self.ensure_tbl_pr().cell_spacing = resolved.map(CT_TblWidth::dxa);
        Ok(())
    }

    /// Set or remove the accessible table caption.
    pub fn set_caption(&mut self, caption: Option<&str>) -> Result<()> {
        let resolved = caption
            .map(|value| checked_table_text("caption", value))
            .transpose()?;
        self.ensure_tbl_pr().caption = resolved;
        Ok(())
    }

    /// Set or remove the accessible table description.
    pub fn set_description(&mut self, description: Option<&str>) -> Result<()> {
        let resolved = description
            .map(|value| checked_table_text("description", value))
            .transpose()?;
        self.ensure_tbl_pr().description = resolved;
        Ok(())
    }

    /// Set the table indentation from the left margin in place.
    pub fn set_indent(&mut self, length: Length) {
        self.ensure_tbl_pr().indent = Some(CT_TblWidth::dxa(length.as_twips().0));
    }

    /// Set a checked signed table indentation.
    pub fn set_indent_checked(&mut self, length: Length) -> Result<()> {
        self.set_indent_value(Some(length))
    }

    /// Set or clear direct indentation without creating properties on clear.
    pub fn set_indent_value(&mut self, length: Option<Length>) -> Result<()> {
        let twips = length
            .map(|length| checked_table_offset_twips("indentation", length))
            .transpose()?;
        if let Some(twips) = twips {
            self.ensure_tbl_pr().indent = Some(CT_TblWidth::dxa(twips));
        } else if let Some(properties) = self.inner.properties.as_mut() {
            properties.indent = None;
        }
        Ok(())
    }

    /// Set the table width as a percentage (0–100).
    pub fn width_pct(mut self, percent: f64) -> Self {
        self.set_width_pct(percent);
        self
    }

    /// Set the table width as a percentage in place.
    pub fn set_width_pct(&mut self, percent: f64) {
        // OOXML uses 50ths of a percent
        self.ensure_tbl_pr().width = Some(CT_TblWidth::pct((percent * 50.0) as i32));
    }

    /// Set table alignment.
    pub fn alignment(mut self, jc: crate::paragraph::Alignment) -> Self {
        self.set_alignment(jc);
        self
    }

    /// Set table alignment in place.
    pub fn set_alignment(&mut self, jc: crate::paragraph::Alignment) {
        use crate::paragraph::Alignment;
        let st_jc = match jc {
            Alignment::Left => ST_Jc::Left,
            Alignment::Center => ST_Jc::Center,
            Alignment::Right => ST_Jc::Right,
            Alignment::Justify => ST_Jc::Both,
        };
        self.ensure_tbl_pr().jc = Some(st_jc);
    }

    /// Set borders on all edges and internal gridlines.
    pub fn borders(mut self, style: crate::BorderStyle, size_eighths_pt: u32, color: &str) -> Self {
        self.set_borders(style, size_eighths_pt, color);
        self
    }

    /// Set borders on all edges and internal gridlines in place.
    pub fn set_borders(&mut self, style: crate::BorderStyle, size_eighths_pt: u32, color: &str) {
        let edge = CT_BorderEdge {
            val: style.to_st(),
            sz: Some(size_eighths_pt),
            space: Some(0),
            color: Some(color.to_string()),
            extra_attributes: Vec::new(),
            source_xml: None,
        };
        let borders = self
            .ensure_tbl_pr()
            .borders
            .get_or_insert_with(CT_TblBorders::default);
        borders.top = Some(edge.clone());
        borders.bottom = Some(edge.clone());
        borders.left = Some(edge.clone());
        borders.right = Some(edge.clone());
        borders.inside_h = Some(edge.clone());
        borders.inside_v = Some(edge);
    }

    /// Set every table edge after validating its width and color.
    pub fn set_all_borders_checked(
        &mut self,
        style: crate::BorderStyle,
        size_eighths_pt: u32,
        color: &str,
    ) -> Result<()> {
        let edge = checked_table_border(style, size_eighths_pt, color)?;
        let borders = self
            .ensure_tbl_pr()
            .borders
            .get_or_insert_with(CT_TblBorders::default);
        borders.top = Some(edge.clone());
        borders.bottom = Some(edge.clone());
        borders.left = Some(edge.clone());
        borders.right = Some(edge.clone());
        borders.inside_h = Some(edge.clone());
        borders.inside_v = Some(edge);
        Ok(())
    }

    /// Set one explicit table edge without replacing the other edges or raw
    /// producer extensions.
    pub fn set_border_checked(
        &mut self,
        position: TableBorderEdge,
        style: crate::BorderStyle,
        size_eighths_pt: u32,
        color: &str,
    ) -> Result<()> {
        let edge = checked_table_border(style, size_eighths_pt, color)?;
        let borders = self
            .ensure_tbl_pr()
            .borders
            .get_or_insert_with(CT_TblBorders::default);
        match position {
            TableBorderEdge::Top => borders.top = Some(edge),
            TableBorderEdge::Bottom => borders.bottom = Some(edge),
            TableBorderEdge::Left => borders.left = Some(edge),
            TableBorderEdge::Right => borders.right = Some(edge),
            TableBorderEdge::InsideHorizontal => borders.inside_h = Some(edge),
            TableBorderEdge::InsideVertical => borders.inside_v = Some(edge),
        }
        Ok(())
    }

    /// Set default cell margins.
    pub fn cell_margins(
        mut self,
        top: Length,
        right: Length,
        bottom: Length,
        left: Length,
    ) -> Self {
        self.set_cell_margins(top, right, bottom, left);
        self
    }

    /// Set default cell margins in place.
    pub fn set_cell_margins(&mut self, top: Length, right: Length, bottom: Length, left: Length) {
        self.ensure_tbl_pr().cell_margin = Some(CT_TblCellMar {
            top: Some(top.as_twips()),
            right: Some(right.as_twips()),
            bottom: Some(bottom.as_twips()),
            left: Some(left.as_twips()),
        });
    }

    /// Set checked nonnegative default cell margins.
    pub fn set_cell_margins_checked(
        &mut self,
        top: Length,
        right: Length,
        bottom: Length,
        left: Length,
    ) -> Result<()> {
        let margins = CT_TblCellMar {
            top: Some(rdocx_oxml::Twips(checked_table_twips(
                "top cell margin",
                top,
            )?)),
            right: Some(rdocx_oxml::Twips(checked_table_twips(
                "right cell margin",
                right,
            )?)),
            bottom: Some(rdocx_oxml::Twips(checked_table_twips(
                "bottom cell margin",
                bottom,
            )?)),
            left: Some(rdocx_oxml::Twips(checked_table_twips(
                "left cell margin",
                left,
            )?)),
        };
        self.ensure_tbl_pr().cell_margin = Some(margins);
        Ok(())
    }

    /// Set the table layout to fixed or auto.
    pub fn layout_fixed(mut self) -> Self {
        self.set_layout_fixed();
        self
    }

    /// Set the table layout to fixed in place.
    pub fn set_layout_fixed(&mut self) {
        self.ensure_tbl_pr().layout = Some("fixed".to_string());
    }

    /// Set the complete table layout mode.
    pub fn set_layout(&mut self, layout: TableLayout) {
        self.ensure_tbl_pr().layout = Some(
            match layout {
                TableLayout::AutoFit => "autofit",
                TableLayout::Fixed => "fixed",
            }
            .to_owned(),
        );
    }

    /// Set checked table shading.
    pub fn set_shading_checked(&mut self, fill_color: &str) -> Result<()> {
        let fill = checked_table_color("shading color", fill_color)?;
        self.ensure_tbl_pr().shading = Some(CT_Shd {
            val: "clear".to_owned(),
            color: Some("auto".to_owned()),
            fill: Some(fill),
            ..Default::default()
        });
        Ok(())
    }

    /// Select the conditional regions supplied by the table style.
    ///
    /// Both forms are written. `Table::look` still reads the legacy `w:val`
    /// bitmask as a fallback, and Word writes both, so writing only the
    /// booleans leaves the two forms free to disagree.
    pub fn set_look(&mut self, look: TableLook) {
        self.ensure_tbl_pr().look = Some(CT_TblLook {
            val: Some(look.to_mask()),
            first_row: Some(look.first_row),
            last_row: Some(look.last_row),
            first_column: Some(look.first_column),
            last_column: Some(look.last_column),
            no_h_band: Some(!look.horizontal_banding),
            no_v_band: Some(!look.vertical_banding),
        });
    }

    /// Remove the conditional region selection.
    pub fn clear_look(&mut self) {
        if let Some(properties) = self.inner.properties.as_mut() {
            properties.look = None;
        }
    }

    /// Set the number of rows in each horizontal conditional band.
    ///
    /// A band is a count of rows, not a length, so no unit conversion applies.
    /// Zero is rejected because a band of no rows selects nothing.
    pub fn set_row_band_size(&mut self, rows: u32) -> Result<()> {
        let rows = checked_band_size("table style row band size", rows)?;
        self.ensure_tbl_pr().row_band_size = Some(rows);
        Ok(())
    }

    /// Set the number of columns in each vertical conditional band.
    pub fn set_column_band_size(&mut self, columns: u32) -> Result<()> {
        let columns = checked_band_size("table style column band size", columns)?;
        self.ensure_tbl_pr().column_band_size = Some(columns);
        Ok(())
    }

    /// Remove both conditional band sizes, restoring the one-row default.
    pub fn clear_band_sizes(&mut self) {
        if let Some(properties) = self.inner.properties.as_mut() {
            properties.row_band_size = None;
            properties.column_band_size = None;
        }
    }

    /// Replace the complete active grid and synchronize the fixed table width
    /// and every covering cell width.
    ///
    /// The input must cover the existing grid exactly. Invalid lengths, row
    /// spans, omissions, and sums are rejected before mutation.
    pub fn set_grid_widths(&mut self, widths: &[Length]) -> Result<()> {
        let Some(grid) = self.inner.grid.as_ref() else {
            return Err(Error::Other("table has no active grid".to_owned()));
        };
        if widths.len() != grid.columns.len() || widths.is_empty() {
            return Err(Error::Other(format!(
                "table grid requires exactly {} positive column widths",
                grid.columns.len()
            )));
        }

        let widths = widths
            .iter()
            .enumerate()
            .map(|(index, width)| {
                let value = checked_table_twips(&format!("grid column {index}"), *width)?;
                if value == 0 {
                    return Err(Error::Other(format!(
                        "table grid column {index} must be positive"
                    )));
                }
                Ok(value)
            })
            .collect::<Result<Vec<_>>>()?;
        let table_width = widths.iter().try_fold(0_i32, |total, width| {
            total.checked_add(*width).ok_or_else(|| {
                Error::Other("table grid width exceeds the signed twip range".to_owned())
            })
        })?;

        let mut cell_widths = Vec::with_capacity(self.inner.rows.len());
        for (row_index, row) in self.inner.rows.iter().enumerate() {
            let before = row
                .properties
                .as_ref()
                .and_then(|properties| properties.grid_before)
                .unwrap_or(0) as usize;
            let after = row
                .properties
                .as_ref()
                .and_then(|properties| properties.grid_after)
                .unwrap_or(0) as usize;
            let limit = widths.len().checked_sub(after).ok_or_else(|| {
                Error::Other(format!(
                    "table row {row_index} grid omissions exceed the grid"
                ))
            })?;
            if before > limit {
                return Err(Error::Other(format!(
                    "table row {row_index} grid omissions exceed the grid"
                )));
            }
            let mut grid_index = before;
            let mut row_widths = Vec::with_capacity(row.cells.len());
            for (cell_index, cell) in row.cells.iter().enumerate() {
                let span = cell
                    .properties
                    .as_ref()
                    .and_then(|properties| properties.grid_span)
                    .unwrap_or(1);
                if span == 0 {
                    return Err(Error::Other(format!(
                        "table row {row_index} cell {cell_index} has a zero grid span"
                    )));
                }
                let span = span as usize;
                let end = grid_index.checked_add(span).ok_or_else(|| {
                    Error::Other(format!(
                        "table row {row_index} cell {cell_index} span overflows"
                    ))
                })?;
                if end > limit {
                    return Err(Error::Other(format!(
                        "table row {row_index} cells exceed the active grid"
                    )));
                }
                let cell_width =
                    widths[grid_index..end]
                        .iter()
                        .try_fold(0_i32, |total, width| {
                            total.checked_add(*width).ok_or_else(|| {
                                Error::Other(format!(
                                    "table row {row_index} cell {cell_index} width overflows"
                                ))
                            })
                        })?;
                row_widths.push(cell_width);
                grid_index = end;
            }
            if grid_index != limit {
                return Err(Error::Other(format!(
                    "table row {row_index} cells do not cover the active grid"
                )));
            }
            cell_widths.push(row_widths);
        }

        for (column, width) in self
            .inner
            .grid
            .as_mut()
            .expect("active grid was validated")
            .columns
            .iter_mut()
            .zip(&widths)
        {
            column.width = rdocx_oxml::Twips(*width);
        }
        self.ensure_tbl_pr().width = Some(CT_TblWidth::dxa(table_width));
        for (row, row_widths) in self.inner.rows.iter_mut().zip(cell_widths) {
            for (cell, width) in row.cells.iter_mut().zip(row_widths) {
                cell.properties.get_or_insert_with(CT_TcPr::default).width =
                    Some(CT_TblWidth::dxa(width));
            }
        }
        Ok(())
    }

    /// Set the leading and trailing grid omissions for one row.
    ///
    /// Increasing an omission removes only untouched empty edge cells.
    /// Decreasing it inserts empty cells with the corresponding grid widths.
    /// The complete table is validated before the candidate replaces the live
    /// value.
    pub fn set_row_grid_omissions(
        &mut self,
        row_index: usize,
        before: Option<u32>,
        after: Option<u32>,
    ) -> Result<()> {
        let mut candidate = self.inner.clone();
        let grid = candidate
            .grid
            .as_ref()
            .ok_or_else(|| Error::Other("table has no active grid".to_owned()))?;
        let grid_widths = grid
            .columns
            .iter()
            .map(|column| column.width.0)
            .collect::<Vec<_>>();
        row_cell_ranges(
            candidate
                .rows
                .get(row_index)
                .ok_or_else(|| Error::Other(format!("table row {row_index} does not exist")))?,
            grid_widths.len(),
        )?;
        let table_properties = candidate.properties.as_ref();
        let mut ordinary_context = None;
        let row = candidate
            .rows
            .get_mut(row_index)
            .ok_or_else(|| Error::Other(format!("table row {row_index} does not exist")))?;
        let current_before = row
            .properties
            .as_ref()
            .and_then(|properties| properties.grid_before)
            .unwrap_or(0) as usize;
        let current_after = row
            .properties
            .as_ref()
            .and_then(|properties| properties.grid_after)
            .unwrap_or(0) as usize;
        let target_before = before.unwrap_or(0) as usize;
        let target_after = after.unwrap_or(0) as usize;
        if target_before
            .checked_add(target_after)
            .is_none_or(|omitted| omitted >= grid_widths.len())
        {
            return Err(Error::Other(
                "table row omissions must leave at least one active column".to_owned(),
            ));
        }

        if target_before > current_before {
            for _ in 0..(target_before - current_before) {
                let cell = row.cells.first().ok_or_else(|| {
                    Error::Other("table row has no leading cell to omit".to_owned())
                })?;
                if !cell_is_discardable_for_grid_edit(cell, false)
                    || !*ordinary_context.get_or_insert_with(|| {
                        ordinary_table_paragraph_context(
                            table_properties,
                            self.styles,
                            self.default_table_style,
                        )
                    })
                {
                    return Err(Error::Other(
                        "table row cannot omit a nonempty leading cell".to_owned(),
                    ));
                }
                remove_row_cell(row, 0);
            }
        } else {
            for column in (target_before..current_before).rev() {
                insert_row_cell(row, 0, empty_grid_cell(grid_widths[column]), false);
            }
        }

        if target_after > current_after {
            for _ in 0..(target_after - current_after) {
                let cell = row.cells.last().ok_or_else(|| {
                    Error::Other("table row has no trailing cell to omit".to_owned())
                })?;
                if !cell_is_discardable_for_grid_edit(cell, false)
                    || !*ordinary_context.get_or_insert_with(|| {
                        ordinary_table_paragraph_context(
                            table_properties,
                            self.styles,
                            self.default_table_style,
                        )
                    })
                {
                    return Err(Error::Other(
                        "table row cannot omit a nonempty trailing cell".to_owned(),
                    ));
                }
                let index = row.cells.len() - 1;
                remove_row_cell(row, index);
            }
        } else {
            let first_column = grid_widths.len() - current_after;
            let last_column = grid_widths.len() - target_after;
            for width in &grid_widths[first_column..last_column] {
                let index = row.cells.len();
                insert_row_cell(row, index, empty_grid_cell(*width), true);
            }
        }

        let properties = row.properties.get_or_insert_with(CT_TrPr::default);
        properties.grid_before = before;
        properties.grid_after = after;
        validate_table_topology(&candidate)?;
        *self.inner = candidate;
        Ok(())
    }

    /// Set one cell's horizontal grid span and reconcile untouched cells that
    /// enter or leave the span.
    pub fn set_cell_grid_span_checked(
        &mut self,
        row_index: usize,
        cell_index: usize,
        span: Option<u32>,
    ) -> Result<()> {
        let desired = span.unwrap_or(1) as usize;
        if desired == 0 {
            return Err(Error::Other(
                "table cell grid span must be positive".to_owned(),
            ));
        }
        let mut candidate = self.inner.clone();
        let grid_columns = candidate
            .grid
            .as_ref()
            .map(|grid| grid.columns.len())
            .filter(|count| *count > 0)
            .ok_or_else(|| Error::Other("table has no active grid".to_owned()))?;
        let ranges = row_cell_ranges(
            candidate
                .rows
                .get(row_index)
                .ok_or_else(|| Error::Other(format!("table row {row_index} does not exist")))?,
            grid_columns,
        )?;
        let (start, end) = *ranges.get(cell_index).ok_or_else(|| {
            Error::Other(format!(
                "table row {row_index} cell {cell_index} does not exist"
            ))
        })?;
        let current = end - start;
        let grid_widths = candidate
            .grid
            .as_ref()
            .expect("active grid was validated")
            .columns
            .iter()
            .map(|column| column.width.0)
            .collect::<Vec<_>>();
        let desired_end = start
            .checked_add(desired)
            .filter(|end| *end <= grid_widths.len())
            .ok_or_else(|| Error::Other("horizontal merge exceeds the row grid".to_owned()))?;
        let desired_width = grid_widths[start..desired_end]
            .iter()
            .try_fold(0_i32, |total, width| total.checked_add(*width))
            .ok_or_else(|| Error::Other("horizontal merge width overflows".to_owned()))?;
        let table_properties = candidate.properties.as_ref();
        let mut ordinary_context = None;
        let row = &mut candidate.rows[row_index];
        if desired > current {
            let mut covered = current;
            while covered < desired {
                let next = row.cells.get(cell_index + 1).ok_or_else(|| {
                    Error::Other("horizontal merge exceeds the row grid".to_owned())
                })?;
                if !cell_is_discardable_for_grid_edit(next, true)
                    || !*ordinary_context.get_or_insert_with(|| {
                        ordinary_table_paragraph_context(
                            table_properties,
                            self.styles,
                            self.default_table_style,
                        )
                    })
                {
                    return Err(Error::Other(
                        "horizontal merge cannot consume a nonempty cell".to_owned(),
                    ));
                }
                let next_span = next
                    .properties
                    .as_ref()
                    .and_then(|properties| properties.grid_span)
                    .unwrap_or(1) as usize;
                covered = covered
                    .checked_add(next_span)
                    .ok_or_else(|| Error::Other("horizontal merge span overflows".to_owned()))?;
                if covered > desired {
                    return Err(Error::Other(
                        "horizontal merge cuts through an existing span".to_owned(),
                    ));
                }
                remove_row_cell(row, cell_index + 1);
            }
        } else if desired < current {
            for (offset, width) in grid_widths[(start + desired)..end].iter().enumerate() {
                insert_row_cell(row, cell_index + 1 + offset, empty_grid_cell(*width), true);
            }
        }
        let properties = row.cells[cell_index]
            .properties
            .get_or_insert_with(CT_TcPr::default);
        properties.grid_span = (desired > 1).then_some(desired as u32);
        properties.width = Some(CT_TblWidth::dxa(desired_width));
        validate_table_topology(&candidate)?;
        *self.inner = candidate;
        Ok(())
    }

    /// Set or clear one cell's vertical merge state after validating the
    /// complete merge topology.
    pub fn set_cell_vertical_merge(
        &mut self,
        row_index: usize,
        cell_index: usize,
        merge: Option<VMerge>,
    ) -> Result<()> {
        let mut candidate = self.inner.clone();
        let cell = candidate
            .rows
            .get_mut(row_index)
            .and_then(|row| row.cells.get_mut(cell_index))
            .ok_or_else(|| {
                Error::Other(format!(
                    "table row {row_index} cell {cell_index} does not exist"
                ))
            })?;
        cell.properties.get_or_insert_with(CT_TcPr::default).v_merge = merge;
        validate_table_topology(&candidate)?;
        *self.inner = candidate;
        Ok(())
    }

    /// Set one grid column's width and keep the table, grid, and covering cell
    /// widths synchronized.
    ///
    /// A cell that spans the changed grid column receives the sum of every
    /// grid column it covers. Returns `false` without changing the table when
    /// `column` is outside the grid, `width` is negative, a row's spans exceed
    /// the grid, or a width total overflows.
    pub fn set_column_width(&mut self, column: usize, width: Length) -> bool {
        if width.as_twips().0 < 0 {
            return false;
        }
        let Some(grid) = self.inner.grid.as_ref() else {
            return false;
        };
        if column >= grid.columns.len() {
            return false;
        }

        let mut grid_widths: Vec<i32> = grid.columns.iter().map(|item| item.width.0).collect();
        grid_widths[column] = width.as_twips().0;
        let Some(table_width) = grid_widths
            .iter()
            .try_fold(0_i32, |total, item| total.checked_add(*item))
        else {
            return false;
        };

        let mut cell_widths = Vec::with_capacity(self.inner.rows.len());
        for row in &self.inner.rows {
            let mut grid_index = 0_usize;
            let mut row_widths = Vec::with_capacity(row.cells.len());
            for cell in &row.cells {
                let span = cell
                    .properties
                    .as_ref()
                    .and_then(|properties| properties.grid_span)
                    .unwrap_or(1)
                    .max(1) as usize;
                let Some(end) = grid_index.checked_add(span) else {
                    return false;
                };
                if end > grid_widths.len() {
                    return false;
                }
                if (grid_index..end).contains(&column) {
                    let Some(cell_width) = grid_widths[grid_index..end]
                        .iter()
                        .try_fold(0_i32, |total, item| total.checked_add(*item))
                    else {
                        return false;
                    };
                    row_widths.push(Some(cell_width));
                } else {
                    row_widths.push(None);
                }
                grid_index = end;
            }
            cell_widths.push(row_widths);
        }

        self.inner.grid.as_mut().unwrap().columns[column].width = width.as_twips();
        self.ensure_tbl_pr().width = Some(CT_TblWidth::dxa(table_width));
        for (row, widths) in self.inner.rows.iter_mut().zip(cell_widths) {
            for (cell, cell_width) in row.cells.iter_mut().zip(widths) {
                if let Some(cell_width) = cell_width {
                    cell.properties.get_or_insert_with(CT_TcPr::default).width =
                        Some(CT_TblWidth::dxa(cell_width));
                }
            }
        }
        true
    }

    /// Get the number of rows.
    pub fn row_count(&self) -> usize {
        self.inner.rows.len()
    }

    /// Get a mutable reference to a row by index.
    pub fn row(&mut self, index: usize) -> Option<Row<'_>> {
        self.inner.rows.get_mut(index).map(|r| Row {
            inner: r,
            styles: self.styles,
            default_table_style: self.default_table_style,
        })
    }

    /// Get a mutable reference to a cell at (row, col).
    pub fn cell(&mut self, row: usize, col: usize) -> Option<Cell<'_>> {
        self.inner
            .rows
            .get_mut(row)
            .and_then(|r| r.cells.get_mut(col))
            .map(|c| Cell {
                inner: c,
                styles: self.styles,
                default_table_style: self.default_table_style,
            })
    }

    fn ensure_tbl_pr(&mut self) -> &mut CT_TblPr {
        self.inner.properties.get_or_insert_with(CT_TblPr::default)
    }
}

// ---- Mutable Row ----

/// A mutable reference to a table row.
pub struct Row<'a> {
    pub(crate) inner: &'a mut CT_Row,
    pub(crate) styles: &'a CT_Styles,
    pub(crate) default_table_style: Option<&'a str>,
}

impl<'a> Row<'a> {
    /// Set the row height.
    pub fn height(mut self, length: Length) -> Self {
        self.set_height(length);
        self
    }

    /// Set the row height in place.
    pub fn set_height(&mut self, length: Length) {
        let pr = self.ensure_tr_pr();
        pr.height = Some(length.as_twips());
        pr.height_rule = Some("atLeast".to_string());
    }

    /// Set exact row height.
    pub fn height_exact(mut self, length: Length) -> Self {
        self.set_height_exact(length);
        self
    }

    /// Set exact row height in place.
    pub fn set_height_exact(&mut self, length: Length) {
        let pr = self.ensure_tr_pr();
        pr.height = Some(length.as_twips());
        pr.height_rule = Some("exact".to_string());
    }

    /// Set a checked minimum or exact row height.
    pub fn set_height_checked(&mut self, height: RowHeight) -> Result<()> {
        let (length, rule) = match height {
            RowHeight::AtLeast(length) => (length, "atLeast"),
            RowHeight::Exact(length) => (length, "exact"),
        };
        let twips = checked_table_twips("row height", length)?;
        let properties = self.ensure_tr_pr();
        properties.height = Some(rdocx_oxml::Twips(twips));
        properties.height_rule = Some(rule.to_owned());
        Ok(())
    }

    /// Mark this row as a header row (repeats on each page).
    pub fn header(mut self) -> Self {
        self.set_header();
        self
    }

    /// Mark this row as a header row in place.
    pub fn set_header(&mut self) {
        self.ensure_tr_pr().header = Some(true);
    }

    /// Set an explicit header toggle or remove the direct value.
    pub fn set_header_value(&mut self, value: Option<bool>) {
        self.ensure_tr_pr().header = value;
    }

    /// Prevent this row from splitting across pages.
    pub fn cant_split(mut self) -> Self {
        self.set_cant_split();
        self
    }

    /// Prevent this row from splitting across pages in place.
    pub fn set_cant_split(&mut self) {
        self.ensure_tr_pr().cant_split = Some(true);
    }

    /// Set an explicit split-policy toggle or remove the direct value.
    pub fn set_cant_split_value(&mut self, value: Option<bool>) {
        self.ensure_tr_pr().cant_split = value;
    }

    /// Set direct row alignment.
    pub fn set_alignment(&mut self, alignment: crate::paragraph::Alignment) {
        use crate::paragraph::Alignment;
        self.ensure_tr_pr().jc = Some(match alignment {
            Alignment::Left => ST_Jc::Left,
            Alignment::Center => ST_Jc::Center,
            Alignment::Right => ST_Jc::Right,
            Alignment::Justify => ST_Jc::Both,
        });
    }

    /// Set direct conditional table-style regions on this row.
    pub fn set_conditional_formatting(&mut self, regions: TableConditionalFormatting) {
        self.ensure_tr_pr().cnf_style = Some(regions.to_value());
    }

    /// Set or remove the width of this row's omitted leading grid columns.
    pub fn set_width_before(&mut self, width: Option<TableWidth>) -> Result<()> {
        let resolved = width
            .map(|value| checked_table_width("leading row width", value))
            .transpose()?;
        self.ensure_tr_pr().width_before = resolved;
        Ok(())
    }

    /// Set or remove the width of this row's omitted trailing grid columns.
    pub fn set_width_after(&mut self, width: Option<TableWidth>) -> Result<()> {
        let resolved = width
            .map(|value| checked_table_width("trailing row width", value))
            .transpose()?;
        self.ensure_tr_pr().width_after = resolved;
        Ok(())
    }

    /// Set or remove this row's gap between adjacent cell content boxes.
    pub fn set_cell_spacing(&mut self, spacing: Option<Length>) -> Result<()> {
        let resolved = spacing
            .map(|value| checked_table_twips("row cell spacing", value))
            .transpose()?;
        self.ensure_tr_pr().cell_spacing = resolved.map(CT_TblWidth::dxa);
        Ok(())
    }

    /// Set or remove the hidden toggle written to `w:hidden`.
    pub fn set_hidden(&mut self, value: Option<bool>) {
        self.ensure_tr_pr().hidden = value;
    }

    /// Get a mutable reference to a cell by index.
    pub fn cell(&mut self, index: usize) -> Option<Cell<'_>> {
        self.inner.cells.get_mut(index).map(|c| Cell {
            inner: c,
            styles: self.styles,
            default_table_style: self.default_table_style,
        })
    }

    /// Get the number of cells in this row.
    pub fn cell_count(&self) -> usize {
        self.inner.cells.len()
    }

    fn ensure_tr_pr(&mut self) -> &mut CT_TrPr {
        self.inner.properties.get_or_insert_with(CT_TrPr::default)
    }
}

// ---- Mutable Cell ----

/// A mutable reference to a table cell.
pub struct Cell<'a> {
    pub(crate) inner: &'a mut CT_Tc,
    pub(crate) styles: &'a CT_Styles,
    pub(crate) default_table_style: Option<&'a str>,
}

impl<'a> Cell<'a> {
    /// Get the combined text of all paragraphs in this cell.
    pub fn text(&self) -> String {
        self.inner.text()
    }

    /// Set the first paragraph's text while preserving its range anchors.
    /// A refused unsafe paragraph edit leaves the cell unchanged. Use
    /// [`Self::try_set_text`] to receive the refusal.
    pub fn set_text(&mut self, text: &str) {
        let _ = self.try_set_text(text);
    }

    /// Set first-paragraph text through the checked, anchor-preserving edit.
    pub fn try_set_text(&mut self, text: &str) -> Result<()> {
        oxml_core::xml::reject_non_xml_characters("cell text", text)?;
        if let Some(paragraph) = self.inner.content.iter_mut().find_map(|content| {
            if let CellContent::Paragraph(paragraph) = content {
                Some(paragraph)
            } else {
                None
            }
        }) {
            Paragraph::detached(paragraph).set_text(text)?;
        } else {
            let mut paragraph = CT_P::new();
            Paragraph::detached(&mut paragraph).set_text(text)?;
            self.inner
                .content
                .insert(0, CellContent::Paragraph(paragraph));
        }
        Ok(())
    }

    /// Add a paragraph to the cell and return a mutable reference.
    pub fn add_paragraph(&mut self, text: &str) -> Paragraph<'_> {
        use rdocx_oxml::table::CellContent;
        let mut p = CT_P::new();
        if !text.is_empty() {
            p.add_run(text);
        }
        self.inner.content.push(CellContent::Paragraph(p));
        let para = self.inner.content.last_mut().unwrap();
        if let CellContent::Paragraph(p) = para {
            Paragraph::detached(p)
        } else {
            unreachable!()
        }
    }

    /// Add an inline image to the cell using a pre-embedded relationship ID.
    ///
    /// Obtain the `rel_id` by calling [`crate::Document::embed_image`] first, then
    /// pass it here along with the desired display dimensions. This matches
    /// the python-docx `run.add_picture()` pattern.
    pub fn add_picture(&mut self, rel_id: &str, width: Length, height: Length) {
        use rdocx_oxml::drawing::{CT_Drawing, CT_Inline};
        use rdocx_oxml::table::CellContent;
        use rdocx_oxml::text::{CT_R, RunContent};

        let inline = CT_Inline::new(rel_id, width.to_emu(), height.to_emu());
        let drawing = CT_Drawing::inline(inline);
        let run = CT_R {
            alt_drawings: Vec::new(),
            properties: None,
            content: vec![RunContent::Drawing(drawing)],
            extra_xml: Vec::new(),
            extra_xml_positions: Vec::new(),
        };
        let mut p = CT_P::new();
        p.runs.push(run);
        self.inner.content.push(CellContent::Paragraph(p));
    }

    /// Remove the first proven plain empty paragraph after adding its replacement.
    ///
    /// The final direct paragraph is retained. A paragraph carrying formatting,
    /// markers, raw XML or wrapped content is retained because this borrowed cell
    /// cannot establish its inherited namespace or package ownership.
    pub fn remove_first_empty_paragraph(&mut self) {
        if self
            .inner
            .content
            .iter()
            .filter(|content| matches!(content, CellContent::Paragraph(_)))
            .count()
            <= 1
        {
            return;
        }
        if let Some(position) = self.inner.content.iter().position(|content| {
            matches!(content, CellContent::Paragraph(paragraph) if paragraph == &CT_P::new())
        }) {
            self.inner.content.remove(position);
        }
    }

    /// Get an iterator over immutable paragraph references.
    pub fn paragraphs(&self) -> impl Iterator<Item = ParagraphRef<'_>> {
        self.inner
            .paragraphs()
            .into_iter()
            .map(|p| ParagraphRef { inner: p })
    }

    /// Get the number of paragraphs in the cell.
    pub fn paragraph_count(&self) -> usize {
        self.inner.paragraphs().len()
    }

    /// Get an immutable paragraph by index.
    pub fn paragraph(&self, index: usize) -> Option<ParagraphRef<'_>> {
        self.inner
            .paragraphs()
            .get(index)
            .map(|inner| ParagraphRef { inner })
    }

    /// Get a mutable paragraph by index.
    pub fn paragraph_mut(&mut self, index: usize) -> Option<Paragraph<'_>> {
        self.inner
            .paragraphs_mut()
            .into_iter()
            .nth(index)
            .map(Paragraph::detached)
    }

    /// Set cell width.
    pub fn width(mut self, length: Length) -> Self {
        self.set_width(length);
        self
    }

    /// Set cell width in place.
    pub fn set_width(&mut self, length: Length) {
        self.ensure_tc_pr().width = Some(CT_TblWidth::dxa(length.as_twips().0));
    }

    /// Set a checked nonnegative cell width.
    pub fn set_width_checked(&mut self, length: Length) -> Result<()> {
        let width = checked_table_twips("cell width", length)?;
        self.ensure_tc_pr().width = Some(CT_TblWidth::dxa(width));
        Ok(())
    }

    /// Set cell background shading color.
    pub fn shading(mut self, fill_color: &str) -> Self {
        self.set_shading(fill_color);
        self
    }

    /// Set cell background shading color in place.
    pub fn set_shading(&mut self, fill_color: &str) {
        self.ensure_tc_pr().shading = Some(CT_Shd {
            val: "clear".to_string(),
            color: Some("auto".to_string()),
            fill: Some(fill_color.to_string()),
            ..Default::default()
        });
    }

    /// Set checked cell shading.
    pub fn set_shading_checked(&mut self, fill_color: &str) -> Result<()> {
        let fill = checked_table_color("cell shading color", fill_color)?;
        self.ensure_tc_pr().shading = Some(CT_Shd {
            val: "clear".to_owned(),
            color: Some("auto".to_owned()),
            fill: Some(fill),
            ..Default::default()
        });
        Ok(())
    }

    /// Set one cell border without replacing other edges or raw extensions.
    pub fn set_border_checked(
        &mut self,
        position: CellBorderEdge,
        style: crate::BorderStyle,
        size_eighths_pt: u32,
        color: &str,
    ) -> Result<()> {
        let edge = checked_table_border(style, size_eighths_pt, color)?;
        let borders = self
            .ensure_tc_pr()
            .borders
            .get_or_insert_with(CT_TblBorders::default);
        match position {
            CellBorderEdge::Top => borders.top = Some(edge),
            CellBorderEdge::Bottom => borders.bottom = Some(edge),
            CellBorderEdge::Left => borders.left = Some(edge),
            CellBorderEdge::Right => borders.right = Some(edge),
            CellBorderEdge::InsideHorizontal => borders.inside_h = Some(edge),
            CellBorderEdge::InsideVertical => borders.inside_v = Some(edge),
        }
        Ok(())
    }

    /// Set checked nonnegative per-cell margins.
    pub fn set_margins_checked(
        &mut self,
        top: Length,
        right: Length,
        bottom: Length,
        left: Length,
    ) -> Result<()> {
        let margins = CT_TblCellMar {
            top: Some(rdocx_oxml::Twips(checked_table_twips(
                "top cell margin",
                top,
            )?)),
            right: Some(rdocx_oxml::Twips(checked_table_twips(
                "right cell margin",
                right,
            )?)),
            bottom: Some(rdocx_oxml::Twips(checked_table_twips(
                "bottom cell margin",
                bottom,
            )?)),
            left: Some(rdocx_oxml::Twips(checked_table_twips(
                "left cell margin",
                left,
            )?)),
        };
        self.ensure_tc_pr().cell_margin = Some(margins);
        Ok(())
    }

    /// Set vertical alignment within the cell.
    pub fn vertical_alignment(mut self, align: VerticalAlignment) -> Self {
        self.set_vertical_alignment(align);
        self
    }

    /// Set vertical alignment within the cell in place.
    pub fn set_vertical_alignment(&mut self, align: VerticalAlignment) {
        self.ensure_tc_pr().v_align = Some(align.to_st());
    }

    /// Set horizontal merge (gridSpan). This cell spans `span` columns.
    pub fn grid_span(mut self, span: u32) -> Self {
        self.set_grid_span(span);
        self
    }

    /// Set horizontal merge span in place.
    pub fn set_grid_span(&mut self, span: u32) {
        self.ensure_tc_pr().grid_span = Some(span);
    }

    /// Start a vertical merge group (this cell is the top of the merged range).
    pub fn v_merge_restart(mut self) -> Self {
        self.set_v_merge_restart();
        self
    }

    /// Start a vertical merge group in place.
    pub fn set_v_merge_restart(&mut self) {
        self.ensure_tc_pr().v_merge = Some(VMerge::Restart);
    }

    /// Continue a vertical merge group (this cell merges with the one above).
    pub fn v_merge_continue(mut self) -> Self {
        self.set_v_merge_continue();
        self
    }

    /// Continue a vertical merge group in place.
    pub fn set_v_merge_continue(&mut self) {
        self.ensure_tc_pr().v_merge = Some(VMerge::Continue);
    }

    /// Set no-wrap for text in this cell.
    pub fn no_wrap(mut self) -> Self {
        self.set_no_wrap();
        self
    }

    /// Set no-wrap for text in this cell in place.
    pub fn set_no_wrap(&mut self) {
        self.ensure_tc_pr().no_wrap = Some(true);
    }

    /// Set an explicit no-wrap toggle or remove the direct value.
    pub fn set_no_wrap_value(&mut self, value: Option<bool>) {
        self.ensure_tc_pr().no_wrap = value;
    }

    /// Set or clear the direct cell text direction.
    pub fn set_text_direction(&mut self, direction: Option<CellTextDirection>) {
        self.ensure_tc_pr().text_direction = direction.map(|value| value.to_str().to_owned());
    }

    /// Set direct conditional table-style regions on this cell.
    pub fn set_conditional_formatting(&mut self, regions: TableConditionalFormatting) {
        self.ensure_tc_pr().cnf_style = Some(regions.to_value());
    }

    /// Add a nested table inside this cell, followed by the trailing cell
    /// paragraph Word requires.
    pub fn add_table(&mut self, rows: usize, cols: usize) -> Table<'_> {
        use rdocx_oxml::table::{
            CT_Row, CT_Tbl, CT_TblGrid, CT_TblGridCol, CT_TblPr, CT_TblWidth, CT_Tc, CellContent,
        };
        use rdocx_oxml::units::Twips;

        // Default nested table column width: use equal splits of 4500tw (~3.125").
        // Clamped so a zero-column request cannot divide by zero.
        let col_width = Twips(4500 / cols.max(1) as i32);

        let grid = CT_TblGrid {
            columns: (0..cols)
                .map(|_| CT_TblGridCol { width: col_width })
                .collect(),
            ..Default::default()
        };

        let mut tbl = CT_Tbl::new();
        tbl.properties = Some(CT_TblPr {
            width: Some(CT_TblWidth::dxa(col_width.0 * cols as i32)),
            ..Default::default()
        });
        tbl.grid = Some(grid);

        for _ in 0..rows {
            let mut row = CT_Row::new();
            for _ in 0..cols {
                row.cells.push(CT_Tc::new());
            }
            tbl.rows.push(row);
        }

        // Word refuses a cell whose last child is a table, so keep the
        // trailing paragraph the schema requires after the nested table.
        let table_index = self.inner.content.len();
        self.inner.content.push(CellContent::Table(tbl));
        self.inner.content.push(CellContent::Paragraph(CT_P::new()));
        match self.inner.content.get_mut(table_index) {
            Some(CellContent::Table(t)) => Table {
                inner: t,
                styles: self.styles,
                default_table_style: self.default_table_style,
            },
            _ => unreachable!(),
        }
    }

    /// Add a nonempty nested table while retaining the required trailing cell
    /// paragraph.
    pub fn add_table_checked(&mut self, rows: usize, cols: usize) -> Result<Table<'_>> {
        use rdocx_oxml::table::{CT_TblGrid, CT_TblGridCol};
        use rdocx_oxml::units::Twips;

        if rows == 0 || cols == 0 {
            return Err(Error::Other(
                "nested table dimensions must be positive".to_owned(),
            ));
        }
        let columns = i32::try_from(cols)
            .map_err(|_| Error::Other("nested table column count is too large".to_owned()))?;
        let col_width = Twips(4500 / columns);
        if col_width.0 == 0 {
            return Err(Error::Other(
                "nested table columns must be at least one twip wide".to_owned(),
            ));
        }

        let mut table = CT_Tbl::new();
        table.properties = Some(CT_TblPr {
            width: Some(CT_TblWidth::dxa(col_width.0 * columns)),
            ..Default::default()
        });
        table.grid = Some(CT_TblGrid {
            columns: (0..cols)
                .map(|_| CT_TblGridCol { width: col_width })
                .collect(),
            ..Default::default()
        });
        for _ in 0..rows {
            let mut row = CT_Row::new();
            row.cells.extend((0..cols).map(|_| CT_Tc::new()));
            table.rows.push(row);
        }
        validate_table_topology(&table)?;

        let table_index = self.inner.content.len();
        self.inner.content.push(CellContent::Table(table));
        self.inner.content.push(CellContent::Paragraph(CT_P::new()));
        match self.inner.content.get_mut(table_index) {
            Some(CellContent::Table(table)) => Ok(Table {
                inner: table,
                styles: self.styles,
                default_table_style: self.default_table_style,
            }),
            _ => unreachable!(),
        }
    }

    fn ensure_tc_pr(&mut self) -> &mut CT_TcPr {
        self.inner.properties.get_or_insert_with(CT_TcPr::default)
    }
}

// ---- Immutable references ----

/// An immutable reference to a table.
pub struct TableRef<'a> {
    pub(crate) inner: &'a CT_Tbl,
}

impl<'a> TableRef<'a> {
    /// Get the number of rows.
    pub fn row_count(&self) -> usize {
        self.inner.rows.len()
    }

    /// Get the number of columns (from the grid definition).
    pub fn column_count(&self) -> usize {
        self.inner
            .grid
            .as_ref()
            .map(|g| g.columns.len())
            .unwrap_or(0)
    }

    /// Whether the table contains direct content other than rows.
    pub fn has_unsupported_content(&self) -> bool {
        !self.inner.extra_xml.is_empty() || !self.inner.content_controls.is_empty()
    }

    /// Whether table properties retain facts outside the public reader model.
    pub fn has_unmodeled_properties(&self) -> bool {
        self.inner.properties.as_ref().is_some_and(|properties| {
            properties.change.is_some()
                || !properties.revision_xml.is_empty()
                || !properties.extra_xml.is_empty()
                || properties
                    .borders
                    .as_ref()
                    .is_some_and(|borders| !borders.extra_xml.is_empty())
        }) || self
            .inner
            .grid
            .as_ref()
            .is_some_and(|grid| !grid.extra_xml.is_empty())
    }

    /// Whether the table preserves a historical grid revision.
    ///
    /// The historical grid is round-trip metadata. Active columns remain the
    /// sole input to current table layout.
    pub fn has_grid_change(&self) -> bool {
        self.inner
            .grid
            .as_ref()
            .is_some_and(|grid| grid.grid_change_xml.is_some())
    }

    /// Get an immutable row reference.
    pub fn row(&self, index: usize) -> Option<RowRef<'_>> {
        self.inner.rows.get(index).map(|r| RowRef { inner: r })
    }

    /// Get a cell reference at (row, col).
    pub fn cell(&self, row: usize, col: usize) -> Option<CellRef<'_>> {
        self.inner
            .rows
            .get(row)
            .and_then(|r| r.cells.get(col))
            .map(|c| CellRef { inner: c })
    }

    /// Get the table style ID, if set.
    pub fn style_id(&self) -> Option<&str> {
        self.inner
            .properties
            .as_ref()
            .and_then(|pr| pr.style_id.as_deref())
    }

    /// Get table alignment, if set.
    pub fn alignment(&self) -> Option<crate::paragraph::Alignment> {
        use crate::paragraph::Alignment;
        self.inner
            .properties
            .as_ref()
            .and_then(|pr| pr.jc)
            .map(|value| match value {
                ST_Jc::Center => Alignment::Center,
                ST_Jc::Right | ST_Jc::End => Alignment::Right,
                ST_Jc::Both | ST_Jc::Distribute => Alignment::Justify,
                _ => Alignment::Left,
            })
    }

    /// Get the table width when stored as twips.
    pub fn width(&self) -> Option<Length> {
        let width = self.inner.properties.as_ref()?.width.as_ref()?;
        (width.width_type == "dxa").then(|| Length::twips(width.w))
    }

    /// Get the complete authored table width mode.
    pub fn width_mode(&self) -> Option<TableWidth> {
        table_width_from_ct(self.inner.properties.as_ref()?.width.as_ref()?)
    }

    /// Get the authored floating table position.
    pub fn float_position(&self) -> Option<TableFloatPosition> {
        self.inner
            .properties
            .as_ref()?
            .float_position
            .as_deref()
            .map(float_position_from_ct)
    }

    /// Get the authored float overlap policy.
    pub fn overlap(&self) -> Option<TableOverlap> {
        self.inner
            .properties
            .as_ref()?
            .overlap
            .map(TableOverlap::from_st)
    }

    /// Get the authored bidirectional visual column order.
    pub fn bidi_visual(&self) -> Option<bool> {
        self.inner.properties.as_ref()?.bidi_visual
    }

    /// Get the authored gap between adjacent cell content boxes.
    pub fn cell_spacing(&self) -> Option<TableWidth> {
        table_width_from_ct(self.inner.properties.as_ref()?.cell_spacing.as_ref()?)
    }

    /// Get the accessible table caption.
    pub fn caption(&self) -> Option<&str> {
        self.inner.properties.as_ref()?.caption.as_deref()
    }

    /// Get the accessible table description.
    pub fn description(&self) -> Option<&str> {
        self.inner.properties.as_ref()?.description.as_deref()
    }

    /// Get the authored table indentation when stored as twips.
    pub fn indent(&self) -> Option<Length> {
        let indent = self.inner.properties.as_ref()?.indent.as_ref()?;
        (indent.width_type == "dxa").then(|| Length::twips(indent.w))
    }

    /// Get the authored table layout mode.
    pub fn layout(&self) -> Option<TableLayout> {
        match self.inner.properties.as_ref()?.layout.as_deref()? {
            "fixed" => Some(TableLayout::Fixed),
            "autofit" => Some(TableLayout::AutoFit),
            _ => None,
        }
    }

    /// Get the direct table shading fill.
    pub fn shading_fill(&self) -> Option<&str> {
        self.inner
            .properties
            .as_ref()?
            .shading
            .as_ref()?
            .fill
            .as_deref()
    }

    /// Get one direct table border, including an explicit invisible edge.
    pub fn border(&self, position: TableBorderEdge) -> Option<TableBorderRef<'_>> {
        let borders = self.inner.properties.as_ref()?.borders.as_ref()?;
        let inner = match position {
            TableBorderEdge::Top => borders.top.as_ref(),
            TableBorderEdge::Bottom => borders.bottom.as_ref(),
            TableBorderEdge::Left => borders.left.as_ref(),
            TableBorderEdge::Right => borders.right.as_ref(),
            TableBorderEdge::InsideHorizontal => borders.inside_h.as_ref(),
            TableBorderEdge::InsideVertical => borders.inside_v.as_ref(),
        }?;
        Some(TableBorderRef { inner })
    }

    /// Get the direct default cell margins.
    pub fn cell_margins(&self) -> Option<TableCellMargins> {
        let margins = self.inner.properties.as_ref()?.cell_margin.as_ref()?;
        Some(TableCellMargins {
            top: margins.top.map(|value| Length::twips(value.0)),
            right: margins.right.map(|value| Length::twips(value.0)),
            bottom: margins.bottom.map(|value| Length::twips(value.0)),
            left: margins.left.map(|value| Length::twips(value.0)),
        })
    }

    /// Get the active grid column widths in source order.
    pub fn grid_widths(&self) -> Vec<Length> {
        self.inner
            .grid
            .as_ref()
            .map(|grid| {
                grid.columns
                    .iter()
                    .map(|column| Length::twips(column.width.0))
                    .collect()
            })
            .unwrap_or_default()
    }

    /// Get the number of rows in each horizontal conditional band.
    pub fn row_band_size(&self) -> Option<u32> {
        self.inner.properties.as_ref()?.row_band_size
    }

    /// Get the number of columns in each vertical conditional band.
    pub fn column_band_size(&self) -> Option<u32> {
        self.inner.properties.as_ref()?.column_band_size
    }

    /// Get the selected conditional table-style regions.
    pub fn look(&self) -> Option<TableLook> {
        let look = self.inner.properties.as_ref()?.look.as_ref()?;
        let mask = look
            .val
            .as_deref()
            .and_then(|value| u16::from_str_radix(value, 16).ok());
        let enabled = |explicit: Option<bool>, bit: u16| {
            explicit.unwrap_or_else(|| mask.is_some_and(|value| value & bit != 0))
        };
        Some(TableLook {
            first_row: enabled(look.first_row, 0x20),
            last_row: enabled(look.last_row, 0x40),
            first_column: enabled(look.first_column, 0x80),
            last_column: enabled(look.last_column, 0x100),
            horizontal_banding: !enabled(look.no_h_band, 0x200),
            vertical_banding: !enabled(look.no_v_band, 0x400),
        })
    }

    /// Whether explicit table width is present.
    pub fn has_width(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .is_some_and(|properties| properties.width.is_some())
    }

    /// Whether explicit table borders are present.
    pub fn has_borders(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .and_then(|properties| properties.borders.as_ref())
            .is_some_and(|borders| !borders.is_empty())
    }

    /// Whether explicit table shading is present.
    pub fn has_shading(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .is_some_and(|properties| properties.shading.is_some())
    }

    /// Whether an explicit table layout mode is present.
    pub fn has_layout(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .is_some_and(|properties| properties.layout.is_some())
    }

    /// Whether default table-cell margins are present.
    pub fn has_cell_margins(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .is_some_and(|properties| properties.cell_margin.is_some())
    }

    /// Whether an explicit table indentation is present.
    pub fn has_indent(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .is_some_and(|properties| properties.indent.is_some())
    }

    /// Whether table-style conditional formatting flags are present.
    pub fn has_style_look(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .is_some_and(|properties| properties.look.is_some())
    }
}

/// An immutable reference to a table row.
pub struct RowRef<'a> {
    pub(crate) inner: &'a CT_Row,
}

impl<'a> RowRef<'a> {
    /// Get the number of cells.
    pub fn cell_count(&self) -> usize {
        self.inner.cells.len()
    }

    /// Whether the row contains direct content other than cells.
    ///
    /// The attributes of the row start tag, such as `w:rsidR` or
    /// `w14:paraId`, are not content.
    pub fn has_unsupported_content(&self) -> bool {
        self.inner
            .extra_xml
            .iter()
            .any(|(position, raw)| !CT_Row::raw_is_root_attributes(*position, raw))
            || !self.inner.content_controls.is_empty()
    }

    /// Whether row properties retain facts outside the public reader model.
    pub fn has_unmodeled_properties(&self) -> bool {
        self.inner.properties.as_ref().is_some_and(|properties| {
            !properties.revision_markers.is_empty()
                || !properties.revision_xml.is_empty()
                || !properties.extra_xml.is_empty()
        })
    }

    /// Number of table grid columns omitted before the first cell.
    pub fn grid_before(&self) -> Option<u32> {
        self.inner
            .properties
            .as_ref()
            .and_then(|properties| properties.grid_before)
    }

    /// Number of table grid columns omitted after the last cell.
    pub fn grid_after(&self) -> Option<u32> {
        self.inner
            .properties
            .as_ref()
            .and_then(|properties| properties.grid_after)
    }

    /// Width of this row's omitted leading grid columns.
    pub fn width_before(&self) -> Option<TableWidth> {
        table_width_from_ct(self.inner.properties.as_ref()?.width_before.as_ref()?)
    }

    /// Width of this row's omitted trailing grid columns.
    pub fn width_after(&self) -> Option<TableWidth> {
        table_width_from_ct(self.inner.properties.as_ref()?.width_after.as_ref()?)
    }

    /// This row's gap between adjacent cell content boxes.
    pub fn cell_spacing(&self) -> Option<TableWidth> {
        table_width_from_ct(self.inner.properties.as_ref()?.cell_spacing.as_ref()?)
    }

    /// The authored hidden toggle, including an explicit false.
    pub fn hidden(&self) -> Option<bool> {
        self.inner.properties.as_ref()?.hidden
    }

    /// Get a cell reference by index.
    pub fn cell(&self, index: usize) -> Option<CellRef<'_>> {
        self.inner.cells.get(index).map(|c| CellRef { inner: c })
    }

    /// Check if this row is a header row.
    pub fn is_header(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .and_then(|pr| pr.header)
            .unwrap_or(false)
    }

    /// Get the direct minimum or exact height.
    pub fn height(&self) -> Option<RowHeight> {
        let properties = self.inner.properties.as_ref()?;
        let height = Length::twips(properties.height?.0);
        match properties.height_rule.as_deref().unwrap_or("atLeast") {
            "atLeast" => Some(RowHeight::AtLeast(height)),
            "exact" => Some(RowHeight::Exact(height)),
            _ => None,
        }
    }

    /// Get the direct repeating-header toggle, including explicit false.
    pub fn header_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|properties| properties.header)
    }

    /// Get the direct split-policy toggle, including explicit false.
    pub fn cant_split_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|properties| properties.cant_split)
    }

    /// Get direct row alignment.
    pub fn alignment(&self) -> Option<crate::paragraph::Alignment> {
        use crate::paragraph::Alignment;
        self.inner
            .properties
            .as_ref()
            .and_then(|properties| properties.jc)
            .map(|value| match value {
                ST_Jc::Center => Alignment::Center,
                ST_Jc::Right | ST_Jc::End => Alignment::Right,
                ST_Jc::Both | ST_Jc::Distribute => Alignment::Justify,
                _ => Alignment::Left,
            })
    }

    /// Get direct conditional table-style regions.
    pub fn conditional_formatting(&self) -> Option<TableConditionalFormatting> {
        self.inner
            .properties
            .as_ref()?
            .cnf_style
            .as_deref()
            .and_then(TableConditionalFormatting::from_value)
    }

    /// Whether the row carries explicit presentation formatting.
    pub fn has_formatting(&self) -> bool {
        self.inner.table_property_exception.is_some()
            || self.inner.properties.as_ref().is_some_and(|properties| {
                properties.height.is_some()
                    || properties.height_rule.is_some()
                    || properties.header.is_some()
                    || properties.jc.is_some()
                    || properties.grid_before.is_some()
                    || properties.grid_after.is_some()
                    || properties.width_before.is_some()
                    || properties.width_after.is_some()
                    || properties.cell_spacing.is_some()
                    || properties.hidden.is_some()
                    || properties.cant_split.is_some()
                    || properties.cnf_style.is_some()
            })
    }
}

/// An immutable reference to a table cell.
pub struct CellRef<'a> {
    pub(crate) inner: &'a CT_Tc,
}

/// One direct child of a table cell, in source order.
#[non_exhaustive]
pub enum CellItemRef<'a> {
    /// A cell paragraph.
    Paragraph(ParagraphRef<'a>),
    /// A nested table.
    Table(TableRef<'a>),
    /// A cell-level content control.
    ContentControl(ContentControlRef<'a>),
    /// A preserved cell child that rdocx does not model.
    UnsupportedXml(&'a [u8]),
}

impl<'a> CellRef<'a> {
    /// Whether cell properties retain facts outside the public reader model.
    pub fn has_unmodeled_properties(&self) -> bool {
        self.inner.properties.as_ref().is_some_and(|properties| {
            !properties.extra_xml.is_empty()
                || properties
                    .borders
                    .as_ref()
                    .is_some_and(|borders| !borders.extra_xml.is_empty())
        })
    }

    /// Get the combined text of all paragraphs.
    pub fn text(&self) -> String {
        self.inner.text()
    }

    /// Iterate over direct cell items in source order.
    ///
    /// Unlike [`Self::paragraphs`], this retains nested tables, content
    /// controls, and preserved unmodelled XML at their original boundaries.
    pub fn items(&self) -> impl Iterator<Item = CellItemRef<'_>> {
        let mut items = Vec::with_capacity(self.inner.content.len() + self.inner.extra_xml.len());
        for index in 0..=self.inner.content.len() {
            items.extend(
                self.inner
                    .extra_xml
                    .iter()
                    .filter(|(at, _)| *at == index)
                    .map(|(_, raw)| CellItemRef::UnsupportedXml(raw.as_slice())),
            );
            if let Some(content) = self.inner.content.get(index) {
                items.push(match content {
                    CellContent::Paragraph(paragraph) => {
                        CellItemRef::Paragraph(ParagraphRef { inner: paragraph })
                    }
                    CellContent::Table(table) => CellItemRef::Table(TableRef { inner: table }),
                    CellContent::ContentControl(control) => {
                        CellItemRef::ContentControl(ContentControlRef { inner: control })
                    }
                });
            }
        }
        items.into_iter()
    }

    /// Get paragraph references.
    pub fn paragraphs(&self) -> impl Iterator<Item = ParagraphRef<'_>> {
        self.inner
            .paragraphs()
            .into_iter()
            .map(|p| ParagraphRef { inner: p })
    }

    /// Get the number of paragraphs in the cell.
    pub fn paragraph_count(&self) -> usize {
        self.inner.paragraphs().len()
    }

    /// Get an immutable paragraph by index.
    pub fn paragraph(&self, index: usize) -> Option<ParagraphRef<'_>> {
        self.inner
            .paragraphs()
            .get(index)
            .map(|inner| ParagraphRef { inner })
    }

    /// Get the cell width when stored as twips.
    pub fn width(&self) -> Option<Length> {
        let width = self.inner.properties.as_ref()?.width.as_ref()?;
        (width.width_type == "dxa").then(|| Length::twips(width.w))
    }

    /// Get the grid span, if set.
    pub fn grid_span(&self) -> Option<u32> {
        self.inner.properties.as_ref().and_then(|pr| pr.grid_span)
    }

    /// Whether the cell uses the legacy horizontal-merge property.
    pub fn has_horizontal_merge(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .is_some_and(|properties| properties.h_merge.is_some())
    }

    /// Get the vertical merge state, if set.
    pub fn v_merge(&self) -> Option<&VMerge> {
        self.inner
            .properties
            .as_ref()
            .and_then(|pr| pr.v_merge.as_ref())
    }

    /// Get the shading fill color, if set.
    pub fn shading_fill(&self) -> Option<&str> {
        self.inner
            .properties
            .as_ref()
            .and_then(|pr| pr.shading.as_ref())
            .and_then(|shd| shd.fill.as_deref())
    }

    /// Get one direct cell border, including an explicit invisible edge.
    pub fn border(&self, position: CellBorderEdge) -> Option<TableBorderRef<'_>> {
        let borders = self.inner.properties.as_ref()?.borders.as_ref()?;
        let inner = match position {
            CellBorderEdge::Top => borders.top.as_ref(),
            CellBorderEdge::Bottom => borders.bottom.as_ref(),
            CellBorderEdge::Left => borders.left.as_ref(),
            CellBorderEdge::Right => borders.right.as_ref(),
            CellBorderEdge::InsideHorizontal => borders.inside_h.as_ref(),
            CellBorderEdge::InsideVertical => borders.inside_v.as_ref(),
        }?;
        Some(TableBorderRef { inner })
    }

    /// Get direct per-cell margins.
    pub fn margins(&self) -> Option<TableCellMargins> {
        let margins = self.inner.properties.as_ref()?.cell_margin.as_ref()?;
        Some(TableCellMargins {
            top: margins.top.map(|value| Length::twips(value.0)),
            right: margins.right.map(|value| Length::twips(value.0)),
            bottom: margins.bottom.map(|value| Length::twips(value.0)),
            left: margins.left.map(|value| Length::twips(value.0)),
        })
    }

    /// Get the direct cell text direction.
    pub fn text_direction(&self) -> Option<CellTextDirection> {
        self.inner
            .properties
            .as_ref()?
            .text_direction
            .as_deref()
            .and_then(CellTextDirection::from_str)
    }

    /// Get the direct no-wrap toggle, including explicit false.
    pub fn no_wrap_value(&self) -> Option<bool> {
        self.inner
            .properties
            .as_ref()
            .and_then(|properties| properties.no_wrap)
    }

    /// Get direct conditional table-style regions.
    pub fn conditional_formatting(&self) -> Option<TableConditionalFormatting> {
        self.inner
            .properties
            .as_ref()?
            .cnf_style
            .as_deref()
            .and_then(TableConditionalFormatting::from_value)
    }

    /// Whether explicit cell width is present.
    pub fn has_width(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .is_some_and(|properties| properties.width.is_some())
    }

    /// Whether explicit cell borders are present.
    pub fn has_borders(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .and_then(|properties| properties.borders.as_ref())
            .is_some_and(|borders| !borders.is_empty())
    }

    /// Whether explicit cell shading is present.
    pub fn has_shading(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .is_some_and(|properties| properties.shading.is_some())
    }

    /// Whether the cell disables wrapping.
    pub fn has_wrapping_formatting(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .is_some_and(|properties| properties.no_wrap.is_some())
    }

    /// Whether the cell carries explicit per-cell margins.
    pub fn has_cell_margins(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .is_some_and(|properties| properties.cell_margin.is_some())
    }

    /// Whether the cell carries an explicit text direction.
    pub fn has_text_direction(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .is_some_and(|properties| properties.text_direction.is_some())
    }

    /// Whether the cell carries table-style conditional formatting flags.
    pub fn has_conditional_formatting(&self) -> bool {
        self.inner
            .properties
            .as_ref()
            .is_some_and(|properties| properties.cnf_style.is_some())
    }

    /// Get the vertical alignment, if set.
    pub fn vertical_alignment(&self) -> Option<VerticalAlignment> {
        self.inner
            .properties
            .as_ref()
            .and_then(|pr| pr.v_align)
            .map(VerticalAlignment::from_st)
    }
}

#[cfg(test)]
mod tests {
    // F375 TESTS-ONLY BEGIN.
    fn row_boundary_fixture(widths: &[i32], children: &str) -> CT_Tbl {
        let grid = widths
            .iter()
            .map(|width| format!("<w:gridCol w:w=\"{width}\"/>"))
            .collect::<String>();
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:keep="urn:f375"><w:body><w:tbl><w:tblGrid>{grid}</w:tblGrid><w:tr w:rsidR="12345678">{children}</w:tr></w:tbl></w:body></w:document>"#
        );
        let parsed = rdocx_oxml::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(table) =
            std::sync::Arc::unwrap_or_clone(parsed.body.content.into_iter().next().unwrap())
        else {
            panic!("F375 table premise")
        };
        *table
    }

    fn row_boundary_cell(text: &str) -> String {
        if text.is_empty() {
            "<w:tc><w:p/></w:tc>".to_owned()
        } else {
            format!("<w:tc><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>")
        }
    }

    fn row_boundary_order(row: &CT_Row) -> Vec<String> {
        use quick_xml::events::Event;
        let mut writer = quick_xml::Writer::new(Vec::new());
        row.to_xml(&mut writer).unwrap();
        let serialized = writer.into_inner();
        let mut xml = br#"<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:keep="urn:f375">"#.to_vec();
        xml.extend(serialized);
        xml.extend(b"</w:tbl>");
        let mut reader = quick_xml::NsReader::from_reader(xml.as_slice());
        let mut buffer = Vec::new();
        let mut depth = 0;
        let mut result = Vec::new();
        loop {
            let event = reader.read_event_into(&mut buffer).unwrap();
            let opens = matches!(event, Event::Start(_));
            match event {
                Event::Start(element) | Event::Empty(element) => {
                    let (namespace, local) = reader.resolver().resolve_element(element.name());
                    if depth == 2 {
                        let namespace = match namespace {
                            quick_xml::name::ResolveResult::Bound(value) => {
                                String::from_utf8(value.as_ref().to_vec()).unwrap()
                            }
                            _ => panic!("F375 emitted child must be qualified"),
                        };
                        let local = String::from_utf8(local.as_ref().to_vec()).unwrap();
                        result.push(
                            if namespace
                                == "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                            {
                                format!("w:{local}")
                            } else {
                                format!("{{{namespace}}}{local}")
                            },
                        );
                    }
                    if opens {
                        depth += 1;
                    }
                }
                Event::End(_) => {
                    depth -= 1;
                }
                Event::Eof => break,
                _ => {}
            }
            buffer.clear();
        }
        result
    }

    fn row_boundary_positions(row: &CT_Row) -> Vec<usize> {
        row.extra_xml
            .iter()
            .filter(|(position, _)| *position != usize::MAX)
            .map(|(position, _)| *position)
            .collect()
    }

    fn row_boundary_assert_raw(before: &CT_Row, after: &CT_Row) {
        assert_eq!(
            before
                .extra_xml
                .iter()
                .map(|(_, bytes)| bytes)
                .collect::<Vec<_>>(),
            after
                .extra_xml
                .iter()
                .map(|(_, bytes)| bytes)
                .collect::<Vec<_>>(),
            "F375 raw bytes/order/multiplicity"
        );
        assert_eq!(
            before
                .extra_xml
                .iter()
                .filter(|(p, _)| *p == usize::MAX)
                .collect::<Vec<_>>(),
            after
                .extra_xml
                .iter()
                .filter(|(p, _)| *p == usize::MAX)
                .collect::<Vec<_>>(),
            "F375 root sentinel"
        );
    }

    fn row_boundary_controlled_fixture(mode: &str) -> CT_Tbl {
        let raw = |id| {
            format!(
                r#"<keep:marker keep:id="{id}"><keep:child keep:value=" exact {id} "/></keep:marker>"#
            )
        };
        let control = |name| {
            format!(
                r#"<w:sdt><w:sdtPr><w:tag w:val="{name}"/><w:group/></w:sdtPr><w:sdtContent/></w:sdt>"#
            )
        };
        let groups = [
            format!("{}{}{}{}", raw(0), control("C0"), raw(1), control("C1")),
            format!("{}{}{}", raw(2), control("C2"), control("C3")),
            format!("{}{}{}{}", raw(3), control("C4"), raw(4), control("C5")),
            format!("{}{}", raw(5), control("C6")),
        ];
        let texts = match mode {
            "span" => ["A", "", "B"],
            "leading" => ["", "A", "B"],
            "trailing" => ["A", "B", ""],
            _ => panic!("finite F375 control mode"),
        };
        let children = format!(
            "{}{}{}{}{}{}{}",
            groups[0],
            row_boundary_cell(texts[0]),
            groups[1],
            row_boundary_cell(texts[1]),
            groups[2],
            row_boundary_cell(texts[2]),
            groups[3]
        );
        row_boundary_fixture(&[700, 1100, 2300], &children)
    }

    fn row_boundary_assert_setter_controls(
        row: &CT_Row,
        expected: &[(usize, usize)],
        original: &CT_Row,
    ) {
        use quick_xml::events::Event;
        assert_eq!(
            row.content_controls.len(),
            7,
            "F375 actual setter must retain all admitted controls"
        );
        assert_eq!(
            row.content_controls
                .iter()
                .map(|(position, before, _)| (*position, *before))
                .collect::<Vec<_>>(),
            expected,
            "F375 actual setter control boundaries/raw ordinals"
        );
        for (index, (_, _, control)) in row.content_controls.iter().enumerate() {
            assert_eq!(
                control, &original.content_controls[index].2,
                "F375 control payload/source order at actual setter"
            );
        }
        row_boundary_assert_raw(original, row);
        let mut writer = quick_xml::Writer::new(Vec::new());
        row.to_xml(&mut writer).unwrap();
        let mut xml = br#"<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:keep="urn:f375">"#.to_vec();
        xml.extend(writer.into_inner());
        xml.extend(b"</w:tbl>");
        let mut reader = quick_xml::NsReader::from_reader(xml.as_slice());
        let mut buffer = Vec::new();
        let mut tags = Vec::new();
        loop {
            match reader.read_event_into(&mut buffer).unwrap() {
                Event::Start(element) | Event::Empty(element) => {
                    let (namespace, local) = reader.resolver().resolve_element(element.name());
                    if local.as_ref() == b"tag"
                        && matches!(namespace, quick_xml::name::ResolveResult::Bound(value) if value.as_ref() == b"http://schemas.openxmlformats.org/wordprocessingml/2006/main")
                    {
                        for attribute in element.attributes() {
                            let attribute = attribute.unwrap();
                            let (namespace, local) =
                                reader.resolver().resolve_attribute(attribute.key);
                            if local.as_ref() == b"val"
                                && matches!(namespace, quick_xml::name::ResolveResult::Bound(value) if value.as_ref() == b"http://schemas.openxmlformats.org/wordprocessingml/2006/main")
                            {
                                tags.push(
                                    std::str::from_utf8(attribute.value.as_ref())
                                        .unwrap()
                                        .to_owned(),
                                );
                            }
                        }
                    }
                }
                Event::Eof => break,
                _ => {}
            }
            buffer.clear();
        }
        assert_eq!(
            tags,
            ["C0", "C1", "C2", "C3", "C4", "C5", "C6"],
            "F375 qualified serialized control payload/order, not helper-only success"
        );
    }

    fn row_boundary_assert_omission_properties(
        row: &CT_Row,
        expected_before: Option<u32>,
        expected_after: Option<u32>,
    ) {
        use quick_xml::events::Event;
        assert_eq!(
            (
                row.properties.as_ref().and_then(|p| p.grid_before),
                row.properties.as_ref().and_then(|p| p.grid_after),
            ),
            (expected_before, expected_after),
            "F375 actual modeled omission values"
        );
        let mut writer = quick_xml::Writer::new(Vec::new());
        row.to_xml(&mut writer).unwrap();
        let mut xml = br#"<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:keep="urn:f375">"#.to_vec();
        xml.extend(writer.into_inner());
        xml.extend(b"</w:tbl>");
        let mut reader = quick_xml::NsReader::from_reader(xml.as_slice());
        let mut buffer = Vec::new();
        let mut depth = 0;
        let mut property_children_depth = None;
        let mut properties_count = 0_usize;
        let mut before_values = Vec::new();
        let mut after_values = Vec::new();
        loop {
            let event = reader.read_event_into(&mut buffer).unwrap();
            let opens = matches!(event, Event::Start(_));
            match event {
                Event::Start(element) | Event::Empty(element) => {
                    let (namespace, local) = reader.resolver().resolve_element(element.name());
                    let word = matches!(namespace, quick_xml::name::ResolveResult::Bound(value) if value.as_ref() == b"http://schemas.openxmlformats.org/wordprocessingml/2006/main");
                    if depth == 2 && word && local.as_ref() == b"trPr" {
                        properties_count += 1;
                        if opens {
                            property_children_depth = Some(depth + 1);
                        }
                    }
                    if property_children_depth == Some(depth)
                        && word
                        && matches!(local.as_ref(), b"gridBefore" | b"gridAfter")
                    {
                        let mut values = Vec::new();
                        for attribute in element.attributes() {
                            let attribute = attribute.unwrap();
                            let (namespace, name) =
                                reader.resolver().resolve_attribute(attribute.key);
                            if name.as_ref() == b"val"
                                && matches!(namespace, quick_xml::name::ResolveResult::Bound(value) if value.as_ref() == b"http://schemas.openxmlformats.org/wordprocessingml/2006/main")
                            {
                                values.push(
                                    std::str::from_utf8(attribute.value.as_ref())
                                        .unwrap()
                                        .to_owned(),
                                );
                            }
                        }
                        assert_eq!(values.len(), 1, "F375 one qualified omission val");
                        if local.as_ref() == b"gridBefore" {
                            before_values.extend(values);
                        } else {
                            after_values.extend(values);
                        }
                    }
                    if opens {
                        depth += 1;
                    }
                }
                Event::End(_) => {
                    depth -= 1;
                    if property_children_depth == Some(depth + 1) {
                        property_children_depth = None;
                    }
                }
                Event::Eof => break,
                _ => {}
            }
            buffer.clear();
        }
        assert_eq!(
            properties_count,
            match (expected_before, expected_after) {
                (None, None) => 0_usize,
                _ => 1_usize,
            },
            "F375 emitted qualified row properties, including empty suppression"
        );
        assert_eq!(
            before_values,
            expected_before
                .into_iter()
                .map(|value| value.to_string())
                .collect::<Vec<_>>(),
            "F375 qualified serialized gridBefore value or absence"
        );
        assert_eq!(
            after_values,
            expected_after
                .into_iter()
                .map(|value| value.to_string())
                .collect::<Vec<_>>(),
            "F375 qualified serialized gridAfter value or absence"
        );
    }

    fn row_boundary_controlled_setter_roundtrip(mode: &str) {
        let mut inner = row_boundary_controlled_fixture(mode);
        let original = inner.rows[0].clone();
        row_boundary_assert_setter_controls(
            &original,
            &[(0, 1), (0, 2), (1, 1), (1, 1), (2, 1), (2, 2), (3, 1)],
            &original,
        );
        assert_eq!(
            row_boundary_positions(&original),
            [0, 0, 1, 2, 2, 3],
            "F375 controlled setter grammar/physical premise"
        );
        let styles = CT_Styles::new();
        let mut table = Table {
            inner: &mut inner,
            styles: &styles,
            default_table_style: None,
        };
        match mode {
            "span" => table.set_cell_grid_span_checked(0, 0, Some(2)).unwrap(),
            "leading" => table.set_row_grid_omissions(0, Some(1), None).unwrap(),
            "trailing" => table.set_row_grid_omissions(0, None, Some(1)).unwrap(),
            _ => unreachable!(),
        }
        let (expected, order) = match mode {
            "span" => (
                vec![(0, 1), (0, 2), (1, 1), (1, 1), (1, 2), (1, 3), (2, 1)],
                vec![
                    "M", "S", "M", "S", "T", "M", "S", "S", "M", "S", "M", "S", "T", "M", "S",
                ],
            ),
            "leading" => (
                vec![(0, 1), (0, 2), (0, 3), (0, 3), (1, 1), (1, 2), (2, 1)],
                vec![
                    "P", "M", "S", "M", "S", "M", "S", "S", "T", "M", "S", "M", "S", "T", "M", "S",
                ],
            ),
            "trailing" => (
                vec![(0, 1), (0, 2), (1, 1), (1, 1), (2, 1), (2, 2), (2, 3)],
                vec![
                    "P", "M", "S", "M", "S", "T", "M", "S", "S", "T", "M", "S", "M", "S", "M", "S",
                ],
            ),
            _ => unreachable!(),
        };
        row_boundary_assert_setter_controls(&table.inner.rows[0], &expected, &original);
        let names = |tokens: Vec<&str>| {
            tokens
                .into_iter()
                .map(|token| match token {
                    "M" => "{urn:f375}marker",
                    "S" => "w:sdt",
                    "T" => "w:tc",
                    "P" => "w:trPr",
                    _ => unreachable!(),
                })
                .collect::<Vec<_>>()
        };
        assert_eq!(
            row_boundary_order(&table.inner.rows[0]),
            names(order),
            "F375 actual setter raw/control/cell interleaving"
        );
        let (expected_before, expected_after) = match mode {
            "span" => (None, None),
            "leading" => (Some(1), None),
            "trailing" => (None, Some(1)),
            _ => unreachable!(),
        };
        row_boundary_assert_omission_properties(
            &table.inner.rows[0],
            expected_before,
            expected_after,
        );
        match mode {
            "span" => table.set_cell_grid_span_checked(0, 0, None).unwrap(),
            _ => table.set_row_grid_omissions(0, None, None).unwrap(),
        }
        let (expected, order) = match mode {
            "span" => (
                vec![(0, 1), (0, 2), (2, 1), (2, 1), (2, 2), (2, 3), (3, 1)],
                vec![
                    "M", "S", "M", "S", "T", "T", "M", "S", "S", "M", "S", "M", "S", "T", "M", "S",
                ],
            ),
            "leading" => (
                vec![(0, 1), (0, 2), (0, 3), (0, 3), (2, 1), (2, 2), (3, 1)],
                vec![
                    "M", "S", "M", "S", "M", "S", "S", "T", "T", "M", "S", "M", "S", "T", "M", "S",
                ],
            ),
            "trailing" => (
                vec![(0, 1), (0, 2), (1, 1), (1, 1), (3, 1), (3, 2), (3, 3)],
                vec![
                    "M", "S", "M", "S", "T", "M", "S", "S", "T", "T", "M", "S", "M", "S", "M", "S",
                ],
            ),
            _ => unreachable!(),
        };
        row_boundary_assert_setter_controls(&table.inner.rows[0], &expected, &original);
        assert_eq!(
            row_boundary_order(&table.inner.rows[0]),
            names(order),
            "F375 actual setter restoration insertion tie"
        );
        row_boundary_assert_omission_properties(&table.inner.rows[0], None, None);
        assert_eq!(table.inner.rows[0].cells.len(), 3);
    }

    #[test]
    fn row_boundary_span_edits_preserve_children() {
        row_boundary_controlled_setter_roundtrip("span");
        let start = r#"<w:permStart w:id="5" w:edGrp="everyone"/>"#;
        let bookmark = r#"<w:bookmarkStart w:id="7" w:name="F375"/><w:bookmarkEnd w:id="7"/>"#;
        let end = r#"<w:permEnd w:id="5"/>"#;
        for count in [1, 2] {
            let widths = if count == 1 {
                vec![700, 1100, 2300]
            } else {
                vec![700, 1100, 1700, 2300]
            };
            let children = format!(
                "{start}{}{}{bookmark}{}{end}",
                row_boundary_cell("A"),
                (0..count)
                    .map(|index| format!(
                        "<keep:boundary keep:id=\"{index}\"/>{}",
                        row_boundary_cell("")
                    ))
                    .collect::<String>(),
                row_boundary_cell("B")
            );
            let mut inner = row_boundary_fixture(&widths, &children);
            let original = inner.rows[0].clone();
            assert_eq!(
                row_boundary_positions(&original),
                [
                    vec![0],
                    (1..=count).collect::<Vec<_>>(),
                    vec![count + 1, count + 1, count + 2]
                ]
                .concat()
            );
            let survivor = original.cells.last().unwrap().clone();
            let styles = CT_Styles::new();
            let mut table = Table {
                inner: &mut inner,
                styles: &styles,
                default_table_style: None,
            };
            table
                .set_cell_grid_span_checked(0, 0, Some((count + 1) as u32))
                .unwrap();
            let row = &table.inner.rows[0];
            assert_eq!(row.cells.len(), 2);
            assert_eq!(row.cells[1], survivor);
            assert_eq!(
                row.cells[0].content, original.cells[0].content,
                "F375 origin payload exact"
            );
            assert_eq!(
                row_boundary_order(row),
                [
                    vec!["w:permStart", "w:tc"],
                    vec!["{urn:f375}boundary"; count],
                    vec!["w:bookmarkStart", "w:bookmarkEnd", "w:tc", "w:permEnd"]
                ]
                .concat(),
                "F375 qualified serialized span sequence"
            );
            row_boundary_assert_raw(&original, row);
            assert_eq!(
                row_boundary_positions(row),
                [vec![0], vec![1; count + 2], vec![2]].concat(),
                "F375 span growth boundaries"
            );
            assert_eq!(
                row.cells[0].properties.as_ref().unwrap().width,
                Some(CT_TblWidth::dxa(widths[..count + 1].iter().sum()))
            );
            table.set_cell_grid_span_checked(0, 0, None).unwrap();
            let row = &table.inner.rows[0];
            assert_eq!(row.cells.len(), count + 2);
            assert_eq!(row.cells.last().unwrap(), &survivor);
            assert_eq!(
                row_boundary_positions(row),
                [vec![0], vec![count + 1; count + 2], vec![count + 2]].concat(),
                "F375 narrowing inserts before following children"
            );
            row_boundary_assert_raw(&original, row);
            for (index, &width) in widths.iter().enumerate().take(count + 1).skip(1) {
                assert_eq!(
                    row.cells[index].content,
                    vec![CellContent::Paragraph(CT_P::new())],
                    "F375 restored cells are actually empty"
                );
                assert_eq!(
                    row.cells[index].properties.as_ref().unwrap().width,
                    Some(CT_TblWidth::dxa(width))
                );
            }
        }
    }

    #[test]
    fn row_boundary_omissions_preserve_children() {
        row_boundary_controlled_setter_roundtrip("leading");
        row_boundary_controlled_setter_roundtrip("trailing");
        for leading in [true, false] {
            for count in [1, 2] {
                let widths = [700, 1100, 1700, 2300];
                let mark = r#"<w:bookmarkStart w:id="7" w:name="F375"/><w:bookmarkEnd w:id="7"/>"#;
                let terminal = r#"<w:permStart w:id="5" w:edGrp="everyone"/><w:permEnd w:id="5"/>"#;
                let cells = if leading {
                    format!(
                        "{}{}",
                        row_boundary_cell("").repeat(count),
                        ["A", "B", "C"]
                            .iter()
                            .take(4 - count)
                            .map(|value| row_boundary_cell(value))
                            .collect::<String>()
                    )
                } else {
                    format!(
                        "{}{}",
                        ["A", "B", "C"]
                            .iter()
                            .take(4 - count)
                            .map(|value| row_boundary_cell(value))
                            .collect::<String>(),
                        row_boundary_cell("").repeat(count)
                    )
                };
                let children = format!("{mark}{cells}{terminal}");
                let mut inner = row_boundary_fixture(&widths, &children);
                let original = inner.rows[0].clone();
                assert_eq!(row_boundary_positions(&original), vec![0, 0, 4, 4]);
                let styles = CT_Styles::new();
                let mut table = Table {
                    inner: &mut inner,
                    styles: &styles,
                    default_table_style: None,
                };
                table
                    .set_row_grid_omissions(
                        0,
                        leading.then_some(count as u32),
                        (!leading).then_some(count as u32),
                    )
                    .unwrap();
                assert_eq!(
                    table.inner.rows[0].cells.as_slice(),
                    if leading {
                        &original.cells[count..]
                    } else {
                        &original.cells[..4 - count]
                    },
                    "F375 surviving omission cells keep exact physical order/payload"
                );
                row_boundary_assert_raw(&original, &table.inner.rows[0]);
                assert_eq!(
                    row_boundary_positions(&table.inner.rows[0]),
                    vec![0, 0, 4 - count, 4 - count],
                    "F375 omission terminal and leading boundaries"
                );
                table.set_row_grid_omissions(0, Some(0), Some(0)).unwrap();
                let row = &table.inner.rows[0];
                assert_eq!(row.cells.len(), 4);
                assert_eq!(
                    row_boundary_positions(row),
                    vec![0, 0, 4, 4],
                    "F375 restoration tie"
                );
                assert_eq!(row.properties.as_ref().unwrap().grid_before, Some(0));
                assert_eq!(row.properties.as_ref().unwrap().grid_after, Some(0));
                row_boundary_assert_raw(&original, row);
                let restored = if leading { 0..count } else { 4 - count..4 };
                for index in restored {
                    assert_eq!(
                        row.cells[index].properties.as_ref().unwrap().width,
                        Some(CT_TblWidth::dxa(widths[index]))
                    );
                }
            }
        }
    }

    #[test]
    fn row_boundary_helpers_preserve_control_order() {
        let control = |name| {
            format!(
                r#"<w:sdt><w:sdtPr><w:tag w:val="{name}"/><w:group/></w:sdtPr><w:sdtContent/></w:sdt>"#
            )
        };
        let raw = |id| {
            format!(
                r#"<keep:bookmarkEnd xmlns:keep="urn:f375" keep:id="{id}"><keep:nested keep:flag=" exact "/></keep:bookmarkEnd>"#
            )
        };
        let children = format!(
            "{}{}{}{}{}{}{}{}{}{}{}{}",
            raw(10),
            control("L0"),
            control("L0x"),
            raw(11),
            control("L1"),
            row_boundary_cell(""),
            raw(20),
            control("R0"),
            control("R0x"),
            raw(21),
            control("R1"),
            row_boundary_cell("")
        );
        let mut table = row_boundary_fixture(&[700, 1100], &children);
        let row = &mut table.rows[0];
        assert_eq!(row.content_controls.len(), 6, "F375 parsed control premise");
        let left = row
            .extra_xml
            .iter()
            .filter(|(p, _)| *p == 0)
            .cloned()
            .collect::<Vec<_>>();
        let right = row
            .extra_xml
            .iter()
            .filter(|(p, _)| *p == 1)
            .cloned()
            .collect::<Vec<_>>();
        assert_eq!((left.len(), right.len()), (2, 2));
        let controls = row.content_controls.clone();
        let root = row
            .extra_xml
            .iter()
            .filter(|(p, _)| *p == usize::MAX)
            .cloned()
            .collect::<Vec<_>>();
        row.extra_xml = [
            vec![
                left[0].clone(),
                right[0].clone(),
                left[1].clone(),
                right[1].clone(),
            ],
            root.clone(),
        ]
        .concat();
        row.content_controls = vec![
            controls[0].clone(),
            controls[3].clone(),
            controls[1].clone(),
            controls[4].clone(),
            controls[2].clone(),
            controls[5].clone(),
        ];
        remove_row_cell(row, 0);
        assert_eq!(row_boundary_positions(row), vec![0, 0, 0, 0]);
        assert_eq!(
            row.extra_xml
                .iter()
                .filter(|(p, _)| *p != usize::MAX)
                .map(|(_, raw)| raw)
                .collect::<Vec<_>>(),
            vec![&left[0].1, &left[1].1, &right[0].1, &right[1].1],
            "F375 coalescing uses boundary sequence, not interleaved storage"
        );
        for (index, (position, raw_before, content)) in row.content_controls.iter().enumerate() {
            assert_eq!(
                (*position, *raw_before),
                (0, [1, 1, 2, 3, 3, 4][index]),
                "F375 right ordinals include left raw count"
            );
            assert_eq!(content, &controls[index].2);
        }
        assert_eq!(
            row.extra_xml
                .iter()
                .filter(|(p, _)| *p == usize::MAX)
                .cloned()
                .collect::<Vec<_>>(),
            root
        );
        assert_eq!(
            row_boundary_order(row),
            vec![
                "{urn:f375}bookmarkEnd",
                "w:sdt",
                "w:sdt",
                "{urn:f375}bookmarkEnd",
                "w:sdt",
                "{urn:f375}bookmarkEnd",
                "w:sdt",
                "w:sdt",
                "{urn:f375}bookmarkEnd",
                "w:sdt",
                "w:tc"
            ],
            "F375 serialized control/raw interleaving"
        );
        let boundary = row.extra_xml.clone();
        insert_row_cell(row, 0, empty_grid_cell(700), false);
        assert_eq!(
            row.extra_xml, boundary,
            "F375 old after-children insertion tie"
        );
        let mut empty = CT_Row::new();
        empty.extra_xml.push((0, raw(99).into_bytes()));
        let mut before_children = empty.clone();
        insert_row_cell(&mut empty, 0, empty_grid_cell(700), false);
        assert_eq!(row_boundary_positions(&empty), vec![0]);
        insert_row_cell(&mut before_children, 0, empty_grid_cell(700), true);
        assert_eq!(row_boundary_positions(&before_children), vec![1]);
        assert_eq!(before_children.extra_xml[0].1, raw(99).into_bytes());
    }

    #[test]
    fn row_boundary_edits_refuse_atomically() {
        for leading in [true, false] {
            let children = if leading {
                format!(
                    "{}{}{}",
                    row_boundary_cell(""),
                    row_boundary_cell(" "),
                    row_boundary_cell("A")
                )
            } else {
                format!(
                    "{}{}{}",
                    row_boundary_cell("A"),
                    row_boundary_cell(" "),
                    row_boundary_cell("")
                )
            };
            let mut inner = row_boundary_fixture(&[700, 1100, 1700], &children);
            let original = inner.clone();
            let styles = CT_Styles::new();
            let mut table = Table {
                inner: &mut inner,
                styles: &styles,
                default_table_style: None,
            };
            let error = table
                .set_row_grid_omissions(0, leading.then_some(2), (!leading).then_some(2))
                .unwrap_err();
            assert_eq!(
                error.to_string(),
                if leading {
                    "table row cannot omit a nonempty leading cell"
                } else {
                    "table row cannot omit a nonempty trailing cell"
                }
            );
            assert_eq!(*table.inner, original);
        }
        let children = format!(
            "{}{}{}",
            row_boundary_cell("A"),
            row_boundary_cell(""),
            row_boundary_cell(" ")
        );
        let mut inner = row_boundary_fixture(&[700, 1100, 1700], &children);
        let original = inner.clone();
        let styles = CT_Styles::new();
        let mut table = Table {
            inner: &mut inner,
            styles: &styles,
            default_table_style: None,
        };
        assert_eq!(
            table
                .set_cell_grid_span_checked(0, 0, Some(3))
                .unwrap_err()
                .to_string(),
            "horizontal merge cannot consume a nonempty cell"
        );
        assert_eq!(*table.inner, original);
        assert_eq!(
            table
                .set_cell_grid_span_checked(99, 99, Some(0))
                .unwrap_err()
                .to_string(),
            "table cell grid span must be positive"
        );
        assert_eq!(*table.inner, original);
    }
    // F375 TESTS-ONLY END.

    use super::*;
    use rdocx_oxml::shared::ST_Border;
    use rdocx_oxml::table::{CT_Row, CT_TblGrid, CT_TblGridCol, CT_TblLook};
    use rdocx_oxml::units::Twips;

    #[test]
    fn reader_exposes_table_row_and_cell_completeness_facts() {
        let border = CT_BorderEdge::new(ST_Border::Single);
        let mut inner = CT_Tbl::new();
        inner.extra_xml.push((0, b"<w:custom/>".to_vec()));
        inner.grid = Some(CT_TblGrid {
            extra_xml: vec![b"<w:customGrid/>".to_vec()],
            ..Default::default()
        });
        inner.properties = Some(CT_TblPr {
            width: Some(CT_TblWidth::dxa(1_000)),
            borders: Some(CT_TblBorders {
                top: Some(border.clone()),
                extra_xml: vec![b"<w:diagonalDown/>".to_vec()],
                ..Default::default()
            }),
            shading: Some(CT_Shd {
                val: "clear".to_owned(),
                color: None,
                fill: Some("FFFFFF".to_owned()),
                ..Default::default()
            }),
            layout: Some("fixed".to_owned()),
            cell_margin: Some(CT_TblCellMar::default()),
            indent: Some(CT_TblWidth::dxa(100)),
            look: Some(CT_TblLook::default()),
            extra_xml: vec![(3, br#"<ext:span xmlns:ext="urn:producer"/>"#.to_vec())],
            ..Default::default()
        });

        let mut row = CT_Row::new();
        row.extra_xml.push((0, b"<w:customRow/>".to_vec()));
        row.properties = Some(CT_TrPr {
            height: Some(Twips(240)),
            grid_before: Some(1),
            grid_after: Some(2),
            extra_xml: vec![(1, br#"<w:divId w:val="1"/>"#.to_vec())],
            ..Default::default()
        });

        let mut cell = CT_Tc::new();
        cell.properties = Some(CT_TcPr {
            width: Some(CT_TblWidth::dxa(1_000)),
            h_merge: Some("restart".to_owned()),
            v_merge: Some(VMerge::Restart),
            borders: Some(CT_TblBorders {
                top: Some(border),
                extra_xml: vec![b"<w:diagonalDown/>".to_vec()],
                ..Default::default()
            }),
            shading: Some(CT_Shd {
                val: "clear".to_owned(),
                color: None,
                fill: Some("FFFFFF".to_owned()),
                ..Default::default()
            }),
            no_wrap: Some(true),
            cell_margin: Some(CT_TblCellMar::default()),
            text_direction: Some("btLr".to_owned()),
            cnf_style: Some("100000000000".to_owned()),
            extra_xml: vec![(0, b"<w:fitText/>".to_vec())],
            ..Default::default()
        });
        row.cells.push(cell);
        inner.rows.push(row);

        let table = TableRef { inner: &inner };
        assert!(table.has_unsupported_content());
        assert!(table.has_unmodeled_properties());
        assert!(table.has_width());
        assert!(table.has_borders());
        assert!(table.has_shading());
        assert!(table.has_layout());
        assert!(table.has_cell_margins());
        assert!(table.has_indent());
        assert!(table.has_style_look());

        let row = table.row(0).expect("table row");
        assert!(row.has_unsupported_content());
        assert!(row.has_unmodeled_properties());
        assert!(row.has_formatting());
        assert_eq!(row.grid_before(), Some(1));
        assert_eq!(row.grid_after(), Some(2));

        let cell = row.cell(0).expect("table cell");
        assert!(cell.has_unmodeled_properties());
        assert!(cell.has_horizontal_merge());
        assert!(matches!(cell.v_merge(), Some(VMerge::Restart)));
        assert!(cell.has_width());
        assert!(cell.has_borders());
        assert!(cell.has_shading());
        assert!(cell.has_wrapping_formatting());
        assert!(cell.has_cell_margins());
        assert!(cell.has_text_direction());
        assert!(cell.has_conditional_formatting());
    }

    #[test]
    fn row_formatting_reports_header_and_grid_offset_facts() {
        for properties in [
            CT_TrPr {
                header: Some(true),
                ..Default::default()
            },
            CT_TrPr {
                grid_before: Some(1),
                ..Default::default()
            },
            CT_TrPr {
                grid_after: Some(1),
                ..Default::default()
            },
        ] {
            let mut row = CT_Row::new();
            row.properties = Some(properties);
            assert!(RowRef { inner: &row }.has_formatting());
        }
    }

    #[test]
    fn table_ref_reports_preserved_grid_change() {
        let historical = br#"<w:tblGridChange w:id="4"><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid></w:tblGridChange>"#;
        let mut document = crate::Document::new();
        {
            let table = document.add_table(1, 1);
            table.inner.grid.as_mut().unwrap().grid_change_xml = Some(historical.to_vec());
        }

        let package = document.to_bytes().expect("table package saves");
        let reopened = crate::Document::from_bytes(&package).expect("table package reopens");

        assert!(reopened.table(0).unwrap().has_grid_change());
        assert_eq!(
            reopened
                .table(0)
                .unwrap()
                .inner
                .grid
                .as_ref()
                .unwrap()
                .grid_change_xml
                .as_deref(),
            Some(historical.as_slice())
        );
    }

    #[test]
    fn table_column_width_updates_grid_table_and_spanning_cells() {
        let mut inner = CT_Tbl::new();
        inner.grid = Some(CT_TblGrid {
            columns: vec![
                CT_TblGridCol {
                    width: Twips(1_000),
                },
                CT_TblGridCol {
                    width: Twips(2_000),
                },
                CT_TblGridCol {
                    width: Twips(3_000),
                },
            ],
            ..Default::default()
        });
        let mut row = CT_Row::new();
        let mut spanning_cell = CT_Tc::new();
        spanning_cell.properties = Some(CT_TcPr {
            grid_span: Some(2),
            ..CT_TcPr::default()
        });
        row.cells.push(spanning_cell);
        row.cells.push(CT_Tc::new());
        inner.rows.push(row);

        let styles = CT_Styles::new();
        let mut table = Table {
            inner: &mut inner,
            styles: &styles,
            default_table_style: None,
        };
        assert!(table.set_column_width(1, Length::twips(4_000)));

        let properties = table.inner.properties.as_ref().unwrap();
        assert_eq!(properties.width, Some(CT_TblWidth::dxa(8_000)));
        let first_cell = &table.inner.rows[0].cells[0];
        assert_eq!(
            first_cell.properties.as_ref().unwrap().width,
            Some(CT_TblWidth::dxa(5_000))
        );
    }

    #[test]
    fn table_column_width_rejects_negative_geometry_without_mutation() {
        let mut inner = CT_Tbl::new();
        inner.grid = Some(CT_TblGrid {
            columns: vec![
                CT_TblGridCol {
                    width: Twips(1_000),
                },
                CT_TblGridCol {
                    width: Twips(2_000),
                },
            ],
            ..Default::default()
        });
        inner.properties = Some(CT_TblPr {
            width: Some(CT_TblWidth::dxa(3_000)),
            ..CT_TblPr::default()
        });
        let before = inner.clone();

        let styles = CT_Styles::new();
        let mut table = Table {
            inner: &mut inner,
            styles: &styles,
            default_table_style: None,
        };
        assert!(!table.set_column_width(0, Length::twips(-1)));
        assert_eq!(*table.inner, before);
    }

    #[test]
    fn checked_grid_omission_rejects_malformed_existing_topology_without_mutation() {
        let mut inner = CT_Tbl::new();
        inner.grid = Some(CT_TblGrid {
            columns: vec![
                CT_TblGridCol {
                    width: Twips(1_000),
                },
                CT_TblGridCol {
                    width: Twips(1_000),
                },
            ],
            ..Default::default()
        });
        let mut row = CT_Row::new();
        row.properties = Some(CT_TrPr {
            grid_after: Some(3),
            ..Default::default()
        });
        row.cells.push(CT_Tc::new());
        inner.rows.push(row);
        let before = inner.clone();

        let styles = CT_Styles::new();
        let mut table = Table {
            inner: &mut inner,
            styles: &styles,
            default_table_style: None,
        };
        assert!(table.set_row_grid_omissions(0, None, None).is_err());
        assert_eq!(*table.inner, before);
    }

    fn issue432_paragraph(xml: &str) -> CT_P {
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>{xml}</w:body></w:document>"#
        );
        let document = rdocx_oxml::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Paragraph(paragraph) =
            std::sync::Arc::unwrap_or_clone(document.body.content.into_iter().next().unwrap())
        else {
            panic!("paragraph fixture")
        };
        *paragraph
    }

    fn fx293_formatted_source(combined: bool) -> crate::Document {
        let mut document = crate::Document::new();
        let mut table = document.add_table(1, 3);
        table.set_style("TableGrid");
        table
            .cell(0, 0)
            .unwrap()
            .set_text(if combined { " Total" } else { "Total" });
        table.cell(0, 2).unwrap().set_text("untouched");
        table
            .cell(0, 0)
            .unwrap()
            .paragraph_mut(0)
            .unwrap()
            .set_alignment(crate::paragraph::Alignment::Center);
        let mut cell = table.cell(0, 1).unwrap();
        let mut paragraph = cell.paragraph_mut(0).unwrap();
        paragraph.set_alignment(crate::paragraph::Alignment::Right);
        if combined {
            paragraph.set_space_before(Length::twips(120));
            paragraph.set_indent_left(Length::twips(240));
            paragraph.set_keep_with_next(true);
            paragraph.set_right_to_left(true);
            paragraph.mark().set_bold(true);
        }
        drop(paragraph);
        document
    }

    fn fx293_compare_public_span_and_merge(combined: bool) {
        let mut source = fx293_formatted_source(combined);
        let bytes = source.to_bytes().unwrap();
        let mut merged = crate::Document::from_bytes(&bytes).unwrap();
        let before = merged.table(0).unwrap().inner.clone();
        let [CellContent::Paragraph(empty)] = before.rows[0].cells[1].content.as_slice() else {
            panic!("one paragraph")
        };
        assert!(empty.runs.is_empty());
        assert_eq!(empty.properties.as_ref().unwrap().jc, Some(ST_Jc::Right));
        if combined {
            let properties = empty.properties.as_ref().unwrap();
            assert_eq!(properties.space_before, Some(oxml_core::units::Twips(120)));
            assert_eq!(properties.ind_left, Some(oxml_core::units::Twips(240)));
            assert_eq!(properties.keep_next, Some(true));
            assert_eq!(properties.bidi, Some(true));
            assert_eq!(properties.rpr.as_ref().unwrap().bold, Some(true));
        }
        assert_eq!(
            merged
                .table_mut(0)
                .unwrap()
                .merge_cells((0, 0), (0, 1))
                .unwrap(),
            (0, 0)
        );
        let expected = merged.table(0).unwrap().inner.clone();
        assert_eq!(expected.rows[0].cells.len(), 2);
        assert_eq!(
            expected.rows[0].cells[0].content,
            before.rows[0].cells[0].content
        );
        assert_eq!(expected.rows[0].cells[1], before.rows[0].cells[2]);
        let expected_width = before.grid.as_ref().unwrap().columns[..2]
            .iter()
            .map(|c| c.width.0)
            .sum::<i32>();
        assert_eq!(
            expected.rows[0].cells[0].properties.as_ref().unwrap().width,
            Some(CT_TblWidth::dxa(expected_width))
        );
        let reopened_merge = crate::Document::from_bytes(&merged.to_bytes().unwrap()).unwrap();
        assert_eq!(
            reopened_merge.table(0).unwrap().cell(0, 0).unwrap().text(),
            if combined { " Total" } else { "Total" }
        );
        eprintln!("F293 same-byte merge and zero-run formatting setup PASS combined={combined}");
        let mut spanned = crate::Document::from_bytes(&bytes).unwrap();
        let result = spanned
            .table_mut(0)
            .unwrap()
            .set_cell_grid_span_checked(0, 0, Some(2));
        if let Err(error) = &result {
            assert_eq!(
                error.to_string(),
                "horizontal merge cannot consume a nonempty cell"
            );
            assert_eq!(spanned.to_bytes().unwrap(), bytes);
        }
        assert!(
            result.is_ok(),
            "formatted-only public span must agree with successful same-byte merge: {result:?}"
        );
        assert_eq!(spanned.table(0).unwrap().inner, &expected);
        let saved = spanned.to_bytes().unwrap();
        let reopened = crate::Document::from_bytes(&saved).unwrap();
        assert_eq!(
            reopened.table(0).unwrap().inner,
            reopened_merge.table(0).unwrap().inner
        );
        assert_eq!(source.to_bytes().unwrap(), bytes);
    }

    #[test]
    fn fx293_grid_span_accepts_the_reported_right_aligned_empty_cell() {
        fx293_compare_public_span_and_merge(false);
    }

    #[test]
    fn fx293_grid_span_accepts_combined_direct_format_without_trimming_origin() {
        fx293_compare_public_span_and_merge(true);
    }

    #[test]
    fn fx293_partial_consumption_and_both_omissions_remain_atomic() {
        let mut source = fx293_formatted_source(true);
        source
            .table_mut(0)
            .unwrap()
            .cell(0, 2)
            .unwrap()
            .set_text(" ");
        let before = source.to_bytes().unwrap();
        let model = source.table(0).unwrap().inner.clone();
        let error = source
            .table_mut(0)
            .unwrap()
            .set_cell_grid_span_checked(0, 0, Some(3))
            .unwrap_err();
        assert_eq!(
            error.to_string(),
            "horizontal merge cannot consume a nonempty cell"
        );
        assert_eq!(source.table(0).unwrap().inner, &model);
        assert_eq!(source.to_bytes().unwrap(), before);
        for leading in [true, false] {
            let mut source = crate::Document::new();
            let mut table = source.add_table(1, 3);
            let edge = if leading { 0 } else { 2 };
            table
                .cell(0, edge)
                .unwrap()
                .paragraph_mut(0)
                .unwrap()
                .set_alignment(crate::paragraph::Alignment::Right);
            let model = table.inner.clone();
            let error = table
                .set_row_grid_omissions(0, leading.then_some(1), (!leading).then_some(1))
                .unwrap_err();
            assert_eq!(
                error.to_string(),
                if leading {
                    "table row cannot omit a nonempty leading cell"
                } else {
                    "table row cannot omit a nonempty trailing cell"
                }
            );
            assert_eq!(*table.inner, model);
        }
    }

    #[test]
    fn fx293_grid_span_keeps_semantic_opaque_and_nontext_payloads() {
        let fragments = [
            r#"<w:pPr><w:numPr><w:numId w:val="7"/></w:numPr></w:pPr>"#,
            r#"<w:pPr><w:pStyle w:val="Normal"/></w:pPr>"#,
            r#"<w:pPr><w:pPrChange w:id="1" w:author="A"><w:pPr/></w:pPrChange></w:pPr>"#,
            r#"<w:pPr><x:keep xmlns:x="urn:opaque" flag="unchanged"/></w:pPr>"#,
            r#"<w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr>"#,
            r#"<w:pPr><w:pBdr><w:top w:val="single"/></w:pBdr></w:pPr>"#,
            r#"<w:r><w:rPr><w:b/></w:rPr></w:r>"#,
            r#"<w:r><w:t xml:space="preserve"> </w:t></w:r>"#,
            r#"<w:r><w:tab/><w:br/><w:fldChar w:fldCharType="begin"/></w:r>"#,
            r#"<w:bookmarkStart w:id="1" w:name="kept"/><w:bookmarkEnd w:id="1"/>"#,
            r#"<w:commentRangeStart w:id="1"/><w:commentRangeEnd w:id="1"/>"#,
            r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#,
            r#"<w:ins w:id="1" w:author="A"><w:r><w:t>kept</w:t></w:r></w:ins>"#,
            r#"<w:sdt><w:sdtPr/><w:sdtContent/></w:sdt>"#,
            r#"<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>"#,
            r#"<x:keep xmlns:x="urn:opaque" flag="unchanged"/>"#,
        ];
        let mut contents = fragments
            .iter()
            .map(|fragment| {
                vec![CellContent::Paragraph(issue432_paragraph(&format!(
                    "<w:p>{fragment}</w:p>"
                )))]
            })
            .collect::<Vec<_>>();
        contents.push(vec![
            CellContent::Paragraph(CT_P::new()),
            CellContent::Paragraph(CT_P::new()),
        ]);
        contents.push(vec![
            CellContent::Table(CT_Tbl::new()),
            CellContent::Paragraph(CT_P::new()),
        ]);
        for content in contents {
            let mut document = crate::Document::new();
            let mut table = document.add_table(1, 3);
            table.cell(0, 0).unwrap().set_text("Total");
            table.inner.rows[0].cells[1].content = content;
            let before = table.inner.clone();
            let error = table.set_cell_grid_span_checked(0, 0, Some(2)).unwrap_err();
            assert_eq!(
                error.to_string(),
                "horizontal merge cannot consume a nonempty cell"
            );
            assert_eq!(*table.inner, before);
        }
        // Merge retains the full numbered paragraph under its own context policy.
        let mut document = crate::Document::new();
        let mut table = document.add_table(1, 2);
        table.cell(0, 0).unwrap().set_text("Total");
        table.inner.rows[0].cells[1].content = vec![CellContent::Paragraph(issue432_paragraph(
            &format!("<w:p>{}</w:p>", fragments[0]),
        ))];
        let expected = [
            table.inner.rows[0].cells[0].content.clone(),
            table.inner.rows[0].cells[1].content.clone(),
        ]
        .concat();
        assert_eq!(expected.len(), 2);
        let CellContent::Paragraph(numbered) = &expected[1] else {
            panic!("actual numbered paragraph before merge")
        };
        assert_eq!(numbered.properties.as_ref().unwrap().num_id, Some(7));
        table.merge_cells((0, 0), (0, 1)).unwrap();
        assert_eq!(table.inner.rows[0].cells[0].content, expected);
        assert_eq!(table.cell(0, 0).unwrap().text(), "Total\n");
        assert_eq!(table.cell(0, 0).unwrap().paragraph_count(), 2);
    }

    #[test]
    fn fx293_grid_span_qualifies_typed_nested_values_but_not_source_tokens() {
        use oxml_core::Twips;
        use rdocx_oxml::shared::{ST_Border, ST_TabJc};
        for populated in [false, true] {
            let mut properties = CT_PPr::default();
            let edge = CT_BorderEdge::new(ST_Border::Single);
            properties.shading = Some(Box::new(CT_Shd::default()));
            properties.borders = Some(Box::new(CT_PBdr::default()));
            properties.tabs = Some(CT_Tabs { tabs: Vec::new() });
            properties.rpr = Some(CT_RPr {
                shading: Some(Box::new(CT_Shd::default())),
                border: Some(Box::new(edge.clone())),
                ..Default::default()
            });
            if populated {
                properties.borders.as_mut().unwrap().top = Some(edge);
                properties
                    .tabs
                    .as_mut()
                    .unwrap()
                    .tabs
                    .push(CT_TabStop::new(ST_TabJc::Left, Twips(720)));
            }
            let mut document = crate::Document::new();
            let mut table = document.add_table(1, 3);
            table.cell(0, 0).unwrap().set_text(" Total");
            let origin = table.inner.rows[0].cells[0].clone();
            let mut paragraph = issue432_paragraph(r#"<w:p w:rsidR="12345678"/>"#);
            paragraph.properties = Some(properties.clone());
            table.inner.rows[0].cells[1].content = vec![CellContent::Paragraph(paragraph)];
            table.set_cell_grid_span_checked(0, 0, Some(2)).unwrap();
            assert_eq!(table.inner.rows[0].cells[0].content, origin.content);
            for excluded in [
                "tab-token",
                "border-source",
                "border-extra",
                "shading-extra",
                "mark-style",
                "mark-opaque",
            ] {
                let mut properties = properties.clone();
                match excluded {
                    "tab-token" => {
                        let mut stop = CT_TabStop::new(ST_TabJc::Left, Twips(720));
                        let ordinary = stop.clone();
                        stop.source_occurrence = Some(0);
                        assert_eq!(stop, ordinary, "provenance omitted by semantic Eq");
                        properties.tabs = Some(CT_Tabs { tabs: vec![stop] });
                    }
                    "border-source" => {
                        properties
                            .rpr
                            .as_mut()
                            .unwrap()
                            .border
                            .as_mut()
                            .unwrap()
                            .source_xml = Some(b"<w:bdr/>".to_vec())
                    }
                    "border-extra" => properties
                        .rpr
                        .as_mut()
                        .unwrap()
                        .border
                        .as_mut()
                        .unwrap()
                        .extra_attributes
                        .push(("x:flag".into(), "kept".into())),
                    "shading-extra" => properties
                        .shading
                        .as_mut()
                        .unwrap()
                        .extra_attributes
                        .push(("x:flag".into(), "kept".into())),
                    "mark-style" => {
                        properties.rpr.as_mut().unwrap().style_id =
                            Some("DefaultParagraphFont".into())
                    }
                    "mark-opaque" => properties
                        .rpr
                        .as_mut()
                        .unwrap()
                        .revision_xml
                        .push(b"<x:keep/>".to_vec()),
                    _ => unreachable!(),
                }
                let mut document = crate::Document::new();
                let mut table = document.add_table(1, 3);
                table.inner.rows[0].cells[1].content = vec![CellContent::Paragraph(CT_P {
                    properties: Some(properties),
                    ..CT_P::new()
                })];
                let before = table.inner.clone();
                assert_eq!(
                    table
                        .set_cell_grid_span_checked(0, 0, Some(2))
                        .unwrap_err()
                        .to_string(),
                    "horizontal merge cannot consume a nonempty cell",
                    "{excluded}"
                );
                assert_eq!(*table.inner, before, "{excluded}");
            }
        }
        for metadata in ["shading", "raw-cell", "raw-properties"] {
            let mut document = crate::Document::new();
            let mut table = document.add_table(1, 3);
            let cell = &mut table.inner.rows[0].cells[1];
            match metadata {
                "shading" => {
                    cell.properties.get_or_insert_with(CT_TcPr::default).shading =
                        Some(CT_Shd::default())
                }
                "raw-cell" => cell.extra_xml.push((0, b"<x:keep/>".to_vec())),
                "raw-properties" => cell
                    .properties
                    .get_or_insert_with(CT_TcPr::default)
                    .extra_xml
                    .push((0, b"<x:keep/>".to_vec())),
                _ => unreachable!(),
            }
            let before = table.inner.clone();
            assert!(table.set_cell_grid_span_checked(0, 0, Some(2)).is_err());
            assert_eq!(*table.inner, before);
        }
    }

    fn f376_merge_pair(
        first: &CT_P,
        second: &CT_P,
        vertical: bool,
        reverse: bool,
    ) -> (Vec<CellContent>, Vec<CellContent>, [CT_P; 2]) {
        let mut document = crate::Document::new();
        let actual;
        let inputs;
        {
            let table =
                document.add_table(if vertical { 2 } else { 1 }, if vertical { 1 } else { 2 });
            let last = if vertical { (1, 0) } else { (0, 1) };
            table.inner.rows[0].cells[0].content = vec![CellContent::Paragraph(first.clone())];
            table.inner.rows[last.0].cells[last.1].content =
                vec![CellContent::Paragraph(second.clone())];
        }
        let input_bytes = document.to_bytes().unwrap();
        document = crate::Document::from_bytes(&input_bytes).unwrap();
        {
            let mut table = document.table_mut(0).unwrap();
            let last = if vertical { (1, 0) } else { (0, 1) };
            let [CellContent::Paragraph(first_input)] =
                table.inner.rows[0].cells[0].content.as_slice()
            else {
                panic!("F376 first whole-input paragraph premise");
            };
            let [CellContent::Paragraph(second_input)] =
                table.inner.rows[last.0].cells[last.1].content.as_slice()
            else {
                panic!("F376 second whole-input paragraph premise");
            };
            inputs = [first_input.clone(), second_input.clone()];
            let endpoints = if reverse {
                (last, (0, 0))
            } else {
                ((0, 0), last)
            };
            assert_eq!(table.merge_cells(endpoints.0, endpoints.1).unwrap(), (0, 0));
            actual = table.inner.rows[0].cells[0].content.clone();
            if vertical {
                assert_eq!(
                    table.inner.rows[1].cells[0].content,
                    [CellContent::Paragraph(CT_P::new())]
                );
                assert_eq!(
                    table.inner.rows[0].cells[0]
                        .properties
                        .as_ref()
                        .unwrap()
                        .v_merge,
                    Some(VMerge::Restart)
                );
                assert_eq!(
                    table.inner.rows[1].cells[0]
                        .properties
                        .as_ref()
                        .unwrap()
                        .v_merge,
                    Some(VMerge::Continue)
                );
            } else {
                assert_eq!(table.inner.rows[0].cells.len(), 1);
                assert_eq!(
                    table.inner.rows[0].cells[0]
                        .properties
                        .as_ref()
                        .unwrap()
                        .grid_span,
                    Some(2)
                );
            }
        }
        let saved = document.to_bytes().unwrap();
        let reopened = crate::Document::from_bytes(&saved).unwrap();
        let after_reopen = reopened.table(0).unwrap().inner.rows[0].cells[0]
            .content
            .clone();
        (actual, after_reopen, inputs)
    }

    fn f376_semantic_merge_rows(label: &str, semantic: &CT_P) -> Vec<String> {
        assert!(semantic.runs.is_empty(), "{label} semantic-only premise");
        assert!(
            !ordinary_grid_paragraph_properties(semantic.properties.as_ref().unwrap()),
            "{label} actual finite semantic/source premise"
        );
        let total = issue432_paragraph("<w:p><w:r><w:t>Total</w:t></w:r></w:p>");
        let blank = CT_P::new();
        let mut failures = Vec::new();
        for (mode, origin, vertical, reverse, all_empty) in [
            ("origin-mixed-across", true, false, false, false),
            ("nonorigin-all-empty-down", false, true, false, true),
            ("nonorigin-mixed-down-reversed", false, true, true, false),
            ("origin-all-empty-across-reversed", true, false, true, true),
        ] {
            let other = if all_empty { &blank } else { &total };
            let (first, second) = if origin {
                (semantic, other)
            } else {
                (other, semantic)
            };
            let (actual, reopened, inputs) = f376_merge_pair(first, second, vertical, reverse);
            let semantic_input = &inputs[usize::from(!origin)];
            assert!(
                semantic_input.runs.is_empty(),
                "{label}/{mode} normalized semantic-only premise"
            );
            assert!(
                !ordinary_grid_paragraph_properties(semantic_input.properties.as_ref().unwrap()),
                "{label}/{mode} normalized semantic/source premise"
            );
            let expected = if all_empty {
                vec![CellContent::Paragraph(semantic_input.clone())]
            } else {
                inputs
                    .into_iter()
                    .map(CellContent::Paragraph)
                    .collect::<Vec<_>>()
            };
            if actual != expected || reopened != expected {
                failures.push(format!("{label}/{mode}: semantic paragraph lost or changed, actual={actual:?}, reopened={reopened:?}"));
                println!("F376 semantic {label}/{mode} FAIL after admitted merge/save/reopen");
            } else {
                println!("F376 semantic {label}/{mode} PASS");
            }
        }
        failures
    }

    #[test]
    fn checked_merge_retains_semantic_empty_paragraphs() {
        let cases = [
            (
                "inserted-mark",
                r#"<w:rPr><w:ins w:id="11" w:author="F376" w:date="2026-11-24T00:00:00Z"/></w:rPr>"#,
            ),
            (
                "deleted-mark",
                r#"<w:rPr><w:del w:id="12" w:author="F376" w:date="2026-11-24T00:00:00Z"/></w:rPr>"#,
            ),
            (
                "property-change",
                r#"<w:pPrChange w:id="13" w:author="F376"><w:pPr/></w:pPrChange>"#,
            ),
            (
                "numbering-change",
                r#"<w:numPr><w:numberingChange w:id="14" w:author="F376"/></w:numPr>"#,
            ),
            (
                "numbering",
                r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr>"#,
            ),
            (
                "numbering-zero",
                r#"<w:numPr><w:numId w:val="0"/></w:numPr>"#,
            ),
            (
                "explicit-style",
                r#"<w:pStyle w:val="F376UnresolvedStyle"/>"#,
            ),
        ];
        let mut failures = Vec::new();
        for (label, properties) in cases {
            let semantic = issue432_paragraph(&format!("<w:p><w:pPr>{properties}</w:pPr></w:p>"));
            failures.extend(f376_semantic_merge_rows(label, &semantic));
        }
        let ordinary = issue432_paragraph(
            r#"<w:p><w:pPr><w:keepNext/><w:bidi/><w:spacing w:after="120"/><w:ind w:left="240"/><w:jc w:val="right"/><w:rPr><w:b/></w:rPr></w:pPr></w:p>"#,
        );
        assert!(ordinary_grid_paragraph_properties(
            ordinary.properties.as_ref().unwrap()
        ));
        let total = issue432_paragraph("<w:p><w:r><w:t>Total</w:t></w:r></w:p>");
        let (actual, reopened, inputs) = f376_merge_pair(&ordinary, &total, false, false);
        assert_eq!(
            inputs,
            [ordinary.clone(), total.clone()],
            "whole-input ordinary premise remains exact"
        );
        assert_eq!(actual, [CellContent::Paragraph(inputs[1].clone())]);
        assert_eq!(reopened, actual);
        println!("F376 ordinary combined-properties mixed PASS");
        let (actual, reopened, inputs) = f376_merge_pair(&ordinary, &CT_P::new(), true, true);
        assert_eq!(
            inputs,
            [ordinary, CT_P::new()],
            "whole-input all-empty ordinary premise remains exact"
        );
        assert_eq!(actual, [CellContent::Paragraph(inputs[0].clone())]);
        assert_eq!(reopened, actual);
        println!("F376 ordinary all-empty top-left PASS");
        assert!(
            failures.is_empty(),
            "F376 semantic retention failures: {failures:?}"
        );
    }

    #[test]
    fn checked_merge_retains_section_and_opaque_paragraphs() {
        let mut failures = Vec::new();
        for (label, properties) in [
            (
                "section",
                r#"<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>"#,
            ),
            (
                "opaque-source",
                r#"<x:producer xmlns:x="urn:f376" x:kept="one"><x:child/></x:producer>"#,
            ),
        ] {
            let semantic = issue432_paragraph(&format!("<w:p><w:pPr>{properties}</w:pPr></w:p>"));
            if label == "section" {
                assert!(semantic.properties.as_ref().unwrap().sect_pr.is_some());
            } else {
                assert!(
                    semantic
                        .properties
                        .as_ref()
                        .unwrap()
                        .revision_xml
                        .iter()
                        .any(|raw| String::from_utf8_lossy(raw).contains("x:producer"))
                );
            }
            failures.extend(f376_semantic_merge_rows(label, &semantic));
        }
        assert!(
            failures.is_empty(),
            "F376 section/opaque retention failures: {failures:?}"
        );
    }

    fn f376_imported_context(layer: &str, ppr: &str) -> (crate::Document, Option<CT_PPr>) {
        const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let mut seed = crate::Document::new();
        {
            let mut table = seed.add_table(1, 2);
            table.set_style("TableGrid");
            table.inner.rows[0].cells[0].content = vec![CellContent::Paragraph(CT_P::new())];
            table.inner.rows[0].cells[1].content = vec![CellContent::Paragraph(
                issue432_paragraph("<w:p><w:r><w:t>Total</w:t></w:r></w:p>"),
            )];
        }
        let defaults = if layer == "defaults" {
            format!("<q:pPrDefault>{ppr}</q:pPrDefault>")
        } else {
            String::new()
        };
        let paragraph = if layer == "paragraph-base" { ppr } else { "" };
        let table = if layer == "table-base" { ppr } else { "" };
        let conditional = if layer == "conditional" {
            format!("<q:tblStylePr q:type=\"firstRow\">{ppr}</q:tblStylePr>")
        } else {
            String::new()
        };
        let styles = format!(r#"<q:styles xmlns:q="{W}" xmlns:a="{W}" xmlns:x="urn:f376-producer"><q:docDefaults>{defaults}</q:docDefaults><q:style q:type="paragraph" q:styleId="F376Base"><q:name q:val="F376 Base"/>{paragraph}</q:style><q:style q:type="paragraph" q:default="1" q:styleId="Normal"><q:name q:val="Normal"/><q:basedOn q:val="F376Base"/></q:style><q:style q:type="table" q:default="1" q:styleId="TableNormal"><q:name q:val="Normal Table"/></q:style><q:style q:type="table" q:styleId="F376TableBase"><q:name q:val="F376 Table Base"/>{table}{conditional}</q:style><q:style q:type="table" q:styleId="TableGrid"><q:name q:val="Table Grid"/><q:basedOn q:val="F376TableBase"/></q:style><q:style q:type="table" q:styleId="F376Clean"><q:name q:val="F376 Clean"/></q:style></q:styles>"#).into_bytes();
        let mut package =
            oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(seed.to_bytes().unwrap()))
                .unwrap();
        package.set_part("/word/styles.xml", styles.clone());
        let numbering = format!(r#"<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum><w:num w:numId="7"><w:abstractNumId w:val="1"/></w:num></w:numbering>"#).into_bytes();
        package.set_part("/word/numbering.xml", numbering);
        package.content_types.add_override(
            "/word/numbering.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
        );
        package
            .get_or_create_part_rels("/word/document.xml")
            .add_with_id(
                "rIdF376Numbering",
                oxml_opc::relationship::rel_types::NUMBERING,
                "numbering.xml",
            );
        let mut bytes = std::io::Cursor::new(Vec::new());
        package.write_to(&mut bytes).unwrap();
        let mut document = crate::Document::from_bytes(bytes.get_ref()).unwrap();
        document = crate::Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
        let admitted =
            oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(document.to_bytes().unwrap()))
                .unwrap();
        assert_eq!(admitted.get_part("/word/styles.xml").unwrap(), styles);
        assert!(document.numbering_instance(7).is_some());
        assert!(document.numbering_level(7, 0).is_some());
        let current = match layer {
            "defaults" => document.styles.doc_defaults.as_ref().unwrap().ppr.clone(),
            "paragraph-base" => document.styles.get_by_id("F376Base").unwrap().ppr.clone(),
            "table-base" => document
                .styles
                .get_by_id("F376TableBase")
                .unwrap()
                .ppr
                .clone(),
            "conditional" => document
                .styles
                .get_by_id("F376TableBase")
                .unwrap()
                .conditional_table_styles[0]
                .paragraph_properties
                .clone(),
            _ => unreachable!(),
        };
        (document, current)
    }

    fn f376_assert_context_merge(document: &mut crate::Document, label: &str, retain: bool) {
        let before_styles = document.styles.clone();
        let before_bytes = document.to_bytes().unwrap();
        let before_package =
            oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(&before_bytes)).unwrap();
        let before_style_bytes = before_package
            .get_part("/word/styles.xml")
            .unwrap()
            .to_vec();
        let (blank, total) = {
            let table = document.table(0).unwrap();
            let cell = table.cell(0, 0).unwrap();
            let paragraph = cell.paragraphs().next().unwrap();
            assert!(paragraph.inner.runs.is_empty(), "{label} empty payload");
            assert!(
                paragraph
                    .inner
                    .properties
                    .as_ref()
                    .is_none_or(ordinary_grid_paragraph_properties),
                "{label} absent or finite ordinary direct pPr"
            );
            (
                table.inner.rows[0].cells[0].content[0].clone(),
                table.inner.rows[0].cells[1].content[0].clone(),
            )
        };
        let expected = if retain {
            vec![blank, total]
        } else {
            vec![total]
        };
        assert_eq!(
            document
                .table_mut(0)
                .unwrap()
                .merge_cells((0, 0), (0, 1))
                .unwrap(),
            (0, 0)
        );
        let actual = document.table(0).unwrap().inner.rows[0].cells[0]
            .content
            .clone();
        assert_eq!(actual, expected, "{label} complete immediate paragraphs");
        assert_eq!(
            document.styles, before_styles,
            "{label} source capsules/current styles unchanged by merge"
        );
        let saved = document.to_bytes().unwrap();
        let saved_package =
            oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(&saved)).unwrap();
        assert_eq!(
            saved_package.get_part("/word/styles.xml").unwrap(),
            before_style_bytes,
            "{label} exact styles output bytes unchanged by merge"
        );
        let reopened = crate::Document::from_bytes(&saved).unwrap();
        assert_eq!(
            reopened.table(0).unwrap().inner.rows[0].cells[0].content,
            expected,
            "{label} complete saved/reopened paragraphs"
        );
        println!("F376 imported context {label} PASS retain={retain}");
    }

    #[test]
    fn checked_merge_observes_current_numbering_context() {
        const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let total = issue432_paragraph("<w:p><w:r><w:t>Total</w:t></w:r></w:p>");
        let mut failures = Vec::new();
        for (label, defaults, numbered) in [
            ("numbered-docDefaults", true, true),
            ("numbered-default-paragraph-base", false, true),
            ("ordinary-sourced-docDefaults", true, false),
            ("ordinary-sourced-paragraph-base", false, false),
        ] {
            let mut seed = crate::Document::new();
            {
                let mut table = seed.add_table(1, 2);
                table.set_style("TableGrid");
                table.inner.rows[0].cells[0].content = vec![CellContent::Paragraph(CT_P::new())];
                table.inner.rows[0].cells[1].content = vec![CellContent::Paragraph(total.clone())];
            }
            let mut package =
                oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(seed.to_bytes().unwrap()))
                    .unwrap();
            let leaf = if numbered {
                r#"<q:numPr><q:ilvl q:val="0"/><q:numId q:val="7"/></q:numPr>"#
            } else {
                r#"<q:jc q:val="right"/>"#
            };
            let properties = format!("<q:pPr>{leaf}</q:pPr>");
            let defaults_ppr = if defaults {
                format!("<q:pPrDefault>{properties}</q:pPrDefault>")
            } else {
                String::new()
            };
            let base_ppr = if defaults { String::new() } else { properties };
            let styles = format!(r#"<q:styles xmlns:q="{W}"><q:docDefaults>{defaults_ppr}</q:docDefaults><q:style q:type="paragraph" q:styleId="F376Base"><q:name q:val="F376 Base"/>{base_ppr}</q:style><q:style q:type="paragraph" q:default="1" q:styleId="Normal"><q:name q:val="Normal"/><q:basedOn q:val="F376Base"/></q:style><q:style q:type="table" q:default="1" q:styleId="TableNormal"><q:name q:val="Normal Table"/></q:style><q:style q:type="table" q:styleId="TableGrid"><q:name q:val="Table Grid"/><q:basedOn q:val="TableNormal"/></q:style></q:styles>"#).into_bytes();
            package.set_part("/word/styles.xml", styles.clone());
            let numbering = format!(r#"<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum><w:num w:numId="7"><w:abstractNumId w:val="1"/></w:num></w:numbering>"#).into_bytes();
            package.set_part("/word/numbering.xml", numbering.clone());
            package.content_types.add_override(
                "/word/numbering.xml",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
            );
            let relationships = package.get_or_create_part_rels("/word/document.xml");
            if !relationships
                .items
                .iter()
                .any(|edge| edge.rel_type == oxml_opc::relationship::rel_types::NUMBERING)
            {
                relationships.add_with_id(
                    "rIdF376Numbering",
                    oxml_opc::relationship::rel_types::NUMBERING,
                    "numbering.xml",
                );
            }
            let mut written = std::io::Cursor::new(Vec::new());
            package.write_to(&mut written).unwrap();
            let mut document = crate::Document::from_bytes(written.get_ref()).unwrap();
            let before = document.to_bytes().unwrap();
            document = crate::Document::from_bytes(&before).unwrap();
            let blank;
            let current_total;
            {
                let table = document.table(0).unwrap();
                let cell = table.cell(0, 0).unwrap();
                let paragraph = cell.paragraphs().next().unwrap();
                assert!(
                    paragraph.inner.properties.is_none(),
                    "{label} actual absent direct properties"
                );
                assert!(
                    paragraph.inner.runs.is_empty(),
                    "{label} actual no inline content"
                );
                let effective = document.effective_paragraph_properties(&paragraph);
                if numbered {
                    assert_eq!(
                        effective.num_id,
                        Some(7),
                        "{label} real effective inherited id"
                    );
                    assert_eq!(effective.num_ilvl, Some(0));
                    assert!(document.numbering_instance(7).is_some());
                    assert!(document.numbering_level(7, 0).is_some());
                } else {
                    assert_eq!(effective.num_id, None);
                    assert_eq!(effective.jc, Some(ST_Jc::Right));
                }
                blank = paragraph.inner.clone();
                current_total = table.inner.rows[0].cells[1].content[0].clone();
            }
            println!(
                "F376 context {label} premise PASS absent-direct effective-numbering={numbered}"
            );
            let expected = if numbered {
                vec![CellContent::Paragraph(blank), current_total]
            } else {
                vec![current_total]
            };
            assert_eq!(
                document
                    .table_mut(0)
                    .unwrap()
                    .merge_cells((0, 0), (0, 1))
                    .unwrap(),
                (0, 0)
            );
            let actual = document.table(0).unwrap().inner.rows[0].cells[0]
                .content
                .clone();
            let saved = document.to_bytes().unwrap();
            let saved_package =
                oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(&saved)).unwrap();
            assert_eq!(
                saved_package.get_part("/word/styles.xml").unwrap(),
                styles,
                "{label} source styles unchanged"
            );
            assert_eq!(
                saved_package.get_part("/word/numbering.xml").unwrap(),
                numbering,
                "{label} source numbering unchanged"
            );
            let reopened = crate::Document::from_bytes(&saved).unwrap();
            let after_reopen = &reopened.table(0).unwrap().inner.rows[0].cells[0].content;
            if actual != expected || after_reopen != &expected {
                failures.push(format!(
                    "{label}: inherited semantic paragraph lost, actual={actual:?}"
                ));
                println!("F376 context {label} FAIL after admitted merge/save/reopen");
            } else {
                println!("F376 context {label} PASS");
            }
        }
        // Equal typed projections do not erase retained-source opacity.
        for layer in ["defaults", "paragraph-base", "table-base", "conditional"] {
            let clean = r#"<q:pPr><q:jc q:val="right"/></q:pPr>"#;
            let (_, clean_projection) = f376_imported_context(layer, clean);
            assert_eq!(clean_projection.as_ref().unwrap().jc, Some(ST_Jc::Right));
            for (name, source, retain, same_projection) in [
                ("clean-empty-jc", clean, false, true),
                (
                    "clean-combined-source",
                    r#"<q:pPr><q:keepNext/><q:bidi/><q:spacing q:before="120"/><q:ind q:left="240"/><q:jc q:val="right"/><q:rPr><q:b/><q:bCs/></q:rPr></q:pPr>"#,
                    false,
                    false,
                ),
                ("clean-empty-ppr-root", "<q:pPr/>", false, false),
                ("clean-start-ppr-root", "<q:pPr></q:pPr>", false, false),
                (
                    "started-jc-current-raw",
                    r#"<q:pPr><q:jc q:val="right"></q:jc></q:pPr>"#,
                    true,
                    false,
                ),
                (
                    "clean-alias-whitespace",
                    "<a:pPr>\n <a:jc a:val=\"right\"/>\n</a:pPr>",
                    false,
                    true,
                ),
                (
                    "opaque-root",
                    r#"<q:pPr x:producer="kept"><q:jc q:val="right"/></q:pPr>"#,
                    true,
                    true,
                ),
                (
                    "opaque-child",
                    r#"<q:pPr><q:jc q:val="right" x:producer="kept"/></q:pPr>"#,
                    true,
                    true,
                ),
                (
                    "duplicate-owners",
                    r#"<q:pPr><q:jc q:val="right"/></q:pPr><q:pPr><q:jc q:val="right"/></q:pPr>"#,
                    true,
                    true,
                ),
                (
                    "duplicate-children",
                    r#"<q:pPr><q:jc q:val="right"/><q:jc q:val="right"/></q:pPr>"#,
                    true,
                    true,
                ),
                (
                    "alias-duplicate-children",
                    r#"<q:pPr><q:jc q:val="right"/><a:jc a:val="right"/></q:pPr>"#,
                    true,
                    true,
                ),
                (
                    "foreign-child",
                    r#"<q:pPr><x:jc x:val="right"/></q:pPr>"#,
                    true,
                    false,
                ),
                (
                    "shadowed-child",
                    r#"<q:pPr><q:jc xmlns:q="urn:f376-foreign" q:val="right"/></q:pPr>"#,
                    true,
                    false,
                ),
                (
                    "numbered-layer",
                    r#"<q:pPr><q:numPr><q:ilvl q:val="0"/><q:numId q:val="7"/></q:numPr></q:pPr>"#,
                    true,
                    false,
                ),
                (
                    "unresolved-inherited-layer",
                    r#"<q:pPr><q:numPr><q:ilvl q:val="0"/><q:numId q:val="99"/></q:numPr></q:pPr>"#,
                    true,
                    false,
                ),
                (
                    "explicit-zero-layer",
                    r#"<q:pPr><q:numPr><q:numId q:val="0"/></q:numPr></q:pPr>"#,
                    true,
                    false,
                ),
            ] {
                let label = format!("{layer}/{name}");
                let (mut document, projected) = f376_imported_context(layer, source);
                if name == "unresolved-inherited-layer" {
                    let current = projected.as_ref().unwrap();
                    assert_eq!(current.num_id, Some(99));
                    assert_eq!(current.num_ilvl, Some(0));
                    assert!(document.numbering_instance(99).is_none());
                    assert!(document.numbering_level(99, 0).is_none());
                    assert!(document.numbering_instance(7).is_some());
                    assert!(document.numbering_level(7, 0).is_some());
                    let table = document.table(0).unwrap();
                    let cell = table.cell(0, 0).unwrap();
                    let paragraph = cell.paragraphs().next().unwrap();
                    assert!(
                        paragraph.inner.properties.is_none(),
                        "{label} actually absent direct pPr"
                    );
                    if layer == "defaults" || layer == "paragraph-base" {
                        let effective = document.effective_paragraph_properties(&paragraph);
                        assert_eq!(effective.num_id, Some(99));
                        assert_eq!(effective.num_ilvl, Some(0));
                    }
                }
                if name == "clean-combined-source" {
                    let current = projected.as_ref().unwrap();
                    assert!(
                        ordinary_grid_paragraph_properties(current),
                        "{label} actual finite combined current properties"
                    );
                    assert_eq!(current.keep_next, Some(true));
                    assert_eq!(current.bidi, Some(true));
                    assert_eq!(current.space_before, Some(rdocx_oxml::units::Twips(120)));
                    assert_eq!(current.ind_left, Some(rdocx_oxml::units::Twips(240)));
                    assert_eq!(current.jc, Some(ST_Jc::Right));
                    let mark = current.rpr.as_ref().unwrap();
                    assert_eq!(mark.bold, Some(true));
                    assert_eq!(mark.bold_cs, Some(true));
                }
                if name == "started-jc-current-raw" {
                    let current = projected.as_ref().unwrap();
                    assert_eq!(current.jc, None, "{label} actual Start dispatch");
                    assert!(
                        !current.revision_xml.is_empty(),
                        "{label} actual current raw carrier"
                    );
                    assert!(
                        !ordinary_grid_paragraph_properties(current),
                        "{label} unchanged typed guard"
                    );
                    let (raw, root) = match layer {
                        "defaults" => (
                            document
                                .styles
                                .doc_defaults
                                .as_ref()
                                .unwrap()
                                .source_xml
                                .as_ref()
                                .unwrap()
                                .as_slice(),
                            MergePprNode::Defaults,
                        ),
                        "paragraph-base" | "table-base" => {
                            let id = if layer == "paragraph-base" {
                                "F376Base"
                            } else {
                                "F376TableBase"
                            };
                            let raw = &document
                                .styles
                                .get_by_id(id)
                                .unwrap()
                                .modeled_xml
                                .iter()
                                .find(|(rank, _)| *rank == 20)
                                .unwrap()
                                .1;
                            (raw.as_slice(), MergePprNode::Paragraph)
                        }
                        "conditional" => (
                            document
                                .styles
                                .get_by_id("F376TableBase")
                                .unwrap()
                                .conditional_table_styles[0]
                                .raw_xml
                                .as_slice(),
                            MergePprNode::Conditional,
                        ),
                        _ => unreachable!(),
                    };
                    assert!(
                        merge_context_ppr_source_is_ordinary(raw, root),
                        "{label} source-only finite grammar, not current erasure authority"
                    );
                } else if name == "clean-empty-ppr-root" || name == "clean-start-ppr-root" {
                    assert!(
                        projected
                            .as_ref()
                            .is_none_or(|current| current == &CT_PPr::default()),
                        "{label} actual finite absent/default current projection"
                    );
                }
                if same_projection {
                    let mut expected = clean_projection.clone();
                    if name == "opaque-child" {
                        let expected = expected.as_mut().unwrap();
                        assert!(expected.revision_xml.is_empty());
                        assert!(expected.revision_xml_positions.is_empty());
                        expected.revision_xml.push(
                            br#"<q:jc q:val="right" x:producer="kept" xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:f376-producer"/>"#
                                .to_vec(),
                        );
                        // The first modeled justification child retains its opaque attribute.
                        expected
                            .revision_xml_positions
                            .push((26, 1 << (usize::BITS - 1)));
                    } else if matches!(name, "duplicate-children" | "alias-duplicate-children") {
                        let expected = expected.as_mut().unwrap();
                        assert_eq!(expected.jc, Some(ST_Jc::Right));
                        assert!(expected.revision_xml.is_empty());
                        assert!(expected.revision_xml_positions.is_empty());
                        // Both fixtures retain their first physical q:jc as duplicate 0.
                        // The last clean carrier is omitted, while typed Right remains.
                        expected.revision_xml.push(
                            br#"<q:jc q:val="right" xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#
                                .to_vec(),
                        );
                        expected
                            .revision_xml_positions
                            .push((26, 1 << (usize::BITS - 2)));
                    }
                    assert_eq!(
                        projected, expected,
                        "{label} actual typed projection and retained carrier"
                    );
                }
                f376_assert_context_merge(&mut document, &label, retain);
            }
            for (name, source, change, retain) in [
                ("current-ordinary-left", clean, "left", false),
                ("current-numbering", clean, "number", true),
                ("current-revision", clean, "revision", true),
                (
                    "opaque-current-cleared",
                    r#"<q:pPr x:producer="kept"><q:jc q:val="right"/></q:pPr>"#,
                    "clear",
                    true,
                ),
                (
                    "semantic-current-cleared",
                    r#"<q:pPr><q:numPr><q:numId q:val="7"/></q:numPr></q:pPr>"#,
                    "clear",
                    true,
                ),
            ] {
                let (mut document, initial_projection) = f376_imported_context(layer, source);
                let before_sources = document.styles.clone();
                if change == "revision" {
                    let initial = initial_projection.as_ref().unwrap();
                    assert_eq!(initial.jc, Some(ST_Jc::Right));
                    assert!(initial.change.is_none());
                    assert!(ordinary_grid_paragraph_properties(initial));
                }
                let styles = std::sync::Arc::make_mut(&mut document.styles);
                let current = match layer {
                    "defaults" => &mut styles.doc_defaults.as_mut().unwrap().ppr,
                    "paragraph-base" => {
                        &mut styles
                            .styles
                            .iter_mut()
                            .find(|s| s.style_id == "F376Base")
                            .unwrap()
                            .ppr
                    }
                    "table-base" => {
                        &mut styles
                            .styles
                            .iter_mut()
                            .find(|s| s.style_id == "F376TableBase")
                            .unwrap()
                            .ppr
                    }
                    "conditional" => {
                        &mut styles
                            .styles
                            .iter_mut()
                            .find(|s| s.style_id == "F376TableBase")
                            .unwrap()
                            .conditional_table_styles[0]
                            .paragraph_properties
                    }
                    _ => unreachable!(),
                };
                match change {
                    "left" => current.as_mut().unwrap().jc = Some(ST_Jc::Left),
                    "number" => {
                        current.as_mut().unwrap().num_id = Some(7);
                        current.as_mut().unwrap().num_ilvl = Some(0);
                    }
                    "revision" => {
                        let changed = issue432_paragraph(
                            r#"<w:p><w:pPr><w:jc w:val="right"/><w:pPrChange w:id="19" w:author="F376"><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange></w:pPr></w:p>"#,
                        );
                        let revision = changed.properties.unwrap().change.unwrap();
                        assert_eq!(revision.id(), 19);
                        assert_eq!(revision.author(), "F376");
                        current.as_mut().unwrap().change = Some(revision);
                        assert!(current.as_ref().unwrap().change.is_some());
                        assert!(!ordinary_grid_paragraph_properties(
                            current.as_ref().unwrap()
                        ));
                    }
                    "clear" => *current = None,
                    _ => unreachable!(),
                }
                if change == "revision" {
                    let (old, actual, root) = match layer {
                        "defaults" => (
                            before_sources
                                .doc_defaults
                                .as_ref()
                                .unwrap()
                                .source_xml
                                .as_deref()
                                .unwrap(),
                            document
                                .styles
                                .doc_defaults
                                .as_ref()
                                .unwrap()
                                .source_xml
                                .as_deref()
                                .unwrap(),
                            MergePprNode::Defaults,
                        ),
                        "paragraph-base" | "table-base" => {
                            let id = if layer == "paragraph-base" {
                                "F376Base"
                            } else {
                                "F376TableBase"
                            };
                            let old = &before_sources
                                .get_by_id(id)
                                .unwrap()
                                .modeled_xml
                                .iter()
                                .find(|(rank, _)| *rank == 20)
                                .unwrap()
                                .1;
                            let actual = &document
                                .styles
                                .get_by_id(id)
                                .unwrap()
                                .modeled_xml
                                .iter()
                                .find(|(rank, _)| *rank == 20)
                                .unwrap()
                                .1;
                            (old.as_slice(), actual.as_slice(), MergePprNode::Paragraph)
                        }
                        "conditional" => (
                            before_sources
                                .get_by_id("F376TableBase")
                                .unwrap()
                                .conditional_table_styles[0]
                                .raw_xml
                                .as_slice(),
                            document
                                .styles
                                .get_by_id("F376TableBase")
                                .unwrap()
                                .conditional_table_styles[0]
                                .raw_xml
                                .as_slice(),
                            MergePprNode::Conditional,
                        ),
                        _ => unreachable!(),
                    };
                    assert_eq!(
                        actual, old,
                        "{layer}/{name} exact original selected source unchanged"
                    );
                    assert!(
                        merge_context_ppr_source_is_ordinary(old, root),
                        "{layer}/{name} independently clean old source"
                    );
                }
                f376_assert_context_merge(&mut document, &format!("{layer}/{name}"), retain);
            }
        }
        for location in ["explicit-table", "default-table", "settings-table"] {
            for numbered in [false, true] {
                let ppr = if numbered {
                    r#"<q:pPr><q:numPr><q:ilvl q:val="0"/><q:numId q:val="7"/></q:numPr></q:pPr>"#
                } else {
                    r#"<q:pPr><q:jc q:val="right"/></q:pPr>"#
                };
                let (mut document, projection) = f376_imported_context("table-base", ppr);
                assert_eq!(projection.as_ref().unwrap().num_id, numbered.then_some(7));
                assert!(document.numbering_instance(7).is_some());
                assert!(document.numbering_level(7, 0).is_some());
                if location != "explicit-table" {
                    document
                        .table_mut(0)
                        .unwrap()
                        .inner
                        .properties
                        .as_mut()
                        .unwrap()
                        .style_id = None;
                }
                if location == "default-table" {
                    for style in &mut std::sync::Arc::make_mut(&mut document.styles).styles {
                        if style.style_type == StyleType::Table {
                            style.is_default = style.style_id == "F376TableBase";
                        }
                    }
                } else if location == "settings-table" {
                    let settings = document.settings.get_or_insert_with(|| {
                        std::sync::Arc::new(rdocx_oxml::settings::CT_Settings::new())
                    });
                    std::sync::Arc::make_mut(settings)
                        .set_default_table_style("F376TableBase".to_owned())
                        .unwrap();
                    assert_eq!(
                        document.settings.as_deref().unwrap().default_table_style(),
                        Some("F376TableBase")
                    );
                }
                f376_assert_context_merge(
                    &mut document,
                    &format!("{location}/numbered={numbered}"),
                    numbered,
                );
            }
        }
        for problem in [
            "missing-base",
            "cycle",
            "wrong-type",
            "duplicate-id",
            "duplicate-default",
            "unknown-conditional",
        ] {
            let (mut document, _) =
                f376_imported_context("conditional", r#"<q:pPr><q:jc q:val="right"/></q:pPr>"#);
            let styles = std::sync::Arc::make_mut(&mut document.styles);
            let index = styles
                .styles
                .iter()
                .position(|s| s.style_id == "F376TableBase")
                .unwrap();
            match problem {
                "missing-base" => styles.styles[index].based_on = Some("F376Missing".to_owned()),
                "cycle" => styles.styles[index].based_on = Some("TableGrid".to_owned()),
                "wrong-type" => styles.styles[index].style_type = StyleType::Paragraph,
                "duplicate-id" => styles.styles.push(styles.styles[index].clone()),
                "duplicate-default" => styles.styles[index].is_default = true,
                "unknown-conditional" => {
                    styles.styles[index].conditional_table_styles[0].region = None;
                }
                _ => unreachable!(),
            }
            // Duplicate default candidates matter only when no explicit table style selects one.
            if problem == "duplicate-default" {
                document
                    .table_mut(0)
                    .unwrap()
                    .inner
                    .properties
                    .as_mut()
                    .unwrap()
                    .style_id = None;
            }
            f376_assert_context_merge(&mut document, problem, true);
        }

        // Selection is current, and an unselected opaque style is not global authority.
        for opaque in [false, true] {
            let source = if opaque {
                r#"<q:pPr x:producer="kept"><q:jc q:val="right"/></q:pPr>"#
            } else {
                r#"<q:pPr><q:jc q:val="right"/></q:pPr>"#
            };
            let (mut document, _) = f376_imported_context("table-base", source);
            let total = {
                let mut table = document.table_mut(0).unwrap();
                table.set_style("F376Clean");
                // This is a real public same-handle style change before the operation.
                assert_eq!(
                    table.inner.properties.as_ref().unwrap().style_id.as_deref(),
                    Some("F376Clean")
                );
                let total = table.inner.rows[0].cells[1].content[0].clone();
                assert_eq!(table.merge_cells((0, 0), (0, 1)).unwrap(), (0, 0));
                assert_eq!(table.inner.rows[0].cells[0].content, vec![total.clone()]);
                total
            };
            let saved = document.to_bytes().unwrap();
            let reopened = crate::Document::from_bytes(&saved).unwrap();
            assert_eq!(
                reopened.table(0).unwrap().inner.rows[0].cells[0].content,
                vec![total]
            );
            println!("F376 current same-handle clean selection PASS old-opaque={opaque}");
        }

        assert!(
            failures.is_empty(),
            "F376 current context retention failures: {failures:?}"
        );
    }

    #[test]
    fn issue432_merge_drops_only_a_lone_empty_paragraph() {
        let empty = issue432_paragraph(
            r#"<w:p w:rsidR="12345678"><w:pPr><w:jc w:val="center"/></w:pPr></w:p>"#,
        );
        let text = issue432_paragraph("<w:p><w:r><w:t>Total</w:t></w:r></w:p>");
        let mut failures = Vec::new();
        for vertical in [false, true] {
            for (first, second, expected) in [
                (text.clone(), empty.clone(), vec![text.clone()]),
                (empty.clone(), text.clone(), vec![text.clone()]),
                (empty.clone(), empty.clone(), vec![empty.clone()]),
                (text.clone(), text.clone(), vec![text.clone(), text.clone()]),
            ] {
                let mut document = crate::Document::new();
                let mut table =
                    document.add_table(if vertical { 2 } else { 1 }, if vertical { 1 } else { 2 });
                table.inner.rows[0].cells[0].content = vec![CellContent::Paragraph(first)];
                let (r, c) = if vertical { (1, 0) } else { (0, 1) };
                table.inner.rows[r].cells[c].content = vec![CellContent::Paragraph(second)];
                table.merge_cells((0, 0), (r, c)).unwrap();
                let actual = &table.inner.rows[0].cells[0].content;
                let expected = expected
                    .into_iter()
                    .map(CellContent::Paragraph)
                    .collect::<Vec<_>>();
                if actual != &expected {
                    failures.push(format!("vertical={vertical}: {actual:?}"));
                }
            }
        }
        assert!(
            failures.is_empty(),
            "lone-empty paragraphs retained: {failures:?}"
        );
    }

    #[test]
    fn issue432_new_cells_inherit_paragraph_mark_not_numbering() {
        let first = issue432_paragraph(r#"<w:p><w:pPr><w:jc w:val="right"/></w:pPr></w:p>"#);
        let source = issue432_paragraph(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="7"/></w:numPr><w:jc w:val="center"/><x:keep xmlns:x="urn:opaque"/><w:sectPr><w:pgSz w:w="12240"/></w:sectPr><w:pPrChange w:id="4" w:author="Prior"><w:pPr/></w:pPrChange></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>source</w:t></w:r></w:p>"#,
        );
        for operation in ["row", "before", "after"] {
            let mut document = crate::Document::new();
            let mut table = document.add_table(1, 1);
            table.inner.rows[0].cells[0].content = vec![
                CellContent::Paragraph(first.clone()),
                CellContent::Paragraph(source.clone()),
            ];
            let original = table.inner.rows[0].cells[0].clone();
            let target = if operation == "row" {
                table.add_row().unwrap();
                (1, 0)
            } else {
                let before = operation == "before";
                table.insert_column(0, before, None).unwrap();
                (0, usize::from(!before))
            };
            let added = &table.inner.rows[target.0].cells[target.1];
            let [CellContent::Paragraph(p)] = added.content.as_slice() else {
                panic!("one empty paragraph")
            };
            assert!(p.runs.is_empty());
            let properties = p
                .properties
                .as_ref()
                .expect("new cell must inherit last paragraph properties");
            assert_eq!(properties.jc, Some(ST_Jc::Center));
            assert_eq!(properties.rpr.as_ref().unwrap().bold, Some(true));
            assert!(
                properties.num_id.is_none()
                    && properties.num_ilvl.is_none()
                    && properties.sect_pr.is_none()
                    && properties.change.is_none()
            );
            assert!(
                properties
                    .revision_xml
                    .iter()
                    .any(|raw| String::from_utf8_lossy(raw).contains("x:keep"))
            );
            let original_index = if operation == "before" { 1 } else { 0 };
            assert_eq!(table.inner.rows[0].cells[original_index], original);
        }
        let mut document = crate::Document::new();
        let mut table = document.add_table(1, 1);
        table.inner.rows[0].cells[0]
            .properties
            .get_or_insert_with(CT_TcPr::default)
            .extra_xml
            .push((0, b"<x:keep xmlns:x=\"urn:opaque\"/>".to_vec()));
        let before = table.inner.clone();
        assert!(table.add_row().is_err());
        assert_eq!(*table.inner, before);
        assert!(table.insert_column(0, false, None).is_err());
        assert_eq!(*table.inner, before);
    }

    #[test]
    fn issue432_merge_keeps_nontext_owners_and_multiple_empty_paragraphs() {
        let fragments = [
            r#"<w:bookmarkStart w:id="1" w:name="kept"/><w:bookmarkEnd w:id="1"/>"#,
            r#"<w:commentRangeStart w:id="1"/><w:commentRangeEnd w:id="1"/>"#,
            r#"<w:ins w:id="1" w:author="A"><w:r><w:t>revision</w:t></w:r></w:ins>"#,
            r#"<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>"#,
            r#"<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr><w:sdtContent><w:r><w:t>control</w:t></w:r></w:sdtContent></w:sdt>"#,
            r#"<w:ruby><w:rubyPr/><w:rt><w:r><w:t>reading</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>base</w:t></w:r></w:rubyBase></w:ruby>"#,
            r#"<x:keep xmlns:x="urn:opaque" x:flag="verbatim"/>"#,
        ];
        for fragment in fragments {
            let payload = issue432_paragraph(&format!("<w:p>{fragment}</w:p>"));
            assert_ne!(
                payload,
                CT_P::new(),
                "fixture must carry actual content: {fragment}"
            );
            let mut document = crate::Document::new();
            let mut table = document.add_table(1, 2);
            table.inner.rows[0].cells[0].content = vec![CellContent::Paragraph(payload.clone())];
            table.inner.rows[0].cells[1].content = vec![CellContent::Paragraph(payload.clone())];
            table.merge_cells((0, 0), (0, 1)).unwrap();
            assert_eq!(
                table.inner.rows[0].cells[0].content,
                vec![
                    CellContent::Paragraph(payload.clone()),
                    CellContent::Paragraph(payload)
                ],
                "payload was discarded: {fragment}"
            );
        }
        for content in [
            vec![
                CellContent::Paragraph(CT_P::new()),
                CellContent::Paragraph(CT_P::new()),
            ],
            vec![
                CellContent::Table(CT_Tbl::new()),
                CellContent::Paragraph(CT_P::new()),
            ],
        ] {
            let mut document = crate::Document::new();
            let mut table = document.add_table(1, 2);
            table.inner.rows[0].cells[0].content = content.clone();
            table.merge_cells((0, 0), (0, 1)).unwrap();
            assert_eq!(table.inner.rows[0].cells[0].content, content);
        }
    }

    #[test]
    fn issue432_added_cells_preserve_mark_priority_and_split_defaults() {
        for empty_source in [false, true] {
            let mut document = crate::Document::new();
            let mut table = document.add_table(1, 1);
            let source = issue432_paragraph(
                r#"<w:p><w:pPr><w:rPr><w:i/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>source</w:t></w:r></w:p>"#,
            );
            table.inner.rows[0].cells[0].content = if empty_source {
                vec![]
            } else {
                vec![CellContent::Paragraph(source)]
            };
            table.add_row().unwrap();
            let [CellContent::Paragraph(added)] = table.inner.rows[1].cells[0].content.as_slice()
            else {
                panic!("one paragraph")
            };
            if empty_source {
                assert_eq!(added, &CT_P::new());
            } else {
                let mark = added.properties.as_ref().unwrap().rpr.as_ref().unwrap();
                assert_eq!(mark.italic, Some(true));
                assert!(mark.bold.is_none());
            }
        }
        let mut fallback_document = crate::Document::new();
        let mut fallback_table = fallback_document.add_table(1, 1);
        let fallback = issue432_paragraph(
            r#"<w:p w:rsidR="12345678"><w:r><w:rPr><w:b/></w:rPr><w:t>direct only</w:t></w:r></w:p>"#,
        );
        fallback_table.inner.rows[0].cells[0].content = vec![CellContent::Paragraph(fallback)];
        fallback_table.add_row().unwrap();
        let [CellContent::Paragraph(added)] =
            fallback_table.inner.rows[1].cells[0].content.as_slice()
        else {
            panic!("one paragraph")
        };
        assert_eq!(
            added
                .properties
                .as_ref()
                .unwrap()
                .rpr
                .as_ref()
                .unwrap()
                .bold,
            Some(true)
        );
        assert!(
            added.extra_xml.is_empty(),
            "source paragraph identity must not be cloned"
        );
        let mut document = crate::Document::new();
        let mut table = document.add_table(1, 2);
        let source = issue432_paragraph(
            r#"<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>source</w:t></w:r></w:p>"#,
        );
        table.inner.rows[0].cells[0].content = vec![CellContent::Paragraph(source.clone())];
        table.merge_cells((0, 0), (0, 1)).unwrap();
        table.split_cell(0, 0).unwrap();
        assert_eq!(
            table.inner.rows[0].cells[0].content,
            vec![CellContent::Paragraph(source)]
        );
        assert_eq!(
            table.inner.rows[0].cells[1].content,
            vec![CellContent::Paragraph(CT_P::new())]
        );
    }

    #[test]
    fn issue432_inheritance_clears_raw_word_ownership_but_keeps_foreign_names() {
        let source = issue432_paragraph(
            r#"<w:p><w:pPr><w:numPr><w:numId w:val="7"/><w:numberingChange w:id="9"/></w:numPr><w:sectPr/><w:pPrChange w:id="1" w:author="A"><w:pPr/></w:pPrChange><w:pPrChange w:id="2" w:author="B"><w:pPr/></w:pPrChange><x:pPrChange xmlns:x="urn:foreign" x:flag="keep"/><x:numPr xmlns:x="urn:foreign"/><w:sectPr xmlns:w="urn:foreign"/></w:pPr></w:p>"#,
        );
        let mut document = crate::Document::new();
        let mut table = document.add_table(1, 1);
        table.inner.rows[0].cells[0].content = vec![CellContent::Paragraph(source)];
        table.add_row().unwrap();
        let [CellContent::Paragraph(added)] = table.inner.rows[1].cells[0].content.as_slice()
        else {
            panic!("one paragraph")
        };
        let properties = added.properties.as_ref().unwrap();
        let mut writer = quick_xml::Writer::new(Vec::new());
        properties.to_xml(&mut writer).unwrap();
        let xml = String::from_utf8(writer.into_inner()).unwrap();
        assert!(
            properties.num_id.is_none()
                && properties.numbering_revision.is_none()
                && properties.change.is_none()
                && properties.sect_pr.is_none()
        );
        assert!(
            !xml.contains("w:pPrChange")
                && !xml.contains("w:numPr")
                && !xml.contains("w:numberingChange"),
            "{xml}"
        );
        assert!(
            xml.contains("x:pPrChange")
                && xml.contains("x:numPr")
                && xml.contains("urn:foreign")
                && xml.contains("<w:sectPr xmlns:w=\"urn:foreign\""),
            "{xml}"
        );
    }

    #[test]
    fn checked_grid_consumption_preserves_inherited_numbering() {
        fn exercise(mut document: crate::Document, mode: &str, label: &str, refuse: bool) {
            if mode != "leading" {
                document.table_mut(0).unwrap().inner.rows[0]
                    .cells
                    .swap(0, 1);
            }
            let target = usize::from(mode != "leading");
            let before = document.table(0).unwrap().inner.clone();
            assert!(
                cell_is_discardable_for_grid_edit(&before.rows[0].cells[target], mode == "span"),
                "{label}/{mode} old direct admission"
            );
            let styles = document.styles.clone();
            let bytes = document.to_bytes().unwrap();
            let result = match mode {
                "span" => document
                    .table_mut(0)
                    .unwrap()
                    .set_cell_grid_span_checked(0, 0, Some(2)),
                "leading" => {
                    document
                        .table_mut(0)
                        .unwrap()
                        .set_row_grid_omissions(0, Some(1), None)
                }
                "trailing" => {
                    document
                        .table_mut(0)
                        .unwrap()
                        .set_row_grid_omissions(0, None, Some(1))
                }
                _ => unreachable!(),
            };
            if refuse {
                let message = match mode {
                    "span" => "horizontal merge cannot consume a nonempty cell",
                    "leading" => "table row cannot omit a nonempty leading cell",
                    _ => "table row cannot omit a nonempty trailing cell",
                };
                assert_eq!(result.unwrap_err().to_string(), message, "{label}/{mode}");
                assert_eq!(
                    document.table(0).unwrap().inner,
                    &before,
                    "{label}/{mode} full candidate atomicity"
                );
                assert_eq!(document.styles, styles);
                assert_eq!(
                    document.to_bytes().unwrap(),
                    bytes,
                    "{label}/{mode} full package unchanged"
                );
                let reopened = crate::Document::from_bytes(&bytes).unwrap();
                assert_eq!(
                    reopened.table(0).unwrap().inner,
                    &before,
                    "{label}/{mode} full reopened table"
                );
            } else {
                result.unwrap();
                assert_eq!(document.table(0).unwrap().row(0).unwrap().cell_count(), 1);
                assert_eq!(
                    document.table(0).unwrap().cell(0, 0).unwrap().text(),
                    "Total"
                );
                assert_eq!(document.styles, styles);
                let reopened = crate::Document::from_bytes(&document.to_bytes().unwrap()).unwrap();
                assert_eq!(reopened.table(0).unwrap().row(0).unwrap().cell_count(), 1);
                assert_eq!(
                    reopened.table(0).unwrap().cell(0, 0).unwrap().text(),
                    "Total"
                );
            }
            println!("F379 context {label}/{mode} PASS refusal={refuse}");
        }
        let numbered =
            r#"<q:pPr><q:numPr><q:ilvl q:val="0"/><q:numId q:val="7"/></q:numPr></q:pPr>"#;
        let ordinary = r#"<q:pPr><q:jc q:val="right"/></q:pPr>"#;
        for layer in ["defaults", "paragraph-base", "table-base", "conditional"] {
            for mode in ["span", "leading", "trailing"] {
                for (name, ppr, refuse) in
                    [("numbered", numbered, true), ("ordinary", ordinary, false)]
                {
                    let (document, projection) = f376_imported_context(layer, ppr);
                    assert_eq!(projection.as_ref().unwrap().num_id, refuse.then_some(7));
                    exercise(document, mode, &format!("{layer}/{name}"), refuse);
                }
            }
        }
        for (layer, mode, ppr) in [
            (
                "defaults",
                "span",
                r#"<q:pPr x:kept="1"><q:jc q:val="right"/></q:pPr>"#,
            ),
            (
                "paragraph-base",
                "leading",
                r#"<q:pPr><q:jc q:val="right" x:kept="1"/></q:pPr>"#,
            ),
            (
                "conditional",
                "trailing",
                r#"<q:pPr x:kept="1"><q:jc q:val="right"/></q:pPr>"#,
            ),
        ] {
            let (mut document, projection) = f376_imported_context(layer, ppr);
            assert_eq!(projection.as_ref().unwrap().num_id, None);
            assert_eq!(projection.as_ref().unwrap().jc, Some(ST_Jc::Right));
            let old_sources = document.styles.clone();
            let clean = CT_PPr {
                jc: Some(ST_Jc::Right),
                ..CT_PPr::default()
            };
            assert!(ordinary_grid_paragraph_properties(&clean));
            let styles = std::sync::Arc::make_mut(&mut document.styles);
            match layer {
                "defaults" => {
                    styles.doc_defaults.as_mut().unwrap().ppr = Some(clean);
                    assert_eq!(
                        styles.doc_defaults.as_ref().unwrap().source_xml,
                        old_sources.doc_defaults.as_ref().unwrap().source_xml
                    );
                }
                "paragraph-base" => {
                    let style = styles
                        .styles
                        .iter_mut()
                        .find(|s| s.style_id == "F376Base")
                        .unwrap();
                    style.ppr = Some(clean);
                    assert_eq!(
                        style.modeled_xml,
                        old_sources.get_by_id("F376Base").unwrap().modeled_xml
                    );
                }
                _ => {
                    let style = styles
                        .styles
                        .iter_mut()
                        .find(|s| s.style_id == "F376TableBase")
                        .unwrap();
                    style.conditional_table_styles[0].paragraph_properties = Some(clean);
                    assert_eq!(
                        style.conditional_table_styles[0].raw_xml,
                        old_sources
                            .get_by_id("F376TableBase")
                            .unwrap()
                            .conditional_table_styles[0]
                            .raw_xml
                    );
                }
            }
            exercise(document, mode, &format!("{layer}/equal-typed-opaque"), true);
        }
        for (label, ppr) in [
            (
                "cancelled-zero",
                r#"<q:pPr><q:numPr><q:numId q:val="0"/></q:numPr></q:pPr>"#,
            ),
            (
                "unresolved-number",
                r#"<q:pPr><q:numPr><q:numId q:val="999"/></q:numPr></q:pPr>"#,
            ),
        ] {
            for mode in ["span", "leading", "trailing"] {
                let (document, projection) = f376_imported_context("defaults", ppr);
                assert!(projection.as_ref().unwrap().num_id.is_some());
                exercise(document, mode, label, true);
            }
        }
        for (location, mode) in [
            ("explicit-table", "span"),
            ("default-table", "leading"),
            ("settings-table", "trailing"),
        ] {
            let (mut document, _) = f376_imported_context("table-base", numbered);
            if location != "explicit-table" {
                document
                    .table_mut(0)
                    .unwrap()
                    .inner
                    .properties
                    .as_mut()
                    .unwrap()
                    .style_id = None;
            }
            if location == "default-table" {
                for style in &mut std::sync::Arc::make_mut(&mut document.styles).styles {
                    if style.style_type == StyleType::Table {
                        style.is_default = style.style_id == "F376TableBase";
                    }
                }
            } else if location == "settings-table" {
                let settings = document.settings.get_or_insert_with(|| {
                    std::sync::Arc::new(rdocx_oxml::settings::CT_Settings::new())
                });
                std::sync::Arc::make_mut(settings)
                    .set_default_table_style("F376TableBase".to_owned())
                    .unwrap();
            }
            exercise(document, mode, location, true);
        }
        for (layer, mode) in [
            ("defaults", "span"),
            ("paragraph-base", "leading"),
            ("conditional", "trailing"),
        ] {
            let (mut document, _) = f376_imported_context(layer, ordinary);
            let styles = std::sync::Arc::make_mut(&mut document.styles);
            let current = match layer {
                "defaults" => styles.doc_defaults.as_mut().unwrap().ppr.as_mut().unwrap(),
                "paragraph-base" => styles
                    .styles
                    .iter_mut()
                    .find(|s| s.style_id == "F376Base")
                    .unwrap()
                    .ppr
                    .as_mut()
                    .unwrap(),
                _ => styles
                    .styles
                    .iter_mut()
                    .find(|s| s.style_id == "F376TableBase")
                    .unwrap()
                    .conditional_table_styles[0]
                    .paragraph_properties
                    .as_mut()
                    .unwrap(),
            };
            current.num_id = Some(7);
            current.num_ilvl = Some(0);
            exercise(
                document,
                mode,
                &format!("{layer}/current-number-over-clean-source"),
                true,
            );
        }
        for mode in ["span", "leading", "trailing"] {
            let (mut document, _) = f376_imported_context("table-base", numbered);
            // A current selected clean table excludes an unrelated numbered chain.
            document.table_mut(0).unwrap().set_style("F376Clean");
            exercise(document, mode, "unselected-numbered-table-chain", false);
        }
    }

    #[test]
    fn checked_grid_context_policy_keeps_operation_specific_admission() {
        let ordinary = r#"<q:pPr><q:jc q:val="right"/></q:pPr>"#;
        for mode in ["span", "leading", "trailing"] {
            let (mut document, _) = f376_imported_context("defaults", ordinary);
            let target = usize::from(mode != "leading");
            if target == 1 {
                document.table_mut(0).unwrap().inner.rows[0]
                    .cells
                    .swap(0, 1);
            }
            {
                let table = document.table_mut(0).unwrap();
                let CellContent::Paragraph(p) = &mut table.inner.rows[0].cells[target].content[0]
                else {
                    panic!("real paragraph");
                };
                p.properties = Some(CT_PPr {
                    jc: Some(ST_Jc::Right),
                    ..CT_PPr::default()
                });
            }
            let before = document.table(0).unwrap().inner.clone();
            let result = match mode {
                "span" => document
                    .table_mut(0)
                    .unwrap()
                    .set_cell_grid_span_checked(0, 0, Some(2)),
                "leading" => {
                    document
                        .table_mut(0)
                        .unwrap()
                        .set_row_grid_omissions(0, Some(1), None)
                }
                _ => document
                    .table_mut(0)
                    .unwrap()
                    .set_row_grid_omissions(0, None, Some(1)),
            };
            if mode == "span" {
                result.unwrap();
                assert_eq!(document.table(0).unwrap().row(0).unwrap().cell_count(), 1);
            } else {
                assert!(result.is_err());
                assert_eq!(document.table(0).unwrap().inner, &before);
            }
            println!("F379 old true/false direct formatting {mode} PASS");
        }
        for mode in ["span", "leading", "trailing"] {
            let (mut document, _) = f376_imported_context("defaults", ordinary);
            if mode != "leading" {
                document.table_mut(0).unwrap().inner.rows[0]
                    .cells
                    .swap(0, 1);
            }
            match mode {
                "span" => document
                    .table_mut(0)
                    .unwrap()
                    .set_cell_grid_span_checked(0, 0, Some(2))
                    .unwrap(),
                "leading" => document
                    .table_mut(0)
                    .unwrap()
                    .set_row_grid_omissions(0, Some(1), None)
                    .unwrap(),
                _ => document
                    .table_mut(0)
                    .unwrap()
                    .set_row_grid_omissions(0, None, Some(1))
                    .unwrap(),
            }
            let styles = std::sync::Arc::make_mut(&mut document.styles);
            styles
                .doc_defaults
                .as_mut()
                .unwrap()
                .ppr
                .as_mut()
                .unwrap()
                .num_id = Some(7);
            match mode {
                "span" => document
                    .table_mut(0)
                    .unwrap()
                    .set_cell_grid_span_checked(0, 0, None)
                    .unwrap(),
                _ => document
                    .table_mut(0)
                    .unwrap()
                    .set_row_grid_omissions(0, None, None)
                    .unwrap(),
            }
            assert_eq!(document.table(0).unwrap().row(0).unwrap().cell_count(), 2);
            // Same-count and omission no-op still do not consume this new semantic cell.
            document
                .table_mut(0)
                .unwrap()
                .set_cell_grid_span_checked(0, 0, Some(1))
                .unwrap();
            document
                .table_mut(0)
                .unwrap()
                .set_row_grid_omissions(0, None, None)
                .unwrap();
            let result = match mode {
                "span" => document
                    .table_mut(0)
                    .unwrap()
                    .set_cell_grid_span_checked(0, 0, Some(2)),
                "leading" => {
                    document
                        .table_mut(0)
                        .unwrap()
                        .set_row_grid_omissions(0, Some(1), None)
                }
                _ => document
                    .table_mut(0)
                    .unwrap()
                    .set_row_grid_omissions(0, None, Some(1)),
            };
            assert!(
                result.is_err(),
                "{mode} restored inherited-number cell now refuses consumption"
            );
            println!("F379 nonconsuming restoration/no-op {mode} PASS");
        }
        let (mut document, _) = f376_imported_context(
            "defaults",
            r#"<q:pPr><q:numPr><q:numId q:val="7"/></q:numPr></q:pPr>"#,
        );
        let before = document.table(0).unwrap().inner.clone();
        for (row, cell, span, message) in [
            (0, 0, Some(0), "table cell grid span must be positive"),
            (99, 0, Some(2), "table row 99 does not exist"),
            (0, 99, Some(2), "table row 0 cell 99 does not exist"),
            (0, 0, Some(3), "horizontal merge exceeds the row grid"),
        ] {
            assert_eq!(
                document
                    .table_mut(0)
                    .unwrap()
                    .set_cell_grid_span_checked(row, cell, span)
                    .unwrap_err()
                    .to_string(),
                message
            );
            assert_eq!(document.table(0).unwrap().inner, &before);
        }
        assert_eq!(
            document
                .table_mut(0)
                .unwrap()
                .set_row_grid_omissions(0, Some(1), Some(1))
                .unwrap_err()
                .to_string(),
            "table row omissions must leave at least one active column"
        );
        assert_eq!(document.table(0).unwrap().inner, &before);
        println!("F379 old pre-context first errors PASS");
    }
}
