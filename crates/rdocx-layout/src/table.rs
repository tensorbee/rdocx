//! Table layout: column widths, cell content, merge handling.

use rdocx_oxml::borders::CT_BorderEdge;
use rdocx_oxml::content_control::{CT_Sdt, SdtContent};
use rdocx_oxml::document::CT_DocGrid;
use rdocx_oxml::drawing::{AnchorAlignH, AnchorAlignV, ST_RelativeFromH, ST_RelativeFromV};
use rdocx_oxml::shared::{ST_Border, ST_Jc};
use rdocx_oxml::styles::{CT_Styles, TableStyleRegion};
use rdocx_oxml::table::{
    CT_Row, CT_Tbl, CT_TblBorders, CT_TblGrid, CT_TblPPr, CT_TblPr, CT_TblWidth, CT_Tc, CT_TrPr,
    ST_TblAnchor, ST_TblOverlap, ST_VerticalJc, ST_YAlign, VMerge,
};

use crate::WordStory;
use crate::block::{
    CellBlockSemantics, CellSemantics, ParagraphBlock, ParagraphSemantics, RowSemantics,
    TableSemantics,
};
use crate::engine::SourceRegistry;
use crate::input::{LayoutInput, MediaRegistry, RevisionView};
use crate::style_resolver::NumberingState;
use oxml_layout::{Color, Diagnostic, FontManager, Result, StructureId};

const CONTROL_PATH_COMPONENT: usize = usize::MAX;

pub(crate) fn layout_table_rows<'a>(
    table: &'a CT_Tbl,
    path: &[usize],
) -> Vec<(&'a CT_Row, Vec<usize>)> {
    let mut rows = Vec::new();
    for boundary in 0..=table.rows.len() {
        for (control_index, (_, _, control)) in table
            .content_controls
            .iter()
            .enumerate()
            .filter(|(_, (position, _, _))| *position == boundary)
        {
            let mut control_path = path.to_vec();
            control_path.extend([CONTROL_PATH_COMPONENT, boundary, control_index]);
            collect_control_rows(control, &control_path, &mut rows);
        }
        if let Some(row) = table.rows.get(boundary) {
            let mut row_path = path.to_vec();
            row_path.push(boundary);
            rows.push((row, row_path));
        }
    }
    rows
}

/// The rows [`layout_table_rows`] returns, less those that accepting every
/// tracked change removes when the accepted view is laid out. The rows that
/// remain keep their source paths.
fn accepted_table_rows<'a>(
    table: &'a CT_Tbl,
    path: &[usize],
    input: &LayoutInput,
) -> Vec<(&'a CT_Row, Vec<usize>)> {
    let mut rows = layout_table_rows(table, path);
    if input.revision_view == RevisionView::Accepted {
        rows.retain(|(row, _)| !row.accepted_view_removes());
    }
    rows
}

fn collect_control_rows<'a>(
    control: &'a CT_Sdt,
    path: &[usize],
    rows: &mut Vec<(&'a CT_Row, Vec<usize>)>,
) {
    for (content_index, content) in control.content.iter().enumerate() {
        let mut content_path = path.to_vec();
        content_path.push(content_index);
        match content {
            SdtContent::Row(row) => rows.push((row, content_path)),
            SdtContent::ContentControl(control) => {
                collect_control_rows(control, &content_path, rows)
            }
            _ => {}
        }
    }
}

pub(crate) fn layout_row_cells<'a>(
    row: &'a CT_Row,
    path: &[usize],
) -> Vec<(&'a CT_Tc, Vec<usize>)> {
    let mut cells = Vec::new();
    for boundary in 0..=row.cells.len() {
        for (control_index, (_, _, control)) in row
            .content_controls
            .iter()
            .enumerate()
            .filter(|(_, (position, _, _))| *position == boundary)
        {
            let mut control_path = path.to_vec();
            control_path.extend([CONTROL_PATH_COMPONENT, boundary, control_index]);
            collect_control_cells(control, &control_path, &mut cells);
        }
        if let Some(cell) = row.cells.get(boundary) {
            let mut cell_path = path.to_vec();
            cell_path.push(boundary);
            cells.push((cell, cell_path));
        }
    }
    cells
}

/// Collapse legacy `<w:hMerge w:val="restart"|"continue"/>` runs into logical
/// column spans, setting covered continuation cells to `None`.
fn collapse_legacy_hmerge(projected: &mut Vec<(&CT_Tc, Vec<usize>, Option<u32>)>) {
    let has_hmerge = projected.iter().any(|(cell, _, span)| {
        span.is_some()
            && cell
                .properties
                .as_ref()
                .and_then(|p| p.h_merge.as_deref())
                .is_some()
    });
    if !has_hmerge {
        return;
    }
    let mut active_restart: Option<usize> = None;
    for idx in 0..projected.len() {
        let Some(span) = projected[idx].2 else {
            continue;
        };
        let h_merge = projected[idx]
            .0
            .properties
            .as_ref()
            .and_then(|p| p.h_merge.as_deref());
        match h_merge {
            Some("restart") => {
                if let Some(owner_span) = projected[idx].2.as_mut() {
                    *owner_span = (*owner_span).max(1);
                }
                active_restart = Some(idx);
            }
            Some("" | "continue") => {
                if let Some(owner) = active_restart {
                    if let Some(owner_span) = projected[owner].2.as_mut() {
                        *owner_span = (*owner_span).max(1).saturating_add(span.max(1));
                    }
                    projected[idx].2 = None;
                } else {
                    active_restart = None;
                }
            }
            _ => {
                active_restart = None;
            }
        }
    }
}

/// Keep source paths stable while applying the accepted cell geometry.
fn projected_row_cells<'a>(
    row: &'a CT_Row,
    path: &[usize],
    view: RevisionView,
) -> Vec<(&'a CT_Tc, Vec<usize>, Option<u32>)> {
    let cells = layout_row_cells(row, path);
    let authored_span = |cell: &CT_Tc| {
        cell.properties
            .as_ref()
            .and_then(|p| p.grid_span)
            .unwrap_or(1)
    };
    let mut out = if view == RevisionView::Accepted
        && cells.iter().any(|(cell, _)| cell.accepted_view_removes())
    {
        let spans = cells
            .iter()
            .map(|(cell, _)| (authored_span(cell), cell.accepted_view_removes()))
            .collect::<Vec<_>>();
        if let Some(projected) = rdocx_oxml::table::project_tracked_cell_spans(&spans) {
            cells
                .into_iter()
                .zip(projected)
                .map(|((cell, path), span)| (cell, path, span))
                .collect()
        } else {
            cells
                .into_iter()
                .map(|(cell, path)| (cell, path, Some(authored_span(cell))))
                .collect()
        }
    } else {
        cells
            .into_iter()
            .map(|(cell, path)| (cell, path, Some(authored_span(cell))))
            .collect()
    };
    collapse_legacy_hmerge(&mut out);
    out
}

/// Report, in flattened `layout_row_cells` order, which cells survive into
/// `TableRow::cells` in `RevisionView::Tracked` (skipping collapsed legacy
/// `<w:hMerge w:val="continue"/>` cells).
pub(crate) fn projected_tracked_cell_presence(row: &CT_Row) -> Vec<bool> {
    projected_row_cells(row, &[], RevisionView::Tracked)
        .into_iter()
        .map(|(_, _, span)| span.is_some())
        .collect()
}

fn collect_control_cells<'a>(
    control: &'a CT_Sdt,
    path: &[usize],
    cells: &mut Vec<(&'a CT_Tc, Vec<usize>)>,
) {
    for (content_index, content) in control.content.iter().enumerate() {
        let mut content_path = path.to_vec();
        content_path.push(content_index);
        match content {
            SdtContent::Cell(cell) => cells.push((cell, content_path)),
            SdtContent::ContentControl(control) => {
                collect_control_cells(control, &content_path, cells)
            }
            _ => {}
        }
    }
}

/// Where a floating table sits, lowered from `w:tblpPr` onto the anchor frames
/// the paginator already resolves for a floating drawing.
///
/// This is deliberately the positioning half of `AnchoredDrawing`, field for
/// field, so `resolve_anchor_h` and `resolve_anchor_v` take it without a
/// signature change. The content half does not apply, because the content is
/// the table's own rows.
#[derive(Debug, Clone)]
pub struct FloatingTable {
    /// Frame the horizontal offset is measured from.
    pub rel_h: ST_RelativeFromH,
    /// Horizontal offset in points.
    pub off_h: f64,
    /// Horizontal alignment, used instead of the offset when present.
    pub align_h: Option<AnchorAlignH>,
    /// Frame the vertical offset is measured from.
    pub rel_v: ST_RelativeFromV,
    /// Vertical offset in points.
    pub off_v: f64,
    /// Vertical alignment, used instead of the offset when present.
    pub align_v: Option<AnchorAlignV>,
    /// Clearance kept between the table and the text flowing around it, in
    /// points.
    pub dist_top: f64,
    pub dist_bottom: f64,
    pub dist_left: f64,
    pub dist_right: f64,
    /// Whether `w:tblOverlap` lets this float overlap another one.
    pub overlap_allowed: bool,
}

/// Map `w:horzAnchor` onto the horizontal frame a drawing anchor names.
///
/// Per ECMA-376 section 17.4.57, an absent `w:horzAnchor` defaults to `text`
/// (the active column track), which matches `margin` in single-column layout.
fn floating_frame_h(anchor: Option<ST_TblAnchor>) -> ST_RelativeFromH {
    match anchor {
        Some(ST_TblAnchor::Page) => ST_RelativeFromH::Page,
        Some(ST_TblAnchor::Margin) => ST_RelativeFromH::Margin,
        Some(ST_TblAnchor::Text) | None => ST_RelativeFromH::Column,
    }
}

/// Map `w:vertAnchor` onto the vertical frame a drawing anchor names.
fn floating_frame_v(anchor: Option<ST_TblAnchor>) -> ST_RelativeFromV {
    match anchor {
        Some(ST_TblAnchor::Page) => ST_RelativeFromV::Page,
        Some(ST_TblAnchor::Text) => ST_RelativeFromV::Paragraph,
        Some(ST_TblAnchor::Margin) | None => ST_RelativeFromV::Margin,
    }
}

/// Lower the resolved table properties onto a float, when they declare one.
///
/// `tblpYSpec="inline"` is how `w:tblpPr` spells "not floating", an empty
/// no-op `<w:tblpPr/>` stays in flow, and an absent `w:tblpPr` means the same.
/// This is the one place that decides whether a table floats, so the engine
/// asks it rather than repeating the rule.
pub(crate) fn floating_table(properties: &CT_TblPr) -> Option<FloatingTable> {
    let position: &CT_TblPPr = properties.float_position.as_deref()?;
    if position.tbl_p_y_spec == Some(ST_YAlign::Inline) {
        return None;
    }
    let is_empty_noop = position.tbl_p_x.is_none()
        && position.tbl_p_y.is_none()
        && position.tbl_p_x_spec.is_none()
        && position.tbl_p_y_spec.is_none()
        && position.horz_anchor.is_none()
        && position.vert_anchor.is_none()
        && position.left_from_text.is_none()
        && position.right_from_text.is_none()
        && position.top_from_text.is_none()
        && position.bottom_from_text.is_none();
    if is_empty_noop {
        return None;
    }
    let align_v = match position.tbl_p_y_spec {
        Some(ST_YAlign::Top) => Some(AnchorAlignV::Top),
        Some(ST_YAlign::Center) => Some(AnchorAlignV::Center),
        Some(ST_YAlign::Bottom) => Some(AnchorAlignV::Bottom),
        Some(ST_YAlign::Inside) => Some(AnchorAlignV::Inside),
        Some(ST_YAlign::Outside) => Some(AnchorAlignV::Outside),
        Some(ST_YAlign::Inline) | None => None,
    };
    // An absent measurement is zero, which is the schema default for each of
    // these attributes and what the public reader already reports.
    let points =
        |value: Option<rdocx_oxml::Twips>| value.map_or(0.0, |twips| twips.0 as f64 / 20.0);
    Some(FloatingTable {
        rel_h: floating_frame_h(position.horz_anchor),
        off_h: points(position.tbl_p_x),
        align_h: position.tbl_p_x_spec,
        rel_v: floating_frame_v(position.vert_anchor),
        off_v: points(position.tbl_p_y),
        align_v,
        dist_top: points(position.top_from_text),
        dist_bottom: points(position.bottom_from_text),
        dist_left: points(position.left_from_text),
        dist_right: points(position.right_from_text),
        overlap_allowed: properties.overlap != Some(ST_TblOverlap::Never),
    })
}

/// A laid-out table.
#[derive(Debug, Clone)]
pub struct TableBlock {
    /// Logical table node allocated before pagination.
    pub structure_id: Option<StructureId>,
    /// Column widths in points.
    pub col_widths: Vec<f64>,
    /// Laid-out rows.
    pub rows: Vec<TableRow>,
    /// Indices of rows that are header rows (repeat on page break).
    pub header_row_indices: Vec<usize>,
    /// Suppressed leading header row indices when every live row of a
    /// standalone table carried `w:tblHeader`. Standalone tables keep
    /// `header_row_indices` empty so an all-header table never repeats on its
    /// own, while adjacent merged inline tables recover these indices when a
    /// trailing constituent table contributes non-header body rows.
    pub all_live_header_indices: Vec<usize>,
    /// Whether every row in this table is removed in Accepted view (`<w:trPr><w:del/>`
    /// or `<w:moveFrom/>`), allowing adjacent-table merging to keep the header
    /// prefix open across a deleted table preceding a replacement table.
    pub all_rows_removed: bool,
    /// Total table width in points.
    pub table_width: f64,
    /// Table indent from left margin in points.
    pub table_indent: f64,
    /// Table-level borders (used as fallback for cell borders).
    pub borders: Option<CT_TblBorders>,
    /// Whether `w:bidiVisual` reverses visual column placement.
    ///
    /// Only the painting order is reversed. `col_widths` and every cell's
    /// `col_index` stay logical, which is what keeps cell ownership, the
    /// structure tree and the body fragments in reading order.
    pub bidi_visual: bool,
    /// Where `w:tblpPr` floats this table, or `None` for a table in the flow.
    ///
    /// Boxed, like the `CT_TblPPr` it is lowered from, so a table stays cheap
    /// on the stack. Test threads build whole documents by value against a
    /// 2 MiB ceiling, and `TableBlock` nests inside itself through `CellBlock`.
    pub floating: Option<Box<FloatingTable>>,
}

impl TableBlock {
    /// Total content height of all rows.
    pub fn content_height(&self) -> f64 {
        self.rows.iter().map(|r| r.height).sum()
    }

    /// Total height (same as content for tables, no before/after spacing).
    pub fn total_height(&self) -> f64 {
        self.content_height()
    }
}

/// A laid-out table row.
#[derive(Debug, Clone)]
pub struct TableRow {
    /// Logical row node allocated before pagination.
    pub structure_id: Option<StructureId>,
    /// Cells in this row.
    pub cells: Vec<TableCell>,
    /// Row height in points.
    pub height: f64,
    /// Whether this row is a header row.
    pub is_header: bool,
    /// Whether Word forbids a page break inside this row.
    pub cant_split: bool,
    /// Whether paragraph `<w:keepNext/>` asks Word to keep this row with the
    /// following table row across a page break.
    pub keep_with_next: bool,
    /// The minimum height in points a `w:trHeight` that is not exact asks
    /// for, zero without one. Word splits the row across pages only when the
    /// part that stays on the first page reaches it.
    pub min_height: f64,
    /// Distance in points from the table origin to this row's first painted
    /// cell, resolved from the row's omitted grid columns and their width.
    ///
    /// A bidirectional row measures the omission on its own leading side,
    /// which is the trailing side of the logical grid.
    pub offset_left: f64,
    /// Effective table-level borders for this row when `w:tblPrEx/w:tblBorders`
    /// overrides the table's own `w:tblBorders`, or `None` to inherit
    /// `TableBlock::borders`.
    pub table_borders: Option<CT_TblBorders>,
    /// Whether legacy compatibility mode (`w:compatibilityMode < 15`, or
    /// absent) allows a 3-line `widowControl` cell paragraph to split `2 + 1`
    /// when two lines fit on the current page.
    pub legacy_three_line_split: bool,
}

/// One source-ordered block inside a table cell.
#[derive(Debug, Clone)]
pub enum CellBlock {
    /// A laid-out paragraph.
    Paragraph(ParagraphBlock),
    /// A recursively laid-out nested table.
    Table(TableBlock),
}

impl CellBlock {
    /// Total block height in points.
    pub fn total_height(&self) -> f64 {
        match self {
            Self::Paragraph(paragraph) => paragraph.total_height(),
            Self::Table(table) => table.total_height(),
        }
    }
}

/// Compute `(x_offset, y_offset)` relative to a cell's inner content origin for
/// every block in `blocks`, together with the total content height.
///
/// Ordinary paragraphs and non-floating nested tables stack vertically.
/// Consecutive nested tables carrying cell-text-anchored `w:tblpPr` (`floating`)
/// share one horizontal band whenever their horizontal spans do not overlap,
/// matching Word's side-by-side layout of nested floating tables inside `<w:tc>`.
pub(crate) fn cell_block_placements(
    blocks: &[CellBlock],
    cell_inner_width: f64,
) -> (Vec<(f64, f64)>, f64) {
    let mut placements = Vec::with_capacity(blocks.len());
    let mut cursor_y = 0.0_f64;
    let mut band_occupied: Vec<(f64, f64)> = Vec::new();
    let mut band_height = 0.0_f64;

    let flush_band =
        |cursor_y: &mut f64, band_occupied: &mut Vec<(f64, f64)>, band_height: &mut f64| {
            if !band_occupied.is_empty() {
                *cursor_y += *band_height;
                band_occupied.clear();
                *band_height = 0.0;
            }
        };

    for block in blocks {
        match block {
            CellBlock::Table(table) => {
                if let Some(floating) = table.floating.as_deref() {
                    let x = match floating.align_h {
                        Some(AnchorAlignH::Right | AnchorAlignH::Outside) => {
                            (cell_inner_width - table.table_width).max(0.0)
                        }
                        Some(AnchorAlignH::Center) => {
                            ((cell_inner_width - table.table_width) / 2.0).max(0.0)
                        }
                        Some(AnchorAlignH::Left | AnchorAlignH::Inside) => 0.0,
                        None => floating.off_h.max(0.0),
                    };
                    let span_end = x + table.table_width;
                    let overlaps_band = band_occupied.iter().any(|&(occ_start, occ_end)| {
                        x < occ_end - 0.5 && span_end > occ_start + 0.5
                    });
                    if overlaps_band {
                        flush_band(&mut cursor_y, &mut band_occupied, &mut band_height);
                    }
                    placements.push((x, cursor_y));
                    band_occupied.push((x, span_end));
                    band_height = band_height.max(table.total_height());
                } else {
                    flush_band(&mut cursor_y, &mut band_occupied, &mut band_height);
                    placements.push((table.table_indent, cursor_y));
                    cursor_y += table.total_height();
                }
            }
            CellBlock::Paragraph(paragraph) => {
                flush_band(&mut cursor_y, &mut band_occupied, &mut band_height);
                placements.push((0.0, cursor_y));
                cursor_y += paragraph.total_height();
            }
        }
    }
    flush_band(&mut cursor_y, &mut band_occupied, &mut band_height);
    (placements, cursor_y)
}

/// Total vertical content height of a cell's blocks inside `cell_inner_width`.
pub(crate) fn cell_blocks_height(blocks: &[CellBlock], cell_inner_width: f64) -> f64 {
    cell_block_placements(blocks, cell_inner_width).1
}

/// A laid-out table cell.
#[derive(Debug, Clone)]
pub struct TableCell {
    /// Logical cell node allocated before pagination.
    pub structure_id: Option<StructureId>,
    /// Source-ordered paragraph and nested-table blocks.
    pub blocks: Vec<CellBlock>,
    /// Cell width in points (may span multiple grid columns).
    pub width: f64,
    /// Cell height in points (set to row height).
    pub height: f64,
    /// Number of grid columns this cell spans.
    pub grid_span: u32,
    /// Whether this cell is part of a vertical merge continuation (render no content).
    pub is_vmerge_continue: bool,
    /// Whether this cell begins a vertical merge.
    pub starts_vmerge: bool,
    /// Height of the complete vertical-merge span.
    pub merged_height: f64,
    /// Whether the same grid span continues in the next row.
    pub merge_with_below: bool,
    /// Whether overflowing cell content must be clipped to its painted span.
    pub clip_content: bool,
    /// Column index in the grid.
    pub col_index: usize,
    /// Cell-level borders.
    pub borders: Option<CT_TblBorders>,
    /// Cell diagonal border from top-left to bottom-right (`w:tcBorders/w:tl2br`).
    pub diagonal_tl2br: Option<CT_BorderEdge>,
    /// Cell diagonal border from top-right to bottom-left (`w:tcBorders/w:tr2bl`).
    pub diagonal_tr2bl: Option<CT_BorderEdge>,
    /// Cell background shading color.
    pub shading: Option<Color>,
    /// Cell margin left in points.
    pub margin_left: f64,
    /// Cell margin right in points.
    pub margin_right: f64,
    /// Cell margin top in points.
    pub margin_top: f64,
    /// Cell margin bottom in points.
    pub margin_bottom: f64,
    /// Points of horizontal border band above the content, which the row
    /// height includes.
    pub border_band_top: f64,
    /// Points of horizontal border band below the content. Only a cell that
    /// reaches the table's last row has one, the table's bottom border.
    pub border_band_bottom: f64,
    /// Whether this cell is in the first row.
    pub is_first_row: bool,
    /// Whether this cell is in the last row.
    pub is_last_row: bool,
    /// Vertical alignment of content within the cell.
    pub v_align: Option<ST_VerticalJc>,
    /// Degrees the cell's content box rotates for `w:tcPr/w:textDirection`.
    ///
    /// `None` is the ordinary horizontal cell, which takes the placement
    /// arithmetic it always had with no group wrapper.
    pub rotation: Option<f64>,
}

/// The diagnostic an upright stacked East Asian direction records.
///
/// Upright stacking is out of scope and stays visible as rotated text, which
/// is the fallback `docs/hld/08-rendering-spec.md` already documents for the
/// DrawingML shape path, so the product says one thing about it.
pub(crate) const UPRIGHT_STACK_DIAGNOSTIC: &str =
    "east Asian vertical text rendered as rotated vertical text";

/// The rotation in degrees a `w:textDirection` value projects onto.
///
/// `lrTb` and any unmodelled value return `None`, which is today's horizontal
/// path. `tbRl` and `tbRlV` rotate 90 degrees, and `btLr`, `lrTbV` and
/// `tbLrV` rotate -90.
pub(crate) fn text_direction_rotation(value: &str) -> Option<f64> {
    match value {
        "tbRl" | "tbRlV" => Some(90.0),
        "btLr" | "lrTbV" | "tbLrV" => Some(-90.0),
        _ => None,
    }
}

/// The rotation one cell's `w:tcPr/w:textDirection` projects onto.
pub(crate) fn cell_rotation(cell: &CT_Tc) -> Option<f64> {
    cell.properties
        .as_ref()
        .and_then(|properties| properties.text_direction.as_deref())
        .and_then(text_direction_rotation)
}

/// Whether a `w:textDirection` value asks for upright stacked East Asian text.
pub(crate) fn text_direction_stacks_upright(value: &str) -> bool {
    matches!(value, "lrTbV" | "tbRlV" | "tbLrV")
}

/// The same-centre transposed content box a rotated cell is laid out in.
///
/// Width and height swap about the box centre, so rotating the laid-out
/// result about that same centre lands it back inside the cell.
pub(crate) fn transposed_box(x: f64, y: f64, width: f64, height: f64) -> (f64, f64, f64, f64) {
    let center_x = x + width / 2.0;
    let center_y = y + height / 2.0;
    (
        center_x - height / 2.0,
        center_y - width / 2.0,
        height,
        width,
    )
}

/// Lay out a table into a TableBlock.
pub fn layout_table(
    tbl: &CT_Tbl,
    available_width: f64,
    styles: &CT_Styles,
    input: &LayoutInput,
    media: &MediaRegistry,
    fm: &mut FontManager,
    num_state: &mut NumberingState,
    diagnostics: &mut Vec<Diagnostic>,
    doc_grid: Option<&CT_DocGrid>,
) -> Result<TableBlock> {
    layout_table_inner(
        tbl,
        available_width,
        None,
        styles,
        input,
        media,
        fm,
        num_state,
        diagnostics,
        None,
        &WordStory::Document,
        &[],
        doc_grid,
        true,
        true,
    )
    .map(|(block, _)| block)
}

#[allow(clippy::too_many_arguments)]
pub(crate) fn layout_table_with_provenance(
    tbl: &CT_Tbl,
    available_width: f64,
    section_geometry: Option<&crate::paginator::PageGeometry>,
    styles: &CT_Styles,
    input: &LayoutInput,
    media: &MediaRegistry,
    fm: &mut FontManager,
    num_state: &mut NumberingState,
    diagnostics: &mut Vec<Diagnostic>,
    sources: Option<&SourceRegistry>,
    story: &WordStory,
    path: &[usize],
    doc_grid: Option<&CT_DocGrid>,
) -> Result<(TableBlock, TableSemantics)> {
    layout_table_inner(
        tbl,
        available_width,
        section_geometry,
        styles,
        input,
        media,
        fm,
        num_state,
        diagnostics,
        sources,
        story,
        path,
        doc_grid,
        true,
        *story == WordStory::Document,
    )
}

#[allow(clippy::too_many_arguments)]
pub(crate) fn layout_table_in_text_box(
    tbl: &CT_Tbl,
    available_width: f64,
    styles: &CT_Styles,
    input: &LayoutInput,
    media: &MediaRegistry,
    fm: &mut FontManager,
    num_state: &mut NumberingState,
    diagnostics: &mut Vec<Diagnostic>,
    sources: Option<&SourceRegistry>,
    story: &WordStory,
    path: &[usize],
    doc_grid: Option<&CT_DocGrid>,
) -> Result<(TableBlock, TableSemantics)> {
    layout_table_inner(
        tbl,
        available_width,
        None,
        styles,
        input,
        media,
        fm,
        num_state,
        diagnostics,
        sources,
        story,
        path,
        doc_grid,
        true,
        false,
    )
}

#[allow(clippy::too_many_arguments)]
fn layout_table_inner(
    tbl: &CT_Tbl,
    available_width: f64,
    section_geometry: Option<&crate::paginator::PageGeometry>,
    styles: &CT_Styles,
    input: &LayoutInput,
    media: &MediaRegistry,
    fm: &mut FontManager,
    num_state: &mut NumberingState,
    diagnostics: &mut Vec<Diagnostic>,
    sources: Option<&SourceRegistry>,
    story: &WordStory,
    path: &[usize],
    doc_grid: Option<&CT_DocGrid>,
    top_level: bool,
    main_story: bool,
) -> Result<(TableBlock, TableSemantics)> {
    let word_row_bars = input.revision_view == RevisionView::Tracked
        && input.revision_style == crate::RevisionStyle::WordAuthors
        && (main_story || matches!(story, WordStory::Header { .. } | WordStory::Footer { .. }));
    let table_has_tracked_revision = word_row_bars && tbl.has_tracked_revision();
    let direct_non_pct_width = tbl
        .properties
        .as_ref()
        .and_then(|properties| properties.width.as_ref())
        .is_some_and(|width| width.width_type != "pct");
    let direct_table_cell_margin = tbl
        .properties
        .as_ref()
        .and_then(|properties| properties.cell_margin.as_ref());
    let mut resolved_table = tbl.clone();
    let mut resolved_properties = resolve_base_table_properties(tbl, styles);
    // The authored width type, captured before a direct non-percentage width
    // is dropped below. Autofit engages against what the author declared, a
    // direct `dxa` `w:tblW` defers to the declared grid, and a direct `pct`
    // `w:tblW` scales the grid proportionally to the declared percentage width.
    let authored_width_type = resolved_properties
        .width
        .as_ref()
        .map(|width| width.width_type.clone());
    if direct_non_pct_width {
        resolved_properties.width = None;
    }
    resolved_table.properties = Some(resolved_properties);
    let tbl = &resolved_table;
    let source_rows = accepted_table_rows(tbl, path, input);
    if let Some(sources) = sources {
        let kept = source_rows
            .iter()
            .map(|(_, path)| path)
            .collect::<std::collections::HashSet<_>>();
        for (_, row_path) in layout_table_rows(tbl, path) {
            if !kept.contains(&row_path) {
                sources.record_table_omission(story, &row_path, num_state);
            }
        }
    }
    let bidi_visual = tbl
        .properties
        .as_ref()
        .and_then(|properties| properties.bidi_visual)
        .unwrap_or(false);
    let mut floating = tbl
        .properties
        .as_ref()
        .and_then(|props| {
            if top_level {
                floating_table(props)
            } else {
                nested_cell_floating(props)
            }
        })
        .map(Box::new);
    // 1. Compute column widths. Content-driven autofit engages only for an
    //    auto or absent width with an autofit or absent layout mode.
    let col_widths = match autofit_column_widths(
        tbl,
        direct_table_cell_margin,
        authored_width_type.as_deref(),
        available_width,
        styles,
        input,
        media,
        fm,
        num_state,
        story,
        path,
        doc_grid,
        main_story,
    )? {
        Some(widths) => widths,
        None => compute_column_widths(
            tbl.grid.as_ref(),
            available_width,
            tbl,
            &source_rows,
            authored_width_type.as_deref(),
            input.revision_view,
        ),
    };
    let table_width: f64 = col_widths.iter().sum();

    // Table indent (supporting both dxa and pct) and bidiVisual-aware alignment.
    let resolved_indent = tbl
        .properties
        .as_ref()
        .and_then(|properties| properties.indent.as_ref())
        .and_then(|indent| table_width_to_pt(Some(indent), available_width));
    let table_jc = tbl.properties.as_ref().and_then(|properties| properties.jc);
    let mut table_indent = compute_table_horizontal_offset(
        table_jc,
        bidi_visual,
        available_width,
        table_width,
        resolved_indent.unwrap_or(0.0),
    );

    // Direct table borders win. Table-style borders are the fallback.
    let table_borders = tbl
        .properties
        .as_ref()
        .and_then(|properties| properties.borders.clone())
        .or_else(|| {
            let mut style_id = tbl.properties.as_ref()?.style_id.as_deref()?;
            let mut visited = std::collections::HashSet::new();
            while visited.insert(style_id) {
                let style = styles.get_by_id(style_id)?;
                if let Some(properties) = &style.table_properties
                    && let Some(borders) = &properties.borders
                {
                    return Some(borders.clone());
                }
                style_id = style.based_on.as_deref()?;
            }
            None
        });

    // Default cell margins
    let default_cell_margin = tbl.properties.as_ref().and_then(|p| p.cell_margin.as_ref());
    let cell_margin_left = default_cell_margin
        .and_then(|m| m.left)
        .map(|t| t.to_pt())
        .unwrap_or(0.0);
    let cell_margin_right = default_cell_margin
        .and_then(|m| m.right)
        .map(|t| t.to_pt())
        .unwrap_or(0.0);
    let cell_margin_top = default_cell_margin
        .and_then(|m| m.top)
        .map(|t| t.to_pt())
        .unwrap_or(0.0);
    let cell_margin_bottom = default_cell_margin
        .and_then(|m| m.bottom)
        .map(|t| t.to_pt())
        .unwrap_or(0.0);
    // A percentage cell gap is a percentage of the table, not of the caller's
    // width, and a gap with no length resolves to none.
    let table_cell_spacing = tbl
        .properties
        .as_ref()
        .and_then(|properties| properties.cell_spacing.as_ref())
        .map(|spacing| {
            table_width_to_pt(Some(spacing), table_width)
                .unwrap_or(0.0)
                .max(0.0)
        });

    #[derive(Clone, Copy)]
    enum RawVMergeState {
        SurvivingOpen,
        DeletedRestart,
    }
    let promoted_vmerge_keys: Vec<std::collections::HashSet<(usize, u32)>> =
        if input.revision_view == RevisionView::Accepted {
            let mut promoted = Vec::with_capacity(source_rows.len());
            let mut col_state: std::collections::HashMap<(usize, u32), RawVMergeState> =
                std::collections::HashMap::new();
            for (raw_row, raw_row_path) in layout_table_rows(tbl, path) {
                let is_removed = raw_row.accepted_view_removes();
                let raw_grid_before = (raw_row
                    .properties
                    .as_ref()
                    .and_then(|p| p.grid_before)
                    .unwrap_or(0) as usize)
                    .min(col_widths.len());
                let mut col_idx = raw_grid_before;
                let mut next_state: std::collections::HashMap<(usize, u32), RawVMergeState> =
                    std::collections::HashMap::new();
                let mut row_promotions = std::collections::HashSet::new();
                for (cell, _, span) in
                    projected_row_cells(raw_row, &raw_row_path, RevisionView::Accepted)
                {
                    let Some(grid_span) = span else {
                        continue;
                    };
                    let key = (col_idx, grid_span);
                    let vm = effective_cell_vmerge(cell, RevisionView::Accepted);
                    match (is_removed, vm) {
                        (true, Some(VMerge::Restart)) => {
                            next_state.insert(key, RawVMergeState::DeletedRestart);
                        }
                        (true, Some(VMerge::Continue)) => {
                            if let Some(prev) = col_state.get(&key).copied() {
                                next_state.insert(key, prev);
                            }
                        }
                        (true, None) => {}
                        (false, Some(VMerge::Restart)) => {
                            next_state.insert(key, RawVMergeState::SurvivingOpen);
                        }
                        (false, Some(VMerge::Continue)) => match col_state.get(&key).copied() {
                            Some(RawVMergeState::DeletedRestart) => {
                                row_promotions.insert(key);
                                next_state.insert(key, RawVMergeState::SurvivingOpen);
                            }
                            Some(RawVMergeState::SurvivingOpen) => {
                                next_state.insert(key, RawVMergeState::SurvivingOpen);
                            }
                            None => {}
                        },
                        (false, None) => {}
                    }
                    col_idx = col_idx.saturating_add(grid_span.max(1) as usize);
                }
                col_state = next_state;
                if !is_removed {
                    promoted.push(row_promotions);
                }
            }
            promoted
        } else {
            Vec::new()
        };

    let num_rows = source_rows.len();
    let mut header_row_indices = Vec::new();
    let mut header_prefix_open = true;
    let mut rows = Vec::new();
    let mut row_semantics = Vec::new();
    let mut exact_rows = Vec::new();
    let mut content_row_heights = Vec::new();
    let mut min_row_heights = Vec::new();
    struct RowHorizontalOverride {
        jc: Option<ST_Jc>,
        indent: Option<f64>,
        actual_width: f64,
        omitted_before: f64,
    }
    let mut row_v_margins = Vec::new();
    let mut row_jc_overrides: Vec<RowHorizontalOverride> = Vec::new();
    let mut live_row_count = 0usize;

    for (row_idx, (row, row_path)) in source_rows.iter().enumerate() {
        let row_tbl_pr_ex = row.parsed_table_property_exception();
        let row_look_override = row_tbl_pr_ex.as_ref().and_then(|ex| ex.look.as_ref());
        let row_properties = resolve_row_properties(
            tbl,
            styles,
            row,
            row_idx,
            num_rows,
            col_widths.len().max(1),
            row_look_override,
        );
        let row_removed_in_accepted =
            input.revision_view == RevisionView::Tracked && row.accepted_view_removes();
        if !row_removed_in_accepted {
            live_row_count += 1;
        }
        let is_header = header_prefix_open
            && !row_removed_in_accepted
            && row_properties.header.unwrap_or(false);
        if is_header {
            header_row_indices.push(row_idx);
        } else if !row_removed_in_accepted {
            header_prefix_open = false;
        }

        // Row-level `w:tblPrEx` borders override table-level borders for this
        // row before cell-level `w:tcBorders` applies.
        let row_table_borders = row_tbl_pr_ex
            .as_ref()
            .and_then(|ex| ex.borders.as_ref())
            .and_then(|ex_borders| {
                let mut merged = table_borders.clone();
                overlay_borders(&mut merged, ex_borders);
                if let Some(borders) = merged.as_mut() {
                    crate::engine::apply_theme_to_tbl_borders(borders, input.theme.as_ref());
                }
                merged
            });

        // Row-level `w:tblPrEx/w:tblCellMar` overlays table default cell
        // margins edge by edge for this row before direct `w:tcMar`.
        let ex_cell_margin = row_tbl_pr_ex
            .as_ref()
            .and_then(|ex| ex.cell_margin.as_ref());
        let row_margin_left = ex_cell_margin
            .and_then(|m| m.left)
            .map(|t| t.to_pt())
            .unwrap_or(cell_margin_left);
        let row_margin_right = ex_cell_margin
            .and_then(|m| m.right)
            .map(|t| t.to_pt())
            .unwrap_or(cell_margin_right);
        let row_margin_top = ex_cell_margin
            .and_then(|m| m.top)
            .map(|t| t.to_pt())
            .unwrap_or(cell_margin_top);
        let row_margin_bottom = ex_cell_margin
            .and_then(|m| m.bottom)
            .map(|t| t.to_pt())
            .unwrap_or(cell_margin_bottom);

        // ECMA-376 section 17.4.45 defines `w:tblCellSpacing` as half the
        // distance between adjacent cells: each cell edge carries one full
        // `w:tblCellSpacing` (`2 * w` between adjacent cells), and each outer
        // table edge carries `2 * w` between the table perimeter and outermost
        // cells. Row-level overrides `w:tblPrEx`, which overrides the table.
        let row_cell_spacing = row_properties
            .cell_spacing
            .as_ref()
            .or_else(|| {
                row_tbl_pr_ex
                    .as_ref()
                    .and_then(|ex| ex.cell_spacing.as_ref())
            })
            .map(|spacing| {
                table_width_to_pt(Some(spacing), table_width)
                    .unwrap_or(0.0)
                    .max(0.0)
            })
            .or(table_cell_spacing)
            .unwrap_or(0.0);

        // Omitted edge columns move the row's own origin. The table origin,
        // the table width and every other row stay where they are.
        let grid_before = (row_properties.grid_before.unwrap_or(0) as usize).min(col_widths.len());
        let grid_after = (row_properties.grid_after.unwrap_or(0) as usize)
            .min(col_widths.len().saturating_sub(grid_before));
        let omitted_before = table_width_to_pt(row_properties.width_before.as_ref(), table_width)
            .unwrap_or_else(|| col_widths.iter().take(grid_before).sum())
            .max(0.0);
        let omitted_after = table_width_to_pt(row_properties.width_after.as_ref(), table_width)
            .unwrap_or_else(|| col_widths.iter().rev().take(grid_after).sum())
            .max(0.0);
        let offset_left = if bidi_visual {
            omitted_after
        } else {
            omitted_before
        };
        let row_actual_width = (table_width - omitted_before - omitted_after).max(0.0);
        let row_jc = row_properties
            .jc
            .or_else(|| row_tbl_pr_ex.as_ref().and_then(|ex| ex.jc));
        let row_indent = row_tbl_pr_ex
            .as_ref()
            .and_then(|ex| ex.indent.as_ref())
            .and_then(|indent| table_width_to_pt(Some(indent), available_width));
        row_jc_overrides.push(RowHorizontalOverride {
            jc: row_jc,
            indent: row_indent,
            actual_width: row_actual_width,
            omitted_before,
        });

        let mut cells = Vec::new();
        let mut cell_semantics = Vec::new();
        let mut col_index = grid_before;

        let source_cells = projected_row_cells(row, row_path, input.revision_view);
        for (cell, cell_path, span) in &source_cells {
            let Some(grid_span) = *span else {
                if let Some(sources) = sources {
                    sources.record_table_omission(story, cell_path, num_state);
                }
                continue;
            };

            let cell_vm = effective_cell_vmerge(cell, input.revision_view);
            let mut is_vmerge_continue = cell_vm == Some(VMerge::Continue);
            let mut starts_vmerge = cell_vm == Some(VMerge::Restart);
            // In Accepted view, if a preceding `vMerge="restart"` row in this
            // exact `(col_index, grid_span)` column was dropped by
            // `<w:trPr><w:del/>`, promote the first surviving continuation cell
            // so its content lays out and renders without altering unrelated
            // columns or authored orphans.
            if is_vmerge_continue
                && promoted_vmerge_keys
                    .get(row_idx)
                    .is_some_and(|keys| keys.contains(&(col_index, grid_span)))
            {
                is_vmerge_continue = false;
                starts_vmerge = true;
            }

            let style_cell = resolve_table_style_cell(
                tbl,
                styles,
                row_idx,
                col_index,
                num_rows,
                col_widths.len(),
                &cell_conditional_selectors(row, cell),
                row_look_override,
            );

            // Direct cell borders overlay table-style region borders.
            let mut cell_borders = style_cell.borders;
            if let Some(direct) = cell.properties.as_ref().and_then(|p| p.borders.as_ref()) {
                overlay_borders(&mut cell_borders, direct);
            }
            if let Some(borders) = cell_borders.as_mut() {
                crate::engine::apply_theme_to_tbl_borders(borders, input.theme.as_ref());
            }
            let (mut diagonal_tl2br, mut diagonal_tr2bl) = cell_borders
                .as_ref()
                .map_or((None, None), CT_TblBorders::diagonal_borders);
            if let Some(edge) = diagonal_tl2br.as_mut() {
                crate::engine::apply_theme_to_border_edge(edge, input.theme.as_ref());
            }
            if let Some(edge) = diagonal_tr2bl.as_mut() {
                crate::engine::apply_theme_to_border_edge(edge, input.theme.as_ref());
            }
            let cell_shading = cell
                .properties
                .as_ref()
                .and_then(|p| p.shading.as_ref())
                .or_else(|| row_tbl_pr_ex.as_ref().and_then(|ex| ex.shading.as_ref()))
                .or(style_cell.shading.as_ref())
                .and_then(|shd| crate::engine::resolve_shading_color(shd, input.theme.as_ref()));

            // ECMA-376 §17.7.2 precedence edge by edge:
            // direct `<w:tcPr><w:tcMar>` -> row `<w:tblPrEx><w:tblCellMar>` ->
            // direct `<w:tblPr><w:tblCellMar>` -> style `<w:tcPr><w:tcMar>` ->
            // style `<w:tblPr><w:tblCellMar>` (in `default_cell_margin`) -> 0.
            let own_margin = cell
                .properties
                .as_ref()
                .and_then(|properties| properties.cell_margin.as_ref());
            let style_margin = style_cell.cell_margin.as_ref();
            let last_col_end = col_widths.len().saturating_sub(grid_after);
            let is_first_col = col_index == grid_before;
            let span_usize = usize::try_from(grid_span).unwrap_or(usize::MAX).max(1);
            let is_last_col = col_index.saturating_add(span_usize) >= last_col_end;
            // Under w:bidiVisual, cells paint right-to-left while margin_left
            // and margin_right stay physical, so the physical outer edges swap.
            let left_is_outer = if bidi_visual {
                is_last_col
            } else {
                is_first_col
            };
            let right_is_outer = if bidi_visual {
                is_first_col
            } else {
                is_last_col
            };
            let left_spacing = if left_is_outer {
                row_cell_spacing * 2.0
            } else {
                row_cell_spacing
            };
            let right_spacing = if right_is_outer {
                row_cell_spacing * 2.0
            } else {
                row_cell_spacing
            };
            let top_spacing = if row_idx == 0 {
                row_cell_spacing * 2.0
            } else {
                row_cell_spacing
            };
            let bottom_spacing = if row_idx + 1 == num_rows {
                row_cell_spacing * 2.0
            } else {
                row_cell_spacing
            };
            let resolve_edge =
                |get: fn(&rdocx_oxml::table::CT_TblCellMar) -> Option<rdocx_oxml::Twips>,
                 fallback: f64,
                 spacing: f64| {
                    own_margin
                        .and_then(get)
                        .or_else(|| ex_cell_margin.and_then(get))
                        .or_else(|| direct_table_cell_margin.and_then(get))
                        .or_else(|| style_margin.and_then(get))
                        .map_or(fallback, |twips| twips.to_pt())
                        + spacing
                };
            let cell_margin_left = resolve_edge(|m| m.left, row_margin_left, left_spacing);
            let cell_margin_right = resolve_edge(|m| m.right, row_margin_right, right_spacing);
            let cell_margin_top = resolve_edge(|m| m.top, row_margin_top, top_spacing);
            let cell_margin_bottom = resolve_edge(|m| m.bottom, row_margin_bottom, bottom_spacing);

            // Calculate cell width from spanned columns
            let end_col = col_index.saturating_add(span_usize).min(col_widths.len());
            let cell_width: f64 = col_widths
                .get(col_index..end_col)
                .map_or(0.0, |slice| slice.iter().sum());

            let content_width = if cell_width > 0.0 {
                // Keep a tiny positive measure when horizontal margins meet or
                // exceed a positive column width so Word's character-level
                // overlong wrapping still runs instead of leaving words whole.
                (cell_width - cell_margin_left - cell_margin_right).max(0.01)
            } else {
                0.0
            };

            // A rotated cell lays its content out in a same-centre transposed
            // box, so the measure runs along the cell's height rather than its
            // width. The painted box is the cell's height less its left and
            // right margins, because those margins sit across the transposed
            // box, so the measure subtracts the same pair. A row that declares
            // a height gives the measure exactly. An auto-height row grows to
            // the text, so the cell lays out unwrapped and the row becomes the
            // length it produced, which is then the measure the paginator
            // paints into.
            let cell_direction = cell
                .properties
                .as_ref()
                .and_then(|properties| properties.text_direction.as_deref());
            let rotation = cell_rotation(cell);
            if cell_direction.is_some_and(text_direction_stacks_upright) {
                crate::engine::push_unique_diagnostic(
                    diagnostics,
                    UPRIGHT_STACK_DIAGNOSTIC.to_owned(),
                );
            }
            let declared_height = row_properties.height.map(|h| h.to_pt()).unwrap_or(0.0);
            let layout_width = match rotation {
                Some(_) if declared_height > 0.0 => {
                    (declared_height - cell_margin_left - cell_margin_right).max(1.0)
                }
                Some(_) => VERTICAL_AUTO_MEASURE,
                None => content_width,
            };

            // Layout cell content (paragraphs and nested tables)
            let hide_mark = cell
                .properties
                .as_ref()
                .is_some_and(rdocx_oxml::table::CT_TcPr::hide_mark);
            let tc_fit_text = rotation.is_none()
                && cell
                    .properties
                    .as_ref()
                    .is_some_and(rdocx_oxml::table::CT_TcPr::tc_fit_text);
            let (blocks, block_semantics) = if is_vmerge_continue {
                if let Some(sources) = sources {
                    sources.record_table_omission(story, cell_path, num_state);
                }
                (Vec::new(), Vec::new())
            } else {
                layout_cell_content(
                    &cell.content,
                    layout_width,
                    section_geometry,
                    styles,
                    input,
                    media,
                    fm,
                    num_state,
                    diagnostics,
                    sources,
                    story,
                    cell_path,
                    style_cell.paragraph_properties.as_ref(),
                    style_cell.run_properties.as_ref(),
                    cell_shading,
                    doc_grid,
                    main_story,
                    hide_mark,
                    true,
                    tc_fit_text,
                )?
            };

            // A rotated cell contributes the transposed box's measure to the
            // row, because its line direction runs down the cell. The left and
            // right margins are added back, so the row height the paginator
            // then strips them from is exactly the measure this laid out at.
            let content_height: f64 = if is_vmerge_continue {
                0.0
            } else if rotation.is_some() {
                measured_content_width(&blocks) + cell_margin_left + cell_margin_right
            } else {
                cell_blocks_height(&blocks, layout_width) + cell_margin_top + cell_margin_bottom
            };

            let v_align = cell
                .properties
                .as_ref()
                .and_then(|p| p.v_align)
                .or(style_cell.v_align);

            cells.push(TableCell {
                structure_id: None,
                blocks,
                width: cell_width,
                height: content_height,
                grid_span,
                is_vmerge_continue,
                starts_vmerge,
                merged_height: content_height,
                merge_with_below: false,
                clip_content: false,
                col_index,
                borders: cell_borders,
                diagonal_tl2br,
                diagonal_tr2bl,
                shading: cell_shading,
                margin_left: cell_margin_left,
                margin_right: cell_margin_right,
                margin_top: cell_margin_top,
                margin_bottom: cell_margin_bottom,
                border_band_top: 0.0,
                border_band_bottom: 0.0,
                is_first_row: row_idx == 0,
                is_last_row: row_idx == num_rows - 1,
                v_align,
                rotation,
            });
            cell_semantics.push(CellSemantics {
                blocks: block_semantics,
            });

            col_index = col_index.saturating_add(span_usize);
        }

        // Word aligns top-aligned (and bottom-aligned) upright cells across a
        // row to the row's largest top and bottom cell margins when only some
        // cells specify `w:tcMar`. `starts_vmerge` cells share the row's top
        // edge but terminate on a later row, so they omit `row_max_margin_bottom`.
        let row_max_margin_top = cells
            .iter()
            .filter(|cell| !cell.is_vmerge_continue && cell.rotation.is_none())
            .map(|cell| cell.margin_top)
            .fold(0.0f64, f64::max);
        let row_max_margin_bottom = cells
            .iter()
            .filter(|cell| {
                !cell.is_vmerge_continue && !cell.starts_vmerge && cell.rotation.is_none()
            })
            .map(|cell| cell.margin_bottom)
            .fold(0.0f64, f64::max);
        for cell in &mut cells {
            if cell.is_vmerge_continue || cell.rotation.is_some() {
                continue;
            }
            let delta_top = (row_max_margin_top - cell.margin_top).max(0.0);
            let delta_bottom = if cell.starts_vmerge {
                0.0
            } else {
                (row_max_margin_bottom - cell.margin_bottom).max(0.0)
            };
            if delta_top > 0.0 || delta_bottom > 0.0 {
                cell.margin_top += delta_top;
                cell.margin_bottom += delta_bottom;
                cell.height += delta_top + delta_bottom;
                cell.merged_height = cell.height;
            }
        }

        let max_cell_height = cells
            .iter()
            .filter(|cell| !cell.starts_vmerge && !cell.is_vmerge_continue)
            .map(|cell| cell.height)
            .fold(0.0f64, f64::max);
        let specified_height = row_properties.height.map(|h| h.to_pt()).unwrap_or(0.0);
        let exact =
            row_properties.height_rule.as_deref() == Some("exact") && specified_height > 0.0;
        exact_rows.push(exact);
        for cell in &mut cells {
            cell.clip_content = exact && !cell.is_vmerge_continue;
        }
        // In Word, `w:trHeight` with `atLeast` (or omitted `hRule`) defines the
        // minimum inner cell height before adding vertical cell margins.
        let max_vertical_margins = cells
            .iter()
            .filter(|cell| !cell.starts_vmerge && !cell.is_vmerge_continue)
            .map(|cell| cell.margin_top + cell.margin_bottom)
            .fold(0.0f64, f64::max);
        let min_row_height = if !exact && specified_height > 0.0 {
            specified_height + max_vertical_margins
        } else {
            specified_height
        };
        let row_height = if exact {
            specified_height
        } else {
            max_cell_height.max(min_row_height)
        };
        content_row_heights.push(max_cell_height);
        min_row_heights.push(min_row_height);
        row_v_margins.push(max_vertical_margins);

        let keep_with_next = !is_header
            && cells
                .iter()
                .find(|cell| !cell.is_vmerge_continue)
                .and_then(|cell| cell.blocks.last())
                .is_some_and(|block| matches!(block, CellBlock::Paragraph(para) if para.keep_next));

        rows.push(TableRow {
            structure_id: None,
            cells,
            height: row_height,
            is_header,
            cant_split: row_properties.cant_split.unwrap_or(false),
            keep_with_next,
            min_height: if exact { 0.0 } else { specified_height },
            offset_left,
            table_borders: row_table_borders,
            legacy_three_line_split: input.legacy_table_positioning,
        });
        let row_has_tracked_revision = word_row_bars
            && (table_has_tracked_revision
                || row.has_tbl_pr_ex_change()
                || row
                    .properties
                    .as_ref()
                    .is_some_and(rdocx_oxml::table::CT_TrPr::has_tracked_revision)
                || source_cells.iter().any(|(cell, _, span)| {
                    span.is_some()
                        && cell
                            .properties
                            .as_ref()
                            .is_some_and(rdocx_oxml::table::CT_TcPr::has_tracked_revision)
                }));
        let mut deleted_cell_authors = Vec::new();
        let mut inserted_cell_authors = Vec::new();
        if input.revision_view == RevisionView::Tracked {
            let mut prev_deleted_author: Option<String> = None;
            let mut prev_inserted_author: Option<String> = None;
            for (cell, _, span) in &source_cells {
                let current_deleted = span.and_then(|_| cell.cell_deletion_author());
                if let Some(ref author) = current_deleted
                    && prev_deleted_author.as_deref() != Some(author.as_str())
                {
                    deleted_cell_authors.push(author.clone());
                }
                prev_deleted_author = current_deleted;

                let current_inserted = span.and_then(|_| cell.cell_insertion_author());
                if let Some(ref author) = current_inserted
                    && prev_inserted_author.as_deref() != Some(author.as_str())
                {
                    inserted_cell_authors.push(author.clone());
                }
                prev_inserted_author = current_inserted;
            }
        }
        row_semantics.push(RowSemantics {
            cells: cell_semantics,
            has_revision_bar: row_has_tracked_revision,
            deleted_cell_authors,
            inserted_cell_authors,
        });
    }

    for row_index in 0..rows.len() {
        let continuing_spans = rows
            .get(row_index + 1)
            .map(|next_row| {
                next_row
                    .cells
                    .iter()
                    .filter(|cell| cell.is_vmerge_continue)
                    .map(|cell| (cell.col_index, cell.grid_span))
                    .collect::<Vec<_>>()
            })
            .unwrap_or_default();
        for cell in &mut rows[row_index].cells {
            cell.merge_with_below = continuing_spans.contains(&(cell.col_index, cell.grid_span));
        }
    }

    // Word gives a horizontal border its own height between two rows rather
    // than drawing it over their content. Compute the boundary bands before
    // resolving vertical merges so overlapping spans account for the interior
    // border bands between their rows and never double-count them.
    let bands = border_bands(&rows, table_borders.as_ref());
    let table_bottom_band = |last_row: usize| {
        if last_row + 1 == num_rows {
            bands[num_rows]
        } else {
            0.0
        }
    };

    // Resolve vertical merges over exact logical grid spans in ascending
    // `last_row` order so shorter merges grow their final row before taller
    // overlapping merges evaluate the combined span height. Only the last
    // non-exact row grows when the restart content exceeds the full span.
    let mut spans = Vec::new();
    for row_index in 0..rows.len() {
        for cell_index in 0..rows[row_index].cells.len() {
            let cell = &rows[row_index].cells[cell_index];
            if !cell.starts_vmerge {
                continue;
            }
            let start_col = cell.col_index;
            let grid_span = cell.grid_span;
            let mut last_row = row_index;
            while let Some(next_row) = rows.get(last_row + 1) {
                let continues = next_row.cells.iter().any(|next| {
                    next.is_vmerge_continue
                        && next.col_index == start_col
                        && next.grid_span == grid_span
                });
                if !continues {
                    break;
                }
                last_row += 1;
            }
            spans.push((row_index, cell_index, last_row, cell.height));
        }
    }
    spans.sort_by_key(|&(row_index, cell_index, last_row, _)| (last_row, row_index, cell_index));
    for &(row_index, _, last_row, required) in &spans {
        let base_height: f64 = rows[row_index..=last_row]
            .iter()
            .map(|row| row.height)
            .sum();
        let interior_bands: f64 = ((row_index + 1)..=last_row)
            .map(|r| {
                if exact_rows[r] {
                    0.0
                } else if r > 0 && min_row_heights[r] > 0.0 && row_v_margins[r] > 0.0 {
                    // Match the post-loop band rule using the pre-vMerge base
                    // height (`content_row_heights[r].max(min_row_heights[r])`),
                    // independent of any prior overlapping `vMerge` growth on `r`.
                    let base = content_row_heights[r].max(min_row_heights[r]);
                    let slack = (base - content_row_heights[r]).max(0.0);
                    (bands[r] - slack).max(0.0)
                } else {
                    bands[r]
                }
            })
            .sum();
        let available = base_height + interior_bands;
        if required > available
            && let Some(grow_row) = (row_index..=last_row)
                .rev()
                .find(|candidate| !exact_rows[*candidate])
        {
            rows[grow_row].height += required - available;
        }
    }

    for (row_index, row) in rows.iter_mut().enumerate() {
        if !exact_rows[row_index] {
            if row_index > 0 && min_row_heights[row_index] > 0.0 && row_v_margins[row_index] > 0.0 {
                // Vertical cell margins already absorb the interior border band
                // on non-exact w:trHeight rows when content does not exceed it.
                let base = content_row_heights[row_index].max(min_row_heights[row_index]);
                let vmerge_growth = (row.height - base).max(0.0);
                let content_plus_band =
                    content_row_heights[row_index] + vmerge_growth + bands[row_index];
                row.height = row.height.max(content_plus_band);
            } else {
                row.height += bands[row_index];
            }
        }
        row.height += table_bottom_band(row_index);
        for cell in &mut row.cells {
            cell.border_band_top = bands[row_index];
            cell.border_band_bottom = table_bottom_band(row_index);
        }
    }

    let mut all_live_header_indices = Vec::new();
    if !header_row_indices.is_empty() && header_row_indices.len() == live_row_count {
        all_live_header_indices = std::mem::take(&mut header_row_indices);
        for row in &mut rows {
            row.is_header = false;
            row.keep_with_next = row
                .cells
                .iter()
                .find(|cell| !cell.is_vmerge_continue)
                .and_then(|cell| cell.blocks.last())
                .is_some_and(|block| matches!(block, CellBlock::Paragraph(para) if para.keep_next));
        }
    }

    // Legacy movement uses the first accepted cell's resolved left margin.
    // Missing indentation differs from an authored or style-inherited zero.
    if top_level
        && input.legacy_table_positioning
        && !bidi_visual
        && floating.is_none()
        && let Some(first) = rows.iter().find_map(|row| row.cells.first())
    {
        match tbl.properties.as_ref().and_then(|properties| properties.jc) {
            Some(ST_Jc::Center) => {}
            Some(ST_Jc::Right | ST_Jc::End) => table_indent += first.margin_left,
            _ if resolved_indent.is_some() => table_indent -= first.margin_left,
            _ => {}
        }
    }

    // Legacy (`compatibilityMode < 15`) margin-anchored or text/default-anchored
    // floating tables without an explicit `w:tblpX` or `w:tblpXSpec` align the
    // first column's text with the left margin by overhanging
    // `first.margin_left`. Modern Word aligns the table box flush at
    // `margin_left`.
    if top_level
        && input.legacy_table_positioning
        && !bidi_visual
        && let Some(floating) = floating.as_deref_mut()
        && let Some(position) = tbl
            .properties
            .as_ref()
            .and_then(|properties| properties.float_position.as_deref())
        && matches!(
            position.horz_anchor,
            None | Some(ST_TblAnchor::Margin | ST_TblAnchor::Text)
        )
        && position.tbl_p_x.is_none()
        && position.tbl_p_x_spec.is_none()
        && let Some(first) = rows.iter().find_map(|row| row.cells.first())
    {
        floating.off_h -= first.margin_left;
    }

    if floating.is_none() {
        let effective_table_jc = effective_table_alignment(table_jc, bidi_visual);
        for (row, override_h) in rows.iter_mut().zip(&row_jc_overrides) {
            if let Some(row_jc) = override_h.jc
                && effective_table_alignment(Some(row_jc), bidi_visual) != effective_table_jc
            {
                let edge_shift = if !bidi_visual && matches!(row_jc, ST_Jc::Left | ST_Jc::Start) {
                    override_h.omitted_before
                } else if bidi_visual && matches!(row_jc, ST_Jc::Right | ST_Jc::Start) {
                    -override_h.omitted_before
                } else {
                    0.0
                };
                let target_x = compute_table_horizontal_offset(
                    Some(row_jc),
                    bidi_visual,
                    available_width,
                    override_h.actual_width,
                    override_h.indent.or(resolved_indent).unwrap_or(0.0),
                );
                row.offset_left = target_x + edge_shift - table_indent;
            } else if let Some(ex_indent) = override_h.indent
                && effective_table_alignment(override_h.jc.or(table_jc), bidi_visual)
                    == EffectiveTableAlign::Start
            {
                let delta = ex_indent - resolved_indent.unwrap_or(0.0);
                row.offset_left += if bidi_visual { -delta } else { delta };
            }
        }
    }

    let row_heights = rows.iter().map(|row| row.height).collect::<Vec<_>>();
    for (row, height) in rows.iter_mut().zip(&row_heights) {
        for cell in &mut row.cells {
            cell.height = *height;
            cell.merged_height = *height;
        }
    }
    for (row_index, cell_index, last_row, required) in spans {
        let restart = &mut rows[row_index].cells[cell_index];
        restart.merged_height = row_heights[row_index..=last_row].iter().sum();
        restart.is_last_row = last_row + 1 == num_rows;
        restart.border_band_bottom = table_bottom_band(last_row);
        restart.clip_content = required > restart.merged_height;
    }

    let mut table_borders = table_borders;
    if let Some(borders) = table_borders.as_mut() {
        crate::engine::apply_theme_to_tbl_borders(borders, input.theme.as_ref());
    }

    Ok((
        TableBlock {
            structure_id: None,
            col_widths,
            rows,
            header_row_indices,
            all_live_header_indices,
            all_rows_removed: live_row_count == 0 && !source_rows.is_empty(),
            table_width,
            table_indent,
            borders: table_borders,
            bidi_visual,
            floating,
        },
        TableSemantics {
            rows: row_semantics,
        },
    ))
}

/// The border one side of a cell draws, or `None` when it draws none.
///
/// The cell's own edge wins over the table's, on the outside of the table as
/// on the inside, so a `nil` cell edge removes it. Word reads a `none` cell
/// edge as unset, so that one falls back to the table's edge.
pub(crate) fn resolved_cell_edge<'a>(
    cell_edge: Option<&'a CT_BorderEdge>,
    table_edge: Option<&'a CT_BorderEdge>,
) -> Option<&'a CT_BorderEdge> {
    let edge = match cell_edge {
        Some(edge) if edge.val != ST_Border::None => edge,
        _ => table_edge?,
    };
    // A picture border has no line to draw, so that side draws none.
    (!edge.val.is_none() && !matches!(edge.val, ST_Border::Art(_))).then_some(edge)
}

/// The height in points a horizontal border takes between two rows. Double,
/// triple, and compound thin/thick styles reserve the full multi-stroke band
/// that `render_cell_borders` paints.
pub(crate) fn border_band(edge: &CT_BorderEdge) -> f64 {
    // Word reserves the raw sz/8 layout band in table row geometry (0.125 pt
    // for w:sz="1") and clamps only the painted stroke thickness to 0.25 pt.
    let width = edge.sz.unwrap_or(4) as f64 / 8.0;
    match edge.val {
        ST_Border::Double | ST_Border::Triple => 3.0 * width,
        ST_Border::ThinThickSmallGap | ST_Border::ThickThinSmallGap => {
            (width * 0.5).max(0.25) + (width * 1.5).max(0.75) + (width * 0.75).max(0.5)
        }
        ST_Border::ThinThickMediumGap | ST_Border::ThickThinMediumGap => {
            (width * 0.5).max(0.25) + (width * 1.5).max(0.75) + (width * 1.5 * 0.75).max(0.5)
        }
        ST_Border::ThinThickLargeGap | ST_Border::ThickThinLargeGap => {
            (width * 0.5).max(0.25) + (width * 1.5).max(0.75) + (width * 2.0 * 0.75).max(0.5)
        }
        ST_Border::ThinThickThinSmallGap => {
            2.0 * (width * 0.45).max(0.25) + (width * 1.1).max(0.5) + 2.0 * (width * 0.6).max(0.4)
        }
        ST_Border::ThinThickThinMediumGap => {
            2.0 * (width * 0.45).max(0.25)
                + (width * 1.1).max(0.5)
                + 2.0 * (width * 1.5 * 0.6).max(0.4)
        }
        ST_Border::ThinThickThinLargeGap => {
            2.0 * (width * 0.45).max(0.25)
                + (width * 1.1).max(0.5)
                + 2.0 * (width * 2.0 * 0.6).max(0.4)
        }
        _ => width,
    }
}

/// The horizontal border band above each row, then the one below the last.
///
/// The band between two rows is the widest edge that meets there, from the
/// bottom edges of the row above and the top edges of the row below, so a
/// border the two rows share counts once. A vertical merge has no edge where
/// it continues into the next row.
fn border_bands(rows: &[TableRow], table_borders: Option<&CT_TblBorders>) -> Vec<f64> {
    let mut bands = vec![0.0f64; rows.len() + 1];
    for (row_index, row) in rows.iter().enumerate() {
        let first_row = row_index == 0;
        let last_row = row_index + 1 == rows.len();
        let row_table_borders = row.table_borders.as_ref().or(table_borders);
        let table_top = row_table_borders.and_then(|borders| {
            if first_row {
                borders.top.as_ref()
            } else {
                borders.inside_h.as_ref()
            }
        });
        let table_bottom = row_table_borders.and_then(|borders| {
            if last_row {
                borders.bottom.as_ref()
            } else {
                borders.inside_h.as_ref()
            }
        });
        for cell in &row.cells {
            let cell_borders = cell.borders.as_ref();
            if !cell.is_vmerge_continue
                && let Some(edge) = resolved_cell_edge(
                    cell_borders.and_then(|borders| borders.top.as_ref()),
                    table_top,
                )
            {
                bands[row_index] = bands[row_index].max(border_band(edge));
            }
            if !cell.merge_with_below
                && let Some(edge) = resolved_cell_edge(
                    cell_borders.and_then(|borders| borders.bottom.as_ref()),
                    table_bottom,
                )
            {
                bands[row_index + 1] = bands[row_index + 1].max(border_band(edge));
            }
        }
    }
    bands
}

fn resolve_base_table_properties(table: &CT_Tbl, styles: &CT_Styles) -> CT_TblPr {
    let direct = table.properties.as_ref();
    let selected_style_id = direct
        .and_then(|properties| properties.style_id.as_deref())
        .or_else(|| {
            styles
                .get_default(rdocx_oxml::styles::StyleType::Table)
                .map(|style| style.style_id.as_str())
        });
    let mut chain = Vec::new();
    let mut current = selected_style_id;
    let mut visited = std::collections::HashSet::new();
    while let Some(style_id) = current.filter(|style_id| visited.insert(*style_id)) {
        let Some(style) = styles.get_by_id(style_id) else {
            break;
        };
        chain.push(style);
        current = style.based_on.as_deref();
    }

    let mut resolved = CT_TblPr {
        style_id: selected_style_id.map(str::to_owned),
        ..CT_TblPr::default()
    };
    for style in chain.into_iter().rev() {
        if let Some(properties) = &style.table_properties {
            overlay_table_properties(&mut resolved, properties);
        }
        // Native controls qualify this fixed built-in identity and metadata,
        // not arbitrary defaults. Only the effective base left edge changes.
        if style.style_id == "TableNormal"
            && style.name.as_deref() == Some("Normal Table")
            && style.style_type == rdocx_oxml::styles::StyleType::Table
            && style.is_default
            && style.based_on.is_none()
            && style.ui_priority == Some(99)
            && style.semi_hidden == Some(true)
            && style.unhide_when_used == Some(true)
            && style.table_properties.as_ref().is_some_and(|properties| {
                properties
                    .indent
                    .as_ref()
                    .is_some_and(|indent| indent.width_type == "dxa" && indent.w == 0)
                    && properties.cell_margin.as_ref().is_some_and(|margin| {
                        margin.top == Some(rdocx_oxml::Twips(0))
                            && margin.bottom == Some(rdocx_oxml::Twips(0))
                    })
            })
        {
            resolved
                .cell_margin
                .get_or_insert_with(Default::default)
                .left = Some(rdocx_oxml::Twips(108));
        }
    }
    if let Some(properties) = direct {
        overlay_table_properties(&mut resolved, properties);
    }
    resolved
}

/// Resolve one row's effective properties base-first.
///
/// The table style's base `w:trPr` applies first, then every conditional
/// region that scopes a whole row, in the same ascending priority the cell
/// layers use, then the row's own direct properties.
fn resolve_row_properties(
    table: &CT_Tbl,
    styles: &CT_Styles,
    row: &CT_Row,
    row_index: usize,
    row_count: usize,
    column_count: usize,
    look_override: Option<&rdocx_oxml::table::CT_TblLook>,
) -> CT_TrPr {
    let mut resolved = CT_TrPr::default();
    if let Some(mut style_id) = table
        .properties
        .as_ref()
        .and_then(|properties| properties.style_id.as_deref())
        .or_else(|| {
            styles
                .get_default(rdocx_oxml::styles::StyleType::Table)
                .map(|style| style.style_id.as_str())
        })
    {
        // Most derived first, so `rev()` below applies from the base outwards.
        let mut chain = Vec::new();
        let mut visited = std::collections::HashSet::new();
        while visited.insert(style_id) {
            let Some(style) = styles.get_by_id(style_id) else {
                break;
            };
            chain.push(style);
            let Some(base) = style.based_on.as_deref() else {
                break;
            };
            style_id = base;
        }
        for style in chain.iter().rev() {
            if let Some(properties) = &style.table_row_properties {
                overlay_row_properties(&mut resolved, properties);
            }
        }
        let selectors = row
            .properties
            .as_ref()
            .and_then(|properties| properties.cnf_style.as_deref())
            .map(|value| vec![value])
            .unwrap_or_default();
        for region in applicable_table_regions(
            table,
            row_index,
            0,
            row_count,
            column_count,
            band_size(
                table
                    .properties
                    .as_ref()
                    .and_then(|properties| properties.row_band_size),
            ),
            1,
            &selectors,
            look_override,
        )
        .into_iter()
        .filter(|region| region_scopes_a_whole_row(*region))
        {
            for style in chain.iter().rev() {
                for conditional in style
                    .conditional_table_styles
                    .iter()
                    .filter(|conditional| conditional.region == Some(region))
                {
                    if let Some(properties) = &conditional.row_properties {
                        overlay_row_properties(&mut resolved, properties);
                    }
                }
            }
        }
    }
    if let Some(direct) = row.properties.as_ref() {
        overlay_row_properties(&mut resolved, direct);
    }
    resolved
}

/// Whether a conditional region applies to every cell of a row.
///
/// A column or corner region formats part of a row, so its `w:trPr` cannot
/// decide that row's height or grid offsets.
fn region_scopes_a_whole_row(region: TableStyleRegion) -> bool {
    matches!(
        region,
        TableStyleRegion::WholeTable
            | TableStyleRegion::Band1Horz
            | TableStyleRegion::Band2Horz
            | TableStyleRegion::FirstRow
            | TableStyleRegion::LastRow
    )
}

/// Absent means one row or column per band, which is what Word assumes.
fn band_size(size: Option<u32>) -> usize {
    size.unwrap_or(1).max(1) as usize
}

fn overlay_row_properties(target: &mut CT_TrPr, source: &CT_TrPr) {
    if source.height.is_some() {
        target.height = source.height;
    }
    if source.height_rule.is_some() {
        target.height_rule.clone_from(&source.height_rule);
    }
    if source.header.is_some() {
        target.header = source.header;
    }
    if source.jc.is_some() {
        target.jc = source.jc;
    }
    if source.grid_before.is_some() {
        target.grid_before = source.grid_before;
    }
    if source.grid_after.is_some() {
        target.grid_after = source.grid_after;
    }
    if source.width_before.is_some() {
        target.width_before.clone_from(&source.width_before);
    }
    if source.width_after.is_some() {
        target.width_after.clone_from(&source.width_after);
    }
    if source.cell_spacing.is_some() {
        target.cell_spacing.clone_from(&source.cell_spacing);
    }
    if source.hidden.is_some() {
        target.hidden = source.hidden;
    }
    if source.cant_split.is_some() {
        target.cant_split = source.cant_split;
    }
    if source.cnf_style.is_some() {
        target.cnf_style.clone_from(&source.cnf_style);
    }
}

/// Resolve a table measurement onto points, or `None` when the spelling
/// carries no length, which is `auto` or `nil`.
///
/// `percentage_base` is what a `pct` measurement is a percentage of. That is
/// the caller's width for a table width and the table's own width for a row
/// or cell measurement inside it.
fn table_width_to_pt(width: Option<&CT_TblWidth>, percentage_base: f64) -> Option<f64> {
    let width = width?;
    match width.width_type.as_str() {
        "dxa" => Some(width.w as f64 / 20.0),
        "pct" => Some(percentage_base * width.w as f64 / 5000.0),
        _ => None,
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum EffectiveTableAlign {
    Left,
    Start,
    Center,
    Right,
}

fn effective_table_alignment(jc: Option<ST_Jc>, bidi_visual: bool) -> EffectiveTableAlign {
    if bidi_visual {
        match jc {
            Some(ST_Jc::Center) => EffectiveTableAlign::Center,
            Some(ST_Jc::Left | ST_Jc::End) => EffectiveTableAlign::Left,
            Some(ST_Jc::Right) => EffectiveTableAlign::Right,
            _ => EffectiveTableAlign::Start,
        }
    } else {
        match jc {
            Some(ST_Jc::Center) => EffectiveTableAlign::Center,
            Some(ST_Jc::Right | ST_Jc::End) => EffectiveTableAlign::Right,
            _ => EffectiveTableAlign::Start,
        }
    }
}

fn compute_table_horizontal_offset(
    jc: Option<ST_Jc>,
    bidi_visual: bool,
    available_width: f64,
    width: f64,
    indent: f64,
) -> f64 {
    if bidi_visual {
        match jc {
            Some(ST_Jc::Center) => (available_width - width) / 2.0,
            Some(ST_Jc::Left | ST_Jc::End) => 0.0,
            Some(ST_Jc::Right) => available_width - width,
            _ => available_width - width - indent,
        }
    } else {
        match jc {
            Some(ST_Jc::Center) => (available_width - width) / 2.0,
            Some(ST_Jc::Right | ST_Jc::End) => available_width - width,
            _ => indent,
        }
    }
}

pub(crate) fn table_resolves_floating(tbl: &CT_Tbl, styles: &CT_Styles) -> bool {
    let resolved = resolve_base_table_properties(tbl, styles);
    floating_table(&resolved).is_some()
}

fn overlay_table_properties(target: &mut CT_TblPr, source: &CT_TblPr) {
    if source.style_id.is_some() {
        target.style_id.clone_from(&source.style_id);
    }
    if source.row_band_size.is_some() {
        target.row_band_size = source.row_band_size;
    }
    if source.column_band_size.is_some() {
        target.column_band_size = source.column_band_size;
    }
    if source.width.is_some() {
        target.width.clone_from(&source.width);
    }
    if source.jc.is_some() {
        target.jc = source.jc;
    }
    if let Some(borders) = &source.borders {
        overlay_borders(&mut target.borders, borders);
    }
    if let Some(margins) = &source.cell_margin {
        let target = target.cell_margin.get_or_insert_default();
        if margins.top.is_some() {
            target.top = margins.top;
        }
        if margins.bottom.is_some() {
            target.bottom = margins.bottom;
        }
        if margins.left.is_some() {
            target.left = margins.left;
        }
        if margins.right.is_some() {
            target.right = margins.right;
        }
    }
    if source.layout.is_some() {
        target.layout.clone_from(&source.layout);
    }
    if source.float_position.is_some() {
        target.float_position.clone_from(&source.float_position);
    }
    if source.overlap.is_some() {
        target.overlap = source.overlap;
    }
    if source.bidi_visual.is_some() {
        target.bidi_visual = source.bidi_visual;
    }
    if source.cell_spacing.is_some() {
        target.cell_spacing.clone_from(&source.cell_spacing);
    }
    if source.indent.is_some() {
        target.indent.clone_from(&source.indent);
    }
    if source.shading.is_some() {
        target.shading.clone_from(&source.shading);
    }
    if let Some(look) = &source.look {
        let target = target.look.get_or_insert_default();
        if look.val.is_some() {
            target.val.clone_from(&look.val);
        }
        if look.first_row.is_some() {
            target.first_row = look.first_row;
        }
        if look.last_row.is_some() {
            target.last_row = look.last_row;
        }
        if look.first_column.is_some() {
            target.first_column = look.first_column;
        }
        if look.last_column.is_some() {
            target.last_column = look.last_column;
        }
        if look.no_h_band.is_some() {
            target.no_h_band = look.no_h_band;
        }
        if look.no_v_band.is_some() {
            target.no_v_band = look.no_v_band;
        }
    }
}

/// The line-length measure an auto-height rotated cell lays out against.
///
/// A rotated cell's line direction runs down the cell, so its measure is the
/// row height. An auto-height row has no height until its content produces
/// one, and Word grows such a row to the text rather than wrapping it, so the
/// cell lays out against a measure only a forced break ends a line inside.
/// Measuring it against the column width instead would wrap on the stacking
/// axis, and the stack would then be taller than the column is wide.
const VERTICAL_AUTO_MEASURE: f64 = AUTOFIT_MAX_TRIAL_WIDTH;

/// The trial width a maximum content measurement is taken against.
///
/// Wide enough that only a forced break ends a line, so the longest line is
/// the paragraph's natural width.
const AUTOFIT_MAX_TRIAL_WIDTH: f64 = 10_000.0;

/// The trial width a minimum content measurement is taken against.
///
/// One point, so every breakable opportunity is taken and the longest line is
/// the longest unbreakable run of text.
const AUTOFIT_MIN_TRIAL_WIDTH: f64 = 1.0;

/// Compute content-driven column widths, or `None` when autofit does not
/// engage and the declared grid stands.
///
/// Autofit engages only when the effective `w:tblLayout` is autofit or absent
/// **and** the effective `w:tblW` type is `auto` or absent. That is narrower
/// than the literal ECMA default, which applies autofit whenever
/// `w:tblLayout` is absent. The narrowing is deliberate: it keeps an authored
/// `dxa` or `pct` table on the declared grid, so adopting the wider predicate
/// stays a separate reviewed change rather than a side effect of this one.
///
/// Measurement runs the production cell path twice, once at a wide trial
/// width for the maximum content width and once at a minimal trial width for
/// the minimum. It consumes a clone of the numbering state and discards its
/// diagnostics, because the production pass that follows emits both for real.
#[allow(clippy::too_many_arguments)]
fn autofit_column_widths(
    tbl: &CT_Tbl,
    direct_table_cell_margin: Option<&rdocx_oxml::table::CT_TblCellMar>,
    authored_width_type: Option<&str>,
    available_width: f64,
    styles: &CT_Styles,
    input: &LayoutInput,
    media: &MediaRegistry,
    fm: &mut FontManager,
    num_state: &NumberingState,
    story: &WordStory,
    path: &[usize],
    doc_grid: Option<&CT_DocGrid>,
    main_story: bool,
) -> Result<Option<Vec<f64>>> {
    let properties = tbl.properties.as_ref();
    let layout_attr = properties.and_then(|properties| properties.layout.as_deref());
    let explicit_autofit = layout_attr == Some("autofit");
    // ECMA defaults absent `w:tblLayout` to autofit. When `w:tblW` is
    // explicitly `auto` and cells do not carry explicit `dxa` widths, autofit
    // sizes columns to content (matching Word on auto-width tables with dummy
    // `tblGrid`), while keeping explicit-`dxa` conformance tables and omitted-
    // `tblW` narrow grids on their declared grid widths.
    let implicit_auto_autofit = layout_attr.is_none() && authored_width_type == Some("auto");
    let auto_width = !matches!(authored_width_type, Some(kind) if kind != "auto");
    if (!explicit_autofit && !implicit_auto_autofit) || !auto_width || available_width <= 0.0 {
        return Ok(None);
    }

    let source_rows = accepted_table_rows(tbl, path, input);
    if !explicit_autofit && rows_have_explicit_dxa_cell_widths(&source_rows, input.revision_view) {
        return Ok(None);
    }
    let max_projected_cols = source_rows
        .iter()
        .map(|(row, row_path)| {
            let before = usize::try_from(
                row.properties
                    .as_ref()
                    .and_then(|p| p.grid_before)
                    .unwrap_or(0),
            )
            .unwrap_or(usize::MAX);
            let after = usize::try_from(
                row.properties
                    .as_ref()
                    .and_then(|p| p.grid_after)
                    .unwrap_or(0),
            )
            .unwrap_or(usize::MAX);
            let mut spans = 0usize;
            for (_, _, span) in projected_row_cells(row, row_path, input.revision_view) {
                if let Some(span) = span {
                    spans =
                        spans.saturating_add(usize::try_from(span.max(1)).unwrap_or(usize::MAX));
                }
            }
            before.saturating_add(spans).saturating_add(after)
        })
        .max()
        .unwrap_or(0)
        .min(MAX_INFERRED_TABLE_COLS);
    let active_grid_cols = tbl.grid.as_ref().map_or(0, |grid| grid.columns.len());
    let hist_grid_widths: Option<Vec<f64>> =
        if input.revision_view == RevisionView::Tracked && max_projected_cols > active_grid_cols {
            tbl.grid
                .as_ref()
                .and_then(|grid| grid.grid_change_xml.as_deref())
                .and_then(parse_grid_change_columns)
        } else {
            None
        };
    let hist_grid_cols = hist_grid_widths
        .as_ref()
        .map_or(0, |cols| cols.len().min(MAX_INFERRED_TABLE_COLS));
    let column_count = if input.revision_view == RevisionView::Tracked {
        active_grid_cols
            .max(hist_grid_cols)
            .max(max_projected_cols)
            .min(MAX_INFERRED_TABLE_COLS)
    } else if active_grid_cols > 0 {
        active_grid_cols.min(MAX_INFERRED_TABLE_COLS)
    } else {
        max_projected_cols.min(MAX_INFERRED_TABLE_COLS)
    };
    if column_count == 0 {
        return Ok(None);
    }

    let default_cell_margin = properties.and_then(|properties| properties.cell_margin.as_ref());
    let table_cell_spacing = properties
        .and_then(|properties| properties.cell_spacing.as_ref())
        .map(|spacing| {
            table_width_to_pt(Some(spacing), available_width)
                .unwrap_or(0.0)
                .max(0.0)
        });

    let mut minima = vec![0.0f64; column_count];
    let mut maxima = vec![0.0f64; column_count];
    let mut deferred_spans: Vec<(usize, usize, f64, f64)> = Vec::new();
    let row_count = source_rows.len();
    for (row_index, (row, row_path)) in source_rows.iter().enumerate() {
        let row_tbl_pr_ex = row.parsed_table_property_exception();
        let row_look_override = row_tbl_pr_ex.as_ref().and_then(|ex| ex.look.as_ref());
        let ex_cell_margin = row_tbl_pr_ex
            .as_ref()
            .and_then(|ex| ex.cell_margin.as_ref());
        // Resolved, not direct, so measurement assigns cells to the same grid
        // columns the production pass will.
        let row_properties = resolve_row_properties(
            tbl,
            styles,
            row,
            row_index,
            row_count,
            column_count,
            row_look_override,
        );
        let row_cell_spacing = row_properties
            .cell_spacing
            .as_ref()
            .or_else(|| {
                row_tbl_pr_ex
                    .as_ref()
                    .and_then(|ex| ex.cell_spacing.as_ref())
            })
            .map(|spacing| {
                table_width_to_pt(Some(spacing), available_width)
                    .unwrap_or(0.0)
                    .max(0.0)
            })
            .or(table_cell_spacing)
            .unwrap_or(0.0);
        let first_col = (row_properties.grid_before.unwrap_or(0) as usize).min(column_count);
        let last_col_end = column_count.saturating_sub(
            (row_properties.grid_after.unwrap_or(0) as usize)
                .min(column_count.saturating_sub(first_col)),
        );
        let mut col_index = first_col;
        for (cell, cell_path, span) in &projected_row_cells(row, row_path, input.revision_view) {
            let Some(grid_span) = span else { continue };
            let end = (col_index + (*grid_span).max(1) as usize).min(column_count);
            if col_index >= end {
                col_index = end;
                continue;
            }
            // Match the final pass's direct, edgewise cell overlay. A missing
            // edge inherits row `w:tblPrEx` then the table, while an explicit
            // zero remains zero. Cell spacing applies `w` to interior edges
            // (`2 * w` between adjacent cells) and `2 * w` to outer table edges.
            let left_spacing = if col_index == first_col {
                row_cell_spacing * 2.0
            } else {
                row_cell_spacing
            };
            let right_spacing = if end >= last_col_end {
                row_cell_spacing * 2.0
            } else {
                row_cell_spacing
            };
            let style_cell = resolve_table_style_cell(
                tbl,
                styles,
                row_index,
                col_index,
                row_count,
                column_count,
                &cell_conditional_selectors(row, cell),
                row_look_override,
            );
            let own_margin = cell
                .properties
                .as_ref()
                .and_then(|properties| properties.cell_margin.as_ref());
            let style_margin = style_cell.cell_margin.as_ref();
            let horizontal_margin = own_margin
                .and_then(|margin| margin.left)
                .or_else(|| ex_cell_margin.and_then(|margin| margin.left))
                .or_else(|| direct_table_cell_margin.and_then(|margin| margin.left))
                .or_else(|| style_margin.and_then(|margin| margin.left))
                .or_else(|| default_cell_margin.and_then(|margin| margin.left))
                .map_or(0.0, |value| value.to_pt())
                + own_margin
                    .and_then(|margin| margin.right)
                    .or_else(|| ex_cell_margin.and_then(|margin| margin.right))
                    .or_else(|| direct_table_cell_margin.and_then(|margin| margin.right))
                    .or_else(|| style_margin.and_then(|margin| margin.right))
                    .or_else(|| default_cell_margin.and_then(|margin| margin.right))
                    .map_or(0.0, |value| value.to_pt())
                + left_spacing
                + right_spacing;
            let (minimum, mut maximum) = match declared_nested_grid_width(cell) {
                // Laying a nested table out at two trial widths would make it
                // autofit twice as well, so a table nested `n` deep would cost
                // three to the `n`. Its declared grid is the answer here, and
                // the production pass below still measures it for real.
                Some(declared) => {
                    let width = declared.min(available_width).max(0.0) + horizontal_margin;
                    (width, width)
                }
                None => {
                    // A rotated cell is measured in its transposed box, so the
                    // width it needs is the stacked height of its lines, not
                    // their length. Its line length belongs to the row height.
                    let rotated = cell_rotation(cell).is_some();
                    let hide_mark = cell
                        .properties
                        .as_ref()
                        .is_some_and(rdocx_oxml::table::CT_TcPr::hide_mark);
                    let mut measure =
                        |trial_width: f64, break_overlong_words: bool| -> Result<f64> {
                            let mut measurement_state = num_state.clone();
                            let mut measurement_diagnostics = Vec::new();
                            let (blocks, _) = layout_cell_content(
                                &cell.content,
                                trial_width,
                                None,
                                styles,
                                input,
                                media,
                                fm,
                                &mut measurement_state,
                                &mut measurement_diagnostics,
                                None,
                                story,
                                cell_path,
                                style_cell.paragraph_properties.as_ref(),
                                style_cell.run_properties.as_ref(),
                                // Text colour does not change a measured width.
                                None,
                                doc_grid,
                                main_story,
                                hide_mark,
                                break_overlong_words,
                                false,
                            )?;
                            Ok(if rotated {
                                cell_blocks_height(&blocks, trial_width)
                            } else {
                                measured_content_width(&blocks)
                            })
                        };
                    if rotated {
                        // The stacked height runs the other way to a content
                        // width across the two trials: a one-point trial puts
                        // one word on every line and makes the stack as tall
                        // as it can be. Measuring a rotated cell at the narrow
                        // trial would hand its minimum the largest number it
                        // can produce, so it is measured once, at the width
                        // its lines will actually have.
                        let width =
                            measure(AUTOFIT_MAX_TRIAL_WIDTH, true)?.max(0.0) + horizontal_margin;
                        (width, width)
                    } else {
                        // Disable character-level overlong word splitting on
                        // the narrow trial so `minimum` measures the longest
                        // unbreakable word rather than one glyph. When
                        // `<w:noWrap/>` is active on the cell (or its table
                        // style), raise `minimum` to the unwrapped single-line
                        // content width (capped at `available_width`).
                        let no_wrap = cell
                            .properties
                            .as_ref()
                            .and_then(|properties| properties.no_wrap)
                            .or(style_cell.no_wrap)
                            == Some(true);
                        let maximum =
                            measure(AUTOFIT_MAX_TRIAL_WIDTH, true)?.max(0.0) + horizontal_margin;
                        let minimum = if no_wrap {
                            maximum.min(available_width)
                        } else {
                            measure(AUTOFIT_MIN_TRIAL_WIDTH, false)?.max(0.0) + horizontal_margin
                        };
                        (minimum, maximum)
                    }
                }
            };
            maximum = maximum.max(minimum);
            // A cell's own preferred width sets its target maximum (whether
            // narrower or wider than unwrapped content), never below what the
            // content needs to render its longest unbreakable word.
            if let Some(preferred) = table_width_to_pt(
                cell.properties
                    .as_ref()
                    .and_then(|properties| properties.width.as_ref()),
                available_width,
            ) {
                maximum = preferred.max(minimum);
            }
            if end - col_index == 1 {
                minima[col_index] = minima[col_index].max(minimum);
                maxima[col_index] = maxima[col_index].max(maximum);
            } else {
                deferred_spans.push((col_index, end, minimum, maximum));
            }
            col_index = end;
        }
    }

    if let Some(ref hist) = hist_grid_widths {
        let active: Vec<f64> = tbl
            .grid
            .as_ref()
            .map(|grid| grid.columns.iter().map(|c| c.width.to_pt()).collect())
            .unwrap_or_default();
        let aligned = merge_tracked_active_and_historical_grid(
            &active,
            hist,
            &source_rows,
            column_count,
            input.revision_view,
        );
        for (column, &aligned_w) in aligned.iter().enumerate().take(column_count) {
            if maxima[column] < 0.01 && aligned_w > 0.0 {
                minima[column] = minima[column].max(aligned_w.min(available_width));
                maxima[column] = aligned_w;
            }
        }
    }
    for column in 0..column_count {
        maxima[column] = maxima[column].max(minima[column]);
    }

    // Distribute multi-column span requirements in a second pass (ascending span
    // length), adding only the positive deficit above what the spanned columns
    // already provide and weighting by each column's existing natural maximum
    // width so wide banner headers do not inflate narrow columns.
    deferred_spans.sort_by_key(|&(start, end, _, _)| end - start);
    for (start, end, minimum, maximum) in deferred_spans {
        let span = (end - start) as f64;
        let weights: Vec<f64> = maxima[start..end].to_vec();
        let weight_sum: f64 = weights.iter().sum();
        let current_min: f64 = minima[start..end].iter().sum();
        if minimum > current_min {
            let deficit = minimum - current_min;
            for column in start..end {
                let share = if weight_sum > 0.0 {
                    weights[column - start] / weight_sum
                } else {
                    1.0 / span
                };
                minima[column] += deficit * share;
                maxima[column] = maxima[column].max(minima[column]);
            }
        }
        let current_max: f64 = maxima[start..end].iter().sum();
        if maximum > current_max {
            let deficit = maximum - current_max;
            for column in start..end {
                let share = if weight_sum > 0.0 {
                    weights[column - start] / weight_sum
                } else {
                    1.0 / span
                };
                maxima[column] += deficit * share;
            }
        }
    }
    let total_min: f64 = minima.iter().sum();
    let total_max: f64 = maxima.iter().sum();
    if total_max < 0.01 {
        // Nothing measurable, so the declared grid is a better answer than a
        // table of zero-width columns.
        return Ok(None);
    }
    let widths = if total_max <= available_width {
        maxima
    } else if total_min >= available_width {
        let scale = available_width / total_min;
        minima.iter().map(|width| width * scale).collect()
    } else {
        let slack = (available_width - total_min) / (total_max - total_min);
        minima
            .iter()
            .zip(&maxima)
            .map(|(minimum, maximum)| minimum + (maximum - minimum) * slack)
            .collect()
    };
    Ok(Some(widths))
}

fn nested_cell_floating(properties: &CT_TblPr) -> Option<FloatingTable> {
    floating_table(properties).filter(|ft| {
        ft.rel_v == ST_RelativeFromV::Paragraph
            && matches!(
                ft.rel_h,
                ST_RelativeFromH::Column | ST_RelativeFromH::Margin
            )
    })
}

#[derive(Default)]
struct NestedFloatBandWidth {
    max_width: f64,
    left_w: f64,
    center_w: f64,
    right_w: f64,
    free_max_right: f64,
}

impl NestedFloatBandWidth {
    fn flush(&mut self) {
        let band_w = self.left_w.max(self.free_max_right) + self.center_w + self.right_w;
        self.max_width = self.max_width.max(band_w);
        self.left_w = 0.0;
        self.center_w = 0.0;
        self.right_w = 0.0;
        self.free_max_right = 0.0;
    }

    fn push_floating(&mut self, floating: &FloatingTable, width: f64) {
        match floating.align_h {
            Some(AnchorAlignH::Left | AnchorAlignH::Inside) => {
                if self.left_w > 0.0 {
                    self.flush();
                }
                self.left_w = width;
            }
            Some(AnchorAlignH::Center) => {
                if self.center_w > 0.0 {
                    self.flush();
                }
                self.center_w = width;
            }
            Some(AnchorAlignH::Right | AnchorAlignH::Outside) => {
                if self.right_w > 0.0 {
                    self.flush();
                }
                self.right_w = width;
            }
            None => {
                let x = floating.off_h.max(0.0);
                if x == 0.0 {
                    if self.left_w > 0.0 {
                        self.flush();
                    }
                    self.left_w = width;
                } else {
                    self.free_max_right = self.free_max_right.max(x + width);
                }
            }
        }
    }

    fn push_block(&mut self, width: f64) {
        self.flush();
        self.max_width = self.max_width.max(width);
    }

    fn finish(mut self) -> f64 {
        self.flush();
        self.max_width
    }
}

/// The widest declared grid among the tables nested directly in one cell, or
/// `None` when the cell holds no nested table.
///
/// This is what keeps autofit measurement linear in nesting depth. It is the
/// declared grid rather than a measured width, so a nested table's own
/// content does not widen the column that holds it.
fn declared_nested_grid_width(cell: &CT_Tc) -> Option<f64> {
    let mut saw_table = false;
    let mut band = NestedFloatBandWidth::default();
    for item in &cell.content {
        match item {
            rdocx_oxml::table::CellContent::Table(nested) => {
                saw_table = true;
                let width = nested
                    .grid
                    .as_ref()
                    .map(|grid| {
                        grid.columns
                            .iter()
                            .map(|column| column.width.to_pt())
                            .sum::<f64>()
                    })
                    .unwrap_or(0.0);
                if let Some(floating) = nested.properties.as_ref().and_then(nested_cell_floating) {
                    band.push_floating(&floating, width);
                } else {
                    band.push_block(width);
                }
            }
            _ => band.flush(),
        }
    }
    saw_table.then(|| band.finish())
}

/// The widest single line any block in a measured cell produced.
fn measured_content_width(blocks: &[CellBlock]) -> f64 {
    let mut band = NestedFloatBandWidth::default();
    for block in blocks {
        match block {
            CellBlock::Paragraph(paragraph) => {
                let w = paragraph.indent_left
                    + paragraph.indent_right
                    + paragraph
                        .lines
                        .iter()
                        .map(|line| line.width)
                        .fold(0.0f64, f64::max);
                band.push_block(w);
            }
            CellBlock::Table(table) => {
                if let Some(floating) = table.floating.as_deref() {
                    band.push_floating(floating, table.table_width);
                } else {
                    band.push_block(table.table_indent + table.table_width);
                }
            }
        }
    }
    band.finish()
}

/// Compute column widths from CT_TblGrid, shrinking to the available width if
/// the declared grid overflows it.
///
/// A grid narrower than the text column keeps its declared width: Word renders
/// a deliberately narrow table at the size the author chose rather than
/// stretching it to the margins, and so do we.
fn rows_have_explicit_dxa_cell_widths(
    rows: &[(&CT_Row, Vec<usize>)],
    revision_view: RevisionView,
) -> bool {
    let all_explicit_dxa = |cells: &[(&CT_Tc, u32)]| {
        !cells.is_empty()
            && cells.iter().all(|(cell, _)| {
                cell.properties
                    .as_ref()
                    .and_then(|properties| properties.width.as_ref())
                    .is_some_and(|width| width.width_type == "dxa" && width.w > 0)
            })
    };
    let mut fallback_banner: Option<Vec<(&CT_Tc, u32)>> = None;
    for (row, row_path) in rows {
        let cells: Vec<(&CT_Tc, u32)> = projected_row_cells(row, row_path, revision_view)
            .into_iter()
            .filter_map(|(cell, _, span)| span.map(|s| (cell, s)))
            .collect();
        if cells.is_empty() {
            continue;
        }
        let is_single_spanning_banner = cells.len() == 1 && cells[0].1 > 1;
        if is_single_spanning_banner {
            fallback_banner.get_or_insert(cells);
            continue;
        }
        return all_explicit_dxa(&cells);
    }
    fallback_banner.is_some_and(|cells| all_explicit_dxa(&cells))
}

fn parse_grid_change_columns(xml: &[u8]) -> Option<Vec<f64>> {
    if xml.is_empty() {
        return None;
    }
    type NsFrame = Vec<(Option<Vec<u8>>, bool)>;
    fn split_qname(qname: &[u8]) -> (Option<&[u8]>, &[u8]) {
        match qname.iter().position(|&b| b == b':') {
            Some(idx) => (Some(&qname[..idx]), &qname[idx + 1..]),
            None => (None, qname),
        }
    }
    let is_word_prefix = |ns_stack: &[NsFrame], prefix: Option<&[u8]>| -> bool {
        for frame in ns_stack.iter().rev() {
            for (bound_prefix, is_word) in frame.iter().rev() {
                if bound_prefix.as_deref() == prefix {
                    return *is_word;
                }
            }
        }
        matches!(prefix, Some(b"w"))
    };
    let push_ns =
        |ns_stack: &mut Vec<NsFrame>, e: &quick_xml::events::BytesStart<'_>| -> Option<()> {
            let mut frame = Vec::new();
            for attr in e.attributes() {
                let attr = attr.ok()?;
                let key = attr.key.as_ref();
                if key == b"xmlns" {
                    frame.push((
                        None,
                        rdocx_oxml::namespace::is_word_namespace(attr.value.as_ref()),
                    ));
                } else if let Some(prefix) = key.strip_prefix(b"xmlns:") {
                    frame.push((
                        Some(prefix.to_vec()),
                        rdocx_oxml::namespace::is_word_namespace(attr.value.as_ref()),
                    ));
                }
            }
            ns_stack.push(frame);
            Some(())
        };
    let parse_w = |e: &quick_xml::events::BytesStart<'_>, ns_stack: &[NsFrame]| -> Option<f64> {
        for attr in e.attributes() {
            let attr = attr.ok()?;
            let (prefix, local) = split_qname(attr.key.as_ref());
            if local != b"w" {
                continue;
            }
            let Some(p) = prefix else {
                continue;
            };
            if !is_word_prefix(ns_stack, Some(p)) {
                continue;
            }
            let raw = std::str::from_utf8(attr.value.as_ref()).ok()?;
            let twips = raw.trim().parse::<i32>().ok()?;
            return Some((twips.max(0) as f64) / 20.0);
        }
        Some(0.0)
    };

    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut buf = Vec::new();
    let mut ns_stack: Vec<NsFrame> = Vec::new();
    let mut depth: usize = 0;
    let mut in_root_grid_change = false;
    let mut in_direct_tbl_grid = false;
    let mut saw_closed_root = false;
    let mut cols = Vec::new();
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(quick_xml::events::Event::Start(ref e)) => {
                push_ns(&mut ns_stack, e)?;
                let qn = e.name();
                let (prefix, local) = split_qname(qn.as_ref());
                let is_word = is_word_prefix(&ns_stack, prefix);
                if depth == 0 && is_word && local == b"tblGridChange" {
                    in_root_grid_change = true;
                } else if depth == 1 && in_root_grid_change && is_word && local == b"tblGrid" {
                    in_direct_tbl_grid = true;
                } else if depth == 2 && in_direct_tbl_grid && is_word && local == b"gridCol" {
                    cols.push(parse_w(e, &ns_stack)?);
                    if cols.len() > MAX_INFERRED_TABLE_COLS {
                        return None;
                    }
                }
                depth = depth.saturating_add(1);
            }
            Ok(quick_xml::events::Event::Empty(ref e)) => {
                push_ns(&mut ns_stack, e)?;
                let qn = e.name();
                let (prefix, local) = split_qname(qn.as_ref());
                let is_word = is_word_prefix(&ns_stack, prefix);
                if depth == 2 && in_direct_tbl_grid && is_word && local == b"gridCol" {
                    cols.push(parse_w(e, &ns_stack)?);
                    if cols.len() > MAX_INFERRED_TABLE_COLS {
                        return None;
                    }
                }
                ns_stack.pop();
            }
            Ok(quick_xml::events::Event::End(_)) => {
                if depth == 0 {
                    return None;
                }
                depth -= 1;
                if depth == 1 && in_direct_tbl_grid {
                    in_direct_tbl_grid = false;
                }
                if depth == 0 && in_root_grid_change {
                    in_root_grid_change = false;
                    saw_closed_root = true;
                }
                ns_stack.pop();
            }
            Ok(quick_xml::events::Event::Eof) => break,
            Err(_) => return None,
            _ => {}
        }
        buf.clear();
    }
    if depth != 0 || !saw_closed_root {
        return None;
    }
    let total: f64 = cols.iter().sum();
    if cols.is_empty() || total < 0.01 {
        None
    } else {
        Some(cols)
    }
}

fn compute_column_widths(
    grid: Option<&CT_TblGrid>,
    available_width: f64,
    table: &CT_Tbl,
    rows: &[(&CT_Row, Vec<usize>)],
    authored_width_type: Option<&str>,
    revision_view: RevisionView,
) -> Vec<f64> {
    let is_fixed_layout = table
        .properties
        .as_ref()
        .and_then(|properties| properties.layout.as_deref())
        == Some("fixed");
    let has_explicit_dxa_widths = is_fixed_layout
        || authored_width_type == Some("dxa")
        || rows_have_explicit_dxa_cell_widths(rows, revision_view);
    let requested_width = table
        .properties
        .as_ref()
        .and_then(|properties| properties.width.as_ref())
        .and_then(|width| match width.width_type.as_str() {
            "dxa" if width.w > 0 => Some(width.w as f64 / 20.0),
            "pct" if width.w > 0 => Some(available_width * width.w as f64 / 5000.0),
            _ => None,
        });
    let target_width = requested_width.unwrap_or(available_width);

    let (max_row_cols, max_physical_cols) = rows
        .iter()
        .map(|(row, path)| {
            let grid_before = usize::try_from(
                row.properties
                    .as_ref()
                    .and_then(|p| p.grid_before)
                    .unwrap_or(0),
            )
            .unwrap_or(usize::MAX);
            let grid_after = usize::try_from(
                row.properties
                    .as_ref()
                    .and_then(|p| p.grid_after)
                    .unwrap_or(0),
            )
            .unwrap_or(usize::MAX);
            let projected = projected_row_cells(row, path, revision_view);
            let mut logical_cells = 0usize;
            let mut physical_cells = 0usize;
            for (_, _, span) in projected {
                if let Some(span) = span {
                    logical_cells = logical_cells
                        .saturating_add(usize::try_from(span.max(1)).unwrap_or(usize::MAX));
                    physical_cells = physical_cells.saturating_add(1);
                }
            }
            (
                grid_before
                    .saturating_add(logical_cells)
                    .saturating_add(grid_after),
                grid_before
                    .saturating_add(physical_cells)
                    .saturating_add(grid_after),
            )
        })
        .fold((0usize, 0usize), |(max_l, max_p), (l, p)| {
            (max_l.max(l), max_p.max(p))
        });
    let max_row_cols = max_row_cols.min(MAX_INFERRED_TABLE_COLS);
    let max_physical_cols = max_physical_cols.min(MAX_INFERRED_TABLE_COLS);

    let rows_have_overflow_evidence = |orig_cols: usize| -> bool {
        rows.iter().any(|(row, path)| {
            let mut col = usize::try_from(
                row.properties
                    .as_ref()
                    .and_then(|p| p.grid_before)
                    .unwrap_or(0),
            )
            .unwrap_or(usize::MAX);
            let projected = projected_row_cells(row, path, revision_view);
            let row_has_cell_rev = revision_view == RevisionView::Tracked
                && projected.iter().any(|(cell, _, _)| {
                    cell.properties
                        .as_ref()
                        .is_some_and(rdocx_oxml::table::CT_TcPr::has_tracked_revision)
                });
            for (cell, _, span) in projected {
                let Some(span) = span else {
                    continue;
                };
                let span_usize = usize::try_from(span.max(1)).unwrap_or(usize::MAX);
                let end = col.saturating_add(span_usize);
                if end > orig_cols {
                    let has_explicit_w = cell
                        .properties
                        .as_ref()
                        .and_then(|p| p.width.as_ref())
                        .is_some_and(|w| matches!(w.width_type.as_str(), "dxa" | "pct") && w.w > 0);
                    if has_explicit_w || row_has_cell_rev {
                        return true;
                    }
                }
                col = end;
            }
            false
        })
    };

    let scale_widths = |widths: Vec<f64>| -> Vec<f64> {
        let total: f64 = widths.iter().sum();
        if total < 0.01 {
            return widths;
        }
        if let Some(req) = requested_width {
            // Honor explicit table width.
            let scale = req / total;
            widths.into_iter().map(|w| w * scale).collect()
        } else if !has_explicit_dxa_widths && total > target_width + 1.0 {
            // Shrink an overflowing grid without explicit twip widths to fit the text column.
            let scale = target_width / total;
            widths.into_iter().map(|w| w * scale).collect()
        } else {
            widths
        }
    };

    let mut grid_widths: Option<Vec<f64>> = None;
    let mut hist_grid_fallback: Option<Vec<f64>> = None;
    if let Some(g) = grid {
        let mut widths: Vec<f64> = g.columns.iter().map(|c| c.width.to_pt()).collect();
        if revision_view == RevisionView::Tracked
            && let Some(gc_xml) = g.grid_change_xml.as_deref()
            && (max_row_cols > widths.len() || widths.iter().any(|&w| w < 0.01))
            && let Some(hist) = parse_grid_change_columns(gc_xml)
        {
            if hist.len() > widths.len() && hist.len() >= max_row_cols {
                widths = hist;
            } else if !hist.is_empty() {
                hist_grid_fallback = Some(hist);
            }
        }
        if !widths.is_empty() || (hist_grid_fallback.is_some() && max_row_cols > 0) {
            grid_widths = Some(widths);
        }
    }

    match grid_widths {
        Some(mut widths) => {
            let mut total: f64 = widths.iter().sum();
            if total < 0.01
                && let Some(hist) = hist_grid_fallback.take()
            {
                let cols = widths.len().max(max_row_cols);
                let seeded = merge_tracked_active_and_historical_grid(
                    &widths,
                    &hist,
                    rows,
                    cols,
                    revision_view,
                );
                if seeded.iter().sum::<f64>() >= 0.01 {
                    widths = seeded;
                    total = widths.iter().sum();
                }
            }
            if total < 0.01 {
                // Zero-width tblGrid: infer from explicit cell <w:tcW> before
                // falling back to equal columns.
                let cols = widths.len().max(max_row_cols);
                if let Some(inferred) = infer_column_widths_from_rows(
                    rows,
                    Some(cols),
                    None,
                    target_width,
                    revision_view,
                ) {
                    return scale_widths(inferred);
                }
                return vec![target_width / cols.max(1) as f64; cols.max(1)];
            }
            let expand_for_logical_overflow = max_row_cols > widths.len()
                && (max_physical_cols > widths.len() || rows_have_overflow_evidence(widths.len()));
            if widths.iter().any(|&w| w < 0.01) || expand_for_logical_overflow {
                let target_cols = if expand_for_logical_overflow {
                    widths.len().max(max_row_cols)
                } else {
                    widths.len()
                };
                if let Some(ref hist) = hist_grid_fallback {
                    widths = merge_tracked_active_and_historical_grid(
                        &widths,
                        hist,
                        rows,
                        target_cols,
                        revision_view,
                    );
                } else {
                    widths.resize(target_cols, 0.0);
                }
                if let Some(inferred) = infer_column_widths_from_rows(
                    rows,
                    Some(target_cols),
                    Some(&widths),
                    target_width,
                    revision_view,
                ) {
                    widths = inferred;
                }
            }
            if authored_width_type == Some("pct")
                && let Some(pct_widths) = infer_pct_column_widths_from_rows(
                    rows,
                    widths.len(),
                    target_width,
                    revision_view,
                )
            {
                return scale_widths(pct_widths);
            }
            scale_widths(widths)
        }
        None => {
            // No grid defined: infer from explicit cell <w:tcW> across rows
            // before falling back to equal columns.
            if let Some(inferred) =
                infer_column_widths_from_rows(rows, None, None, target_width, revision_view)
            {
                return scale_widths(inferred);
            }
            let num_cols = rows
                .first()
                .map(|(row, path)| {
                    layout_row_cells(row, path)
                        .iter()
                        .fold(0usize, |acc, (cell, _)| {
                            let span = usize::try_from(
                                cell.properties
                                    .as_ref()
                                    .and_then(|p| p.grid_span)
                                    .unwrap_or(1)
                                    .max(1),
                            )
                            .unwrap_or(usize::MAX);
                            acc.saturating_add(span)
                        })
                })
                .unwrap_or(1)
                .clamp(1, MAX_INFERRED_TABLE_COLS);
            vec![target_width / num_cols as f64; num_cols]
        }
    }
}

/// Resolve a cell's effective vertical-merge state for `view`, consulting direct
/// `<w:vMerge>` first and falling back to `<w:cellMerge w:vMerge/w:vMergeOrig>`.
fn effective_cell_vmerge(cell: &CT_Tc, view: RevisionView) -> Option<VMerge> {
    if let Some(vm) = cell.properties.as_ref().and_then(|p| p.v_merge) {
        return Some(vm);
    }
    let (vm_new, vm_orig) = cell.cell_merge_states()?;
    match view {
        RevisionView::Accepted => vm_new,
        RevisionView::Tracked => vm_orig.or(vm_new),
    }
}

/// Merge active `<w:tblGrid>` widths with historical `<w:tblGridChange>` widths
/// in Tracked view when a table mixes deleted (`<w:cellDel>`) and inserted
/// (`<w:cellIns>`) columns, or when active grid columns are zeroed.
fn merge_tracked_active_and_historical_grid(
    active: &[f64],
    hist: &[f64],
    rows: &[(&CT_Row, Vec<usize>)],
    target_cols: usize,
    revision_view: RevisionView,
) -> Vec<f64> {
    let mut col_is_del_single = vec![false; target_cols];
    let mut col_is_ins_single = vec![false; target_cols];
    let mut col_is_normal_single = vec![false; target_cols];
    let mut col_is_del_span = vec![false; target_cols];
    let mut col_is_ins_span = vec![false; target_cols];
    let mut col_is_normal_span = vec![false; target_cols];
    for (row, path) in rows {
        let mut col = usize::try_from(
            row.properties
                .as_ref()
                .and_then(|p| p.grid_before)
                .unwrap_or(0),
        )
        .unwrap_or(usize::MAX);
        for (cell, _, span) in projected_row_cells(row, path, revision_view) {
            let Some(span) = span else {
                continue;
            };
            let span_usize = usize::try_from(span.max(1)).unwrap_or(usize::MAX);
            let end = col.saturating_add(span_usize).min(target_cols);
            let is_del = cell.accepted_view_removes();
            let is_ins = !is_del
                && cell
                    .properties
                    .as_ref()
                    .is_some_and(rdocx_oxml::table::CT_TcPr::has_cell_insertion);
            if span_usize == 1 {
                for c in col..end {
                    if is_del {
                        col_is_del_single[c] = true;
                    } else if is_ins {
                        col_is_ins_single[c] = true;
                    } else {
                        col_is_normal_single[c] = true;
                    }
                }
            } else {
                for c in col..end {
                    if is_del {
                        col_is_del_span[c] = true;
                    } else if is_ins {
                        col_is_ins_span[c] = true;
                    } else {
                        col_is_normal_span[c] = true;
                    }
                }
            }
            col = col.saturating_add(span_usize);
            if col >= target_cols {
                break;
            }
        }
    }
    let mut col_is_del = vec![false; target_cols];
    let mut col_is_ins = vec![false; target_cols];
    let mut col_is_normal = vec![false; target_cols];
    for c in 0..target_cols {
        if col_is_del_single[c] || col_is_ins_single[c] || col_is_normal_single[c] {
            col_is_del[c] = col_is_del_single[c];
            col_is_ins[c] = col_is_ins_single[c];
            col_is_normal[c] = col_is_normal_single[c];
        } else {
            col_is_del[c] = col_is_del_span[c];
            col_is_ins[c] = col_is_ins_span[c];
            col_is_normal[c] = col_is_normal_span[c];
        }
    }

    let has_mixed_col_revs = (0..target_cols).any(|c| {
        (col_is_del[c] && !col_is_normal[c] && !col_is_ins[c])
            || (col_is_ins[c] && !col_is_normal[c] && !col_is_del[c])
    });

    let mut merged = vec![0.0; target_cols];
    if has_mixed_col_revs {
        let prefer_hist_for_normal = hist.len() > active.len();
        let mut a_idx = 0usize;
        let mut h_idx = 0usize;
        for c in 0..target_cols {
            if col_is_del[c] && !col_is_normal[c] && !col_is_ins[c] {
                if let Some(&hw) = hist.get(h_idx).filter(|&&v| v > 0.01) {
                    merged[c] = hw;
                }
                h_idx += 1;
            } else if col_is_ins[c] && !col_is_normal[c] && !col_is_del[c] {
                if let Some(&aw) = active.get(a_idx).filter(|&&v| v > 0.01) {
                    merged[c] = aw;
                }
                a_idx += 1;
            } else {
                let aw = active.get(a_idx).copied().unwrap_or(0.0);
                let hw = hist.get(h_idx).copied().unwrap_or(0.0);
                merged[c] = if prefer_hist_for_normal {
                    if hw > 0.01 {
                        hw
                    } else if aw > 0.01 {
                        aw
                    } else {
                        0.0
                    }
                } else if aw > 0.01 {
                    aw
                } else if hw > 0.01 {
                    hw
                } else {
                    0.0
                };
                a_idx += 1;
                h_idx += 1;
            }
        }
    } else {
        for (c, slot) in merged.iter_mut().enumerate() {
            let aw = active.get(c).copied().unwrap_or(0.0);
            let hw = hist.get(c).copied().unwrap_or(0.0);
            *slot = if aw > 0.01 {
                aw
            } else if hw > 0.01 {
                hw
            } else {
                0.0
            };
        }
    }
    merged
}

/// Upper bound on grid columns allocated during `<w:tcW>` inference (Word's
/// native hard limit is 63 columns per table). Prevents OOM from crafted
/// `w:gridSpan` / `w:gridBefore` / `w:gridAfter` values when `<w:tblGrid>` is
/// absent or all-zero.
const MAX_INFERRED_TABLE_COLS: usize = 512;

/// Infer complete column widths strictly from explicit positive `<w:tcW w:type="pct">`
/// cells when a table specifies `<w:tblW w:type="pct">`, allowing Word's authored cell
/// percentages to take precedence over a stale or mismatched `<w:tblGrid>`.
fn infer_pct_column_widths_from_rows(
    rows: &[(&CT_Row, Vec<usize>)],
    num_cols: usize,
    target_width: f64,
    revision_view: RevisionView,
) -> Option<Vec<f64>> {
    if num_cols == 0
        || num_cols > MAX_INFERRED_TABLE_COLS
        || !target_width.is_finite()
        || target_width <= 0.0
    {
        return None;
    }
    let resolve_pct_width = |cell: &rdocx_oxml::table::CT_Tc| -> Option<f64> {
        let w = cell.properties.as_ref().and_then(|p| p.width.as_ref())?;
        (w.width_type == "pct" && w.w > 0).then(|| target_width * w.w as f64 / 5000.0)
    };
    let infer_from_slice = |slice: &[(&CT_Row, Vec<usize>)]| -> Option<Vec<f64>> {
        let mut widths: Vec<Option<f64>> = vec![None; num_cols];
        let mut spanning: Vec<(usize, usize, f64)> = Vec::new();
        let pct_tolerance = (target_width * 0.02).max(1.0);
        for (row, row_path) in slice {
            let mut col = usize::try_from(
                row.properties
                    .as_ref()
                    .and_then(|p| p.grid_before)
                    .unwrap_or(0),
            )
            .unwrap_or(usize::MAX);
            for (cell, _, span) in projected_row_cells(row, row_path, revision_view) {
                let Some(span) = span else {
                    continue;
                };
                let span = usize::try_from(span.max(1)).unwrap_or(usize::MAX);
                let end = col.saturating_add(span);
                if end > num_cols {
                    col = end;
                    continue;
                }
                if span == 1 {
                    if let Some(pt) = resolve_pct_width(cell) {
                        if let Some(existing) = widths[col] {
                            if (existing - pt).abs() > pct_tolerance {
                                return None;
                            }
                        } else {
                            widths[col] = Some(pt);
                        }
                    }
                } else if span > 1
                    && let Some(span_w) = resolve_pct_width(cell)
                {
                    spanning.push((col, end, span_w));
                }
                col = end;
            }
        }
        // Pass 2: resolve spanning cells ONLY when they uniquely determine a single
        // missing column (`unknown_cnt == 1`), so a multi-column banner row
        // (`gridSpan="N" tcW="5000 pct"`) never fabricates equal `1/N` widths over
        // an authored unequal `<w:tblGrid>`.
        while widths.iter().any(Option::is_none) {
            let mut best: Option<(usize, usize, f64)> = None;
            for (idx, &(col, end, span_w)) in spanning.iter().enumerate() {
                let unknown_cnt = (col..end).filter(|&i| widths[i].is_none()).count();
                if unknown_cnt != 1 {
                    continue;
                }
                let known: f64 = (col..end).filter_map(|i| widths[i]).sum();
                let rem = span_w - known;
                if rem <= 0.01 {
                    continue;
                }
                let key = (end - col, idx, rem);
                if best.is_none_or(|b| (key.0, key.1) < (b.0, b.1)) {
                    best = Some(key);
                }
            }
            let Some((_, idx, rem)) = best else {
                break;
            };
            let (col, end, _) = spanning[idx];
            for slot in &mut widths[col..end] {
                if slot.is_none() {
                    *slot = Some(rem);
                }
            }
        }
        let resolved: Vec<f64> = widths
            .into_iter()
            .map(|w| w.filter(|&v| v.is_finite() && v >= 0.01))
            .collect::<Option<Vec<f64>>>()?;
        let total: f64 = resolved.iter().sum();
        if total < 0.01 || total > target_width * 1.01 + 0.01 {
            return None;
        }
        for (col, end, span_w) in spanning {
            let span_sum: f64 = resolved[col..end].iter().sum();
            if (span_sum - span_w).abs() > pct_tolerance {
                return None;
            }
        }
        Some(resolved)
    };
    if let Some(resolved) = infer_from_slice(rows) {
        return Some(resolved);
    }
    if revision_view == RevisionView::Tracked {
        let live_rows: Vec<(&CT_Row, Vec<usize>)> = rows
            .iter()
            .filter(|(row, _)| !row.accepted_view_removes())
            .cloned()
            .collect();
        if !live_rows.is_empty() && live_rows.len() < rows.len() {
            return infer_from_slice(&live_rows);
        }
    }
    None
}

fn infer_column_widths_from_rows(
    rows: &[(&CT_Row, Vec<usize>)],
    expected_cols: Option<usize>,
    seed_widths: Option<&[f64]>,
    target_width: f64,
    revision_view: RevisionView,
) -> Option<Vec<f64>> {
    let num_cols = expected_cols.or_else(|| {
        rows.iter()
            .map(|(row, path)| {
                let grid_before = usize::try_from(
                    row.properties
                        .as_ref()
                        .and_then(|p| p.grid_before)
                        .unwrap_or(0),
                )
                .unwrap_or(usize::MAX);
                let grid_after = usize::try_from(
                    row.properties
                        .as_ref()
                        .and_then(|p| p.grid_after)
                        .unwrap_or(0),
                )
                .unwrap_or(usize::MAX);
                let cell_spans = projected_row_cells(row, path, revision_view)
                    .iter()
                    .filter_map(|(_, _, span)| *span)
                    .fold(0usize, |acc, span| {
                        acc.saturating_add(usize::try_from(span.max(1)).unwrap_or(usize::MAX))
                    });
                grid_before
                    .saturating_add(cell_spans)
                    .saturating_add(grid_after)
            })
            .max()
    })?;
    if num_cols == 0 || num_cols > MAX_INFERRED_TABLE_COLS {
        return None;
    }

    let resolve_tc_width = |cell: &rdocx_oxml::table::CT_Tc| -> Option<f64> {
        let w = cell.properties.as_ref().and_then(|p| p.width.as_ref())?;
        match w.width_type.as_str() {
            "dxa" if w.w > 0 => Some(w.w as f64 / 20.0),
            "pct" if w.w > 0 => Some(target_width.max(0.0) * w.w as f64 / 5000.0),
            _ => None,
        }
    };

    let mut widths: Vec<Option<f64>> = vec![None; num_cols];
    if let Some(seeds) = seed_widths {
        for (slot, &seed) in widths.iter_mut().zip(seeds.iter()) {
            if seed >= 0.01 {
                *slot = Some(seed);
            }
        }
    }
    let mut spanning_candidates: Vec<(usize, usize, f64)> = Vec::new();
    // Pass 1: single-column explicit dxa/pct widths across all rows; collect
    // spanning cells for Pass 2.
    for (row, row_path) in rows {
        let mut col = usize::try_from(
            row.properties
                .as_ref()
                .and_then(|p| p.grid_before)
                .unwrap_or(0),
        )
        .unwrap_or(usize::MAX);
        for (cell, _, span) in projected_row_cells(row, row_path, revision_view) {
            let Some(span) = span else {
                continue;
            };
            let span = usize::try_from(span.max(1)).unwrap_or(usize::MAX);
            let end = col.saturating_add(span).min(num_cols);
            if span == 1 && col < num_cols && widths[col].is_none() {
                if let Some(pt) = resolve_tc_width(cell) {
                    widths[col] = Some(pt);
                }
            } else if span > 1
                && col < end
                && let Some(span_w) = resolve_tc_width(cell)
            {
                spanning_candidates.push((col, end, span_w));
            }
            col = col.saturating_add(span);
        }
    }

    // Pass 2: resolve spanning cells with the fewest unknown columns first
    // (tie-breaking by narrowest span, then document order) so a full-width
    // banner row with explicit `tcW` cannot mask narrower body-row spans.
    while widths.iter().any(Option::is_none) {
        let mut best: Option<(usize, usize, usize, f64)> = None; // (unknown_cnt, span_len, idx, span_w)
        for (idx, &(col, end, span_w)) in spanning_candidates.iter().enumerate() {
            let unknown_cnt = (col..end).filter(|&i| widths[i].is_none()).count();
            if unknown_cnt == 0 {
                continue;
            }
            let known: f64 = (col..end).filter_map(|i| widths[i]).sum();
            if span_w - known <= 0.01 {
                continue;
            }
            let span_len = end - col;
            if best.is_none_or(|(b_unk, b_len, _, _)| (unknown_cnt, span_len) < (b_unk, b_len)) {
                best = Some((unknown_cnt, span_len, idx, span_w));
            }
        }
        let Some((unknown_cnt, _, idx, span_w)) = best else {
            break;
        };
        let (col, end, _) = spanning_candidates[idx];
        let known: f64 = (col..end).filter_map(|i| widths[i]).sum();
        let share = (span_w - known) / unknown_cnt as f64;
        for slot in widths.iter_mut().take(end).skip(col) {
            if slot.is_none() {
                *slot = Some(share);
            }
        }
    }

    if !widths.iter().any(Option::is_some) {
        return None;
    }
    // Fill any still-unspecified columns from remaining target_width.
    let unknown_count = widths.iter().filter(|w| w.is_none()).count();
    let known_sum: f64 = widths.iter().flatten().sum();
    let inferred: Vec<f64> = if unknown_count > 0 {
        let rem = target_width - known_sum;
        let fill = if rem > 0.01 {
            rem / unknown_count as f64
        } else {
            target_width / num_cols as f64
        };
        widths.into_iter().map(|w| w.unwrap_or(fill)).collect()
    } else {
        widths.into_iter().flatten().collect()
    };
    let total: f64 = inferred.iter().sum();
    if total < 0.01 {
        return None;
    }
    Some(inferred)
}

fn is_empty_cell_line_item(item: &oxml_layout::LineItem) -> bool {
    match item {
        oxml_layout::LineItem::Text(seg) => {
            seg.text.is_empty()
                && seg.glyph_ids.is_empty()
                && seg.width == 0.0
                && seg.field_kind.is_none()
                && seg.field_source.is_none()
                && seg.note.is_none()
        }
        oxml_layout::LineItem::MultilingualText(span) => {
            let base = span.base();
            span.text().is_empty()
                && span.glyph_ids().is_empty()
                && base.width == 0.0
                && base.field_kind.is_none()
                && base.field_source.is_none()
                && base.note.is_none()
        }
        _ => false,
    }
}

fn has_visible_paragraph_borders(borders: Option<&rdocx_oxml::borders::CT_PBdr>) -> bool {
    borders.is_some_and(|b| {
        [
            b.top.as_ref(),
            b.bottom.as_ref(),
            b.left.as_ref(),
            b.right.as_ref(),
            b.between.as_ref(),
            b.bar.as_ref(),
        ]
        .into_iter()
        .any(|edge| crate::block::paragraph_border_width(edge) > 0.0)
    })
}

fn is_structurally_empty_cell_paragraph(
    para: &ParagraphBlock,
    semantics: &CellBlockSemantics,
    allow_change_bar: bool,
) -> bool {
    let CellBlockSemantics::Paragraph(sem) = semantics else {
        return false;
    };
    let paint = sem.paint.as_ref();
    let paint_empty = paint.inline_forms.is_empty()
        && paint.logical_forms.is_empty()
        && paint.block_forms.is_empty()
        && paint.field_occurrences.is_empty()
        && paint.anchors.is_empty()
        && paint.rows.is_empty()
        && paint.line_annotations.is_empty()
        && paint.line_inline_groups.is_empty();
    paint_empty
        && para.anchored.is_empty()
        && para.list.is_none()
        && !has_visible_paragraph_borders(para.borders.as_ref())
        && para.shading.is_none()
        && (allow_change_bar || para.change_bar.is_none())
        && para.comment_anchors.is_empty()
        && para.content_offset_top == 0.0
        && para.lines.len() <= 1
        && para.lines.iter().all(|line| {
            line.forced_break_after.is_none() && line.items.iter().all(is_empty_cell_line_item)
        })
}

fn suppress_cell_paragraph_height(para: &mut ParagraphBlock, semantics: &mut CellBlockSemantics) {
    para.space_before = 0.0;
    para.space_after = 0.0;
    para.change_bar = None;
    for line in &mut para.lines {
        line.height = 0.0;
        line.ascent = 0.0;
        line.descent = 0.0;
        line.line_gap = 0.0;
    }
    if let CellBlockSemantics::Paragraph(sem) = semantics {
        let paint = std::sync::Arc::make_mut(&mut sem.paint);
        paint.word_change_lines.clear();
        paint.word_change_mark_edited = false;
        paint.word_change_all_lines = false;
    }
}

/// Layout content within a table cell (paragraphs and nested tables).
///
/// Nested tables remain recursive blocks in source order.
#[allow(clippy::too_many_arguments)]
fn layout_cell_content(
    content: &[rdocx_oxml::table::CellContent],
    available_width: f64,
    section_geometry: Option<&crate::paginator::PageGeometry>,
    styles: &CT_Styles,
    input: &LayoutInput,
    media: &MediaRegistry,
    fm: &mut FontManager,
    num_state: &mut NumberingState,
    diagnostics: &mut Vec<Diagnostic>,
    sources: Option<&SourceRegistry>,
    story: &WordStory,
    cell_path: &[usize],
    table_style_ppr: Option<&rdocx_oxml::properties::CT_PPr>,
    table_style_rpr: Option<&rdocx_oxml::properties::CT_RPr>,
    cell_shading: Option<Color>,
    doc_grid: Option<&CT_DocGrid>,
    main_story: bool,
    hide_mark: bool,
    break_overlong_words: bool,
    tc_fit_text: bool,
) -> Result<(Vec<CellBlock>, Vec<CellBlockSemantics>)> {
    use crate::engine;
    use rdocx_oxml::table::CellContent;

    let mut blocks = Vec::new();
    let mut semantics = Vec::new();
    for (content_index, item) in content.iter().enumerate() {
        let mut source_path = cell_path.to_vec();
        source_path.push(content_index);
        match item {
            CellContent::Paragraph(para) => {
                let source = sources.and_then(|sources| sources.id(story, &source_path));
                let word_change_bars = main_story
                    || matches!(story, WordStory::Header { .. } | WordStory::Footer { .. });
                let (mut block, reflow_direction, mut paint) =
                    engine::layout_paragraph_with_source_in_table(
                        para,
                        available_width,
                        section_geometry,
                        styles,
                        input,
                        media,
                        fm,
                        num_state,
                        diagnostics,
                        source,
                        table_style_ppr,
                        table_style_rpr,
                        cell_shading,
                        doc_grid,
                        main_story,
                        word_change_bars,
                        break_overlong_words,
                        tc_fit_text,
                    )?;
                if let Some(registry) = sources {
                    registry.bind_paragraph_sources(&mut block, &mut paint, source)?;
                }
                blocks.push(CellBlock::Paragraph(block));
                semantics.push(CellBlockSemantics::Paragraph(ParagraphSemantics {
                    paint: std::sync::Arc::new(paint),
                    tb_rl_exact_baseline: None,
                    border_group_before: false,
                    source_node: Some(source),
                    structure_id: None,
                    reflow_direction,
                }));
            }
            CellContent::Table(tbl)
                if input.revision_view == RevisionView::Accepted && tbl.accepted_view_removes() =>
            {
                if let Some(sources) = sources {
                    sources.record_table_omission(story, &source_path, num_state);
                }
            }
            CellContent::Table(tbl) => {
                // Recursively lay out the nested table
                let (nested, nested_semantics) = layout_table_inner(
                    tbl,
                    available_width,
                    section_geometry,
                    styles,
                    input,
                    media,
                    fm,
                    num_state,
                    diagnostics,
                    sources,
                    story,
                    &source_path,
                    doc_grid,
                    false,
                    main_story,
                )?;
                blocks.push(CellBlock::Table(nested));
                semantics.push(CellBlockSemantics::Table(nested_semantics));
            }
            CellContent::ContentControl(control) => layout_control_cell_content(
                control,
                available_width,
                section_geometry,
                styles,
                input,
                media,
                fm,
                num_state,
                diagnostics,
                sources,
                story,
                &source_path,
                table_style_ppr,
                table_style_rpr,
                cell_shading,
                doc_grid,
                main_story,
                break_overlong_words,
                tc_fit_text,
                &mut blocks,
                &mut semantics,
            )?,
        }
    }
    let paragraphs = blocks
        .iter()
        .map(|block| match block {
            CellBlock::Paragraph(paragraph) => Some(paragraph),
            CellBlock::Table(_) => None,
        })
        .collect::<Vec<_>>();
    let groups = crate::block::paragraph_border_groups(&paragraphs);
    let shading_groups = crate::block::paragraph_shading_groups(&paragraphs);
    let contextual = if input.allow_space_of_same_style_in_table {
        vec![(false, false); paragraphs.len()]
    } else {
        crate::block::paragraph_contextual_spacing(&paragraphs)
    };
    for (
        (((block, semantics), (top, bottom)), shading_before),
        (suppress_before, suppress_after),
    ) in blocks
        .iter_mut()
        .zip(&mut semantics)
        .zip(groups)
        .zip(shading_groups)
        .zip(contextual)
    {
        if let CellBlockSemantics::Paragraph(semantics) = semantics {
            semantics.border_group_before = top;
        }
        if let CellBlock::Paragraph(paragraph) = block {
            paragraph.remove_group_border_edges(top, bottom);
            paragraph.spacing_context.shading_group_before = shading_before;
            if suppress_before {
                paragraph.space_before = 0.0;
                paragraph.spacing_context.before_autospacing = false;
            }
            if suppress_after {
                paragraph.space_after = 0.0;
                paragraph.spacing_context.after_autospacing = false;
            }
        }
    }
    // HTML auto-spacing collapses to zero at the top and bottom of a table cell.
    if !input.do_not_use_html_paragraph_auto_spacing {
        if let Some(CellBlock::Paragraph(first)) = blocks.first_mut()
            && first.spacing_context.before_autospacing
        {
            first.space_before = 0.0;
            first.spacing_context.before_autospacing = false;
        }
        if let Some(CellBlock::Paragraph(last)) = blocks.last_mut()
            && last.spacing_context.after_autospacing
        {
            last.space_after = 0.0;
            last.spacing_context.after_autospacing = false;
        }
    }
    // Two consecutive paragraphs of a cell are one flow, so Word keeps the
    // larger of their facing spacing there as it does in the body. The space
    // before is reduced here to what it adds below the space after above it,
    // which keeps the cell height a plain sum. A nested table breaks the run.
    if !input.do_not_use_html_paragraph_auto_spacing {
        let mut prev_after: Option<f64> = None;
        for block in &mut blocks {
            match block {
                CellBlock::Paragraph(para) => {
                    if para.lines.is_empty()
                        && para.anchored.is_empty()
                        && para.space_before == 0.0
                        && para.space_after == 0.0
                    {
                        continue;
                    }
                    if let Some(after) = prev_after {
                        para.space_before = (para.space_before - after).max(0.0);
                    }
                    prev_after = Some(para.space_after);
                }
                CellBlock::Table(_) => {
                    prev_after = None;
                }
            }
        }
    }
    // OOXML requires every `<w:tc>` to end with a `<w:p>`, even immediately
    // after a nested `<w:tbl>`. Word does not add blank-line height for that
    // structurally empty trailing paragraph after a nested table (unless the
    // nested table is a zero-height floating table whose anchor paragraph
    // still retains one line height), and `<w:hideMark/>` suppresses the
    // end-of-cell mark height on any cell ending in a structurally empty
    // paragraph.
    let len = blocks.len();
    let after_zero_height_float = len >= 2
        && matches!(&blocks[len - 2], CellBlock::Table(tbl) if tbl.floating.is_some())
        && {
            let (placements, _) = cell_block_placements(&blocks[..len - 1], available_width);
            let band_y = placements[len - 2].1;
            blocks[..len - 1]
                .iter()
                .zip(&placements)
                .rev()
                .take_while(|(blk, (_, y))| {
                    matches!(blk, CellBlock::Table(tbl) if tbl.floating.is_some())
                        && (*y - band_y).abs() < 0.01
                })
                .all(|(blk, _)| matches!(blk, CellBlock::Table(tbl) if tbl.total_height() <= 0.01))
        };
    if !after_zero_height_float
        && len >= 2
        && matches!(blocks[len - 2], CellBlock::Table(_))
        && let CellBlock::Paragraph(last) = &mut blocks[len - 1]
        && is_structurally_empty_cell_paragraph(last, &semantics[len - 1], true)
    {
        suppress_cell_paragraph_height(last, &mut semantics[len - 1]);
    } else if !after_zero_height_float
        && hide_mark
        && len >= 1
        && let CellBlock::Paragraph(last) = &mut blocks[len - 1]
        && is_structurally_empty_cell_paragraph(last, &semantics[len - 1], false)
    {
        suppress_cell_paragraph_height(last, &mut semantics[len - 1]);
    }

    Ok((blocks, semantics))
}

#[allow(clippy::too_many_arguments)]
fn layout_control_cell_content(
    control: &CT_Sdt,
    available_width: f64,
    section_geometry: Option<&crate::paginator::PageGeometry>,
    styles: &CT_Styles,
    input: &LayoutInput,
    media: &MediaRegistry,
    fm: &mut FontManager,
    num_state: &mut NumberingState,
    diagnostics: &mut Vec<Diagnostic>,
    sources: Option<&SourceRegistry>,
    story: &WordStory,
    path: &[usize],
    table_style_ppr: Option<&rdocx_oxml::properties::CT_PPr>,
    table_style_rpr: Option<&rdocx_oxml::properties::CT_RPr>,
    cell_shading: Option<Color>,
    doc_grid: Option<&CT_DocGrid>,
    main_story: bool,
    break_overlong_words: bool,
    tc_fit_text: bool,
    blocks: &mut Vec<CellBlock>,
    semantics: &mut Vec<CellBlockSemantics>,
) -> Result<()> {
    use crate::engine;

    for (content_index, content) in control.content.iter().enumerate() {
        let mut source_path = path.to_vec();
        source_path.push(content_index);
        match content {
            SdtContent::Paragraph(paragraph) => {
                let source = sources.and_then(|sources| sources.id(story, &source_path));
                let word_change_bars = main_story
                    || matches!(story, WordStory::Header { .. } | WordStory::Footer { .. });
                let (mut block, reflow_direction, mut paint) =
                    engine::layout_paragraph_with_source_in_table(
                        paragraph,
                        available_width,
                        section_geometry,
                        styles,
                        input,
                        media,
                        fm,
                        num_state,
                        diagnostics,
                        source,
                        table_style_ppr,
                        table_style_rpr,
                        cell_shading,
                        doc_grid,
                        main_story,
                        word_change_bars,
                        break_overlong_words,
                        tc_fit_text,
                    )?;
                if let Some(registry) = sources {
                    registry.bind_paragraph_sources(&mut block, &mut paint, source)?;
                }
                blocks.push(CellBlock::Paragraph(block));
                semantics.push(CellBlockSemantics::Paragraph(ParagraphSemantics {
                    paint: std::sync::Arc::new(paint),
                    tb_rl_exact_baseline: None,
                    border_group_before: false,
                    source_node: Some(source),
                    structure_id: None,
                    reflow_direction,
                }));
            }
            SdtContent::Table(table)
                if input.revision_view == RevisionView::Accepted
                    && table.accepted_view_removes() =>
            {
                if let Some(sources) = sources {
                    sources.record_table_omission(story, &source_path, num_state);
                }
            }
            SdtContent::Table(table) => {
                let (nested, nested_semantics) = layout_table_inner(
                    table,
                    available_width,
                    section_geometry,
                    styles,
                    input,
                    media,
                    fm,
                    num_state,
                    diagnostics,
                    sources,
                    story,
                    &source_path,
                    doc_grid,
                    false,
                    main_story,
                )?;
                blocks.push(CellBlock::Table(nested));
                semantics.push(CellBlockSemantics::Table(nested_semantics));
            }
            SdtContent::ContentControl(control) => layout_control_cell_content(
                control,
                available_width,
                section_geometry,
                styles,
                input,
                media,
                fm,
                num_state,
                diagnostics,
                sources,
                story,
                &source_path,
                table_style_ppr,
                table_style_rpr,
                cell_shading,
                doc_grid,
                main_story,
                break_overlong_words,
                tc_fit_text,
                blocks,
                semantics,
            )?,
            SdtContent::Row(_)
            | SdtContent::Cell(_)
            | SdtContent::Run(_)
            | SdtContent::RawXml(_) => {}
        }
    }
    Ok(())
}

/// Effective accepted cell paragraph properties in physical source order.
///
/// This source projection uses the same table-style chain, conditional regions,
/// logical grid positions and cell content selection as native table layout.
/// Nested tables resolve their own style instead of inheriting the outer cell.
/// It does not perform layout or mutate the imported model.
pub fn effective_table_paragraph_properties<'a>(
    table: &'a CT_Tbl,
    styles: &CT_Styles,
) -> Vec<(&'a rdocx_oxml::text::CT_P, rdocx_oxml::properties::CT_PPr)> {
    let mut output = Vec::new();
    if table.accepted_view_removes() {
        return output;
    }
    let mut resolved_table = CT_Tbl::new();
    resolved_table.properties = Some(resolve_base_table_properties(table, styles));
    let mut rows = layout_table_rows(table, &[]);
    rows.retain(|(row, _)| !row.accepted_view_removes());
    // Only the count is used. Native fallback column inference is reused,
    // so no declared-grid, grid-span or omitted-column policy is duplicated.
    let columns = compute_column_widths(
        table.grid.as_ref(),
        0.0,
        &resolved_table,
        &rows,
        None,
        RevisionView::Accepted,
    )
    .len();
    for (row_index, (row, path)) in rows.iter().enumerate() {
        let row_tbl_pr_ex = row.parsed_table_property_exception();
        let row_look_override = row_tbl_pr_ex.as_ref().and_then(|ex| ex.look.as_ref());
        let row_properties = resolve_row_properties(
            &resolved_table,
            styles,
            row,
            row_index,
            rows.len(),
            columns.max(1),
            row_look_override,
        );
        let mut column = (row_properties.grid_before.unwrap_or(0) as usize).min(columns);
        for (cell, _, span) in projected_row_cells(row, path, RevisionView::Accepted) {
            let Some(span) = span else { continue };
            let cell_style = resolve_table_style_cell(
                &resolved_table,
                styles,
                row_index,
                column,
                rows.len(),
                columns,
                &cell_conditional_selectors(row, cell),
                row_look_override,
            );
            if effective_cell_vmerge(cell, RevisionView::Accepted) != Some(VMerge::Continue) {
                for item in &cell.content {
                    match item {
                        rdocx_oxml::table::CellContent::Paragraph(paragraph) => {
                            let direct = paragraph.properties.as_ref();
                            let mut properties =
                                crate::style_resolver::resolve_paragraph_properties_in_table(
                                    direct.and_then(|properties| properties.style_id.as_deref()),
                                    styles,
                                    cell_style.paragraph_properties.as_ref(),
                                );
                            if let Some(direct) = direct {
                                properties.merge_from(direct);
                            }
                            output.push((paragraph, properties));
                        }
                        rdocx_oxml::table::CellContent::Table(nested) => {
                            output.extend(effective_table_paragraph_properties(nested, styles));
                        }
                        rdocx_oxml::table::CellContent::ContentControl(control) => {
                            collect_control_paragraph_properties(
                                control,
                                styles,
                                cell_style.paragraph_properties.as_ref(),
                                &mut output,
                            );
                        }
                    }
                }
            }
            column = column.saturating_add(span as usize);
        }
    }
    output
}

fn collect_control_paragraph_properties<'a>(
    control: &'a CT_Sdt,
    styles: &CT_Styles,
    table_properties: Option<&rdocx_oxml::properties::CT_PPr>,
    output: &mut Vec<(&'a rdocx_oxml::text::CT_P, rdocx_oxml::properties::CT_PPr)>,
) {
    for item in &control.content {
        match item {
            SdtContent::Paragraph(paragraph) => {
                let direct = paragraph.properties.as_ref();
                let mut properties = crate::style_resolver::resolve_paragraph_properties_in_table(
                    direct.and_then(|properties| properties.style_id.as_deref()),
                    styles,
                    table_properties,
                );
                if let Some(direct) = direct {
                    properties.merge_from(direct);
                }
                output.push((paragraph, properties));
            }
            SdtContent::Table(table) => {
                output.extend(effective_table_paragraph_properties(table, styles))
            }
            SdtContent::ContentControl(nested) => {
                collect_control_paragraph_properties(nested, styles, table_properties, output);
            }
            // Native cell layout does not admit row/cell/run/raw block owners here.
            SdtContent::Row(_)
            | SdtContent::Cell(_)
            | SdtContent::Run(_)
            | SdtContent::RawXml(_) => {}
        }
    }
}

#[derive(Default)]
struct ResolvedTableCellStyle {
    paragraph_properties: Option<rdocx_oxml::properties::CT_PPr>,
    run_properties: Option<rdocx_oxml::properties::CT_RPr>,
    borders: Option<CT_TblBorders>,
    shading: Option<rdocx_oxml::properties::CT_Shd>,
    v_align: Option<ST_VerticalJc>,
    cell_margin: Option<rdocx_oxml::table::CT_TblCellMar>,
    no_wrap: Option<bool>,
}

fn overlay_cell_margins(
    target: &mut Option<rdocx_oxml::table::CT_TblCellMar>,
    source: &rdocx_oxml::table::CT_TblCellMar,
) {
    let dest = target.get_or_insert_with(rdocx_oxml::table::CT_TblCellMar::default);
    if source.top.is_some() {
        dest.top = source.top;
    }
    if source.bottom.is_some() {
        dest.bottom = source.bottom;
    }
    if source.left.is_some() {
        dest.left = source.left;
    }
    if source.right.is_some() {
        dest.right = source.right;
    }
}

/// The conditional-region selectors that apply to one cell.
///
/// Word writes `w:cnfStyle` on the row, on the cell and on every paragraph
/// inside the cell, and a bit set anywhere selects the region. The cell's own
/// paragraphs are collected here because a table style resolves once per cell,
/// before its paragraphs are laid out.
fn cell_conditional_selectors<'a>(row: &'a CT_Row, cell: &'a CT_Tc) -> Vec<&'a str> {
    let mut selectors = Vec::new();
    if let Some(value) = row
        .properties
        .as_ref()
        .and_then(|properties| properties.cnf_style.as_deref())
    {
        selectors.push(value);
    }
    if let Some(value) = cell
        .properties
        .as_ref()
        .and_then(|properties| properties.cnf_style.as_deref())
    {
        selectors.push(value);
    }
    for item in &cell.content {
        if let rdocx_oxml::table::CellContent::Paragraph(paragraph) = item
            && let Some(value) = paragraph
                .properties
                .as_ref()
                .and_then(|properties| properties.cnf_style.as_deref())
        {
            selectors.push(value);
        }
    }
    selectors
}

fn resolve_table_style_cell(
    table: &CT_Tbl,
    styles: &CT_Styles,
    row: usize,
    column: usize,
    row_count: usize,
    column_count: usize,
    selectors: &[&str],
    look_override: Option<&rdocx_oxml::table::CT_TblLook>,
) -> ResolvedTableCellStyle {
    let Some(mut style_id) = table
        .properties
        .as_ref()
        .and_then(|p| p.style_id.as_deref())
        .or_else(|| {
            styles
                .get_default(rdocx_oxml::styles::StyleType::Table)
                .map(|style| style.style_id.as_str())
        })
    else {
        return ResolvedTableCellStyle::default();
    };
    // Most derived first, so `rev()` below applies from the base outwards.
    let mut chain = Vec::new();
    let mut visited = std::collections::HashSet::new();
    while visited.insert(style_id) {
        let Some(style) = styles.get_by_id(style_id) else {
            break;
        };
        chain.push(style);
        let Some(base) = style.based_on.as_deref() else {
            break;
        };
        style_id = base;
    }

    let mut resolved = ResolvedTableCellStyle::default();
    // The style's own property layers, applied base first.
    for style in chain.iter().rev() {
        if let Some(properties) = &style.ppr {
            resolved
                .paragraph_properties
                .get_or_insert_with(rdocx_oxml::properties::CT_PPr::default)
                .merge_from(properties);
        }
        if let Some(properties) = &style.rpr {
            resolved
                .run_properties
                .get_or_insert_with(rdocx_oxml::properties::CT_RPr::default)
                .merge_from(properties);
        }
        // The style's `w:tblBorders` are table borders, not cell borders. They
        // reach the table through `resolve_base_table_properties`, under the
        // table's own, and its outer edges apply to the table's outer edges
        // only (ECMA-376 Part 1, 17.4.39).
        if let Some(shading) = style
            .table_properties
            .as_ref()
            .and_then(|properties| properties.shading.as_ref())
        {
            resolved.shading = Some(shading.clone());
        }
        // Base table-style cell properties (`<w:style w:type="table"><w:tcPr>`)
        // supply default borders, shading, vertical alignment, and cell margins
        // beneath conditional regions and direct cell properties.
        if let Some(tc_pr) = &style.table_cell_properties {
            if let Some(borders) = &tc_pr.borders {
                overlay_borders(&mut resolved.borders, borders);
            }
            if let Some(shading) = &tc_pr.shading {
                resolved.shading = Some(shading.clone());
            }
            if let Some(v_align) = tc_pr.v_align {
                resolved.v_align = Some(v_align);
            }
            if let Some(cell_margin) = &tc_pr.cell_margin {
                overlay_cell_margins(&mut resolved.cell_margin, cell_margin);
            }
            if tc_pr.no_wrap.is_some() {
                resolved.no_wrap = tc_pr.no_wrap;
            }
        }
    }

    // `table` already carries the style chain's table properties, resolved by
    // `resolve_base_table_properties` before the rows are laid out, so the
    // band sizes here are the resolved ones.
    let row_band_size = band_size(
        table
            .properties
            .as_ref()
            .and_then(|properties| properties.row_band_size),
    );
    let column_band_size = band_size(
        table
            .properties
            .as_ref()
            .and_then(|properties| properties.column_band_size),
    );

    // Regions apply in ascending priority. The whole `basedOn` chain is
    // flattened for one region before the next region starts, so a base
    // style's `firstRow` still beats a derived style's `wholeTable`.
    for region in applicable_table_regions(
        table,
        row,
        column,
        row_count,
        column_count,
        row_band_size,
        column_band_size,
        selectors,
        look_override,
    ) {
        for style in chain.iter().rev() {
            for conditional in style
                .conditional_table_styles
                .iter()
                .filter(|conditional| conditional.region == Some(region))
            {
                apply_conditional_region(&mut resolved, conditional);
            }
        }
    }
    resolved
}

/// Overlay one conditional region's layers onto the resolved cell style.
///
/// The region's `w:trPr` is modeled and round-tripped but not applied. Row
/// geometry from a conditional region belongs to F-268a.
fn apply_conditional_region(
    resolved: &mut ResolvedTableCellStyle,
    conditional: &rdocx_oxml::styles::CT_TblStylePr,
) {
    if let Some(properties) = &conditional.paragraph_properties {
        resolved
            .paragraph_properties
            .get_or_insert_with(rdocx_oxml::properties::CT_PPr::default)
            .merge_from(properties);
    }
    if let Some(properties) = &conditional.run_properties {
        resolved
            .run_properties
            .get_or_insert_with(rdocx_oxml::properties::CT_RPr::default)
            .merge_from(properties);
    }
    if let Some(borders) = conditional
        .cell_properties
        .as_ref()
        .and_then(|properties| properties.borders.as_ref())
        .or_else(|| {
            conditional
                .table_properties
                .as_ref()
                .and_then(|properties| properties.borders.as_ref())
        })
    {
        overlay_borders(&mut resolved.borders, borders);
    }
    if let Some(shading) = conditional
        .cell_properties
        .as_ref()
        .and_then(|properties| properties.shading.as_ref())
        .or_else(|| {
            conditional
                .table_properties
                .as_ref()
                .and_then(|properties| properties.shading.as_ref())
        })
    {
        resolved.shading = Some(shading.clone());
    }
    if let Some(tc_pr) = &conditional.cell_properties {
        if let Some(v_align) = tc_pr.v_align {
            resolved.v_align = Some(v_align);
        }
        if let Some(cell_margin) = &tc_pr.cell_margin {
            overlay_cell_margins(&mut resolved.cell_margin, cell_margin);
        }
        if tc_pr.no_wrap.is_some() {
            resolved.no_wrap = tc_pr.no_wrap;
        }
    }
}

fn applicable_table_regions(
    table: &CT_Tbl,
    row: usize,
    column: usize,
    row_count: usize,
    column_count: usize,
    row_band_size: usize,
    column_band_size: usize,
    selectors: &[&str],
    look_override: Option<&rdocx_oxml::table::CT_TblLook>,
) -> Vec<TableStyleRegion> {
    let cnf = |index: usize| {
        selectors
            .iter()
            .any(|value| value.as_bytes().get(index) == Some(&b'1'))
    };
    let base_look = table
        .properties
        .as_ref()
        .and_then(|properties| properties.look.as_ref());
    let flag_from = |look: &rdocx_oxml::table::CT_TblLook,
                     get: fn(&rdocx_oxml::table::CT_TblLook) -> Option<bool>,
                     mask: u16| {
        get(look).or_else(|| {
            look.val
                .as_deref()
                .and_then(|value| u16::from_str_radix(value, 16).ok())
                .map(|value| value & mask != 0)
        })
    };
    let enabled =
        |get: fn(&rdocx_oxml::table::CT_TblLook) -> Option<bool>, mask: u16, default: bool| {
            look_override
                .and_then(|look| flag_from(look, get, mask))
                .or_else(|| base_look.and_then(|look| flag_from(look, get, mask)))
                .unwrap_or(default)
        };
    let heads_rows = enabled(|look| look.first_row, 0x20, false);
    let heads_columns = enabled(|look| look.first_column, 0x80, false);
    let first_row = (heads_rows && row == 0) || cnf(0);
    let last_row = (enabled(|look| look.last_row, 0x40, false)
        && row.checked_add(1) == Some(row_count))
        || cnf(1);
    let first_column = (heads_columns && column == 0) || cnf(2);
    let last_column = (enabled(|look| look.last_column, 0x100, false)
        && column.checked_add(1) == Some(column_count))
        || cnf(3);
    let no_h_band = enabled(|look| look.no_h_band, 0x200, false);
    let no_v_band = enabled(|look| look.no_v_band, 0x400, false);

    let mut regions = vec![TableStyleRegion::WholeTable];
    // Banding counts whole bands of the resolved size, and starts after the
    // header row the look designates. The header row itself is in no band.
    if cnf(6) {
        regions.push(TableStyleRegion::Band1Horz);
    } else if cnf(7) {
        regions.push(TableStyleRegion::Band2Horz);
    } else if !no_h_band && let Some(offset) = row.checked_sub(usize::from(heads_rows)) {
        regions.push(if (offset / row_band_size).is_multiple_of(2) {
            TableStyleRegion::Band1Horz
        } else {
            TableStyleRegion::Band2Horz
        });
    }
    if cnf(4) {
        regions.push(TableStyleRegion::Band1Vert);
    } else if cnf(5) {
        regions.push(TableStyleRegion::Band2Vert);
    } else if !no_v_band && let Some(offset) = column.checked_sub(usize::from(heads_columns)) {
        regions.push(if (offset / column_band_size).is_multiple_of(2) {
            TableStyleRegion::Band1Vert
        } else {
            TableStyleRegion::Band2Vert
        });
    }
    if first_column {
        regions.push(TableStyleRegion::FirstCol);
    }
    if last_column {
        regions.push(TableStyleRegion::LastCol);
    }
    if first_row {
        regions.push(TableStyleRegion::FirstRow);
    }
    if last_row {
        regions.push(TableStyleRegion::LastRow);
    }
    if cnf(9) {
        regions.push(TableStyleRegion::NwCell);
    } else if cnf(8) {
        regions.push(TableStyleRegion::NeCell);
    } else if cnf(11) {
        regions.push(TableStyleRegion::SwCell);
    } else if cnf(10) {
        regions.push(TableStyleRegion::SeCell);
    } else {
        match (first_row, last_row, first_column, last_column) {
            (true, _, true, _) => regions.push(TableStyleRegion::NwCell),
            (true, _, _, true) => regions.push(TableStyleRegion::NeCell),
            (_, true, true, _) => regions.push(TableStyleRegion::SwCell),
            (_, true, _, true) => regions.push(TableStyleRegion::SeCell),
            _ => {}
        }
    }
    // Declaration order is priority order, so sorting is what makes the
    // precedence a property of the type rather than of the push order above.
    regions.sort_unstable();
    regions.dedup();
    regions
}

fn overlay_borders(target: &mut Option<CT_TblBorders>, source: &CT_TblBorders) {
    let target = target.get_or_insert_with(CT_TblBorders::default);
    if source.top.is_some() {
        target.top = source.top.clone();
    }
    if source.bottom.is_some() {
        target.bottom = source.bottom.clone();
    }
    if source.left.is_some() {
        target.left = source.left.clone();
    }
    if source.right.is_some() {
        target.right = source.right.clone();
    }
    if source.inside_h.is_some() {
        target.inside_h = source.inside_h.clone();
    }
    if source.inside_v.is_some() {
        target.inside_v = source.inside_v.clone();
    }
    let mut has_src_tl2br = false;
    let mut has_src_tr2bl = false;
    for raw in &source.extra_xml {
        if let Some((is_tl2br, _)) = CT_TblBorders::raw_diagonal_edge(raw) {
            if is_tl2br {
                has_src_tl2br = true;
            } else {
                has_src_tr2bl = true;
            }
        }
    }
    if has_src_tl2br || has_src_tr2bl {
        target.extra_xml.retain(|raw| {
            !matches!(
                CT_TblBorders::raw_diagonal_edge(raw),
                Some((true, _)) if has_src_tl2br
            ) && !matches!(
                CT_TblBorders::raw_diagonal_edge(raw),
                Some((false, _)) if has_src_tr2bl
            )
        });
        for raw in &source.extra_xml {
            if CT_TblBorders::raw_diagonal_edge(raw).is_some() {
                target.extra_xml.push(raw.clone());
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use rdocx_oxml::table::{
        CT_Row, CT_TblCellMar, CT_TblGrid, CT_TblGridCol, CT_TblLook, CT_TblPr, CT_TblWidth, CT_Tc,
        CT_TcPr, CT_TrPr,
    };
    use rdocx_oxml::units::Twips;

    fn layout_with_defaults(table: &CT_Tbl, width: f64) -> TableBlock {
        let styles = CT_Styles::default();
        layout_with_styles(table, width, &styles)
    }

    fn layout_with_styles(table: &CT_Tbl, width: f64, styles: &CT_Styles) -> TableBlock {
        layout_with_styles_and_view(table, width, styles, crate::input::RevisionView::Accepted)
    }

    fn layout_with_styles_and_view(
        table: &CT_Tbl,
        width: f64,
        styles: &CT_Styles,
        revision_view: crate::input::RevisionView,
    ) -> TableBlock {
        let input = LayoutInput {
            sequence_snapshot: None,
            revision_view,
            revision_style: crate::input::RevisionStyle::Plain,
            automatic_hyphenation: false,
            mirror_margins: false,
            gutter_at_top: false,
            do_not_use_html_paragraph_auto_spacing: false,
            do_not_expand_shift_return: false,
            display_background_shape: false,
            do_not_use_indent_as_numbering_tab_stop: false,
            allow_space_of_same_style_in_table: false,
            split_pg_break_and_para_mark: false,
            diagram_drawings: std::collections::HashMap::new(),
            basic_block_diagram_layouts: Default::default(),
            default_tab_stop: None,
            clamp_tabs_past_margin: false,
            wp_justification: false,
            legacy_table_positioning: false,
            modern_footnote_layout: false,
            footnote_layout_like_word8: false,
            math_properties: None,
            note_defaults: [None, None],
            document: rdocx_oxml::document::CT_Document {
                body: rdocx_oxml::document::CT_Body {
                    content: Vec::new(),
                    sect_pr: None,
                    root_attributes: None,
                },
                extra_namespaces: Vec::new(),
                background_xml: None,
                background_extra_xml: Vec::new(),
                root_attributes: Vec::new(),
            },
            styles: styles.clone(),
            numbering: None,
            story_part_names: Default::default(),
            story_bodies: Default::default(),
            headers: std::collections::HashMap::new(),
            footers: std::collections::HashMap::new(),
            images: std::collections::HashMap::new(),
            charts: std::collections::HashMap::new(),
            chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
            chart_color_map: oxml_drawing::color::ColorMap::default(),
            hyperlink_urls: std::collections::HashMap::new(),
            footnotes: None,
            endnotes: None,
            core_properties: None,
            theme: None,
            fonts: Vec::new(),
            embedded_fonts: Vec::new(),
        };
        let media = MediaRegistry::new(&input.images);
        let mut font_manager = FontManager::new();
        let mut numbering = NumberingState::new();
        layout_table(
            table,
            width,
            styles,
            &input,
            &media,
            &mut font_manager,
            &mut numbering,
            &mut Vec::new(),
            None,
        )
        .unwrap()
    }

    #[test]
    fn absent_side_margins_match_zero_in_intrinsic_and_final_layout() {
        let mut table = CT_Tbl::new();
        table.properties = Some(CT_TblPr {
            layout: Some("autofit".to_owned()),
            ..Default::default()
        });
        let mut row = CT_Row::new();
        let mut cell = CT_Tc::new();
        cell.paragraphs_mut()[0].add_run("Unbreakable");
        row.cells.push(cell);
        table.rows.push(row);
        let absent = layout_with_defaults(&table, 468.0);
        table.properties.as_mut().unwrap().cell_margin = Some(CT_TblCellMar {
            left: Some(Twips(0)),
            right: Some(Twips(0)),
            ..Default::default()
        });
        let zero = layout_with_defaults(&table, 468.0);
        assert_eq!(absent.table_width, zero.table_width);
        assert_eq!(absent.rows[0].cells[0].margin_left, 0.0);
        assert_eq!(absent.rows[0].cells[0].margin_right, 0.0);
        table.properties.as_mut().unwrap().cell_margin = Some(CT_TblCellMar {
            left: Some(Twips(108)),
            right: Some(Twips(108)),
            ..Default::default()
        });
        let padded = layout_with_defaults(&table, 468.0);
        assert!((padded.table_width - absent.table_width - 10.8).abs() < 1e-9);
        // Direct edge overlays must contribute the same intrinsic padding as
        // their equivalent resolved table margins, including explicit zero.
        for (table_left, table_right, own_left, own_right) in [
            (None, None, Some(108), Some(108)),
            (Some(108), Some(108), Some(0), None),
            (None, Some(108), Some(288), Some(0)),
            (Some(108), None, None, Some(0)),
        ] {
            table.properties.as_mut().unwrap().cell_margin = Some(CT_TblCellMar {
                left: table_left.map(Twips),
                right: table_right.map(Twips),
                ..Default::default()
            });
            table.rows[0].cells[0].properties = Some(CT_TcPr {
                cell_margin: Some(CT_TblCellMar {
                    left: own_left.map(Twips),
                    right: own_right.map(Twips),
                    ..Default::default()
                }),
                ..Default::default()
            });
            let direct = layout_with_defaults(&table, 468.0);
            let left = own_left.or(table_left).unwrap_or(0);
            let right = own_right.or(table_right).unwrap_or(0);
            table.rows[0].cells[0].properties = None;
            table.properties.as_mut().unwrap().cell_margin = Some(CT_TblCellMar {
                left: Some(Twips(left)),
                right: Some(Twips(right)),
                ..Default::default()
            });
            let equivalent = layout_with_defaults(&table, 468.0);
            assert_eq!(
                direct.table_width, equivalent.table_width,
                "direct-cell padding differs from equivalent table padding"
            );
            assert_eq!(direct.rows[0].cells[0].margin_left, left as f64 / 20.0);
            assert_eq!(direct.rows[0].cells[0].margin_right, right as f64 / 20.0);
        }
    }

    #[test]
    fn narrow_grid_keeps_its_declared_width() {
        let tbl = CT_Tbl::new();
        let grid = CT_TblGrid {
            columns: vec![
                CT_TblGridCol { width: Twips(2880) }, // 2 inches = 144pt
                CT_TblGridCol { width: Twips(2880) },
            ],
            ..Default::default()
        };

        // 288pt total in a 468pt text column: the author asked for a narrow
        // table, so it must not be stretched to the margins.
        let widths =
            compute_column_widths(Some(&grid), 468.0, &tbl, &[], None, RevisionView::Accepted);

        assert_eq!(widths.len(), 2);
        let total: f64 = widths.iter().sum();
        assert!((total - 288.0).abs() < 1.0, "got {total}");
    }

    #[test]
    fn fx546_parse_grid_change_columns_validates_structure_and_word_namespaces() {
        // Valid direct Word tblGridChange.
        assert_eq!(
            parse_grid_change_columns(
                br#"<w:tblGridChange w:id="1"><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="4000"/></w:tblGrid></w:tblGridChange>"#
            ),
            Some(vec![100.0, 200.0])
        );
        // Aliased Word namespace with shadowed `w` prefix.
        assert_eq!(
            parse_grid_change_columns(
                br#"<x:tblGridChange xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w="urn:foreign" x:id="1"><x:tblGrid><x:gridCol x:w="1800" w:w="9999"/><x:gridCol x:w="2200"/></x:tblGrid></x:tblGridChange>"#
            ),
            Some(vec![90.0, 110.0])
        );
        // Truncated XML after gridCol must return None rather than partial columns.
        assert_eq!(
            parse_grid_change_columns(
                br#"<w:tblGridChange w:id="1"><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="4000"/>"#
            ),
            None
        );
        // Malformed attribute on root must return None.
        assert_eq!(
            parse_grid_change_columns(
                br#"<w:tblGridChange w:id="1" bad><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid></w:tblGridChange>"#
            ),
            None
        );
        // Foreign namespace tblGrid or nested non-direct tblGrid must be ignored.
        assert_eq!(
            parse_grid_change_columns(
                br#"<w:tblGridChange xmlns:ext="urn:ext" w:id="1"><ext:tblGrid><ext:gridCol ext:w="2000"/></ext:tblGrid><w:ext><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid></w:ext></w:tblGridChange>"#
            ),
            None
        );
    }

    #[test]
    fn historical_table_grid_never_changes_active_column_widths() {
        let table = CT_Tbl::new();
        let grid = CT_TblGrid {
            columns: vec![
                CT_TblGridCol { width: Twips(1440) },
                CT_TblGridCol { width: Twips(2880) },
            ],
            grid_change_xml: Some(
                br#"<w:tblGridChange w:id="4"><w:tblGrid><w:gridCol w:w="9000"/><w:gridCol w:w="9000"/></w:tblGrid></w:tblGridChange>"#
                    .to_vec(),
            ),
            ..CT_TblGrid::default()
        };

        assert_eq!(
            compute_column_widths(
                Some(&grid),
                468.0,
                &table,
                &[],
                None,
                RevisionView::Accepted,
            ),
            vec![72.0, 144.0]
        );
    }

    #[test]
    fn overflowing_grid_is_scaled_down_to_fit() {
        let tbl = CT_Tbl::new();
        let grid = CT_TblGrid {
            columns: vec![
                CT_TblGridCol { width: Twips(7200) }, // 5 inches = 360pt
                CT_TblGridCol { width: Twips(7200) },
            ],
            ..Default::default()
        };

        // 720pt total will not fit a 468pt column, so scale it down.
        let widths =
            compute_column_widths(Some(&grid), 468.0, &tbl, &[], None, RevisionView::Accepted);

        let total: f64 = widths.iter().sum();
        assert!((total - 468.0).abs() < 1.0, "got {total}");
        // Proportions are preserved.
        assert!((widths[0] - widths[1]).abs() < 0.01);
    }

    #[test]
    fn column_widths_no_grid() {
        let tbl = CT_Tbl::new();
        let widths = compute_column_widths(None, 468.0, &tbl, &[], None, RevisionView::Accepted);
        assert_eq!(widths.len(), 1);
        assert!((widths[0] - 468.0).abs() < 0.01);
    }

    #[test]
    fn column_widths_zero_grid() {
        let tbl = CT_Tbl::new();
        let grid = CT_TblGrid {
            columns: vec![
                CT_TblGridCol { width: Twips(0) },
                CT_TblGridCol { width: Twips(0) },
                CT_TblGridCol { width: Twips(0) },
            ],
            ..Default::default()
        };
        let widths =
            compute_column_widths(Some(&grid), 468.0, &tbl, &[], None, RevisionView::Accepted);
        assert_eq!(widths.len(), 3);
        for w in &widths {
            assert!((w - 156.0).abs() < 0.01);
        }
    }

    #[test]
    fn column_widths_inferred_from_rows() {
        use rdocx_oxml::table::{CT_Row, CT_Tc};
        let mut tbl = CT_Tbl::new();
        let mut row = CT_Row::new();
        row.cells.push(CT_Tc::new());
        row.cells.push(CT_Tc::new());
        row.cells.push(CT_Tc::new());
        tbl.rows.push(row);
        let widths = compute_column_widths(
            None,
            300.0,
            &tbl,
            &layout_table_rows(&tbl, &[]),
            None,
            RevisionView::Accepted,
        );
        assert_eq!(widths.len(), 3);
        for w in &widths {
            assert!((w - 100.0).abs() < 0.01);
        }
    }

    #[test]
    fn nested_tables_remain_recursive_cell_blocks() {
        use rdocx_oxml::table::{CT_Row, CT_Tbl, CT_Tc, CellContent};

        // Build an outer table with one cell containing a nested table
        let mut outer = CT_Tbl::new();
        outer.grid = Some(CT_TblGrid {
            columns: vec![CT_TblGridCol { width: Twips(4680) }], // 3.25"
            ..Default::default()
        });

        let mut outer_row = CT_Row::new();
        let mut outer_cell = CT_Tc::new();
        outer_cell.paragraphs_mut()[0].add_run("Before nested");

        // Nested table with 2 columns
        let mut nested = CT_Tbl::new();
        nested.grid = Some(CT_TblGrid {
            columns: vec![
                CT_TblGridCol { width: Twips(2000) },
                CT_TblGridCol { width: Twips(2000) },
            ],
            ..Default::default()
        });
        let mut nr = CT_Row::new();
        let mut nc1 = CT_Tc::new();
        nc1.paragraphs_mut()[0].add_run("N1");
        let mut nc2 = CT_Tc::new();
        nc2.paragraphs_mut()[0].add_run("N2");
        nr.cells.push(nc1);
        nr.cells.push(nc2);
        nested.rows.push(nr);

        outer_cell.content.push(CellContent::Table(nested));
        outer_row.cells.push(outer_cell);
        outer.rows.push(outer_row);

        // Layout with default styles
        let styles = rdocx_oxml::styles::CT_Styles::default();
        let input = crate::input::LayoutInput {
            sequence_snapshot: None,
            revision_view: crate::input::RevisionView::Accepted,
            revision_style: crate::input::RevisionStyle::Plain,
            automatic_hyphenation: false,
            mirror_margins: false,
            gutter_at_top: false,
            do_not_use_html_paragraph_auto_spacing: false,
            do_not_expand_shift_return: false,
            display_background_shape: false,
            do_not_use_indent_as_numbering_tab_stop: false,
            allow_space_of_same_style_in_table: false,
            split_pg_break_and_para_mark: false,
            diagram_drawings: std::collections::HashMap::new(),
            basic_block_diagram_layouts: Default::default(),
            default_tab_stop: None,
            clamp_tabs_past_margin: false,
            wp_justification: false,
            legacy_table_positioning: false,
            modern_footnote_layout: false,
            footnote_layout_like_word8: false,
            math_properties: None,
            note_defaults: [None, None],
            document: rdocx_oxml::document::CT_Document {
                body: rdocx_oxml::document::CT_Body {
                    content: Vec::new(),
                    sect_pr: None,
                    root_attributes: None,
                },
                extra_namespaces: Vec::new(),
                background_xml: None,
                background_extra_xml: Vec::new(),
                root_attributes: Vec::new(),
            },
            styles: styles.clone(),
            numbering: None,
            story_part_names: Default::default(),
            story_bodies: Default::default(),
            headers: std::collections::HashMap::new(),
            footers: std::collections::HashMap::new(),
            images: std::collections::HashMap::new(),
            charts: std::collections::HashMap::new(),
            chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
            chart_color_map: oxml_drawing::color::ColorMap::default(),
            hyperlink_urls: std::collections::HashMap::new(),
            footnotes: None,
            endnotes: None,
            core_properties: None,
            theme: None,
            fonts: Vec::new(),
            embedded_fonts: Vec::new(),
        };

        let mut fm = FontManager::new();
        let mut num_state = crate::style_resolver::NumberingState::new();
        let mut diagnostics = Vec::new();
        let media = MediaRegistry::new(&input.images);

        let result = layout_table(
            &outer,
            234.0,
            &styles,
            &input,
            &media,
            &mut fm,
            &mut num_state,
            &mut diagnostics,
            None,
        );
        assert!(result.is_ok());
        let block = result.unwrap();

        // Outer table should have 1 row, 1 cell
        assert_eq!(block.rows.len(), 1);
        assert_eq!(block.rows[0].cells.len(), 1);

        // The nested table remains a distinct block at its source-order slot.
        let cell = &block.rows[0].cells[0];
        assert_eq!(cell.blocks.len(), 2);
        assert!(matches!(cell.blocks[0], CellBlock::Paragraph(_)));
        assert!(matches!(cell.blocks[1], CellBlock::Table(_)));

        // This table declares neither a width nor a layout mode. Autofit
        // engagement requires the `w:tblLayout` element, so the width comes
        // from the declared grid and never exceeds the caller's width.
        assert!(block.table_width > 0.0);
        assert!(block.table_width <= 234.0);
    }

    #[test]
    fn vertical_merges_and_row_height_rules_share_the_exact_grid_span() {
        let mut table = CT_Tbl::new();
        table.grid = Some(CT_TblGrid {
            columns: vec![
                CT_TblGridCol { width: Twips(600) },
                CT_TblGridCol { width: Twips(600) },
            ],
            ..Default::default()
        });

        let mut exact_row = CT_Row::new();
        exact_row.properties = Some(CT_TrPr {
            height: Some(Twips(200)),
            height_rule: Some("exact".to_owned()),
            ..Default::default()
        });
        let mut restart = CT_Tc::new();
        restart.properties = Some(CT_TcPr {
            grid_span: Some(2),
            v_merge: Some(VMerge::Restart),
            ..Default::default()
        });
        restart.paragraphs_mut()[0].add_run(
            "merged content wraps across enough words to require both rows and grow only a minimum row",
        );
        exact_row.cells.push(restart);

        let mut minimum_row = CT_Row::new();
        minimum_row.properties = Some(CT_TrPr {
            height: Some(Twips(200)),
            height_rule: Some("atLeast".to_owned()),
            ..Default::default()
        });
        let mut continuation = CT_Tc::new();
        continuation.properties = Some(CT_TcPr {
            grid_span: Some(2),
            v_merge: Some(VMerge::Continue),
            ..Default::default()
        });
        minimum_row.cells.push(continuation);
        table.rows = vec![exact_row, minimum_row];

        let block = layout_with_defaults(&table, 60.0);
        assert_eq!(block.rows[0].height, 10.0, "exact row must stay pinned");
        assert!(block.rows[1].height >= 10.0);
        let restart = &block.rows[0].cells[0];
        assert_eq!(restart.grid_span, 2);
        assert!(restart.merge_with_below);
        assert_eq!(
            restart.merged_height,
            block.rows[0].height + block.rows[1].height
        );
        assert!(
            restart.is_last_row,
            "merge ends on the table's outer bottom"
        );
        assert!(block.rows[1].cells[0].is_vmerge_continue);

        let mut minimum_merge = CT_Tbl::new();
        minimum_merge.grid = Some(CT_TblGrid {
            columns: vec![CT_TblGridCol { width: Twips(600) }],
            ..Default::default()
        });
        let mut restart_row = CT_Row::new();
        let mut restart = CT_Tc::new();
        restart.properties = Some(CT_TcPr {
            v_merge: Some(VMerge::Restart),
            ..Default::default()
        });
        restart.paragraphs_mut()[0]
            .add_run("merged content grows the final eligible row in this span");
        restart_row.cells.push(restart);
        let mut final_row = CT_Row::new();
        final_row.properties = Some(CT_TrPr {
            height: Some(Twips(200)),
            height_rule: Some("atLeast".to_owned()),
            ..Default::default()
        });
        let mut continuation = CT_Tc::new();
        continuation.properties = Some(CT_TcPr {
            v_merge: Some(VMerge::Continue),
            ..Default::default()
        });
        final_row.cells.push(continuation);
        minimum_merge.rows = vec![restart_row, final_row];

        let minimum_block = layout_with_defaults(&minimum_merge, 30.0);
        assert_eq!(minimum_block.rows[0].height, 0.0);
        assert!(
            minimum_block.rows[1].height > 10.0,
            "restart content grows the final non-exact row"
        );
    }

    #[test]
    fn table_style_cascade_resolves_borders_and_paragraph_spacing() {
        let styles = CT_Styles::from_xml(
            format!(
                r#"<w:styles xmlns:w="{}"><w:style w:type="table" w:styleId="Base"><w:pPr><w:spacing w:after="80"/></w:pPr><w:tblPr><w:tblBorders><w:left w:val="single" w:sz="8" w:color="AA0000"/></w:tblBorders></w:tblPr></w:style><w:style w:type="table" w:styleId="Dense"><w:basedOn w:val="Base"/><w:pPr><w:spacing w:after="40"/></w:pPr><w:tblStylePr w:type="firstRow"><w:pPr><w:spacing w:after="0"/></w:pPr><w:tcPr><w:tcBorders><w:top w:val="double" w:sz="12" w:color="0000AA"/></w:tcBorders><w:shd w:val="clear" w:fill="DDEEFF"/></w:tcPr></w:tblStylePr><w:tblStylePr w:type="firstCol"><w:tcPr><w:shd w:val="clear" w:fill="CCFFCC"/></w:tcPr></w:tblStylePr></w:style></w:styles>"#,
                rdocx_oxml::namespace::W_NS
            )
            .as_bytes(),
        )
        .unwrap();
        let mut table = CT_Tbl::new();
        table.properties = Some(CT_TblPr {
            style_id: Some("Dense".to_owned()),
            look: Some(CT_TblLook {
                first_row: Some(false),
                first_column: Some(false),
                no_h_band: Some(true),
                no_v_band: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        });
        table.grid = Some(CT_TblGrid {
            columns: vec![CT_TblGridCol { width: Twips(1200) }],
            ..Default::default()
        });
        for (index, text) in ["header", "body"].into_iter().enumerate() {
            let mut row = CT_Row::new();
            let mut cell = CT_Tc::new();
            if index == 0 {
                row.properties = Some(CT_TrPr {
                    cnf_style: Some("100000000000".to_owned()),
                    ..Default::default()
                });
            } else {
                cell.properties = Some(CT_TcPr {
                    cnf_style: Some("001000000000".to_owned()),
                    ..Default::default()
                });
            }
            cell.paragraphs_mut()[0].add_run(text);
            row.cells.push(cell);
            table.rows.push(row);
        }

        let block = layout_with_styles(&table, 60.0, &styles);
        let CellBlock::Paragraph(header) = &block.rows[0].cells[0].blocks[0] else {
            panic!("header paragraph");
        };
        let CellBlock::Paragraph(body) = &block.rows[1].cells[0].blocks[0] else {
            panic!("body paragraph");
        };
        assert_eq!(header.space_after, 0.0);
        assert_eq!(body.space_after, 2.0);
        assert_eq!(
            block.rows[0].cells[0].shading,
            Some(Color::from_hex("DDEEFF"))
        );
        assert_eq!(
            block.rows[1].cells[0].shading,
            Some(Color::from_hex("CCFFCC"))
        );
        let header_borders = block.rows[0].cells[0].borders.as_ref().unwrap();
        assert_eq!(header_borders.top.as_ref().unwrap().sz, Some(12));
        assert_eq!(
            header_borders.top.as_ref().unwrap().color.as_deref(),
            Some("0000AA")
        );
        // The style's `w:tblBorders` stays on the table, where paint uses it
        // as the fallback for a cell edge the cell itself did not set.
        assert!(header_borders.left.is_none());
        let table_borders = block.borders.as_ref().expect("style table borders");
        assert_eq!(
            table_borders.left.as_ref().unwrap().color.as_deref(),
            Some("AA0000")
        );
    }

    #[test]
    fn table_without_an_explicit_style_uses_the_authored_default() {
        let styles = CT_Styles::from_xml(
            format!(
                r#"<w:styles xmlns:w="{}"><w:style w:type="table" w:styleId="CorpusTable" w:default="1"><w:tblPr><w:shd w:val="clear" w:fill="D9EAF7"/></w:tblPr></w:style></w:styles>"#,
                rdocx_oxml::namespace::W_NS
            )
            .as_bytes(),
        )
        .unwrap();
        let resolved = resolve_table_style_cell(&CT_Tbl::new(), &styles, 0, 0, 1, 1, &[], None);
        assert_eq!(
            resolved
                .shading
                .as_ref()
                .and_then(|shading| shading.fill.as_deref()),
            Some("D9EAF7")
        );

        let styles = CT_Styles::from_xml(
            format!(
                r#"<w:styles xmlns:w="{}"><w:style w:type="table" w:styleId="Sized" w:default="1"><w:tblPr><w:tblW w:w="2000" w:type="dxa"/><w:jc w:val="center"/><w:tblCellMar><w:left w:w="200" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>"#,
                rdocx_oxml::namespace::W_NS
            )
            .as_bytes(),
        )
        .unwrap();
        let mut table = CT_Tbl::new();
        table.grid = Some(CT_TblGrid {
            columns: vec![CT_TblGridCol { width: Twips(4000) }],
            ..CT_TblGrid::default()
        });
        let mut row = CT_Row::new();
        row.cells.push(CT_Tc::new());
        table.rows.push(row);
        let laid_out = layout_with_styles(&table, 300.0, &styles);
        assert!((laid_out.table_width - 100.0).abs() < 0.01);
        assert!((laid_out.table_indent - 100.0).abs() < 0.01);
        assert!((laid_out.rows[0].cells[0].margin_left - 10.0).abs() < 0.01);
        assert!((laid_out.rows[0].cells[0].margin_right - 5.0).abs() < 0.01);

        table.properties = Some(CT_TblPr {
            width: Some(CT_TblWidth::dxa(3000)),
            jc: Some(ST_Jc::Left),
            indent: Some(CT_TblWidth::dxa(400)),
            cell_margin: Some(CT_TblCellMar {
                left: Some(Twips(40)),
                ..CT_TblCellMar::default()
            }),
            ..CT_TblPr::default()
        });
        let overlaid = layout_with_styles(&table, 300.0, &styles);
        assert!((overlaid.table_width - 200.0).abs() < 0.01);
        assert!((overlaid.table_indent - 20.0).abs() < 0.01);
        assert!((overlaid.rows[0].cells[0].margin_left - 2.0).abs() < 0.01);
        assert!((overlaid.rows[0].cells[0].margin_right - 5.0).abs() < 0.01);

        let styles = CT_Styles::from_xml(
            format!(
                r#"<w:styles xmlns:w="{}"><w:style w:type="table" w:styleId="Base"><w:tblPr><w:tblLook w:firstRow="1" w:noHBand="1"/></w:tblPr></w:style><w:style w:type="table" w:styleId="Derived" w:default="1"><w:basedOn w:val="Base"/><w:tblPr><w:tblLook w:lastRow="1"/></w:tblPr></w:style></w:styles>"#,
                rdocx_oxml::namespace::W_NS
            )
            .as_bytes(),
        )
        .unwrap();
        let inherited = resolve_base_table_properties(&CT_Tbl::new(), &styles);
        let look = inherited.look.unwrap();
        assert_eq!(look.first_row, Some(true));
        assert_eq!(look.last_row, Some(true));
        assert_eq!(look.no_h_band, Some(true));
    }

    #[test]
    fn fx413c_tr_height_margins_border_absorption_and_explicit_dxa_overwide_widths() {
        use rdocx_oxml::borders::CT_BorderEdge;
        use rdocx_oxml::shared::ST_Border;
        use rdocx_oxml::table::{
            CT_Row, CT_TblBorders, CT_TblCellMar, CT_TblGrid, CT_TblGridCol, CT_TblPr, CT_TblWidth,
            CT_Tc, CT_TcPr, CT_TrPr,
        };

        let edge = || CT_BorderEdge {
            val: ST_Border::Single,
            sz: Some(8), // 1.0pt
            space: None,
            color: Some("000000".to_owned()),
            extra_attributes: Vec::new(),
            source_xml: None,
        };
        // 1. Overwide explicit dxa cell widths with centered jc keep declared width and overhang.
        let mut table = CT_Tbl::new();
        table.properties = Some(CT_TblPr {
            width: Some(CT_TblWidth::dxa(10_000)), // 500pt > 400pt available
            jc: Some(ST_Jc::Center),
            borders: Some(CT_TblBorders {
                top: Some(edge()),
                inside_h: Some(edge()),
                ..CT_TblBorders::default()
            }),
            cell_margin: Some(CT_TblCellMar {
                top: Some(Twips(100)),    // 5pt
                bottom: Some(Twips(100)), // 5pt
                ..CT_TblCellMar::default()
            }),
            ..CT_TblPr::default()
        });
        table.grid = Some(CT_TblGrid {
            columns: vec![
                CT_TblGridCol { width: Twips(5000) },
                CT_TblGridCol { width: Twips(5000) },
            ],
            ..CT_TblGrid::default()
        });
        for _ in 0..2 {
            let mut row = CT_Row::new();
            row.properties = Some(CT_TrPr {
                height: Some(Twips(720)), // 36pt
                ..CT_TrPr::default()
            });
            for _ in 0..2 {
                let mut cell = CT_Tc::new();
                cell.properties = Some(CT_TcPr {
                    width: Some(CT_TblWidth::dxa(5000)),
                    ..CT_TcPr::default()
                });
                row.cells.push(cell);
            }
            table.rows.push(row);
        }
        let laid_out = layout_with_defaults(&table, 400.0);
        assert!((laid_out.table_width - 500.0).abs() < 0.01);
        assert!((laid_out.table_indent - (-50.0)).abs() < 0.01);
        // Row 0 includes top border band (36 + 10 + 1 = 47pt); interior row 1 absorbs 1pt border into vertical margins (36 + 10 = 46pt).
        assert!(
            (laid_out.rows[0].height - 47.0).abs() < 0.1,
            "row0={}",
            laid_out.rows[0].height
        );
        assert!(
            (laid_out.rows[1].height - 46.0).abs() < 0.1,
            "row1={}",
            laid_out.rows[1].height
        );

        // 2. When vertical cell margins are zero, interior border band is added to non-exact trHeight.
        table.properties.as_mut().unwrap().cell_margin = None;
        let zero_margin = layout_with_defaults(&table, 400.0);
        assert!(
            (zero_margin.rows[1].height - 37.0).abs() < 0.1,
            "zero-margin row1={}",
            zero_margin.rows[1].height
        );
    }

    #[test]
    fn fx488_nested_table_trailing_empty_paragraph_and_hide_mark() {
        use rdocx_oxml::properties::CT_PPr;
        use rdocx_oxml::table::{
            CT_Row, CT_Tbl, CT_TblGrid, CT_TblGridCol, CT_TblWidth, CT_Tc, CT_TcPr, CellContent,
        };
        use rdocx_oxml::text::{CT_P, CT_R};
        use rdocx_oxml::units::{HalfPoint, Twips};

        let make_outer_with_nested = |hide_mark: bool, trailing_text: Option<&str>| {
            let mut inner = CT_Tbl::new();
            inner.grid = Some(CT_TblGrid {
                columns: vec![CT_TblGridCol { width: Twips(4000) }],
                ..CT_TblGrid::default()
            });
            let mut inner_row = CT_Row::new();
            let mut inner_cell = CT_Tc::new();
            inner_cell.content.clear();
            let mut inner_p = CT_P::new();
            inner_p.runs.push(CT_R::new("NestedCell"));
            inner_cell.content.push(CellContent::Paragraph(inner_p));
            inner_row.cells.push(inner_cell);
            inner.rows.push(inner_row);

            let mut outer = CT_Tbl::new();
            outer.grid = Some(CT_TblGrid {
                columns: vec![
                    CT_TblGridCol { width: Twips(2000) },
                    CT_TblGridCol { width: Twips(4400) },
                ],
                ..CT_TblGrid::default()
            });
            let mut row = CT_Row::new();
            let mut left_cell = CT_Tc::new();
            left_cell.content.clear();
            let mut left_p = CT_P::new();
            left_p.runs.push(CT_R::new("Label"));
            left_cell.content.push(CellContent::Paragraph(left_p));
            row.cells.push(left_cell);

            let mut right_cell = CT_Tc::new();
            right_cell.content.clear();
            let mut tc_pr = CT_TcPr {
                width: Some(CT_TblWidth::dxa(4400)),
                ..CT_TcPr::default()
            };
            if hide_mark {
                tc_pr.extra_xml.push((12, br#"<w:hideMark/>"#.to_vec()));
            }
            right_cell.properties = Some(tc_pr);
            right_cell.content.push(CellContent::Table(inner));

            let mut trailing = CT_P::new();
            trailing.properties = Some(CT_PPr {
                line_spacing: Some(Twips(360)),
                line_rule: Some("auto".to_string()),
                rpr: Some(rdocx_oxml::properties::CT_RPr {
                    sz: Some(HalfPoint(24)),
                    ..Default::default()
                }),
                ..Default::default()
            });
            if let Some(text) = trailing_text {
                trailing.runs.push(CT_R::new(text));
            }
            right_cell.content.push(CellContent::Paragraph(trailing));
            row.cells.push(right_cell);
            outer.rows.push(row);
            outer
        };

        let hidden_empty = layout_with_defaults(&make_outer_with_nested(true, None), 400.0);
        let plain_empty = layout_with_defaults(&make_outer_with_nested(false, None), 400.0);
        let non_empty =
            layout_with_defaults(&make_outer_with_nested(true, Some("VisibleText")), 400.0);

        // Both with and without hideMark, the structurally empty trailing paragraph after
        // a nested table contributes 0 pt height (matching Mac Word 13.20 pt vs 33.84 pt).
        assert!(
            hidden_empty.rows[0].height < 18.0,
            "nested table + hideMark empty trailing p inflated row: {}",
            hidden_empty.rows[0].height
        );
        assert!(
            (hidden_empty.rows[0].height - plain_empty.rows[0].height).abs() < 1e-6,
            "empty trailing p after nested table must match with or without hideMark"
        );
        assert!(
            non_empty.rows[0].height > hidden_empty.rows[0].height + 12.0,
            "non-empty trailing paragraph must keep its height: non_empty={} vs empty={}",
            non_empty.rows[0].height,
            hidden_empty.rows[0].height
        );

        // Standalone empty cell with <w:hideMark/> contributes 0 content height so it
        // does not inflate a row whose sibling cell is shorter.
        let mut hm_tbl = CT_Tbl::new();
        hm_tbl.grid = Some(CT_TblGrid {
            columns: vec![CT_TblGridCol { width: Twips(2000) }],
            ..CT_TblGrid::default()
        });
        let mut hm_row = CT_Row::new();
        let mut hm_cell = CT_Tc::new();
        hm_cell.content.clear();
        hm_cell.properties = Some(CT_TcPr {
            width: Some(CT_TblWidth::dxa(2000)),
            extra_xml: vec![(12, br#"<w:hideMark/>"#.to_vec())],
            ..CT_TcPr::default()
        });
        let mut big_empty = CT_P::new();
        big_empty.properties = Some(CT_PPr {
            rpr: Some(rdocx_oxml::properties::CT_RPr {
                sz: Some(HalfPoint(48)),
                ..Default::default()
            }),
            ..Default::default()
        });
        hm_cell.content.push(CellContent::Paragraph(big_empty));
        hm_row.cells.push(hm_cell);
        hm_tbl.rows.push(hm_row);
        let hm_laid_out = layout_with_defaults(&hm_tbl, 400.0);
        assert!(
            hm_laid_out.rows[0].height < 5.0,
            "empty hideMark cell must not contribute 24pt mark height: {}",
            hm_laid_out.rows[0].height
        );

        // Tracked-deleted trailing text after a nested table: suppressed in Accepted
        // view (where the paragraph becomes empty) and preserved in Tracked view.
        let tracked_doc = rdocx_oxml::document::CT_Document::from_xml(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl>
      <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="4400"/></w:tblGrid>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Label</w:t></w:r></w:p></w:tc>
        <w:tc>
          <w:tcPr><w:tcW w:w="4400" w:type="dxa"/><w:hideMark/></w:tcPr>
          <w:tbl>
            <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
            <w:tr><w:tc><w:p><w:r><w:t>Inner</w:t></w:r></w:p></w:tc></w:tr>
          </w:tbl>
          <w:p>
            <w:pPr><w:spacing w:line="360" w:lineRule="auto"/><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr>
            <w:del w:id="1" w:author="Tester" w:date="2026-01-01T00:00:00Z">
              <w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:delText>DeletedTrailing</w:delText></w:r>
            </w:del>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:pPr><w:pStyle w:val="FooterChar"/></w:pPr><w:r><w:t>WRONG_PSTYLE_1</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="FooterChar"/></w:pPr><w:r><w:t>WRONG_PSTYLE_2</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr><w:r><w:t>NORMAL_PSTYLE_1</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr><w:r><w:t>NORMAL_PSTYLE_2</w:t></w:r></w:p>
  </w:body>
</w:document>"#,
        )
        .expect("parse tracked document");
        let styles = CT_Styles::from_xml(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr>
  </w:style>
  <w:style w:type="character" w:styleId="FooterChar">
    <w:name w:val="Footer Char"/>
    <w:rPr><w:sz w:val="18"/></w:rPr>
  </w:style>
</w:styles>"#,
        )
        .expect("parse styles");

        let make_input = |view: crate::input::RevisionView| LayoutInput {
            sequence_snapshot: None,
            revision_view: view,
            revision_style: crate::input::RevisionStyle::Plain,
            automatic_hyphenation: false,
            mirror_margins: false,
            gutter_at_top: false,
            do_not_use_html_paragraph_auto_spacing: false,
            do_not_expand_shift_return: false,
            display_background_shape: false,
            do_not_use_indent_as_numbering_tab_stop: false,
            allow_space_of_same_style_in_table: false,
            split_pg_break_and_para_mark: false,
            diagram_drawings: std::collections::HashMap::new(),
            basic_block_diagram_layouts: Default::default(),
            default_tab_stop: None,
            clamp_tabs_past_margin: false,
            wp_justification: false,
            legacy_table_positioning: false,
            modern_footnote_layout: false,
            footnote_layout_like_word8: false,
            math_properties: None,
            note_defaults: [None, None],
            document: tracked_doc.clone(),
            styles: styles.clone(),
            numbering: None,
            story_part_names: Default::default(),
            story_bodies: Default::default(),
            headers: std::collections::HashMap::new(),
            footers: std::collections::HashMap::new(),
            images: std::collections::HashMap::new(),
            charts: std::collections::HashMap::new(),
            chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
            chart_color_map: oxml_drawing::color::ColorMap::default(),
            hyperlink_urls: std::collections::HashMap::new(),
            footnotes: None,
            endnotes: None,
            core_properties: None,
            theme: None,
            fonts: Vec::new(),
            embedded_fonts: Vec::new(),
        };

        fn find_text_y(elements: &[oxml_layout::PositionedElement], needle: &str) -> Option<f64> {
            for el in elements {
                match el {
                    oxml_layout::PositionedElement::Text(t) if t.text.contains(needle) => {
                        return Some(t.origin.y);
                    }
                    oxml_layout::PositionedElement::Group(g) => {
                        if let Some(y) = find_text_y(&g.children, needle) {
                            return Some(y);
                        }
                    }
                    oxml_layout::PositionedElement::MarkedContent { children, .. } => {
                        if let Some(y) = find_text_y(children, needle) {
                            return Some(y);
                        }
                    }
                    _ => {}
                }
            }
            None
        }
        let text_y = |result: &oxml_layout::LayoutResult, needle: &str| -> f64 {
            find_text_y(&result.pages[0].elements, needle)
                .unwrap_or_else(|| panic!("missing text {needle:?}"))
        };

        let accepted = crate::layout_document(&make_input(crate::input::RevisionView::Accepted))
            .expect("accepted layout");
        let accepted_bounded = crate::layout_document_up_to(
            &make_input(crate::input::RevisionView::Accepted),
            Some(1),
        )
        .expect("accepted bounded layout");
        assert_eq!(accepted.pages.len(), accepted_bounded.pages.len());
        assert!(
            (text_y(&accepted, "WRONG_PSTYLE_1") - text_y(&accepted_bounded, "WRONG_PSTYLE_1"))
                .abs()
                < 1e-6,
            "bounded pagination must match full layout"
        );

        let tracked = crate::layout_document(&make_input(crate::input::RevisionView::Tracked))
            .expect("tracked layout");
        let tracked_bounded =
            crate::layout_document_up_to(&make_input(crate::input::RevisionView::Tracked), Some(1))
                .expect("tracked bounded layout");
        assert_eq!(tracked.pages.len(), tracked_bounded.pages.len());
        assert!(
            (text_y(&tracked, "WRONG_PSTYLE_1") - text_y(&tracked_bounded, "WRONG_PSTYLE_1")).abs()
                < 1e-6,
            "tracked bounded pagination must match full layout"
        );
        assert!(
            text_y(&tracked, "WRONG_PSTYLE_1") > text_y(&accepted, "WRONG_PSTYLE_1") + 10.0,
            "tracked deleted trailing paragraph must keep its height vs accepted suppression: tracked={} accepted={}",
            text_y(&tracked, "WRONG_PSTYLE_1"),
            text_y(&accepted, "WRONG_PSTYLE_1")
        );

        let wrong_step = text_y(&accepted, "WRONG_PSTYLE_2") - text_y(&accepted, "WRONG_PSTYLE_1");
        let normal_step =
            text_y(&accepted, "NORMAL_PSTYLE_2") - text_y(&accepted, "NORMAL_PSTYLE_1");
        assert!(
            (wrong_step - normal_step).abs() < 1e-6,
            "wrong-type FooterChar pStyle must match Normal step: wrong={wrong_step} normal={normal_step}"
        );

        // Structural guards: empty trailing paragraph carrying shading, borders or an
        // empty interactive text form control must keep its height and never fail paint
        // ownership validation.
        let mut shaded_outer = make_outer_with_nested(true, None);
        if let CellContent::Paragraph(ref mut p) = shaded_outer.rows[0].cells[1].content[1] {
            p.properties.get_or_insert_with(CT_PPr::default).shading =
                Some(Box::new(rdocx_oxml::properties::CT_Shd {
                    fill: Some("FFFF00".to_string()),
                    ..Default::default()
                }));
        }
        let shaded_laid = layout_with_defaults(&shaded_outer, 400.0);
        assert!(
            shaded_laid.rows[0].height > hidden_empty.rows[0].height + 12.0,
            "shaded empty trailing paragraph must not be suppressed: shaded={} vs plain={}",
            shaded_laid.rows[0].height,
            hidden_empty.rows[0].height
        );

        let form_doc = rdocx_oxml::document::CT_Document::from_xml(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl>
      <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
      <w:tr>
        <w:tc>
          <w:tcPr><w:tcW w:w="4000" w:type="dxa"/><w:hideMark/></w:tcPr>
          <w:p>
            <w:sdt>
              <w:sdtPr><w:text/></w:sdtPr>
              <w:sdtContent><w:r><w:t></w:t></w:r></w:sdtContent>
            </w:sdt>
          </w:p>
        </w:tc>
      </w:tr>
      <w:tr>
        <w:tc>
          <w:tcPr><w:tcW w:w="4000" w:type="dxa"/><w:hideMark/></w:tcPr>
          <w:tbl>
            <w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>
            <w:tr><w:tc><w:p><w:r><w:t>Nested</w:t></w:r></w:p></w:tc></w:tr>
          </w:tbl>
          <w:p>
            <w:sdt>
              <w:sdtPr><w:text/></w:sdtPr>
              <w:sdtContent><w:r><w:t></w:t></w:r></w:sdtContent>
            </w:sdt>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>"#,
        )
        .expect("parse empty form document");
        let mut form_input = make_input(crate::input::RevisionView::Accepted);
        form_input.document = form_doc;
        let form_result = crate::layout_document(&form_input).expect(
            "empty form control in hideMark or post-nested-table cell must lay out cleanly",
        );
        assert_eq!(form_result.pages.len(), 1);
    }

    #[test]
    fn fx510_bidi_visual_pct_indent_row_jc_contiguous_headers_and_nested_or_empty_floats() {
        let avail = 468.0;

        // 1. bidiVisual default (Start/None) aligns to right margin minus pct tblInd,
        // while bidiVisual + End aligns to left margin, and w:trPr/w:jc shifts an individual row.
        let bidi_doc = rdocx_oxml::document::CT_Document::from_xml(
            br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:tbl>
    <w:tblPr>
      <w:bidiVisual/>
      <w:tblW w:w="4000" w:type="dxa"/>
      <w:tblInd w:w="500" w:type="pct"/>
      <w:tblLayout w:type="fixed"/>
    </w:tblPr>
    <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
    <w:tr><w:tc><w:p><w:r><w:t>R0</w:t></w:r></w:p></w:tc></w:tr>
    <w:tr><w:trPr><w:jc w:val="center"/></w:trPr><w:tc><w:p><w:r><w:t>R1</w:t></w:r></w:p></w:tc></w:tr>
  </w:tbl>
  <w:tbl>
    <w:tblPr>
      <w:bidiVisual/>
      <w:jc w:val="end"/>
      <w:tblW w:w="4000" w:type="dxa"/>
      <w:tblLayout w:type="fixed"/>
    </w:tblPr>
    <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
    <w:tr><w:tc><w:p><w:r><w:t>EndRow</w:t></w:r></w:p></w:tc></w:tr>
  </w:tbl>
</w:body></w:document>"#,
        )
        .unwrap();
        let rdocx_oxml::document::BodyContent::Table(bidi_tbl) = bidi_doc.body.content[0].as_ref()
        else {
            panic!("expected table 0");
        };
        let block0 = layout_with_defaults(bidi_tbl, avail);
        // table_width = 200pt, pct tblInd = 500/5000 = 10% of 468 = 46.8pt
        // bidiVisual Start/None => 468 - 200 - 46.8 = 221.2pt.
        assert!(
            (block0.table_indent - (avail - 200.0 - 46.8)).abs() < 0.05,
            "expected bidiVisual right-margin minus pct indent, got {}",
            block0.table_indent
        );
        // Row 1 has w:trPr/w:jc="center" => centered at (468 - 200)/2 = 134.0pt => offset_left = 134.0 - 221.2.
        assert!(
            ((block0.table_indent + block0.rows[1].offset_left) - 134.0).abs() < 0.05,
            "row-level w:trPr/w:jc=center must center the row, got x={}",
            block0.table_indent + block0.rows[1].offset_left
        );

        let rdocx_oxml::document::BodyContent::Table(end_tbl) = bidi_doc.body.content[1].as_ref()
        else {
            panic!("expected table 1");
        };
        let block1 = layout_with_defaults(end_tbl, avail);
        assert!(
            block1.table_indent.abs() < 0.05,
            "bidiVisual + jc=end must align to left margin (0), got {}",
            block1.table_indent
        );

        // 2. Contiguous row-0 header prefix, all-header suppression, empty <w:tblpPr/>,
        // absent horzAnchor => Column, and nested table <w:tblpPr> ignored.
        let hdr_float_doc = rdocx_oxml::document::CT_Document::from_xml(
            br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:tbl>
    <w:tblPr><w:tblpPr/><w:tblW w:w="4000" w:type="dxa"/></w:tblPr>
    <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
    <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p><w:r><w:t>H0</w:t></w:r></w:p></w:tc></w:tr>
    <w:tr><w:tc><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc></w:tr>
    <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p><w:r><w:t>NonContigH2</w:t></w:r></w:p></w:tc></w:tr>
  </w:tbl>
  <w:tbl>
    <w:tblPr><w:tblpPr w:tblpY="100"/><w:tblW w:w="4000" w:type="dxa"/></w:tblPr>
    <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
    <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p><w:r><w:t>AllH0</w:t></w:r></w:p></w:tc></w:tr>
    <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>
      <w:tbl>
        <w:tblPr><w:tblpPr w:horzAnchor="page" w:vertAnchor="page" w:tblpX="100" w:tblpY="100"/><w:tblW w:w="2000" w:type="dxa"/></w:tblPr>
        <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
        <w:tr><w:tc><w:p><w:r><w:t>NestedNoFloat</w:t></w:r></w:p></w:tc></w:tr>
      </w:tbl>
      <w:p/>
    </w:tc></w:tr>
  </w:tbl>
</w:body></w:document>"#,
        )
        .unwrap();
        let rdocx_oxml::document::BodyContent::Table(t0) = hdr_float_doc.body.content[0].as_ref()
        else {
            panic!("expected t0");
        };
        let b0 = layout_with_defaults(t0, avail);
        assert!(b0.floating.is_none(), "empty <w:tblpPr/> must stay in flow");
        assert_eq!(
            b0.header_row_indices,
            vec![0],
            "non-contiguous row-2 tblHeader must not be included"
        );

        let rdocx_oxml::document::BodyContent::Table(t1) = hdr_float_doc.body.content[1].as_ref()
        else {
            panic!("expected t1");
        };
        let b1 = layout_with_defaults(t1, avail);
        assert_eq!(
            b1.floating.as_ref().map(|f| f.rel_h),
            Some(ST_RelativeFromH::Column),
            "absent horzAnchor must default to Column"
        );
        assert!(
            b1.header_row_indices.is_empty(),
            "all-header table must clear header_row_indices"
        );
        let nested_block = b1.rows[1].cells[0]
            .blocks
            .iter()
            .find_map(|cb| match cb {
                CellBlock::Table(nested) => Some(nested),
                _ => None,
            })
            .expect("nested table block");
        assert!(
            nested_block.floating.is_none(),
            "nested table must ignore w:tblpPr"
        );

        // Explicit zero coordinates <w:tblpPr w:tblpX="0" w:tblpY="0"/> must still float
        // (unlike genuinely empty <w:tblpPr/>).
        let zero_float_doc = rdocx_oxml::document::CT_Document::from_xml(
            br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:tbl>
    <w:tblPr><w:tblpPr w:tblpX="0" w:tblpY="0"/><w:tblW w:w="4000" w:type="dxa"/></w:tblPr>
    <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
    <w:tr><w:tc><w:p><w:r><w:t>ZeroFloat</w:t></w:r></w:p></w:tc></w:tr>
  </w:tbl>
</w:body></w:document>"#,
        )
        .unwrap();
        let rdocx_oxml::document::BodyContent::Table(zf) = zero_float_doc.body.content[0].as_ref()
        else {
            panic!("expected zf");
        };
        assert!(
            layout_with_defaults(zf, avail).floating.is_some(),
            "explicit tblpX=0 tblpY=0 must remain floating"
        );

        // 3. Equivalent row jc (LTR left on table_jc=None with legacy_table_positioning)
        // must not strip legacy_table_positioning shift, and bidiVisual right row with
        // gridBefore/gridAfter must shift by -omitted_before without overflowing right margin.
        let legacy_ltr_doc = rdocx_oxml::document::CT_Document::from_xml(
            br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:tbl>
    <w:tblPr>
      <w:tblW w:w="4000" w:type="dxa"/>
      <w:tblInd w:w="360" w:type="dxa"/>
      <w:tblCellMar><w:left w:w="108" w:type="dxa"/></w:tblCellMar>
      <w:tblLayout w:type="fixed"/>
    </w:tblPr>
    <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
    <w:tr><w:trPr><w:jc w:val="left"/></w:trPr><w:tc><w:p><w:r><w:t>LtrSame</w:t></w:r></w:p></w:tc></w:tr>
  </w:tbl>
  <w:tbl>
    <w:tblPr>
      <w:bidiVisual/>
      <w:jc w:val="end"/>
      <w:tblW w:w="6000" w:type="dxa"/>
      <w:tblLayout w:type="fixed"/>
    </w:tblPr>
    <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="3000"/><w:gridCol w:w="2000"/></w:tblGrid>
    <w:tr>
      <w:trPr><w:jc w:val="right"/><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/></w:trPr>
      <w:tc><w:p><w:r><w:t>RtlGrid</w:t></w:r></w:p></w:tc>
    </w:tr>
  </w:tbl>
</w:body></w:document>"#,
        )
        .unwrap();
        let rdocx_oxml::document::BodyContent::Table(legacy_tbl) =
            legacy_ltr_doc.body.content[0].as_ref()
        else {
            panic!("expected legacy_tbl");
        };
        use std::collections::HashMap;
        let mut legacy_input = LayoutInput {
            sequence_snapshot: None,
            revision_view: crate::input::RevisionView::Accepted,
            revision_style: crate::input::RevisionStyle::Plain,
            automatic_hyphenation: false,
            mirror_margins: false,
            gutter_at_top: false,
            do_not_use_html_paragraph_auto_spacing: false,
            do_not_expand_shift_return: false,
            display_background_shape: false,
            do_not_use_indent_as_numbering_tab_stop: false,
            allow_space_of_same_style_in_table: false,
            split_pg_break_and_para_mark: false,
            diagram_drawings: std::collections::HashMap::new(),
            basic_block_diagram_layouts: Default::default(),
            default_tab_stop: None,
            clamp_tabs_past_margin: false,
            wp_justification: false,
            legacy_table_positioning: true,
            modern_footnote_layout: false,
            footnote_layout_like_word8: false,
            math_properties: None,
            note_defaults: [None, None],
            document: legacy_ltr_doc.clone(),
            styles: CT_Styles::default(),
            numbering: None,
            story_part_names: HashMap::new(),
            story_bodies: HashMap::new(),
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
        };
        let mut fm = FontManager::new();
        let media = MediaRegistry::new(&legacy_input.images);
        let mut num_state = NumberingState::new();
        let mut diagnostics = Vec::new();
        let legacy_block = layout_table(
            legacy_tbl,
            avail,
            &legacy_input.styles,
            &legacy_input,
            &media,
            &mut fm,
            &mut num_state,
            &mut diagnostics,
            None,
        )
        .unwrap();
        // tblInd=18pt minus cell_margin_left=5.4pt => 12.6pt, and row_jc=left matches table_jc=None
        // so row.offset_left stays 0.0 (preserving legacy_table_positioning shift).
        assert!(
            (legacy_block.table_indent - 12.6).abs() < 0.05
                && legacy_block.rows[0].offset_left.abs() < 0.05,
            "equivalent row jc=left on LTR table must keep legacy_table_positioning shift, got indent={} offset={}",
            legacy_block.table_indent,
            legacy_block.rows[0].offset_left
        );

        let rdocx_oxml::document::BodyContent::Table(rtl_grid_tbl) =
            legacy_ltr_doc.body.content[1].as_ref()
        else {
            panic!("expected rtl_grid_tbl");
        };
        legacy_input.legacy_table_positioning = false;
        let rtl_grid_block = layout_with_defaults(rtl_grid_tbl, avail);
        // gridCols = [50, 150, 100] (300pt total). gridBefore=1 => omitted_before=50pt,
        // gridAfter=1 => omitted_after=100pt, row_actual_width=150pt.
        // Right-aligned row with right-side gridBefore gap => x = avail - 150 - 50 = 268pt,
        // right edge = 268 + 150 = 418pt <= avail (468pt).
        let rtl_x = rtl_grid_block.table_indent + rtl_grid_block.rows[0].offset_left;
        assert!(
            (rtl_x - (avail - 150.0 - 50.0)).abs() < 0.05 && rtl_x + 150.0 <= avail + 0.05,
            "bidiVisual right row with gridBefore/gridAfter must shift by -omitted_before and stay within right margin, got x={rtl_x}"
        );
    }

    #[test]
    fn fx511_direct_pct_tbl_w_scales_grid_proportionally_while_direct_dxa_defers_to_grid() {
        let xml = format!(
            r#"<w:document xmlns:w="{}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/></w:tblPr>
                    <w:tblGrid><w:gridCol w:w="300"/><w:gridCol w:w="300"/><w:gridCol w:w="4400"/></w:tblGrid>
                    <w:tr><w:tc><w:p><w:r><w:t>Sat</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Sun</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Body</w:t></w:r></w:p></w:tc></w:tr>
                </w:tbl>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr>
                    <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
                    <w:tr><w:tc><w:p><w:r><w:t>Grid</w:t></w:r></w:p></w:tc></w:tr>
                </w:tbl>
            </w:body></w:document>"#,
            rdocx_oxml::namespace::W_NS
        );
        let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(pct_tbl) = doc.body.content[0].as_ref() else {
            panic!("expected pct table");
        };
        let pct_block = layout_with_defaults(pct_tbl, 468.0);
        assert!(
            (pct_block.table_width - 468.0).abs() < 0.05,
            "100% pct tblW must scale 250pt grid to 468pt, got {}",
            pct_block.table_width
        );
        assert!(
            (pct_block.col_widths[0] - 28.08).abs() < 0.05
                && (pct_block.col_widths[2] - 411.84).abs() < 0.05,
            "columns must scale proportionally, got {:?}",
            pct_block.col_widths
        );
        let rdocx_oxml::document::BodyContent::Table(dxa_tbl) = doc.body.content[1].as_ref() else {
            panic!("expected dxa table");
        };
        let dxa_block = layout_with_defaults(dxa_tbl, 468.0);
        assert!(
            (dxa_block.table_width - 200.0).abs() < 0.05,
            "direct dxa tblW must still defer to tblGrid (200pt), got {}",
            dxa_block.table_width
        );
    }

    #[test]
    fn fx517_no_grid_tc_w_and_auto_tbl_w_overflow_clamping() {
        let xml = format!(
            r#"<w:document xmlns:w="{}"><w:body>
              <w:tbl>
                <w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
                <w:tr>
                  <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                  <w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                </w:tr>
              </w:tbl>
              <w:tbl>
                <w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
                <w:tblGrid><w:gridCol w:w="6000"/><w:gridCol w:w="6000"/></w:tblGrid>
                <w:tr>
                  <w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Wide1</w:t></w:r></w:p></w:tc>
                  <w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Wide2</w:t></w:r></w:p></w:tc>
                </w:tr>
              </w:tbl>
              <w:tbl>
                <w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
                <w:tblGrid><w:gridCol w:w="6000"/><w:gridCol w:w="6000"/></w:tblGrid>
                <w:tr>
                  <w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>Auto1</w:t></w:r></w:p></w:tc>
                  <w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>Auto2</w:t></w:r></w:p></w:tc>
                </w:tr>
              </w:tbl>
              <w:tbl>
                <w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/></w:tblPr>
                <w:tblGrid><w:gridCol w:w="6000"/><w:gridCol w:w="6000"/></w:tblGrid>
                <w:tr>
                  <w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>Fix1</w:t></w:r></w:p></w:tc>
                  <w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>Fix2</w:t></w:r></w:p></w:tc>
                </w:tr>
              </w:tbl>
              <w:tbl>
                <w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
                <w:tblGrid/>
                <w:tr>
                  <w:tc><w:tcPr><w:tcW w:w="2000" w:type="pct"/><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Span</w:t></w:r></w:p></w:tc>
                  <w:tc><w:tcPr><w:tcW w:w="3000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>Right</w:t></w:r></w:p></w:tc>
                </w:tr>
              </w:tbl>
              <w:tbl>
                <w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
                <w:tr>
                  <w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Over1</w:t></w:r></w:p></w:tc>
                  <w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Over2</w:t></w:r></w:p></w:tc>
                </w:tr>
              </w:tbl>
              <w:tbl>
                <w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
                <w:tr>
                  <w:tc><w:tcPr><w:tcW w:w="3000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>Pct1</w:t></w:r></w:p></w:tc>
                  <w:tc><w:tcPr><w:tcW w:w="3000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>Pct2</w:t></w:r></w:p></w:tc>
                </w:tr>
              </w:tbl>
            </w:body></w:document>"#,
            rdocx_oxml::namespace::W_NS
        );
        let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(no_grid_tbl) = doc.body.content[0].as_ref()
        else {
            panic!("expected no-grid table");
        };
        let no_grid_block = layout_with_defaults(no_grid_tbl, 468.0);
        assert!(
            (no_grid_block.col_widths[0] - 100.0).abs() < 0.05
                && (no_grid_block.col_widths[1] - 300.0).abs() < 0.05,
            "no-grid table must infer 100pt/300pt from tcW dxa instead of equal split, got {:?}",
            no_grid_block.col_widths
        );

        let rdocx_oxml::document::BodyContent::Table(auto_dxa_tbl) = doc.body.content[1].as_ref()
        else {
            panic!("expected auto-dxa-overflow table");
        };
        let auto_dxa_block = layout_with_defaults(auto_dxa_tbl, 468.0);
        assert!(
            (auto_dxa_block.table_width - 600.0).abs() < 0.05,
            "tblW=auto table with explicit dxa tcW on every cell must preserve declared 600pt grid, got {}",
            auto_dxa_block.table_width
        );

        let rdocx_oxml::document::BodyContent::Table(auto_no_dxa_tbl) =
            doc.body.content[2].as_ref()
        else {
            panic!("expected auto-without-dxa-overflow table");
        };
        let auto_no_dxa_rows: Vec<_> = auto_no_dxa_tbl
            .rows
            .iter()
            .enumerate()
            .map(|(i, row)| (row, vec![i]))
            .collect();
        let clamped_grid = compute_column_widths(
            auto_no_dxa_tbl.grid.as_ref(),
            468.0,
            auto_no_dxa_tbl,
            &auto_no_dxa_rows,
            Some("auto"),
            RevisionView::Accepted,
        );
        assert!(
            (clamped_grid.iter().sum::<f64>() - 468.0).abs() < 0.05,
            "compute_column_widths must clamp overflowing tblW=auto grid without explicit dxa cell widths to 468pt, got {:?}",
            clamped_grid
        );
        let auto_no_dxa_block = layout_with_defaults(auto_no_dxa_tbl, 468.0);
        assert!(
            auto_no_dxa_block.table_width < 120.0,
            "tblW=auto table with absent tblLayout and tcW=auto autofits short content to content width, got {}",
            auto_no_dxa_block.table_width
        );

        let rdocx_oxml::document::BodyContent::Table(fixed_tbl) = doc.body.content[3].as_ref()
        else {
            panic!("expected fixed-overflow table");
        };
        let fixed_block = layout_with_defaults(fixed_tbl, 468.0);
        assert!(
            (fixed_block.table_width - 600.0).abs() < 0.05,
            "fixed-layout table must preserve declared 600pt grid even when overflowing, got {}",
            fixed_block.table_width
        );

        let rdocx_oxml::document::BodyContent::Table(pct_span_tbl) = doc.body.content[4].as_ref()
        else {
            panic!("expected empty-grid pct+gridSpan table");
        };
        let pct_span_block = layout_with_defaults(pct_span_tbl, 500.0);
        assert_eq!(pct_span_block.col_widths.len(), 3);
        assert!(
            (pct_span_block.col_widths[0] - 100.0).abs() < 0.05
                && (pct_span_block.col_widths[1] - 100.0).abs() < 0.05
                && (pct_span_block.col_widths[2] - 300.0).abs() < 0.05,
            "empty tblGrid with pct tcW and gridSpan=2 must infer [100, 100, 300], got {:?}",
            pct_span_block.col_widths
        );

        let rdocx_oxml::document::BodyContent::Table(no_grid_dxa_over_tbl) =
            doc.body.content[5].as_ref()
        else {
            panic!("expected no-grid overflowing dxa table");
        };
        let no_grid_dxa_over_block = layout_with_defaults(no_grid_dxa_over_tbl, 468.0);
        assert!(
            (no_grid_dxa_over_block.table_width - 600.0).abs() < 0.05,
            "no-grid tblW=auto table with explicit dxa tcW must preserve 600pt widths, got {}",
            no_grid_dxa_over_block.table_width
        );

        let rdocx_oxml::document::BodyContent::Table(no_grid_pct_over_tbl) =
            doc.body.content[6].as_ref()
        else {
            panic!("expected no-grid overflowing pct table");
        };
        let no_grid_pct_over_block = layout_with_defaults(no_grid_pct_over_tbl, 468.0);
        assert!(
            (no_grid_pct_over_block.table_width - 468.0).abs() < 0.05,
            "no-grid tblW=auto table with overflowing pct tcW must clamp to 468pt, got {}",
            no_grid_pct_over_block.table_width
        );
    }

    #[test]
    fn fx530_autofit_preserves_unbreakable_word_minimum_and_cell_spacing() {
        let xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
            <w:tbl>
                <w:tblPr>
                    <w:tblW w:w="0" w:type="auto"/>
                    <w:tblCellSpacing w:w="50" w:type="dxa"/>
                    <w:tblLayout w:type="autofit"/>
                    <w:tblCellMar><w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar>
                </w:tblPr>
                <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="6000"/></w:tblGrid>
                <w:tr>
                    <w:tc><w:p><w:r><w:t>SpecializaceLabel:</w:t></w:r></w:p></w:tc>
                    <w:tc><w:p><w:r><w:t>This second column contains a very long multi sentence paragraph whose unwrapped natural width is well over one thousand points so autofit must allocate slack without crushing the first column below its longest word width and padding.</w:t></w:r></w:p></w:tc>
                </w:tr>
            </w:tbl>
        </w:body></w:document>"#;
        let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl) = doc.body.content[0].as_ref() else {
            panic!("expected autofit table");
        };
        let block = layout_with_defaults(tbl, 450.0);
        assert_eq!(block.col_widths.len(), 2);
        // The first cell has a single unbreakable word; it must stay on one line
        // instead of wrapping mid-word because of a 1pt character-split trial.
        let CellBlock::Paragraph(first_para) = &block.rows[0].cells[0].blocks[0] else {
            panic!("expected paragraph");
        };
        assert_eq!(
            first_para.lines.len(),
            1,
            "autofit column 0 must keep 'SpecializaceLabel:' on one line, got {} lines at col width {:.2}pt",
            first_para.lines.len(),
            block.col_widths[0]
        );

        // Discriminating intrinsic padding proof: compare an autofit table with
        // zero margins/spacing against one with w:tblCellSpacing (100 twips = 5pt)
        // and w:tblPrEx w:tblCellMar (left=200 twips = 10pt, right=100 twips = 5pt).
        let base_xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
            <w:tbl>
                <w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/></w:tblPr>
                <w:tr><w:tc><w:p><w:r><w:t>ExactWord</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
        </w:body></w:document>"#;
        let padded_xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
            <w:tbl>
                <w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/></w:tblPr>
                <w:tr>
                    <w:tblPrEx>
                        <w:tblCellSpacing w:w="100" w:type="dxa"/>
                        <w:tblCellMar><w:left w:w="200" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar>
                    </w:tblPrEx>
                    <w:tc><w:p><w:r><w:t>ExactWord</w:t></w:r></w:p></w:tc>
                </w:tr>
            </w:tbl>
        </w:body></w:document>"#;
        let base_doc = rdocx_oxml::document::CT_Document::from_xml(base_xml.as_bytes()).unwrap();
        let padded_doc =
            rdocx_oxml::document::CT_Document::from_xml(padded_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(base_tbl) = base_doc.body.content[0].as_ref()
        else {
            panic!("expected base table");
        };
        let rdocx_oxml::document::BodyContent::Table(padded_tbl) =
            padded_doc.body.content[0].as_ref()
        else {
            panic!("expected padded table");
        };
        let base_block = layout_with_defaults(base_tbl, 450.0);
        let padded_block = layout_with_defaults(padded_tbl, 450.0);
        // 10pt left + 5pt right + 20pt perimeter cell spacing (2*5pt left + 2*5pt right
        // on a 1-column table per ECMA-376 section 17.4.45) = +35pt intrinsic width.
        assert!(
            ((padded_block.table_width - base_block.table_width) - 35.0).abs() < 1e-6,
            "tblPrEx margins (15pt) + perimeter tblCellSpacing (20pt) must add exactly 35pt, got {:.4}",
            padded_block.table_width - base_block.table_width
        );
        // Production cell margins match: left = 10 + 10 = 20pt, right = 5 + 10 = 15pt.
        assert!((padded_block.rows[0].cells[0].margin_left - 20.0).abs() < 1e-6);
        assert!((padded_block.rows[0].cells[0].margin_right - 15.0).abs() < 1e-6);
    }

    #[test]
    fn fx530_tbl_pr_ex_applies_borders_bands_shading_margins_and_alignment() {
        let styles_xml = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="table" w:styleId="GridStyled">
                <w:tblPr>
                    <w:shd w:val="clear" w:color="auto" w:fill="EEEEEE"/>
                </w:tblPr>
                <w:tblStylePr w:type="firstRow">
                    <w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="112233"/></w:tcPr>
                </w:tblStylePr>
                <w:tblStylePr w:type="firstCol">
                    <w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="445566"/></w:tcPr>
                </w:tblStylePr>
            </w:style>
        </w:styles>"#;
        let styles = CT_Styles::from_xml(styles_xml.as_bytes()).unwrap();
        let xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
            <w:tbl>
                <w:tblPr>
                    <w:tblStyle w:val="GridStyled"/>
                    <w:tblW w:w="4000" w:type="dxa"/>
                    <w:tblBorders>
                        <w:top w:val="single" w:sz="16" w:space="0" w:color="000000"/>
                        <w:left w:val="single" w:sz="16" w:space="0" w:color="000000"/>
                        <w:bottom w:val="single" w:sz="16" w:space="0" w:color="000000"/>
                        <w:right w:val="single" w:sz="16" w:space="0" w:color="000000"/>
                        <w:insideH w:val="single" w:sz="16" w:space="0" w:color="000000"/>
                        <w:insideV w:val="single" w:sz="16" w:space="0" w:color="000000"/>
                    </w:tblBorders>
                    <w:tblCellSpacing w:w="40" w:type="dxa"/>
                    <w:tblCellMar><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar>
                    <w:tblLook w:firstRow="1" w:firstColumn="1" w:noHBand="1" w:noVBand="1"/>
                </w:tblPr>
                <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
                <w:tr>
                    <w:tblPrEx>
                        <w:jc w:val="center"/>
                        <w:tblCellSpacing w:w="120" w:type="dxa"/>
                        <w:tblBorders>
                            <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
                            <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
                            <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
                            <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
                            <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
                            <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
                        </w:tblBorders>
                        <w:shd w:val="clear" w:color="auto" w:fill="FFCC00"/>
                        <w:tblCellMar><w:left w:w="240" w:type="dxa"/></w:tblCellMar>
                    </w:tblPrEx>
                    <w:tc><w:p><w:r><w:t>Row0A</w:t></w:r></w:p></w:tc>
                    <w:tc>
                        <w:tcPr>
                            <w:tcBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/></w:tcBorders>
                            <w:shd w:val="clear" w:color="auto" w:fill="00AAFF"/>
                        </w:tcPr>
                        <w:p><w:r><w:t>Row0B</w:t></w:r></w:p>
                    </w:tc>
                </w:tr>
                <w:tr>
                    <w:tblPrEx>
                        <w:tblInd w:w="400" w:type="dxa"/>
                        <w:shd w:val="clear" w:color="auto" w:fill="auto"/>
                    </w:tblPrEx>
                    <w:tc><w:p><w:r><w:t>Row1A</w:t></w:r></w:p></w:tc>
                    <w:tc><w:p><w:r><w:t>Row1B</w:t></w:r></w:p></w:tc>
                </w:tr>
            </w:tbl>
            <w:tbl>
                <w:tblPr>
                    <w:tblStyle w:val="GridStyled"/>
                    <w:tblW w:w="4000" w:type="dxa"/>
                    <w:tblLook w:firstRow="1" w:firstColumn="1" w:noHBand="1" w:noVBand="1"/>
                </w:tblPr>
                <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
                <w:tr>
                    <w:tblPrEx><w:tblLook w:firstRow="0"/></w:tblPrEx>
                    <w:tc><w:p><w:r><w:t>PartialLookCol0</w:t></w:r></w:p></w:tc>
                    <w:tc><w:p><w:r><w:t>PartialLookCol1</w:t></w:r></w:p></w:tc>
                </w:tr>
            </w:tbl>
        </w:body></w:document>"#;
        let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl) = doc.body.content[0].as_ref() else {
            panic!("expected table 0");
        };
        let block = layout_with_styles(tbl, 400.0, &styles);
        // Row 0 has tblPrEx all-none borders EXCEPT cell 1's direct top border (sz=8 = 1pt),
        // proving direct tcBorders survives tblPrEx all-none in band calculation,
        // while row 1 inherits the 2pt (sz=16) table bottom border band.
        assert!((block.rows[0].cells[0].border_band_top - 1.0).abs() < 1e-6);
        assert!((block.rows[1].cells[0].border_band_bottom - 2.0).abs() < 1e-6);
        assert!(block.rows[0].table_borders.is_some());
        assert!(block.rows[1].table_borders.is_none());
        // Row 0 cell 0 gets tblPrEx shading (#FFCC00), cell 1 direct tcPr/shd wins (#00AAFF).
        assert_eq!(
            block.rows[0].cells[0].shading,
            Some(Color::from_hex("FFCC00"))
        );
        assert_eq!(
            block.rows[0].cells[1].shading,
            Some(Color::from_hex("00AAFF"))
        );
        // Row 1 has tblPrEx fill="auto", which suppresses inherited GridStyled shading (#EEEEEE / #445566).
        assert_eq!(block.rows[1].cells[0].shading, None);
        assert_eq!(block.rows[1].cells[1].shading, None);
        // Per ECMA-376 section 17.4.45:
        // Row 0 left cell margin (outer edge) = 240 twips (12pt) + 2 * tblPrEx spacing (120 twips = 6pt) = 24pt.
        // Row 0 right cell margin (interior edge) = table 100 twips (5pt) + 1 * 6pt = 11pt.
        // Row 1 inherits table cell spacing (40 twips = 2pt): outer left = 5 + 2 * 2 = 9pt.
        assert!((block.rows[0].cells[0].margin_left - 24.0).abs() < 1e-6);
        assert!((block.rows[0].cells[0].margin_right - 11.0).abs() < 1e-6);
        assert!((block.rows[1].cells[0].margin_left - 9.0).abs() < 1e-6);
        // Row 0 jc=center centers 200pt table in 400pt available width -> offset_left=100pt.
        assert!((block.rows[0].offset_left - 100.0).abs() < 1e-6);
        // Row 1 tblInd=400 twips (20pt) shifts start-aligned row right by 20pt.
        assert!((block.rows[1].offset_left - 20.0).abs() < 1e-6);

        // Table 1: partial <w:tblPrEx><w:tblLook w:firstRow="0"/></w:tblPrEx> disables firstRow
        // (#112233) while preserving table-level firstColumn="1" (#445566 on col 0, #EEEEEE on col 1).
        let rdocx_oxml::document::BodyContent::Table(tbl_look) = doc.body.content[1].as_ref()
        else {
            panic!("expected table 1");
        };
        let look_block = layout_with_styles(tbl_look, 400.0, &styles);
        assert_eq!(
            look_block.rows[0].cells[0].shading,
            Some(Color::from_hex("445566")),
            "partial tblPrEx tblLook must disable firstRow while keeping table firstColumn"
        );
        assert_eq!(
            look_block.rows[0].cells[1].shading,
            Some(Color::from_hex("EEEEEE")),
            "partial tblPrEx tblLook must disable firstRow on col 1 and fall back to base style shading"
        );
    }

    #[test]
    fn fx532_narrow_margin_squeezed_cell_wraps_overlong_words() {
        let word = rdocx_oxml::namespace::W_NS;
        // Column width is 26 twips (1.3 pt) while tblPrEx sets 108 twips (5.4 pt)
        // left and right margins, making cell_width - margins < 0.
        let xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>
                    <w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="26"/></w:tblGrid>
                    <w:tr>
                        <w:tblPrEx><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPrEx>
                        <w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Main</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="26" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>SpreadsheetRegister</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(table) = doc.body.content[0].as_ref() else {
            panic!("expected table");
        };
        let block = layout_with_styles(table, 468.0, &CT_Styles::new());
        let CellBlock::Paragraph(narrow_para) = &block.rows[0].cells[1].blocks[0] else {
            panic!("expected paragraph in narrow cell");
        };
        assert!(
            narrow_para.lines.len() >= 10,
            "margin-squeezed positive-width cell must wrap character-by-character, got {} lines",
            narrow_para.lines.len()
        );
        assert!(
            block.rows[0].height > 100.0,
            "row height must reflect wrapped narrow cell, got {:.2}",
            block.rows[0].height
        );
    }

    #[test]
    fn fx533_nested_table_trailing_empty_paragraph_with_mark_revision_suppresses_height_and_change_bar()
     {
        let word = rdocx_oxml::namespace::W_NS;
        let xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>
                    <w:tr>
                        <w:tc>
                            <w:tbl>
                                <w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>
                                <w:tr><w:tc><w:p><w:r><w:t>Inner</w:t></w:r></w:p></w:tc></w:tr>
                            </w:tbl>
                            <w:p><w:pPr><w:rPr><w:ins w:id="1" w:author="Reviewer"/></w:rPr></w:pPr></w:p>
                        </w:tc>
                        <w:tc>
                            <w:tbl>
                                <w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>
                                <w:tr><w:tc><w:p><w:r><w:t>Inner</w:t></w:r></w:p></w:tc></w:tr>
                            </w:tbl>
                            <w:p><w:ins w:id="2" w:author="Reviewer"><w:r><w:t>Trailing note</w:t></w:r></w:ins></w:p>
                        </w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(table) = doc.body.content[0].as_ref() else {
            panic!("expected table");
        };
        for style in [
            crate::input::RevisionStyle::Plain,
            crate::input::RevisionStyle::WordAuthors,
        ] {
            let input = LayoutInput {
                sequence_snapshot: None,
                revision_view: crate::input::RevisionView::Tracked,
                revision_style: style,
                automatic_hyphenation: false,
                mirror_margins: false,
                gutter_at_top: false,
                do_not_use_html_paragraph_auto_spacing: false,
                do_not_expand_shift_return: false,
                display_background_shape: false,
                do_not_use_indent_as_numbering_tab_stop: false,
                allow_space_of_same_style_in_table: false,
                split_pg_break_and_para_mark: false,
                diagram_drawings: std::collections::HashMap::new(),
                basic_block_diagram_layouts: Default::default(),
                default_tab_stop: None,
                clamp_tabs_past_margin: false,
                wp_justification: false,
                legacy_table_positioning: false,
                modern_footnote_layout: false,
                footnote_layout_like_word8: false,
                math_properties: None,
                note_defaults: [None, None],
                document: doc.clone(),
                styles: CT_Styles::new(),
                numbering: None,
                story_part_names: Default::default(),
                story_bodies: Default::default(),
                headers: std::collections::HashMap::new(),
                footers: std::collections::HashMap::new(),
                images: std::collections::HashMap::new(),
                charts: std::collections::HashMap::new(),
                chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
                chart_color_map: oxml_drawing::color::ColorMap::default(),
                hyperlink_urls: std::collections::HashMap::new(),
                footnotes: None,
                endnotes: None,
                core_properties: None,
                theme: None,
                fonts: Vec::new(),
                embedded_fonts: Vec::new(),
            };
            let media = MediaRegistry::new(&input.images);
            let mut fm = FontManager::new_deterministic().unwrap();
            let mut num_state = NumberingState::new();
            let mut diagnostics = Vec::new();
            let (block, semantics) = layout_table_with_provenance(
                table,
                468.0,
                None,
                &input.styles,
                &input,
                &media,
                &mut fm,
                &mut num_state,
                &mut diagnostics,
                None,
                &WordStory::Document,
                &[0],
                None,
            )
            .unwrap();

            let CellBlock::Paragraph(empty_trailing) = &block.rows[0].cells[0].blocks[1] else {
                panic!("expected trailing paragraph in col 0");
            };
            assert_eq!(
                empty_trailing.total_height(),
                0.0,
                "structurally empty trailing paragraph after nested table must suppress height even with mark revision ({style:?})"
            );
            assert_eq!(
                empty_trailing.change_bar, None,
                "suppressed structurally empty trailing paragraph must omit synthetic change bar ({style:?})"
            );
            let CellBlockSemantics::Paragraph(empty_sem) = &semantics.rows[0].cells[0].blocks[1]
            else {
                panic!("expected trailing paragraph semantics in col 0");
            };
            assert!(
                empty_sem.paint.word_change_lines.iter().all(|&b| !b),
                "suppressed structurally empty trailing paragraph must clear word_change_lines ({style:?})"
            );

            // Negative control: trailing paragraph with real inserted text keeps height and change bar.
            let CellBlock::Paragraph(non_empty_trailing) = &block.rows[0].cells[1].blocks[1] else {
                panic!("expected trailing paragraph in col 1");
            };
            assert!(
                non_empty_trailing.total_height() > 8.0,
                "non-empty trailing paragraph after nested table must retain full height ({style:?})"
            );
            assert!(
                non_empty_trailing.change_bar.is_some(),
                "non-empty trailing paragraph with tracked insertion must keep its change bar ({style:?})"
            );
            if style == crate::input::RevisionStyle::WordAuthors {
                let CellBlockSemantics::Paragraph(non_empty_sem) =
                    &semantics.rows[0].cells[1].blocks[1]
                else {
                    panic!("expected trailing paragraph semantics in col 1");
                };
                assert!(
                    non_empty_sem.paint.word_change_lines.iter().any(|&b| b),
                    "non-empty trailing paragraph with tracked insertion must retain word_change_lines in Word style"
                );
            }
        }
    }

    #[test]
    fn fx534_nested_table_trailing_empty_paragraph_with_all_nil_borders_suppresses_height() {
        let word = rdocx_oxml::namespace::W_NS;
        let styles_xml = format!(
            r#"<w:styles xmlns:w="{word}">
                <w:style w:type="paragraph" w:styleId="NilBorderPara">
                    <w:name w:val="NilBorderPara"/>
                    <w:pPr><w:pBdr><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/></w:pBdr></w:pPr>
                </w:style>
                <w:style w:type="paragraph" w:styleId="VisibleBorderPara">
                    <w:name w:val="VisibleBorderPara"/>
                    <w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:color="000000"/></w:pBdr></w:pPr>
                </w:style>
            </w:styles>"#
        );
        let styles = CT_Styles::from_xml(styles_xml.as_bytes()).unwrap();
        let doc_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>
                    <w:tr>
                        <w:tc>
                            <w:tbl>
                                <w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>
                                <w:tr><w:tc><w:p><w:r><w:t>Inner</w:t></w:r></w:p></w:tc></w:tr>
                            </w:tbl>
                            <w:p><w:pPr><w:pStyle w:val="NilBorderPara"/></w:pPr></w:p>
                        </w:tc>
                        <w:tc>
                            <w:tbl>
                                <w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>
                                <w:tr><w:tc><w:p><w:r><w:t>Inner</w:t></w:r></w:p></w:tc></w:tr>
                            </w:tbl>
                            <w:p><w:pPr><w:pStyle w:val="VisibleBorderPara"/></w:pPr></w:p>
                        </w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc = rdocx_oxml::document::CT_Document::from_xml(doc_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(table) = doc.body.content[0].as_ref() else {
            panic!("expected table");
        };
        let block = layout_with_styles(table, 468.0, &styles);

        let CellBlock::Paragraph(nil_trailing) = &block.rows[0].cells[0].blocks[1] else {
            panic!("expected trailing paragraph in col 0");
        };
        assert_eq!(
            nil_trailing.total_height(),
            0.0,
            "all-nil paragraph borders must not block height suppression after nested table"
        );

        let CellBlock::Paragraph(visible_trailing) = &block.rows[0].cells[1].blocks[1] else {
            panic!("expected trailing paragraph in col 1");
        };
        assert!(
            visible_trailing.total_height() > 8.0,
            "visible paragraph border on trailing paragraph must retain height"
        );
    }

    #[test]
    fn fx537_tbl_cell_spacing_half_distance_and_autofit_tcw_preferred_width() {
        let word = rdocx_oxml::namespace::W_NS;
        // 2x3 table with w:tblCellSpacing=50 dxa (2.5pt) and w:tblCellMar=80 dxa (4.0pt).
        // Per ECMA-376 section 17.4.45:
        // - outer edges get 2 * 2.5pt = 5.0pt (+ 4.0pt cellMar = 9.0pt)
        // - interior cell edges get 1 * 2.5pt = 2.5pt (+ 4.0pt cellMar = 6.5pt),
        //   producing 5.0pt gap between adjacent cells.
        let spacing_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr>
                        <w:tblW w:w="0" w:type="auto"/>
                        <w:tblCellSpacing w:w="50" w:type="dxa"/>
                        <w:tblLayout w:type="autofit"/>
                        <w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/></w:tblCellMar>
                    </w:tblPr>
                    <w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="1100"/><w:gridCol w:w="1100"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Kraj</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="1100" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Od</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="1100" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Do</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Row2</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="1100" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="1100" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>2</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc = rdocx_oxml::document::CT_Document::from_xml(spacing_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(table) = doc.body.content[0].as_ref() else {
            panic!("expected table");
        };
        let block = layout_with_defaults(table, 451.2);

        // Explicit tcW preferred widths (120pt, 55pt, 55pt) must be honored even
        // though the cell text ("Kraj", "Od", "Do") is much narrower than tcW.
        assert!(
            (block.col_widths[0] - 120.0).abs() < 0.1,
            "got {:?}",
            block.col_widths
        );
        assert!(
            (block.col_widths[1] - 55.0).abs() < 0.1,
            "got {:?}",
            block.col_widths
        );
        assert!(
            (block.col_widths[2] - 55.0).abs() < 0.1,
            "got {:?}",
            block.col_widths
        );

        // Outer vs interior margins match ECMA-376 section 17.4.45.
        let r0c0 = &block.rows[0].cells[0];
        let r0c1 = &block.rows[0].cells[1];
        let r0c2 = &block.rows[0].cells[2];
        let r1c0 = &block.rows[1].cells[0];
        assert!((r0c0.margin_left - 9.0).abs() < 1e-6);
        assert!((r0c0.margin_right - 6.5).abs() < 1e-6);
        assert!((r0c1.margin_left - 6.5).abs() < 1e-6);
        assert!((r0c1.margin_right - 6.5).abs() < 1e-6);
        assert!((r0c2.margin_left - 6.5).abs() < 1e-6);
        assert!((r0c2.margin_right - 9.0).abs() < 1e-6);
        assert!((r0c0.margin_top - 9.0).abs() < 1e-6);
        assert!((r0c0.margin_bottom - 6.5).abs() < 1e-6);
        assert!((r1c0.margin_top - 6.5).abs() < 1e-6);
        assert!((r1c0.margin_bottom - 9.0).abs() < 1e-6);

        // bidiVisual swaps physical outer edges: logical col 0 sits on physical right
        // (outer right = 9.0pt, interior left = 6.5pt), logical col 1 sits on physical
        // left (outer left = 9.0pt, interior right = 6.5pt).
        let bidi_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr>
                        <w:tblW w:w="0" w:type="auto"/>
                        <w:tblCellSpacing w:w="50" w:type="dxa"/>
                        <w:tblLayout w:type="autofit"/>
                        <w:bidiVisual/>
                        <w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/></w:tblCellMar>
                    </w:tblPr>
                    <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>First</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Last</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let bidi_doc = rdocx_oxml::document::CT_Document::from_xml(bidi_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(bidi_tbl) = bidi_doc.body.content[0].as_ref()
        else {
            panic!("expected bidi table");
        };
        let bidi_block = layout_with_defaults(bidi_tbl, 451.2);
        assert!((bidi_block.rows[0].cells[0].margin_left - 6.5).abs() < 1e-6);
        assert!((bidi_block.rows[0].cells[0].margin_right - 9.0).abs() < 1e-6);
        assert!((bidi_block.rows[0].cells[1].margin_left - 9.0).abs() < 1e-6);
        assert!((bidi_block.rows[0].cells[1].margin_right - 6.5).abs() < 1e-6);

        // gridBefore / gridAfter / gridSpan and tcW edge cases (pct, 0 dxa, auto, overflowing).
        let span_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr>
                        <w:tblW w:w="0" w:type="auto"/>
                        <w:tblCellSpacing w:w="40" w:type="dxa"/>
                        <w:tblLayout w:type="autofit"/>
                        <w:tblCellMar><w:left w:w="60" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar>
                    </w:tblPr>
                    <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>
                    <w:tr>
                        <w:trPr><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/></w:trPr>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>SpanMiddle</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/></w:tblPr>
                    <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="1000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>P</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="0" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>ZeroDxa</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>AutoText</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="20000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Wide</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let span_doc = rdocx_oxml::document::CT_Document::from_xml(span_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(span_tbl) = span_doc.body.content[0].as_ref()
        else {
            panic!("expected span table");
        };
        let span_block = layout_with_defaults(span_tbl, 400.0);
        // gridBefore=1, gridAfter=1, gridSpan=2 covers both first and last rendered cols:
        // left=3+4=7pt, right=3+4=7pt.
        assert!((span_block.rows[0].cells[0].margin_left - 7.0).abs() < 1e-6);
        assert!((span_block.rows[0].cells[0].margin_right - 7.0).abs() < 1e-6);

        let rdocx_oxml::document::BodyContent::Table(edge_tbl) = span_doc.body.content[1].as_ref()
        else {
            panic!("expected edge tcW table");
        };
        let edge_block = layout_with_defaults(edge_tbl, 400.0);
        assert!(
            (edge_block.table_width - 400.0).abs() < 0.1,
            "overflowing tcW must distribute within available_width, got {}",
            edge_block.table_width
        );
        assert!(edge_block.col_widths[0] > 20.0 && edge_block.col_widths[1] > 10.0);
        assert!(
            edge_block.col_widths[2] > 10.0 && edge_block.col_widths[3] > edge_block.col_widths[0]
        );
    }

    #[test]
    fn fx538_zero_width_grid_infers_multi_row_and_partial_pct_tcw() {
        let word = rdocx_oxml::namespace::W_NS;
        // Table 0: zero-width 2-col tblGrid, full-span banner row[0], body row with
        // partial pct tcW (col 0 = 25% = 1250 pct, col 1 omitted -> gets remaining 75%).
        // Table 1: zero-width 3-col tblGrid, full-span banner row[0], body row with
        // col 0 = 25% (1250 pct) and col 1..2 spanning 75% (3750 pct).
        let xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/></w:tblPr>
                    <w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>
                    <w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Banner</w:t></w:r></w:p></w:tc></w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="1250" w:type="pct"/></w:tcPr><w:p><w:r><w:t>Label</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Value</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/></w:tblPr>
                    <w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>
                    <w:tr><w:tc><w:tcPr><w:gridSpan w:val="3"/></w:tcPr><w:p><w:r><w:t>Banner3</w:t></w:r></w:p></w:tc></w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="1250" w:type="pct"/></w:tcPr><w:p><w:r><w:t>L</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:tcW w:w="3750" w:type="pct"/></w:tcPr><w:p><w:r><w:t>V</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(t0) = doc.body.content[0].as_ref() else {
            panic!("expected table 0");
        };
        let b0 = layout_with_defaults(t0, 512.0);
        assert!(
            (b0.col_widths[0] - 128.0).abs() < 0.1 && (b0.col_widths[1] - 384.0).abs() < 0.1,
            "zero-width grid with partial 25% pct tcW must infer 128/384pt, got {:?}",
            b0.col_widths
        );

        let rdocx_oxml::document::BodyContent::Table(t1) = doc.body.content[1].as_ref() else {
            panic!("expected table 1");
        };
        let b1 = layout_with_defaults(t1, 512.0);
        assert!(
            (b1.col_widths[0] - 128.0).abs() < 0.1
                && ((b1.col_widths[1] + b1.col_widths[2]) - 384.0).abs() < 0.1,
            "zero-width 3-col grid must infer 128pt + 384pt span, got {:?}",
            b1.col_widths
        );

        // Table 2: full-width banner row[0] carrying explicit tcW=5000 pct must NOT
        // mask a narrower body-row 2-col span (col 0..1 = 4000 pct, col 2 = 1000 pct
        // with no single-col cells anywhere).
        let xml2 = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/></w:tblPr>
                    <w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>
                    <w:tr><w:tc><w:tcPr><w:gridSpan w:val="3"/><w:tcW w:w="5000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>FullBanner</w:t></w:r></w:p></w:tc></w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:tcW w:w="4000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>Wide2</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Narrow</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
                <w:tbl>
                    <w:tblPr>
                        <w:tblW w:w="5000" w:type="pct"/>
                        <w:tblLayout w:type="fixed"/>
                        <w:tblLook w:val="05E0" w:firstRow="1" w:lastRow="1" w:firstColumn="1" w:lastColumn="1"/>
                    </w:tblPr>
                    <w:tr>
                        <w:tc><w:tcPr><w:gridSpan w:val="4294967295"/><w:tcW w:w="5000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>HugeSpan</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>AfterSaturation</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc2 = rdocx_oxml::document::CT_Document::from_xml(xml2.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(t2) = doc2.body.content[0].as_ref() else {
            panic!("expected table 2");
        };
        let b2 = layout_with_defaults(t2, 500.0);
        assert!(
            (b2.col_widths[0] - 200.0).abs() < 0.1
                && (b2.col_widths[1] - 200.0).abs() < 0.1
                && (b2.col_widths[2] - 100.0).abs() < 0.1,
            "narrower body span must resolve before full-width banner tcW, got {:?}",
            b2.col_widths
        );

        // Table 3: crafted huge gridSpan with absent tblGrid and a following cell
        // must not overflow or OOM, and `applicable_table_regions` must not overflow
        // at `column == usize::MAX` on 32-bit targets.
        let rdocx_oxml::document::BodyContent::Table(t3) = doc2.body.content[1].as_ref() else {
            panic!("expected table 3");
        };
        let b3 = layout_with_defaults(t3, 500.0);
        assert!(
            b3.col_widths.len() <= MAX_INFERRED_TABLE_COLS && !b3.col_widths.is_empty(),
            "crafted huge gridSpan must remain bounded, got {} cols",
            b3.col_widths.len()
        );
        let look = rdocx_oxml::table::CT_TblLook {
            val: Some("05E0".into()),
            first_row: Some(true),
            last_row: Some(true),
            first_column: Some(true),
            last_column: Some(true),
            no_h_band: Some(false),
            no_v_band: Some(false),
        };
        let regions = applicable_table_regions(
            t3,
            usize::MAX,
            usize::MAX,
            1,
            b3.col_widths.len(),
            1,
            1,
            &[],
            Some(&look),
        );
        assert!(
            !regions.contains(&TableStyleRegion::LastCol)
                && !regions.contains(&TableStyleRegion::LastRow),
            "saturated row/column indices must not wrap into LastCol/LastRow"
        );
    }

    #[test]
    fn fx539_row_level_max_tcmar_and_floating_margin_overhang() {
        let word = rdocx_oxml::namespace::W_NS;
        // Table 0: asymmetric tcMar on row 0 (col 0 has top=100=5pt, bottom=120=6pt,
        // col 1 omits tcMar), plus a vertical merge starting in row 1 col 0 whose
        // bottom margin must not inflate row 1's bottom margin, and a rotated cell
        // in row 3 whose large top/bottom tcMar must not alter upright cells or itself.
        // Table 1: margin-anchored floating table with omitted tblpX (overhangs
        // by -first.margin_left) vs Table 2 with explicit tblpX="0" (no overhang).
        let xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr>
                        <w:tblW w:w="6000" w:type="dxa"/>
                        <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>
                    </w:tblPr>
                    <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcMar><w:top w:w="100" w:type="dxa"/><w:bottom w:w="120" w:type="dxa"/></w:tcMar></w:tcPr><w:p><w:r><w:t>Left</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Right</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:vMerge w:val="restart"/><w:tcMar><w:top w:w="80" w:type="dxa"/><w:bottom w:w="200" w:type="dxa"/></w:tcMar></w:tcPr><w:p><w:r><w:t>Span</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Row1Right</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:p><w:r><w:t>Row2Right</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:textDirection w:val="btLr"/><w:tcMar><w:top w:w="300" w:type="dxa"/><w:bottom w:w="300" w:type="dxa"/></w:tcMar></w:tcPr><w:p><w:r><w:t>Rotated</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Upright</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
                <w:tbl>
                    <w:tblPr>
                        <w:tblpPr w:horzAnchor="margin" w:vertAnchor="page" w:tblpY="1440"/>
                        <w:tblW w:w="6000" w:type="dxa"/>
                        <w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>
                    </w:tblPr>
                    <w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>
                    <w:tr><w:tc><w:p><w:r><w:t>OmittedX</w:t></w:r></w:p></w:tc></w:tr>
                </w:tbl>
                <w:tbl>
                    <w:tblPr>
                        <w:tblpPr w:horzAnchor="margin" w:vertAnchor="page" w:tblpX="0" w:tblpY="1440"/>
                        <w:tblW w:w="6000" w:type="dxa"/>
                        <w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>
                    </w:tblPr>
                    <w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>
                    <w:tr><w:tc><w:p><w:r><w:t>ExplicitZeroX</w:t></w:r></w:p></w:tc></w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(t0) = doc.body.content[0].as_ref() else {
            panic!("expected table 0");
        };
        let b0 = layout_with_defaults(t0, 468.0);
        // Row 0: col 1 inherits col 0's 5pt top and 6pt bottom margins.
        assert!((b0.rows[0].cells[1].margin_top - 5.0).abs() < 0.01);
        assert!((b0.rows[0].cells[1].margin_bottom - 6.0).abs() < 0.01);
        // Row 1: col 1 gets row 1's max top margin (4pt from starts_vmerge col 0),
        // but does NOT inherit starts_vmerge col 0's 10pt bottom margin.
        assert!((b0.rows[1].cells[1].margin_top - 4.0).abs() < 0.01);
        assert!(b0.rows[1].cells[1].margin_bottom.abs() < 0.01);
        // Row 3: rotated cell's 15pt top/bottom tcMar must not propagate to upright col 1.
        assert!((b0.rows[3].cells[0].margin_top - 15.0).abs() < 0.01);
        assert!(b0.rows[3].cells[1].margin_top.abs() < 0.01);
        assert!(b0.rows[3].cells[1].margin_bottom.abs() < 0.01);

        // Table 1 vs Table 2: modern Word (`legacy_table_positioning = false`) aligns
        // omitted `tblpX` flush at 0.0pt, while legacy (`legacy_table_positioning = true`)
        // overhangs by -5.4pt; explicit `tblpX="0"` stays 0.0pt in both modes.
        let rdocx_oxml::document::BodyContent::Table(t1) = doc.body.content[1].as_ref() else {
            panic!("expected table 1");
        };
        let b1_modern = layout_with_defaults(t1, 468.0);
        assert!(
            b1_modern.floating.as_ref().unwrap().off_h.abs() < 0.01,
            "modern margin-anchored floating table with omitted tblpX must stay at 0.0pt, got {:?}",
            b1_modern.floating.as_ref().unwrap().off_h
        );
        let mut legacy_input = LayoutInput {
            sequence_snapshot: None,
            revision_view: crate::input::RevisionView::Accepted,
            revision_style: crate::input::RevisionStyle::Plain,
            automatic_hyphenation: false,
            mirror_margins: false,
            gutter_at_top: false,
            do_not_use_html_paragraph_auto_spacing: false,
            do_not_expand_shift_return: false,
            display_background_shape: false,
            do_not_use_indent_as_numbering_tab_stop: false,
            allow_space_of_same_style_in_table: false,
            split_pg_break_and_para_mark: false,
            diagram_drawings: std::collections::HashMap::new(),
            basic_block_diagram_layouts: Default::default(),
            default_tab_stop: None,
            clamp_tabs_past_margin: false,
            wp_justification: false,
            legacy_table_positioning: true,
            modern_footnote_layout: false,
            footnote_layout_like_word8: false,
            math_properties: None,
            note_defaults: [None, None],
            document: rdocx_oxml::document::CT_Document::default(),
            styles: CT_Styles::default(),
            numbering: None,
            story_part_names: std::collections::HashMap::new(),
            story_bodies: std::collections::HashMap::new(),
            headers: std::collections::HashMap::new(),
            footers: std::collections::HashMap::new(),
            images: std::collections::HashMap::new(),
            charts: std::collections::HashMap::new(),
            chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
            chart_color_map: oxml_drawing::color::ColorMap::default(),
            core_properties: None,
            hyperlink_urls: std::collections::HashMap::new(),
            footnotes: None,
            endnotes: None,
            theme: None,
            fonts: Vec::new(),
            embedded_fonts: Vec::new(),
        };
        let media = crate::MediaRegistry::new(&std::collections::HashMap::new());
        let mut fm = oxml_layout::FontManager::new_deterministic().unwrap();
        let mut num_state = NumberingState::new();
        let mut diags = Vec::new();
        let b1_legacy = layout_table(
            t1,
            468.0,
            &CT_Styles::default(),
            &legacy_input,
            &media,
            &mut fm,
            &mut num_state,
            &mut diags,
            None,
        )
        .unwrap();
        assert!(
            (b1_legacy.floating.as_ref().unwrap().off_h + 5.4).abs() < 0.05,
            "legacy margin-anchored floating table with omitted tblpX must overhang by -5.4pt, got {:?}",
            b1_legacy.floating.as_ref().unwrap().off_h
        );
        let rdocx_oxml::document::BodyContent::Table(t2) = doc.body.content[2].as_ref() else {
            panic!("expected table 2");
        };
        let b2 = layout_with_defaults(t2, 468.0);
        assert!(
            b2.floating.as_ref().unwrap().off_h.abs() < 0.01,
            "explicit tblpX=0 must stay at 0.0pt, got {:?}",
            b2.floating.as_ref().unwrap().off_h
        );
        legacy_input.legacy_table_positioning = true;
        let b2_legacy = layout_table(
            t2,
            468.0,
            &CT_Styles::default(),
            &legacy_input,
            &media,
            &mut fm,
            &mut num_state,
            &mut diags,
            None,
        )
        .unwrap();
        assert!(
            b2_legacy.floating.as_ref().unwrap().off_h.abs() < 0.01,
            "legacy explicit tblpX=0 must stay at 0.0pt, got {:?}",
            b2_legacy.floating.as_ref().unwrap().off_h
        );
    }

    #[test]
    fn fx550_logical_grid_span_column_widths() {
        // tblGrid declares 3 columns, while row 0 has two physical cells each
        // with gridSpan=2 (4 logical columns > 3 grid columns, even though 2
        // physical cells <= 3). Logical max_row_cols must resize col_widths to
        // 4 columns so the trailing spanned cell receives positive width.
        let word = rdocx_oxml::namespace::W_NS;
        let xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr>
                    <w:tblGrid>
                        <w:gridCol w:w="2000"/>
                        <w:gridCol w:w="2000"/>
                        <w:gridCol w:w="2000"/>
                    </w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Left</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Right</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl) = doc.body.content[0].as_ref() else {
            panic!("expected table");
        };
        let block = layout_with_defaults(tbl, 468.0);
        assert_eq!(
            block.col_widths.len(),
            4,
            "logical gridSpan sum (2+2=4) must resize 3-column tblGrid to 4 columns, got {:?}",
            block.col_widths
        );
        assert!(
            block.rows[0].cells[1].width > 100.0,
            "trailing gridSpan=2 cell must receive positive width across cols 2..4, got {:.1}",
            block.rows[0].cells[1].width
        );

        // Conversely, when a non-zero tblGrid has no overflow tcW and no cell
        // revisions (e.g. a malformed over-span without tcW), keep the declared
        // tblGrid intact instead of synthesizing phantom columns.
        let no_tcw_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblGrid>
                        <w:gridCol w:w="2340"/>
                        <w:gridCol w:w="2340"/>
                        <w:gridCol w:w="2340"/>
                        <w:gridCol w:w="2340"/>
                    </w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let no_tcw_doc =
            rdocx_oxml::document::CT_Document::from_xml(no_tcw_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(no_tcw_tbl) =
            no_tcw_doc.body.content[0].as_ref()
        else {
            panic!("expected table");
        };
        let no_tcw_block = layout_with_defaults(no_tcw_tbl, 468.0);
        assert_eq!(
            no_tcw_block.col_widths.len(),
            4,
            "non-zero tblGrid without overflow tcW or tracked cell revisions must not synthesize phantom columns, got {:?}",
            no_tcw_block.col_widths
        );

        // Tracked cell-revision overflow (<w:cellDel>) and <w:tblGridChange>
        // selection with logical gridSpan > tblGrid.len():
        let tracked_rev_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblGrid>
                        <w:gridCol w:w="2000"/>
                        <w:gridCol w:w="2000"/>
                        <w:gridCol w:w="2000"/>
                    </w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:cellDel w:id="1" w:author="Ada"/></w:tcPr><w:p><w:r><w:t>DelSpan</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
                <w:tbl>
                    <w:tblGrid>
                        <w:gridCol w:w="2000"/>
                        <w:gridCol w:w="2000"/>
                        <w:gridCol w:w="2000"/>
                        <w:tblGridChange w:id="2" w:author="Ada">
                            <w:tblGrid>
                                <w:gridCol w:w="1500"/>
                                <w:gridCol w:w="1500"/>
                                <w:gridCol w:w="1500"/>
                                <w:gridCol w:w="1500"/>
                            </w:tblGrid>
                        </w:tblGridChange>
                    </w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>L</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>R</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let tracked_doc =
            rdocx_oxml::document::CT_Document::from_xml(tracked_rev_xml.as_bytes()).unwrap();
        let styles = CT_Styles::default();
        let tracked_input = LayoutInput {
            sequence_snapshot: None,
            revision_view: crate::input::RevisionView::Tracked,
            revision_style: crate::input::RevisionStyle::WordAuthors,
            automatic_hyphenation: false,
            mirror_margins: false,
            gutter_at_top: false,
            do_not_use_html_paragraph_auto_spacing: false,
            do_not_expand_shift_return: false,
            display_background_shape: false,
            do_not_use_indent_as_numbering_tab_stop: false,
            allow_space_of_same_style_in_table: false,
            split_pg_break_and_para_mark: false,
            diagram_drawings: std::collections::HashMap::new(),
            basic_block_diagram_layouts: Default::default(),
            default_tab_stop: None,
            clamp_tabs_past_margin: false,
            wp_justification: false,
            legacy_table_positioning: false,
            modern_footnote_layout: false,
            footnote_layout_like_word8: false,
            math_properties: None,
            note_defaults: [None, None],
            document: tracked_doc.clone(),
            styles: styles.clone(),
            numbering: None,
            story_part_names: Default::default(),
            story_bodies: Default::default(),
            headers: std::collections::HashMap::new(),
            footers: std::collections::HashMap::new(),
            images: std::collections::HashMap::new(),
            charts: std::collections::HashMap::new(),
            chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
            chart_color_map: oxml_drawing::color::ColorMap::default(),
            hyperlink_urls: std::collections::HashMap::new(),
            footnotes: None,
            endnotes: None,
            core_properties: None,
            theme: None,
            fonts: Vec::new(),
            embedded_fonts: Vec::new(),
        };
        let media = MediaRegistry::new(&tracked_input.images);
        let mut fm = FontManager::new_deterministic().unwrap();
        let mut numbering = NumberingState::new();
        let rdocx_oxml::document::BodyContent::Table(rev_tbl) =
            tracked_doc.body.content[0].as_ref()
        else {
            panic!("expected rev table");
        };
        let rev_block = layout_table(
            rev_tbl,
            468.0,
            &styles,
            &tracked_input,
            &media,
            &mut fm,
            &mut numbering,
            &mut Vec::new(),
            None,
        )
        .unwrap();
        assert_eq!(
            rev_block.col_widths.len(),
            4,
            "tracked cell revision overflow with logical gridSpan=4 must expand 3-col tblGrid, got {:?}",
            rev_block.col_widths
        );
        let rdocx_oxml::document::BodyContent::Table(gc_tbl) = tracked_doc.body.content[1].as_ref()
        else {
            panic!("expected gridChange table");
        };
        let gc_block = layout_table(
            gc_tbl,
            468.0,
            &styles,
            &tracked_input,
            &media,
            &mut fm,
            &mut numbering,
            &mut Vec::new(),
            None,
        )
        .unwrap();
        assert_eq!(
            gc_block.col_widths.len(),
            4,
            "tblGridChange with 4 historical columns must be selected when logical gridSpan=4 > 3 active cols, got {:?}",
            gc_block.col_widths
        );
        assert!(
            (gc_block.col_widths[3] - 75.0).abs() < 0.1,
            "historical gridCol 1500 dxa = 75.0pt must be used, got {:?}",
            gc_block.col_widths
        );
    }

    #[test]
    fn fx551_table_style_tcpr_and_legacy_hmerge() {
        let word = rdocx_oxml::namespace::W_NS;
        let styles_xml = format!(
            r#"<w:styles xmlns:w="{word}">
                <w:style w:type="table" w:styleId="StyledCells">
                    <w:name w:val="StyledCells"/>
                    <w:tcPr>
                        <w:shd w:val="clear" w:fill="EEEEEE"/>
                        <w:vAlign w:val="center"/>
                        <w:tcMar><w:top w:w="120" w:type="dxa"/><w:left w:w="200" w:type="dxa"/></w:tcMar>
                    </w:tcPr>
                    <w:tblStylePr w:type="firstRow">
                        <w:tcPr>
                            <w:vAlign w:val="bottom"/>
                            <w:tcMar><w:top w:w="240" w:type="dxa"/></w:tcMar>
                        </w:tcPr>
                    </w:tblStylePr>
                </w:style>
            </w:styles>"#
        );
        let doc_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr>
                        <w:tblStyle w:val="StyledCells"/>
                        <w:tblLook w:firstRow="1"/>
                    </w:tblPr>
                    <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:hMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>MergedHeader</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:hMerge/></w:tcPr><w:p/></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>Body0</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Body1</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let styles = CT_Styles::from_xml(styles_xml.as_bytes()).unwrap();
        let doc = rdocx_oxml::document::CT_Document::from_xml(doc_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl) = doc.body.content[0].as_ref() else {
            panic!("expected table");
        };
        let block = layout_with_styles(tbl, 468.0, &styles);
        // Row 0: legacy hMerge collapses 2 cells into 1 cell spanning 2 columns (200pt),
        // and firstRow conditional tcPr overrides vAlign=Bottom and top margin=12pt while
        // keeping base style left margin=10pt and shading=#EEEEEE.
        assert_eq!(block.rows[0].cells.len(), 1);
        assert_eq!(block.rows[0].cells[0].grid_span, 2);
        assert!((block.rows[0].cells[0].width - 200.0).abs() < 0.1);
        assert_eq!(block.rows[0].cells[0].v_align, Some(ST_VerticalJc::Bottom));
        assert!((block.rows[0].cells[0].margin_top - 12.0).abs() < 0.1);
        assert!((block.rows[0].cells[0].margin_left - 10.0).abs() < 0.1);
        assert!(block.rows[0].cells[0].shading.is_some());
        // Row 1: base style tcPr applies vAlign=Center, top=6pt, left=10pt, shading=#EEEEEE.
        assert_eq!(block.rows[1].cells.len(), 2);
        assert_eq!(block.rows[1].cells[0].v_align, Some(ST_VerticalJc::Center));
        assert!((block.rows[1].cells[0].margin_top - 6.0).abs() < 0.1);
        assert!((block.rows[1].cells[0].margin_left - 10.0).abs() < 0.1);
        assert!(block.rows[1].cells[0].shading.is_some());

        // D2 precedence: direct `<w:tblPr><w:tblCellMar>` (left=18pt) beats table-style
        // `<w:tcPr><w:tcMar>` (left=10pt), while direct `<w:tcPr><w:tcMar>` beats both.
        let precedence_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr>
                        <w:tblStyle w:val="StyledCells"/>
                        <w:tblCellMar><w:left w:w="360" w:type="dxa"/></w:tblCellMar>
                    </w:tblPr>
                    <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>DirectTblMarWins</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcMar><w:left w:w="60" w:type="dxa"/></w:tcMar></w:tcPr><w:p><w:r><w:t>DirectCellWins</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let prec_doc =
            rdocx_oxml::document::CT_Document::from_xml(precedence_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(prec_tbl) = prec_doc.body.content[0].as_ref()
        else {
            panic!("expected table");
        };
        let prec_block = layout_with_styles(prec_tbl, 468.0, &styles);
        assert!(
            (prec_block.rows[0].cells[0].margin_left - 18.0).abs() < 0.1,
            "direct tblPr/tblCellMar (18pt) must beat style tcPr/tcMar (10pt), got {:.1}",
            prec_block.rows[0].cells[0].margin_left
        );
        assert!(
            (prec_block.rows[0].cells[0].margin_top - 6.0).abs() < 0.1,
            "unoverridden top edge still inherits style tcPr/tcMar (6pt), got {:.1}",
            prec_block.rows[0].cells[0].margin_top
        );
        assert!(
            (prec_block.rows[0].cells[1].margin_left - 3.0).abs() < 0.1,
            "direct tcPr/tcMar (3pt) must beat direct tblCellMar (18pt), got {:.1}",
            prec_block.rows[0].cells[1].margin_left
        );

        // Autofit measurement with style `tcPr/tcMar`: wide left margin (20pt)
        // in a table style expands autofit column widths relative to an unstyled table.
        let wide_mar_styles_xml = format!(
            r#"<w:styles xmlns:w="{word}">
                <w:style w:type="table" w:styleId="WideMar">
                    <w:name w:val="WideMar"/>
                    <w:tcPr><w:tcMar><w:left w:w="600" w:type="dxa"/><w:right w:w="600" w:type="dxa"/></w:tcMar></w:tcPr>
                </w:style>
            </w:styles>"#
        );
        let wide_styles = CT_Styles::from_xml(wide_mar_styles_xml.as_bytes()).unwrap();
        let autofit_styled_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblStyle w:val="WideMar"/><w:tblLayout w:type="autofit"/></w:tblPr>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>Alpha</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Beta</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let autofit_plain_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblLayout w:type="autofit"/></w:tblPr>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>Alpha</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Beta</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let af_styled_doc =
            rdocx_oxml::document::CT_Document::from_xml(autofit_styled_xml.as_bytes()).unwrap();
        let af_plain_doc =
            rdocx_oxml::document::CT_Document::from_xml(autofit_plain_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(af_styled_tbl) =
            af_styled_doc.body.content[0].as_ref()
        else {
            panic!("expected styled autofit table");
        };
        let rdocx_oxml::document::BodyContent::Table(af_plain_tbl) =
            af_plain_doc.body.content[0].as_ref()
        else {
            panic!("expected plain autofit table");
        };
        let af_styled_block = layout_with_styles(af_styled_tbl, 468.0, &wide_styles);
        let af_plain_block = layout_with_styles(af_plain_tbl, 468.0, &wide_styles);
        assert!(
            af_styled_block.col_widths[0] > af_plain_block.col_widths[0] + 30.0,
            "autofit must account for style tcPr/tcMar (30pt left + 30pt right), got styled={:.1} vs plain={:.1}",
            af_styled_block.col_widths[0],
            af_plain_block.col_widths[0]
        );

        // Gridless legacy `<w:hMerge>` table: `infer_column_widths_from_rows`
        // must infer two columns from row 1's `<w:tcW>` and collapse row 0 to
        // span both columns (`100pt + 150pt = 250pt`).
        let gridless_hmerge_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>
                    <w:tr>
                        <w:tc><w:tcPr><w:hMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>SpanAll</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:hMerge/></w:tcPr><w:p/></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>C0</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>C1</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let gl_doc =
            rdocx_oxml::document::CT_Document::from_xml(gridless_hmerge_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(gl_tbl) = gl_doc.body.content[0].as_ref()
        else {
            panic!("expected gridless hMerge table");
        };
        let gl_block = layout_with_styles(gl_tbl, 468.0, &styles);
        assert_eq!(gl_block.col_widths.len(), 2);
        assert!((gl_block.col_widths[0] - 100.0).abs() < 0.1);
        assert!((gl_block.col_widths[1] - 150.0).abs() < 0.1);
        assert_eq!(gl_block.rows[0].cells.len(), 1);
        assert_eq!(gl_block.rows[0].cells[0].grid_span, 2);
        assert!((gl_block.rows[0].cells[0].width - 250.0).abs() < 0.1);

        // F-X552: table-style `<w:tcPr><w:noWrap/>` inheritance and direct cell
        // `<w:noWrap w:val="0"/>` override in autofit column measurement.
        let nowrap_styles_xml = format!(
            r#"<w:styles xmlns:w="{word}">
                <w:style w:type="table" w:styleId="NoWrapTbl">
                    <w:name w:val="NoWrapTbl"/>
                    <w:tcPr><w:noWrap/></w:tcPr>
                </w:style>
            </w:styles>"#
        );
        let nw_styles = CT_Styles::from_xml(nowrap_styles_xml.as_bytes()).unwrap();
        let nw_inherit_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblStyle w:val="NoWrapTbl"/><w:tblLayout w:type="autofit"/></w:tblPr>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>KEEP THIS HEADER SINGLE LINE</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Very long description column text that forces wrapping pressure onto column zero in autofit mode.</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let nw_override_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblStyle w:val="NoWrapTbl"/><w:tblLayout w:type="autofit"/></w:tblPr>
                    <w:tr>
                        <w:tc><w:tcPr><w:noWrap w:val="0"/></w:tcPr><w:p><w:r><w:t>KEEP THIS HEADER SINGLE LINE</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Very long description column text that forces wrapping pressure onto column zero in autofit mode.</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let nwi_doc =
            rdocx_oxml::document::CT_Document::from_xml(nw_inherit_xml.as_bytes()).unwrap();
        let nwo_doc =
            rdocx_oxml::document::CT_Document::from_xml(nw_override_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(nwi_tbl) = nwi_doc.body.content[0].as_ref()
        else {
            panic!("expected inherited noWrap table");
        };
        let rdocx_oxml::document::BodyContent::Table(nwo_tbl) = nwo_doc.body.content[0].as_ref()
        else {
            panic!("expected overridden noWrap table");
        };
        let nwi_block = layout_with_styles(nwi_tbl, 300.0, &nw_styles);
        let nwo_block = layout_with_styles(nwo_tbl, 300.0, &nw_styles);
        assert!(
            nwi_block.col_widths[0] > nwo_block.col_widths[0] + 40.0,
            "style tcPr/noWrap must keep col 0 wider than direct noWrap=0 override, got inherited={:.1} vs override={:.1}",
            nwi_block.col_widths[0],
            nwo_block.col_widths[0]
        );
    }

    #[test]
    fn fx555_tracked_autofit_tbl_grid_change_and_accepted_vmerge_promotion() {
        let word = rdocx_oxml::namespace::W_NS;
        // 1. Tracked autofit table with <w:tblLayout w:type="autofit"/>, 2 active gridCols,
        //    and a 3rd <w:cellDel> column plus <w:tblGridChange>: col 2 must NOT collapse to 0pt.
        let tracked_autofit_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/></w:tblPr>
                    <w:tblGrid>
                        <w:gridCol w:w="2400"/>
                        <w:gridCol w:w="2400"/>
                        <w:tblGridChange w:id="1"><w:tblGrid>
                            <w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/>
                        </w:tblGrid></w:tblGridChange>
                    </w:tblGrid>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>Col A</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Col B</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:cellDel w:id="2" w:author="Ed"/></w:tcPr><w:p><w:r><w:t>Deleted Col C</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc =
            rdocx_oxml::document::CT_Document::from_xml(tracked_autofit_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl) = doc.body.content[0].as_ref() else {
            panic!("expected table");
        };
        let styles = CT_Styles::default();
        let tracked_block = layout_with_styles_and_view(tbl, 400.0, &styles, RevisionView::Tracked);
        assert_eq!(
            tracked_block.col_widths.len(),
            3,
            "tracked autofit table must preserve all 3 columns including <w:cellDel>: {:?}",
            tracked_block.col_widths
        );
        assert!(
            tracked_block.col_widths[2] > 20.0,
            "deleted column 2 must receive real positive width, got {:?}",
            tracked_block.col_widths
        );

        // 1b. Empty <w:cellDel> column (no text, no tcW, zero cell margins) must still
        //     receive its historical tblGridChange width rather than collapsing to 0.0pt.
        let empty_del_autofit_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr>
                        <w:tblW w:w="0" w:type="auto"/>
                        <w:tblLayout w:type="autofit"/>
                        <w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
                    </w:tblPr>
                    <w:tblGrid>
                        <w:gridCol w:w="2400"/>
                        <w:tblGridChange w:id="1"><w:tblGrid>
                            <w:gridCol w:w="2000"/><w:gridCol w:w="1800"/>
                        </w:tblGrid></w:tblGridChange>
                    </w:tblGrid>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>Col A</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:cellDel w:id="2" w:author="Ed"/></w:tcPr><w:p/></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let empty_del_doc =
            rdocx_oxml::document::CT_Document::from_xml(empty_del_autofit_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(empty_del_tbl) =
            empty_del_doc.body.content[0].as_ref()
        else {
            panic!("expected table");
        };
        let empty_del_block =
            layout_with_styles_and_view(empty_del_tbl, 400.0, &styles, RevisionView::Tracked);
        assert_eq!(empty_del_block.col_widths.len(), 2);
        assert!(
            empty_del_block.col_widths[1] >= 80.0,
            "empty <w:cellDel> column must inherit historical tblGridChange width (90pt), got {:?}",
            empty_del_block.col_widths
        );

        // 1c. Mixed insert+delete tblGridChange on fixed table where max_row_cols > hist.len().
        let mixed_rev_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>
                    <w:tblGrid>
                        <w:gridCol w:w="2000"/><w:gridCol w:w="2000"/>
                        <w:tblGridChange w:id="3"><w:tblGrid>
                            <w:gridCol w:w="1600"/><w:gridCol w:w="1600"/><w:gridCol w:w="1600"/>
                        </w:tblGrid></w:tblGridChange>
                    </w:tblGrid>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:cellDel w:id="4" w:author="Ed"/></w:tcPr><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="1200" w:type="dxa"/><w:cellIns w:id="5" w:author="Ed"/></w:tcPr><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let mixed_doc =
            rdocx_oxml::document::CT_Document::from_xml(mixed_rev_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(mixed_tbl) =
            mixed_doc.body.content[0].as_ref()
        else {
            panic!("expected table");
        };
        let mixed_block =
            layout_with_styles_and_view(mixed_tbl, 400.0, &styles, RevisionView::Tracked);
        assert_eq!(
            mixed_block.col_widths.len(),
            4,
            "mixed insert+delete tblGridChange must retain all 4 columns: {:?}",
            mixed_block.col_widths
        );
        // Active grid has 2x 2000 twips (100pt), whereas historical tblGridChange has
        // 3x 1600 twips (80pt) and the 4th inserted cell has tcW=1200 twips (60pt).
        for (idx, expected) in [80.0, 80.0, 80.0, 60.0].into_iter().enumerate() {
            assert!(
                (mixed_block.col_widths[idx] - expected).abs() < 1.0,
                "mixed insert+delete col {idx} must adopt historical 80pt / inserted 60pt width (not active 100pt): {:?}",
                mixed_block.col_widths
            );
        }

        // 1d. Huge gridBefore/gridSpan in autofit Tracked view must saturate and clamp to MAX_INFERRED_TABLE_COLS.
        let huge_span_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/></w:tblPr>
                    <w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>
                    <w:tr>
                        <w:trPr><w:gridBefore w:val="4000000000"/></w:trPr>
                        <w:tc><w:tcPr><w:gridSpan w:val="4000000000"/></w:tcPr><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let huge_doc =
            rdocx_oxml::document::CT_Document::from_xml(huge_span_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(huge_tbl) = huge_doc.body.content[0].as_ref()
        else {
            panic!("expected table");
        };
        let huge_block =
            layout_with_styles_and_view(huge_tbl, 400.0, &styles, RevisionView::Tracked);
        assert!(
            huge_block.col_widths.len() <= MAX_INFERRED_TABLE_COLS,
            "autofit column count must clamp to MAX_INFERRED_TABLE_COLS, got {}",
            huge_block.col_widths.len()
        );

        // 2. Accepted view promotes orphaned vMerge="continue" in col 0 when its restart row
        //    has <w:trPr><w:del/>, while NOT promoting an unrelated authored orphan in col 1,
        //    and properly promoting across a deleted separator + deleted restart row.
        let vmerge_del_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>
                    <w:tr>
                        <w:trPr><w:del w:id="10" w:author="Ed"/></w:trPr>
                        <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>Deleted Restart</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>R0</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>Surviving Cont</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>Unrelated Orphan</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:trPr><w:del w:id="11" w:author="Ed"/></w:trPr>
                        <w:tc><w:p><w:r><w:t>Deleted Separator</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>R2</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:trPr><w:del w:id="12" w:author="Ed"/></w:trPr>
                        <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>Deleted Restart 2</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>R3</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>Surviving Cont 2</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>R4</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc2 = rdocx_oxml::document::CT_Document::from_xml(vmerge_del_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl2) = doc2.body.content[0].as_ref() else {
            panic!("expected table2");
        };
        let acc_block = layout_with_styles(tbl2, 400.0, &styles);
        assert_eq!(acc_block.rows.len(), 2);
        assert!(
            !acc_block.rows[0].cells[0].is_vmerge_continue
                && acc_block.rows[0].cells[0].starts_vmerge
                && !acc_block.rows[0].cells[0].blocks.is_empty(),
            "surviving vMerge continue cell after deleted restart row must promote to starts_vmerge"
        );
        assert!(
            acc_block.rows[0].cells[1].is_vmerge_continue
                && !acc_block.rows[0].cells[1].starts_vmerge,
            "unrelated authored orphan vMerge in col 1 must NOT be falsely promoted"
        );
        assert!(
            !acc_block.rows[1].cells[0].is_vmerge_continue
                && acc_block.rows[1].cells[0].starts_vmerge
                && !acc_block.rows[1].cells[0].blocks.is_empty(),
            "surviving vMerge continue after deleted separator + deleted restart must promote to a new span"
        );
    }

    #[test]
    fn fx556_mixed_tbl_grid_change_and_cell_merge_geometry() {
        let word = rdocx_oxml::namespace::W_NS;
        let styles = CT_Styles::default();
        // 1. Mixed insert+delete where active tblGrid has 2 cols (100pt + 0pt zeroed) and
        //    historical tblGridChange has 2 cols (80pt + 120pt) while Tracked row has 3 cols.
        let mixed_eq_len_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>
                    <w:tblGrid>
                        <w:gridCol w:w="2000"/><w:gridCol w:w="0"/>
                        <w:tblGridChange w:id="1"><w:tblGrid>
                            <w:gridCol w:w="1600"/><w:gridCol w:w="2400"/>
                        </w:tblGrid></w:tblGridChange>
                    </w:tblGrid>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:cellDel w:id="2" w:author="Ed"/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="1200" w:type="dxa"/><w:cellIns w:id="3" w:author="Ed"/></w:tcPr><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc1 =
            rdocx_oxml::document::CT_Document::from_xml(mixed_eq_len_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl1) = doc1.body.content[0].as_ref() else {
            panic!("expected table");
        };
        let b1 = layout_with_styles_and_view(tbl1, 400.0, &styles, RevisionView::Tracked);
        assert_eq!(b1.col_widths.len(), 3);
        assert!(
            (b1.col_widths[1] - 120.0).abs() < 1.0,
            "zeroed deleted col 1 must seed from equal-length tblGridChange (120pt), got {:?}",
            b1.col_widths
        );
        assert!(
            (b1.col_widths[2] - 60.0).abs() < 1.0,
            "inserted col 2 must keep its 60pt tcW, got {:?}",
            b1.col_widths
        );

        // 2. <w:cellMerge w:vMerge="cont" w:vMergeOrig="rest"/> with omitted direct <w:vMerge>:
        //    Accepted view uses vMerge="cont" (continuation), Tracked view uses vMergeOrig="rest" (restart).
        let cell_merge_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>Top</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:cellMerge w:id="4" w:author="Ed" w:vMerge="cont" w:vMergeOrig="rest"/></w:tcPr><w:p><w:r><w:t>MergedBody</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc2 = rdocx_oxml::document::CT_Document::from_xml(cell_merge_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl2) = doc2.body.content[0].as_ref() else {
            panic!("expected table2");
        };
        let acc = layout_with_styles_and_view(tbl2, 400.0, &styles, RevisionView::Accepted);
        assert!(
            acc.rows[1].cells[0].is_vmerge_continue && !acc.rows[1].cells[0].starts_vmerge,
            "Accepted view must honor cellMerge vMerge=cont"
        );
        let trk = layout_with_styles_and_view(tbl2, 400.0, &styles, RevisionView::Tracked);
        assert!(
            !trk.rows[1].cells[0].is_vmerge_continue && trk.rows[1].cells[0].starts_vmerge,
            "Tracked view must honor cellMerge vMergeOrig=rest"
        );
        // S2: effective_table_paragraph_properties must also skip cellMerge vMerge=cont in Accepted view.
        let eff_props = effective_table_paragraph_properties(tbl2, &styles);
        assert_eq!(
            eff_props.len(),
            1,
            "effective_table_paragraph_properties must omit cellMerge vMerge=cont paragraphs"
        );

        // 1b. Non-zeroed mixed insert+delete: active=[100pt, 60pt], hist=[100pt, 120pt],
        //     tracked row=[normal, cellDel, cellIns] (no tcW on cellIns) -> [100, 120, 60].
        let mixed_nonzero_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>
                    <w:tblGrid>
                        <w:gridCol w:w="2000"/><w:gridCol w:w="1200"/>
                        <w:tblGridChange w:id="1"><w:tblGrid>
                            <w:gridCol w:w="2000"/><w:gridCol w:w="2400"/>
                        </w:tblGrid></w:tblGridChange>
                    </w:tblGrid>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:cellDel w:id="2" w:author="Ed"/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:tcPr><w:cellIns w:id="3" w:author="Ed"/></w:tcPr><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc1b =
            rdocx_oxml::document::CT_Document::from_xml(mixed_nonzero_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl1b) = doc1b.body.content[0].as_ref() else {
            panic!("expected table1b");
        };
        let b1b = layout_with_styles_and_view(tbl1b, 400.0, &styles, RevisionView::Tracked);
        assert_eq!(b1b.col_widths.len(), 3);
        assert!(
            (b1b.col_widths[0] - 100.0).abs() < 1.0
                && (b1b.col_widths[1] - 120.0).abs() < 1.0
                && (b1b.col_widths[2] - 60.0).abs() < 1.0,
            "non-zero mixed insert+delete must merge active [100,60] + hist [100,120] -> [100,120,60], got {:?}",
            b1b.col_widths
        );

        // 1c. All-zero active tblGrid [0, 0] with historical tblGridChange [80pt, 120pt].
        let all_zero_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>
                    <w:tblGrid>
                        <w:gridCol w:w="0"/><w:gridCol w:w="0"/>
                        <w:tblGridChange w:id="1"><w:tblGrid>
                            <w:gridCol w:w="1600"/><w:gridCol w:w="2400"/>
                        </w:tblGrid></w:tblGridChange>
                    </w:tblGrid>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc1c = rdocx_oxml::document::CT_Document::from_xml(all_zero_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl1c) = doc1c.body.content[0].as_ref() else {
            panic!("expected table1c");
        };
        let b1c = layout_with_styles_and_view(tbl1c, 400.0, &styles, RevisionView::Tracked);
        assert_eq!(b1c.col_widths.len(), 2);
        assert!(
            (b1c.col_widths[0] - 80.0).abs() < 1.0 && (b1c.col_widths[1] - 120.0).abs() < 1.0,
            "all-zero active tblGrid must seed from tblGridChange [80, 120], got {:?}",
            b1c.col_widths
        );

        // 1d. D10: all-zero active tblGrid [0, 0] + hist [120, 80] + mixed [cellDel, normal, cellIns(tcW=60pt)]
        //     must merge once (not double-merge) -> [120, 80, 60].
        let all_zero_mixed_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>
                    <w:tblGrid>
                        <w:gridCol w:w="0"/><w:gridCol w:w="0"/>
                        <w:tblGridChange w:id="1"><w:tblGrid>
                            <w:gridCol w:w="2400"/><w:gridCol w:w="1600"/>
                        </w:tblGrid></w:tblGridChange>
                    </w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:cellDel w:id="2" w:author="Ed"/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="1200" w:type="dxa"/><w:cellIns w:id="3" w:author="Ed"/></w:tcPr><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc1d =
            rdocx_oxml::document::CT_Document::from_xml(all_zero_mixed_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl1d) = doc1d.body.content[0].as_ref() else {
            panic!("expected table1d");
        };
        let b1d = layout_with_styles_and_view(tbl1d, 400.0, &styles, RevisionView::Tracked);
        assert_eq!(b1d.col_widths.len(), 3);
        assert!(
            (b1d.col_widths[0] - 120.0).abs() < 1.0
                && (b1d.col_widths[1] - 80.0).abs() < 1.0
                && (b1d.col_widths[2] - 60.0).abs() < 1.0,
            "all-zero active tblGrid with mixed revisions must not double-merge: expected [120, 80, 60], got {:?}",
            b1d.col_widths
        );

        // 1e. S5: asymmetric mixed table (more deletes than inserts, max_row_cols > hist.len() > active.len()):
        //     active=[100, 60], hist=[100, 120, 90], row=[normal, cellDel, cellDel, cellIns] (no tcW) -> [100, 120, 90, 60].
        let asym_mixed_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>
                    <w:tblGrid>
                        <w:gridCol w:w="2000"/><w:gridCol w:w="1200"/>
                        <w:tblGridChange w:id="1"><w:tblGrid>
                            <w:gridCol w:w="2000"/><w:gridCol w:w="2400"/><w:gridCol w:w="1800"/>
                        </w:tblGrid></w:tblGridChange>
                    </w:tblGrid>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:cellDel w:id="2" w:author="Ed"/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:tcPr><w:cellDel w:id="3" w:author="Ed"/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:tcPr><w:cellIns w:id="4" w:author="Ed"/></w:tcPr><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc1e = rdocx_oxml::document::CT_Document::from_xml(asym_mixed_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl1e) = doc1e.body.content[0].as_ref() else {
            panic!("expected table1e");
        };
        let b1e = layout_with_styles_and_view(tbl1e, 400.0, &styles, RevisionView::Tracked);
        assert_eq!(b1e.col_widths.len(), 4);
        assert!(
            (b1e.col_widths[0] - 100.0).abs() < 1.0
                && (b1e.col_widths[1] - 120.0).abs() < 1.0
                && (b1e.col_widths[2] - 90.0).abs() < 1.0
                && (b1e.col_widths[3] - 60.0).abs() < 1.0,
            "asymmetric mixed insert+delete must preserve active inserted col 3 (60pt): expected [100, 120, 90, 60], got {:?}",
            b1e.col_widths
        );
    }

    #[test]
    fn fx559_hide_mark_suppresses_trailing_empty_paragraph_in_multi_paragraph_cell() {
        let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let styles = rdocx_oxml::styles::CT_Styles::from_xml(
            format!(
                r#"<w:styles xmlns:w="{word}">
                    <w:docDefaults>
                        <w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault>
                        <w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault>
                    </w:docDefaults>
                </w:styles>"#
            )
            .as_bytes(),
        )
        .unwrap();
        let make_row_height = |tc_inner: &str, hide_mark: bool| -> f64 {
            let hm = if hide_mark { "<w:hideMark/>" } else { "" };
            let xml = format!(
                r#"<w:document xmlns:w="{word}"><w:body>
                    <w:tbl>
                        <w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr>
                        <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
                        <w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/>{hm}</w:tcPr>{tc_inner}</w:tc></w:tr>
                    </w:tbl>
                </w:body></w:document>"#
            );
            let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
            let rdocx_oxml::document::BodyContent::Table(tbl) = doc.body.content[0].as_ref() else {
                panic!("expected table");
            };
            layout_with_styles_and_view(tbl, 400.0, &styles, RevisionView::Accepted).rows[0].height
        };
        let single_para = make_row_height("<w:p><w:r><w:t>Body text</w:t></w:r></w:p>", false);
        let trailing_empty_hidden =
            make_row_height("<w:p><w:r><w:t>Body text</w:t></w:r></w:p><w:p/>", true);
        let trailing_empty_visible =
            make_row_height("<w:p><w:r><w:t>Body text</w:t></w:r></w:p><w:p/>", false);
        let leading_empty_hidden =
            make_row_height("<w:p/><w:p><w:r><w:t>Body text</w:t></w:r></w:p>", true);

        assert!(
            (trailing_empty_hidden - single_para).abs() < 0.1,
            "hideMark must suppress trailing empty paragraph height in multi-paragraph cell: single={single_para:.2} hidden={trailing_empty_hidden:.2}"
        );
        assert!(
            trailing_empty_visible > single_para + 15.0,
            "without hideMark, trailing empty paragraph must retain its height: single={single_para:.2} visible={trailing_empty_visible:.2}"
        );
        assert!(
            leading_empty_hidden > single_para + 15.0,
            "hideMark must NOT suppress a leading empty paragraph: single={single_para:.2} leading={leading_empty_hidden:.2}"
        );
    }

    #[test]
    fn fx561_autofit_grid_span_excess_dxa_projection_and_tracked_banner() {
        let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let styles = CT_Styles::default();

        // 1. Two-pass autofit gridSpan excess distribution: a banner spanning a narrow col 0
        //    and wide col 1 must NOT inflate narrow col 0 when col 0 + col 1 already exceed banner.
        let autofit_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/></w:tblPr>
                    <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="5000"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Banner Header Title</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>1.</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Long body description that easily exceeds the banner width by itself</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let autofit_doc =
            rdocx_oxml::document::CT_Document::from_xml(autofit_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(autofit_tbl) =
            autofit_doc.body.content[0].as_ref()
        else {
            panic!("expected table");
        };
        let autofit_block =
            layout_with_styles_and_view(autofit_tbl, 468.0, &styles, RevisionView::Accepted);
        assert_eq!(autofit_block.col_widths.len(), 2);
        assert!(
            autofit_block.col_widths[0] < 40.0,
            "narrow col 0 ('1.') must not be inflated by spanning banner, got {:?}",
            autofit_block.col_widths
        );

        // 2. rows_have_explicit_dxa_cell_widths skips Accepted <w:cellDel> and single-cell spanning banners.
        let banner_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
                    <w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>Banner</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:cellDel w:id="1" w:author="A"/><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>Del</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let banner_doc =
            rdocx_oxml::document::CT_Document::from_xml(banner_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(banner_tbl) =
            banner_doc.body.content[0].as_ref()
        else {
            panic!("expected table");
        };
        let rows = layout_table_rows(banner_tbl, &[0]);
        assert!(
            rows_have_explicit_dxa_cell_widths(&rows, RevisionView::Accepted),
            "spanning banner row 0 and Accepted <w:cellDel> must not hide explicit dxa widths on body row"
        );
        assert!(
            !rows_have_explicit_dxa_cell_widths(&rows, RevisionView::Tracked),
            "Tracked view keeps the auto-width <w:cellDel> cell so not all body cells have explicit dxa"
        );

        // 2b. Legacy <w:hMerge> single-cell banner is also recognized via projected span > 1.
        let hmerge_banner_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
                    <w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:hMerge w:val="restart"/><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>Banner</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:hMerge/><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p/></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let hmerge_doc =
            rdocx_oxml::document::CT_Document::from_xml(hmerge_banner_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(hmerge_tbl) =
            hmerge_doc.body.content[0].as_ref()
        else {
            panic!("expected table");
        };
        let hmerge_rows = layout_table_rows(hmerge_tbl, &[0]);
        assert!(
            rows_have_explicit_dxa_cell_widths(&hmerge_rows, RevisionView::Accepted),
            "legacy hMerge spanning banner row 0 must not hide explicit dxa widths on body row"
        );

        // 3. Tracked tblGridChange with BOTH <w:cellDel> and <w:cellIns> (3 tracked columns >
        //    2 active and 2 historical columns, entering merge_tracked_active_and_historical_grid)
        //    plus a spanning banner row preserves [200, 100, 150] instead of masking deleted/inserted
        //    columns behind the banner span.
        let tracked_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
                    <w:tblGrid>
                        <w:gridCol w:w="4000"/>
                        <w:gridCol w:w="3000"/>
                        <w:tblGridChange w:id="1">
                            <w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="2000"/></w:tblGrid>
                        </w:tblGridChange>
                    </w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:gridSpan w:val="3"/></w:tcPr><w:p><w:r><w:t>Full Banner</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Keep</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:cellDel w:id="2" w:author="A"/><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Gone</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:cellIns w:id="3" w:author="A"/><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Added</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let tracked_doc =
            rdocx_oxml::document::CT_Document::from_xml(tracked_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tracked_tbl) =
            tracked_doc.body.content[0].as_ref()
        else {
            panic!("expected table");
        };
        let tracked_block =
            layout_with_styles_and_view(tracked_tbl, 468.0, &styles, RevisionView::Tracked);
        assert_eq!(tracked_block.col_widths.len(), 3);
        assert!(
            (tracked_block.col_widths[0] - 200.0).abs() < 1.0
                && (tracked_block.col_widths[1] - 100.0).abs() < 1.0
                && (tracked_block.col_widths[2] - 150.0).abs() < 1.0,
            "banner span must not mask deleted/inserted columns in merge_tracked_active_and_historical_grid (expected [200, 100, 150]), got {:?}",
            tracked_block.col_widths
        );
    }

    #[test]
    fn fx565_allow_space_of_same_style_in_table_preserves_contextual_spacing() {
        let word = rdocx_oxml::namespace::W_NS;
        let styles_xml = format!(
            r#"<w:styles xmlns:w="{word}">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
                <w:style w:type="paragraph" w:styleId="Ctx">
                    <w:name w:val="Ctx"/>
                    <w:pPr><w:spacing w:before="200" w:after="200"/><w:contextualSpacing/></w:pPr>
                </w:style>
            </w:styles>"#
        );
        let styles = CT_Styles::from_xml(styles_xml.as_bytes()).unwrap();
        let doc_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr>
                    <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
                    <w:tr><w:tc>
                        <w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>
                        <w:p><w:pPr><w:pStyle w:val="Ctx"/></w:pPr><w:r><w:t>CTX1</w:t></w:r></w:p>
                        <w:p><w:pPr><w:pStyle w:val="Ctx"/></w:pPr><w:r><w:t>CTX2</w:t></w:r></w:p>
                    </w:tc></w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc = rdocx_oxml::document::CT_Document::from_xml(doc_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl) = doc.body.content[0].as_ref() else {
            panic!("expected table");
        };
        let mut input = LayoutInput {
            sequence_snapshot: None,
            revision_view: crate::input::RevisionView::Accepted,
            revision_style: crate::input::RevisionStyle::Plain,
            automatic_hyphenation: false,
            mirror_margins: false,
            gutter_at_top: false,
            do_not_use_html_paragraph_auto_spacing: false,
            do_not_expand_shift_return: false,
            display_background_shape: false,
            do_not_use_indent_as_numbering_tab_stop: false,
            allow_space_of_same_style_in_table: false,
            split_pg_break_and_para_mark: false,
            diagram_drawings: std::collections::HashMap::new(),
            basic_block_diagram_layouts: Default::default(),
            default_tab_stop: None,
            clamp_tabs_past_margin: false,
            wp_justification: false,
            legacy_table_positioning: false,
            modern_footnote_layout: false,
            footnote_layout_like_word8: false,
            math_properties: None,
            note_defaults: [None, None],
            document: rdocx_oxml::document::CT_Document::default(),
            styles: styles.clone(),
            numbering: None,
            story_part_names: std::collections::HashMap::new(),
            story_bodies: std::collections::HashMap::new(),
            headers: std::collections::HashMap::new(),
            footers: std::collections::HashMap::new(),
            images: std::collections::HashMap::new(),
            charts: std::collections::HashMap::new(),
            chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
            chart_color_map: oxml_drawing::color::ColorMap::default(),
            core_properties: None,
            hyperlink_urls: std::collections::HashMap::new(),
            footnotes: None,
            endnotes: None,
            theme: None,
            fonts: Vec::new(),
            embedded_fonts: Vec::new(),
        };
        let media = crate::MediaRegistry::new(&std::collections::HashMap::new());
        let mut fm = oxml_layout::FontManager::new_deterministic().unwrap();
        let mut num_state = NumberingState::new();
        let mut diags = Vec::new();
        let collapsed = layout_table(
            tbl,
            468.0,
            &styles,
            &input,
            &media,
            &mut fm,
            &mut num_state,
            &mut diags,
            None,
        )
        .unwrap();
        input.allow_space_of_same_style_in_table = true;
        let preserved = layout_table(
            tbl,
            468.0,
            &styles,
            &input,
            &media,
            &mut fm,
            &mut num_state,
            &mut diags,
            None,
        )
        .unwrap();
        assert!(
            (preserved.rows[0].height - collapsed.rows[0].height - 10.0).abs() < 0.5,
            "allowSpaceOfSameStyleInTable must preserve the 10pt gap between CTX1 and CTX2 (collapsed={}, preserved={})",
            collapsed.rows[0].height,
            preserved.rows[0].height
        );
    }

    #[test]
    fn fx566_sz1_layout_band_vs_paint_floor_and_tracked_tbl_header() {
        let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        // 1. w:sz="1" reserves 0.125 pt in layout bands vs 0.25 pt for w:sz="2".
        let make_border_tbl = |sz: u32| {
            format!(
                r#"<w:document xmlns:w="{word}"><w:body>
                    <w:tbl>
                        <w:tblPr>
                            <w:tblW w:w="3000" w:type="dxa"/>
                            <w:tblBorders>
                                <w:top w:val="single" w:sz="{sz}" w:color="000000"/>
                                <w:bottom w:val="single" w:sz="{sz}" w:color="000000"/>
                                <w:insideH w:val="single" w:sz="{sz}" w:color="000000"/>
                            </w:tblBorders>
                        </w:tblPr>
                        <w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>
                        <w:tr><w:trPr><w:trHeight w:val="400" w:hRule="atLeast"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>R0</w:t></w:r></w:p></w:tc></w:tr>
                        <w:tr><w:trPr><w:trHeight w:val="400" w:hRule="atLeast"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>R1</w:t></w:r></w:p></w:tc></w:tr>
                    </w:tbl>
                </w:body></w:document>"#
            )
        };
        let mut fm = FontManager::new_deterministic().unwrap();
        let styles = CT_Styles::default();
        let make_input = |doc: rdocx_oxml::document::CT_Document, view: RevisionView| LayoutInput {
            sequence_snapshot: None,
            revision_view: view,
            revision_style: crate::input::RevisionStyle::Plain,
            automatic_hyphenation: false,
            mirror_margins: false,
            gutter_at_top: false,
            do_not_use_html_paragraph_auto_spacing: false,
            do_not_expand_shift_return: false,
            display_background_shape: false,
            do_not_use_indent_as_numbering_tab_stop: false,
            allow_space_of_same_style_in_table: false,
            split_pg_break_and_para_mark: false,
            diagram_drawings: std::collections::HashMap::new(),
            basic_block_diagram_layouts: Default::default(),
            default_tab_stop: None,
            clamp_tabs_past_margin: false,
            wp_justification: false,
            legacy_table_positioning: false,
            modern_footnote_layout: false,
            footnote_layout_like_word8: false,
            math_properties: None,
            note_defaults: [None, None],
            document: doc,
            styles: styles.clone(),
            numbering: None,
            story_part_names: std::collections::HashMap::new(),
            story_bodies: std::collections::HashMap::new(),
            headers: std::collections::HashMap::new(),
            footers: std::collections::HashMap::new(),
            images: std::collections::HashMap::new(),
            charts: std::collections::HashMap::new(),
            chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
            chart_color_map: oxml_drawing::color::ColorMap::default(),
            core_properties: None,
            hyperlink_urls: std::collections::HashMap::new(),
            footnotes: None,
            endnotes: None,
            theme: None,
            fonts: Vec::new(),
            embedded_fonts: Vec::new(),
        };
        let layout_one = |xml: &str, fm: &mut FontManager| {
            let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
            let tbl = match doc.body.content[0].as_ref() {
                rdocx_oxml::document::BodyContent::Table(t) => t.as_ref(),
                _ => panic!("expected table"),
            };
            let input = make_input(doc.clone(), RevisionView::Accepted);
            let media = MediaRegistry::new(&input.images);
            let mut num_state = NumberingState::new();
            let mut diags = Vec::new();
            layout_table(
                tbl,
                468.0,
                &styles,
                &input,
                &media,
                fm,
                &mut num_state,
                &mut diags,
                None,
            )
            .unwrap()
        };
        let t_sz1 = layout_one(&make_border_tbl(1), &mut fm);
        let t_sz2 = layout_one(&make_border_tbl(2), &mut fm);
        assert!(
            (t_sz2.total_height() - t_sz1.total_height() - 0.375).abs() < 1e-6,
            "two-row table with 3 horizontal borders must differ by 3 * 0.125 = 0.375pt between sz=1 and sz=2 (sz1={}, sz2={})",
            t_sz1.total_height(),
            t_sz2.total_height()
        );

        // 2. Tracked tblHeader skips deleted leading rows without breaking or duplicating the header prefix.
        for row0_is_header in [false, true] {
            let r0_hdr = if row0_is_header { "<w:tblHeader/>" } else { "" };
            let xml = format!(
                r#"<w:document xmlns:w="{word}"><w:body>
                    <w:tbl>
                        <w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr>
                        <w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>
                        <w:tr><w:trPr>{r0_hdr}<w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:trPr><w:tc><w:p><w:del w:id="2" w:author="A"><w:r><w:delText>DEL_R0</w:delText></w:r></w:del></w:p></w:tc></w:tr>
                        <w:tr><w:trPr><w:tblHeader/><w:ins w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:trPr><w:tc><w:p><w:ins w:id="4" w:author="A"><w:r><w:t>INS_HDR</w:t></w:r></w:ins></w:p></w:tc></w:tr>
                        <w:tr><w:tc><w:p><w:r><w:t>BODY</w:t></w:r></w:p></w:tc></w:tr>
                    </w:tbl>
                </w:body></w:document>"#
            );
            let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
            let tbl = match doc.body.content[0].as_ref() {
                rdocx_oxml::document::BodyContent::Table(t) => t.as_ref(),
                _ => panic!("expected table"),
            };
            let input = make_input(doc.clone(), RevisionView::Tracked);
            let media = MediaRegistry::new(&input.images);
            let mut num_state = NumberingState::new();
            let mut diags = Vec::new();
            let block = layout_table(
                tbl,
                468.0,
                &styles,
                &input,
                &media,
                &mut fm,
                &mut num_state,
                &mut diags,
                None,
            )
            .unwrap();
            assert_eq!(
                block.header_row_indices,
                vec![1],
                "row0_is_header={row0_is_header}: only live row 1 must be in header_row_indices"
            );
            assert!(!block.rows[0].is_header);
            assert!(block.rows[1].is_header);
        }

        // 3. When every live row is a header and row 0 is tracked-deleted, clear is_header.
        let all_live_hdr_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr>
                    <w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>
                    <w:tr><w:trPr><w:del w:id="1" w:author="A"/></w:trPr><w:tc><w:p><w:del w:id="2" w:author="A"><w:r><w:delText>DEL_R0</w:delText></w:r></w:del></w:p></w:tc></w:tr>
                    <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p><w:r><w:t>ONLY_LIVE_ROW</w:t></w:r></w:p></w:tc></w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let all_hdr_doc =
            rdocx_oxml::document::CT_Document::from_xml(all_live_hdr_xml.as_bytes()).unwrap();
        let all_hdr_tbl = match all_hdr_doc.body.content[0].as_ref() {
            rdocx_oxml::document::BodyContent::Table(t) => t.as_ref(),
            _ => panic!("expected table"),
        };
        let all_hdr_input = make_input(all_hdr_doc.clone(), RevisionView::Tracked);
        let media = MediaRegistry::new(&all_hdr_input.images);
        let mut num_state = NumberingState::new();
        let mut diags = Vec::new();
        let all_hdr_block = layout_table(
            all_hdr_tbl,
            468.0,
            &styles,
            &all_hdr_input,
            &media,
            &mut fm,
            &mut num_state,
            &mut diags,
            None,
        )
        .unwrap();
        assert!(
            all_hdr_block.header_row_indices.is_empty() && !all_hdr_block.rows[1].is_header,
            "all-live-header table with a deleted row must clear header_row_indices and is_header"
        );
    }

    #[test]
    fn fx571_tblw_pct_honors_explicit_tcw_pct_over_mismatched_grid() {
        let word = rdocx_oxml::namespace::W_NS;
        let styles = CT_Styles::default();
        let mut fm = FontManager::new_deterministic().unwrap();

        let mut layout_col_widths = |tbl_layout: &str,
                                     tc_type: &str,
                                     tc_vals: (i32, i32)|
         -> Vec<f64> {
            let xml = format!(
                r#"<w:document xmlns:w="{word}"><w:body>
                    <w:tbl>
                        <w:tblPr><w:tblW w:w="5000" w:type="pct"/>{tbl_layout}</w:tblPr>
                        <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="8360"/></w:tblGrid>
                        <w:tr>
                            <w:tc><w:tcPr><w:tcW w:w="{}" w:type="{tc_type}"/></w:tcPr><w:p><w:r><w:t>C1</w:t></w:r></w:p></w:tc>
                            <w:tc><w:tcPr><w:tcW w:w="{}" w:type="{tc_type}"/></w:tcPr><w:p><w:r><w:t>C2</w:t></w:r></w:p></w:tc>
                        </w:tr>
                    </w:tbl>
                </w:body></w:document>"#,
                tc_vals.0, tc_vals.1
            );
            let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
            let tbl = match doc.body.content[0].as_ref() {
                rdocx_oxml::document::BodyContent::Table(t) => t.as_ref(),
                _ => panic!("expected table"),
            };
            let input = LayoutInput {
                sequence_snapshot: None,
                revision_view: RevisionView::Accepted,
                revision_style: crate::input::RevisionStyle::Plain,
                automatic_hyphenation: false,
                mirror_margins: false,
                gutter_at_top: false,
                do_not_use_html_paragraph_auto_spacing: false,
                do_not_expand_shift_return: false,
                wp_justification: false,
                display_background_shape: false,
                do_not_use_indent_as_numbering_tab_stop: false,
                allow_space_of_same_style_in_table: false,
                split_pg_break_and_para_mark: false,
                diagram_drawings: std::collections::HashMap::new(),
                basic_block_diagram_layouts: Default::default(),
                default_tab_stop: None,
                clamp_tabs_past_margin: false,
                legacy_table_positioning: false,
                modern_footnote_layout: false,
                footnote_layout_like_word8: false,
                math_properties: None,
                note_defaults: [None, None],
                document: doc.clone(),
                styles: styles.clone(),
                numbering: None,
                story_part_names: std::collections::HashMap::new(),
                story_bodies: std::collections::HashMap::new(),
                headers: std::collections::HashMap::new(),
                footers: std::collections::HashMap::new(),
                images: std::collections::HashMap::new(),
                charts: std::collections::HashMap::new(),
                chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
                chart_color_map: oxml_drawing::color::ColorMap::default(),
                core_properties: None,
                hyperlink_urls: std::collections::HashMap::new(),
                footnotes: None,
                endnotes: None,
                theme: None,
                fonts: Vec::new(),
                embedded_fonts: Vec::new(),
            };
            let media = MediaRegistry::new(&input.images);
            let mut num_state = NumberingState::new();
            let mut diags = Vec::new();
            let block = layout_table(
                tbl,
                468.0,
                &styles,
                &input,
                &media,
                &mut fm,
                &mut num_state,
                &mut diags,
                None,
            )
            .unwrap();
            block.col_widths
        };

        // Positive controls: omitted tblLayout and fixed tblLayout both honor 50%/50% tcW pct over mismatched tblGrid.
        for layout_xml in ["", r#"<w:tblLayout w:type="fixed"/>"#] {
            let widths = layout_col_widths(layout_xml, "pct", (2500, 2500));
            assert_eq!(widths.len(), 2);
            assert!(
                (widths[0] - 234.0).abs() < 0.5 && (widths[1] - 234.0).abs() < 0.5,
                "tblW pct with explicit 50%/50% tcW pct must resolve to [234, 234] (layout={layout_xml:?}), got {widths:?}"
            );
        }

        // Negative control: when cells use dxa rather than pct, tblGrid proportions stay intact.
        let dxa_widths = layout_col_widths("", "dxa", (4680, 4680));
        assert!(
            dxa_widths[0] < 80.0 && dxa_widths[1] > 380.0,
            "non-pct cell widths must keep tblGrid proportions, got {dxa_widths:?}"
        );

        let mut layout_custom = |tbl_xml: &str| -> Vec<f64> {
            let doc_xml =
                format!(r#"<w:document xmlns:w="{word}"><w:body>{tbl_xml}</w:body></w:document>"#);
            let doc = rdocx_oxml::document::CT_Document::from_xml(doc_xml.as_bytes()).unwrap();
            let tbl = match doc.body.content[0].as_ref() {
                rdocx_oxml::document::BodyContent::Table(t) => t.as_ref(),
                _ => panic!("expected table"),
            };
            let input = LayoutInput {
                sequence_snapshot: None,
                revision_view: RevisionView::Accepted,
                revision_style: crate::input::RevisionStyle::Plain,
                automatic_hyphenation: false,
                mirror_margins: false,
                gutter_at_top: false,
                do_not_use_html_paragraph_auto_spacing: false,
                do_not_expand_shift_return: false,
                wp_justification: false,
                display_background_shape: false,
                do_not_use_indent_as_numbering_tab_stop: false,
                allow_space_of_same_style_in_table: false,
                split_pg_break_and_para_mark: false,
                diagram_drawings: std::collections::HashMap::new(),
                basic_block_diagram_layouts: Default::default(),
                default_tab_stop: None,
                clamp_tabs_past_margin: false,
                legacy_table_positioning: false,
                modern_footnote_layout: false,
                footnote_layout_like_word8: false,
                math_properties: None,
                note_defaults: [None, None],
                document: doc.clone(),
                styles: styles.clone(),
                numbering: None,
                story_part_names: std::collections::HashMap::new(),
                story_bodies: std::collections::HashMap::new(),
                headers: std::collections::HashMap::new(),
                footers: std::collections::HashMap::new(),
                images: std::collections::HashMap::new(),
                charts: std::collections::HashMap::new(),
                chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
                chart_color_map: oxml_drawing::color::ColorMap::default(),
                core_properties: None,
                hyperlink_urls: std::collections::HashMap::new(),
                footnotes: None,
                endnotes: None,
                theme: None,
                fonts: Vec::new(),
                embedded_fonts: Vec::new(),
            };
            let media = MediaRegistry::new(&input.images);
            let mut num_state = NumberingState::new();
            let mut diags = Vec::new();
            layout_table(
                tbl,
                468.0,
                &styles,
                &input,
                &media,
                &mut fm,
                &mut num_state,
                &mut diags,
                None,
            )
            .unwrap()
            .col_widths
        };

        // 3. Unique single-unknown span resolves missing third column ([20%, 30%, 50%]).
        let span_unique = layout_custom(
            r#"<w:tbl>
                <w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr>
                <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
                <w:tr>
                    <w:tc><w:tcPr><w:tcW w:w="1000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                    <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:tcW w:w="4000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>BC</w:t></w:r></w:p></w:tc>
                </w:tr>
                <w:tr>
                    <w:tc><w:tcPr><w:tcW w:w="1000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                    <w:tc><w:tcPr><w:tcW w:w="1500" w:type="pct"/></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                    <w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
                </w:tr>
            </w:tbl>"#,
        );
        assert!(
            (span_unique[0] - 93.6).abs() < 0.5
                && (span_unique[1] - 140.4).abs() < 0.5
                && (span_unique[2] - 234.0).abs() < 0.5,
            "uniquely determined pct span must resolve [20%, 30%, 50%], got {span_unique:?}"
        );

        // 4. Multi-column full-width banner (`gridSpan="3" tcW="5000 pct"`) with dxa/auto body rows
        //    must NOT fabricate equal 33% columns and must preserve unequal tblGrid [1000, 2000, 6000].
        let banner = layout_custom(
            r#"<w:tbl>
                <w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr>
                <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="2000"/><w:gridCol w:w="6000"/></w:tblGrid>
                <w:tr>
                    <w:tc><w:tcPr><w:gridSpan w:val="3"/><w:tcW w:w="5000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>Banner</w:t></w:r></w:p></w:tc>
                </w:tr>
                <w:tr>
                    <w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                    <w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                    <w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
                </w:tr>
            </w:tbl>"#,
        );
        assert!(
            banner[0] < 60.0 && banner[2] > 300.0,
            "full-width pct banner must not fabricate equal columns over unequal tblGrid, got {banner:?}"
        );

        // 5. Incomplete pct (only col 0 has pct) falls back to tblGrid.
        let incomplete = layout_custom(
            r#"<w:tbl>
                <w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr>
                <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="8360"/></w:tblGrid>
                <w:tr>
                    <w:tc><w:tcPr><w:tcW w:w="2500" w:type="pct"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                    <w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                </w:tr>
            </w:tbl>"#,
        );
        assert!(
            incomplete[0] < 80.0 && incomplete[1] > 380.0,
            "incomplete pct columns must fall back to tblGrid, got {incomplete:?}"
        );
    }

    #[test]
    fn fx572_inconsistent_ragged_pct_cells_defer_to_tbl_grid() {
        let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let styles = rdocx_oxml::styles::CT_Styles::new();
        let mut fm = FontManager::new_deterministic().unwrap();
        let mut layout_custom = |tbl_xml: &str| -> Vec<f64> {
            let doc_xml =
                format!(r#"<w:document xmlns:w="{word}"><w:body>{tbl_xml}</w:body></w:document>"#);
            let doc = rdocx_oxml::document::CT_Document::from_xml(doc_xml.as_bytes()).unwrap();
            let tbl = match doc.body.content[0].as_ref() {
                rdocx_oxml::document::BodyContent::Table(t) => t.as_ref(),
                _ => panic!("expected table"),
            };
            let input = LayoutInput {
                sequence_snapshot: None,
                revision_view: RevisionView::Accepted,
                revision_style: crate::input::RevisionStyle::Plain,
                automatic_hyphenation: false,
                mirror_margins: false,
                gutter_at_top: false,
                do_not_use_html_paragraph_auto_spacing: false,
                do_not_expand_shift_return: false,
                wp_justification: false,
                display_background_shape: false,
                do_not_use_indent_as_numbering_tab_stop: false,
                allow_space_of_same_style_in_table: false,
                split_pg_break_and_para_mark: false,
                diagram_drawings: std::collections::HashMap::new(),
                basic_block_diagram_layouts: Default::default(),
                default_tab_stop: None,
                clamp_tabs_past_margin: false,
                legacy_table_positioning: false,
                modern_footnote_layout: false,
                footnote_layout_like_word8: false,
                math_properties: None,
                note_defaults: [None, None],
                document: doc.clone(),
                styles: styles.clone(),
                numbering: None,
                story_part_names: std::collections::HashMap::new(),
                story_bodies: std::collections::HashMap::new(),
                headers: std::collections::HashMap::new(),
                footers: std::collections::HashMap::new(),
                images: std::collections::HashMap::new(),
                charts: std::collections::HashMap::new(),
                chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
                chart_color_map: oxml_drawing::color::ColorMap::default(),
                core_properties: None,
                hyperlink_urls: std::collections::HashMap::new(),
                footnotes: None,
                endnotes: None,
                theme: None,
                fonts: Vec::new(),
                embedded_fonts: Vec::new(),
            };
            let media = MediaRegistry::new(&input.images);
            let mut num_state = NumberingState::new();
            let mut diags = Vec::new();
            layout_table(
                tbl,
                468.0,
                &styles,
                &input,
                &media,
                &mut fm,
                &mut num_state,
                &mut diags,
                None,
            )
            .unwrap()
            .col_widths
        };

        // 1. Conflicting single-span pct values across rows (col 2 is 1538 vs 1297) defer to tblGrid.
        let ragged_conflict = layout_custom(
            r#"<w:tbl>
                <w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/></w:tblPr>
                <w:tblGrid>
                    <w:gridCol w:w="2419"/><w:gridCol w:w="4332"/><w:gridCol w:w="4332"/>
                    <w:gridCol w:w="2957"/><w:gridCol w:w="236"/>
                </w:tblGrid>
                <w:tr>
                    <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:tcW w:w="868" w:type="pct"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                    <w:tc><w:tcPr><w:tcW w:w="1538" w:type="pct"/></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                    <w:tc><w:tcPr><w:tcW w:w="1297" w:type="pct"/></w:tcPr><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>
                    <w:tc><w:tcPr><w:tcW w:w="1297" w:type="pct"/></w:tcPr><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc>
                </w:tr>
                <w:tr>
                    <w:tc><w:tcPr><w:tcW w:w="868" w:type="pct"/></w:tcPr><w:p><w:r><w:t>E</w:t></w:r></w:p></w:tc>
                    <w:tc><w:tcPr><w:tcW w:w="1538" w:type="pct"/></w:tcPr><w:p><w:r><w:t>F</w:t></w:r></w:p></w:tc>
                    <w:tc><w:tcPr><w:tcW w:w="1297" w:type="pct"/></w:tcPr><w:p><w:r><w:t>G</w:t></w:r></w:p></w:tc>
                    <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:tcW w:w="1297" w:type="pct"/></w:tcPr><w:p><w:r><w:t>H</w:t></w:r></w:p></w:tc>
                </w:tr>
            </w:tbl>"#,
        );
        assert!(
            ragged_conflict[4] < 20.0,
            "conflicting single-span pct rows must defer to tblGrid (narrow col 4), got {ragged_conflict:?}"
        );

        // 2. Single-span pct columns summing above 101% with no per-column conflict defer to tblGrid.
        let over_100 = layout_custom(
            r#"<w:tbl>
                <w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr>
                <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="8360"/></w:tblGrid>
                <w:tr>
                    <w:tc><w:tcPr><w:tcW w:w="3000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                    <w:tc><w:tcPr><w:tcW w:w="3000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                </w:tr>
            </w:tbl>"#,
        );
        assert!(
            over_100[0] < 80.0 && over_100[1] > 380.0,
            "pct columns summing above 101% must defer to tblGrid, got {over_100:?}"
        );

        // 3. Consistent single-span columns summing to 100% (2000 + 3000 = 5000) contradicted by a
        //    spanning cell (gridSpan="2" tcW="4000 pct") must fail the spanning-sum check and defer to tblGrid.
        let span_mismatch = layout_custom(
            r#"<w:tbl>
                <w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr>
                <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="8360"/></w:tblGrid>
                <w:tr>
                    <w:tc><w:tcPr><w:tcW w:w="2000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>
                    <w:tc><w:tcPr><w:tcW w:w="3000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>
                </w:tr>
                <w:tr>
                    <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:tcW w:w="4000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>Span</w:t></w:r></w:p></w:tc>
                </w:tr>
            </w:tbl>"#,
        );
        assert!(
            span_mismatch[0] < 80.0 && span_mismatch[1] > 380.0,
            "spanning cell pct disagreeing with constituent column sum must defer to tblGrid, got {span_mismatch:?}"
        );
    }

    #[test]
    fn fx573_nested_cell_floats_filter_autofit_and_placements() {
        let mut fm = oxml_layout::FontManager::new_deterministic().unwrap();
        let styles = rdocx_oxml::styles::CT_Styles::default();
        let empty_images = std::collections::HashMap::new();
        let media = crate::input::MediaRegistry::new(&empty_images);
        let mut num_state = crate::style_resolver::NumberingState::new();
        let mut diagnostics = Vec::new();
        let mut layout_tbl = |xml: &str, avail: f64| {
            let full = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{xml}</w:body></w:document>"#
            );
            let doc = rdocx_oxml::document::CT_Document::from_xml(full.as_bytes()).unwrap();
            let input = crate::LayoutInput {
                sequence_snapshot: None,
                document: doc.clone(),
                styles: styles.clone(),
                numbering: None,
                headers: std::collections::HashMap::new(),
                footers: std::collections::HashMap::new(),
                story_part_names: std::collections::HashMap::new(),
                story_bodies: std::collections::HashMap::new(),
                images: std::collections::HashMap::new(),
                charts: std::collections::HashMap::new(),
                chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
                chart_color_map: oxml_drawing::color::ColorMap::default(),
                core_properties: None,
                hyperlink_urls: std::collections::HashMap::new(),
                footnotes: None,
                endnotes: None,
                theme: None,
                fonts: Vec::new(),
                embedded_fonts: Vec::new(),
                revision_view: RevisionView::Accepted,
                revision_style: crate::input::RevisionStyle::Plain,
                automatic_hyphenation: false,
                default_tab_stop: None,
                clamp_tabs_past_margin: true,
                wp_justification: false,
                legacy_table_positioning: false,
                modern_footnote_layout: true,
                footnote_layout_like_word8: false,
                mirror_margins: false,
                gutter_at_top: false,
                do_not_use_html_paragraph_auto_spacing: false,
                do_not_expand_shift_return: false,
                display_background_shape: false,
                do_not_use_indent_as_numbering_tab_stop: false,
                allow_space_of_same_style_in_table: false,
                split_pg_break_and_para_mark: false,
                diagram_drawings: std::collections::HashMap::new(),
                basic_block_diagram_layouts: Default::default(),
                math_properties: None,
                note_defaults: [None, None],
            };
            let rdocx_oxml::document::BodyContent::Table(tbl) = doc.body.content[0].as_ref() else {
                panic!("expected table");
            };
            layout_table(
                tbl,
                avail,
                &styles,
                &input,
                &media,
                &mut fm,
                &mut num_state,
                &mut diagnostics,
                None,
            )
            .unwrap()
        };

        // 1. Nested float retention filter: vertAnchor="text" with default/text horzAnchor
        //    retains floating, while vertAnchor="page" and vertAnchor="margin" stay non-floating.
        let filtered = layout_tbl(
            r#"<w:tbl>
                <w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr>
                <w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>
                <w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>
                    <w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" w:tblpXSpec="left"/><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>T</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                    <w:tbl><w:tblPr><w:tblpPr w:vertAnchor="page" w:horzAnchor="page" w:tblpX="100" w:tblpY="100"/><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>P</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                    <w:tbl><w:tblPr><w:tblpPr w:vertAnchor="margin" w:tblpXSpec="right"/><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>M</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                    <w:p/>
                </w:tc></w:tr>
            </w:tbl>"#,
            468.0,
        );
        let nested_flags: Vec<bool> = filtered.rows[0].cells[0]
            .blocks
            .iter()
            .filter_map(|b| match b {
                CellBlock::Table(t) => Some(t.floating.is_some()),
                _ => None,
            })
            .collect();
        assert_eq!(
            nested_flags,
            vec![true, false, false],
            "only vertAnchor=text column-anchored nested tables may retain floating"
        );

        // 2. Autofit parent table measures combined side-by-side nested floating band width
        //    (200pt left + 200pt right => >= 400pt) so nested floats stay side by side.
        let autofit = layout_tbl(
            r#"<w:tbl>
                <w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/></w:tblPr>
                <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
                <w:tr><w:tc>
                    <w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text"/><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="1000" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>L</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                    <w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" w:tblpXSpec="right"/><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="1000" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>R</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                    <w:p/>
                </w:tc></w:tr>
            </w:tbl>"#,
            468.0,
        );
        assert!(
            autofit.col_widths[0] >= 400.0,
            "autofit column must accommodate combined side-by-side nested floats (>=400pt), got {:.2}",
            autofit.col_widths[0]
        );
        let cell = &autofit.rows[0].cells[0];
        let inner_w = (cell.width - cell.margin_left - cell.margin_right).max(0.0);
        let (placements, total_h) = cell_block_placements(&cell.blocks, inner_w);
        assert!((placements[0].1 - placements[1].1).abs() < 0.01);
        assert!(placements[1].0 >= placements[0].0 + 199.0);
        assert!(
            total_h < 60.0,
            "side-by-side 50pt nested floats must share height (~50pt), got {:.2}",
            total_h
        );

        // 3. D2 regression: positive tblpX (9pt) + 200pt nested float paired with a 200pt
        //    right-aligned nested float must require >= 409pt so autofit does not shrink
        //    the parent column and force stacking.
        let offset_pair = layout_tbl(
            r#"<w:tbl>
                <w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/></w:tblPr>
                <w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
                <w:tr><w:tc>
                    <w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" w:tblpX="180"/><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="1000" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>O</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                    <w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" w:tblpXSpec="right"/><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="1000" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>R</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                    <w:p/>
                </w:tc></w:tr>
            </w:tbl>"#,
            468.0,
        );
        assert!(
            offset_pair.col_widths[0] >= 409.0,
            "autofit column must include positive tblpX + right_w (>=409pt), got {:.2}",
            offset_pair.col_widths[0]
        );
    }

    #[test]
    fn fx574_zero_height_floating_nested_table_preserves_trailing_anchor_paragraph() {
        let mut fm = FontManager::new_deterministic().unwrap();
        let styles = rdocx_oxml::styles::CT_Styles::default();
        let empty_images = std::collections::HashMap::new();
        let media = crate::input::MediaRegistry::new(&empty_images);
        let mut num_state = crate::style_resolver::NumberingState::new();
        let mut diagnostics = Vec::new();

        let mut row_height = |inner_tbl_xml: &str| -> f64 {
            let full = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
                    <w:tbl>
                        <w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>
                        <w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>
                        <w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/><w:hideMark/></w:tcPr>{inner_tbl_xml}<w:p/></w:tc></w:tr>
                    </w:tbl>
                </w:body></w:document>"#
            );
            let doc = rdocx_oxml::document::CT_Document::from_xml(full.as_bytes()).unwrap();
            let input = crate::LayoutInput {
                sequence_snapshot: None,
                document: doc.clone(),
                styles: styles.clone(),
                numbering: None,
                headers: std::collections::HashMap::new(),
                footers: std::collections::HashMap::new(),
                story_part_names: std::collections::HashMap::new(),
                story_bodies: std::collections::HashMap::new(),
                images: std::collections::HashMap::new(),
                charts: std::collections::HashMap::new(),
                chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
                chart_color_map: oxml_drawing::color::ColorMap::default(),
                core_properties: None,
                hyperlink_urls: std::collections::HashMap::new(),
                footnotes: None,
                endnotes: None,
                theme: None,
                fonts: Vec::new(),
                embedded_fonts: Vec::new(),
                revision_view: RevisionView::Accepted,
                revision_style: crate::input::RevisionStyle::Plain,
                automatic_hyphenation: false,
                default_tab_stop: None,
                clamp_tabs_past_margin: true,
                wp_justification: false,
                legacy_table_positioning: false,
                modern_footnote_layout: true,
                footnote_layout_like_word8: false,
                mirror_margins: false,
                gutter_at_top: false,
                do_not_use_html_paragraph_auto_spacing: false,
                do_not_expand_shift_return: false,
                display_background_shape: false,
                do_not_use_indent_as_numbering_tab_stop: false,
                allow_space_of_same_style_in_table: false,
                split_pg_break_and_para_mark: false,
                diagram_drawings: std::collections::HashMap::new(),
                basic_block_diagram_layouts: Default::default(),
                math_properties: None,
                note_defaults: [None, None],
            };
            let rdocx_oxml::document::BodyContent::Table(tbl) = &*doc.body.content[0] else {
                panic!("expected table");
            };
            let laid = layout_table(
                tbl,
                468.0,
                &styles,
                &input,
                &media,
                &mut fm,
                &mut num_state,
                &mut diagnostics,
                None,
            )
            .unwrap();
            laid.rows[0].height
        };

        // 1. Zero-height floating nested table + trailing empty <w:p> + <w:hideMark/> keeps 1 line height.
        let zero_float_h = row_height(
            r#"<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/><w:hideMark/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#,
        );
        assert!(
            zero_float_h >= 10.0,
            "zero-height floating nested table must preserve trailing anchor paragraph line height, got {zero_float_h:.2}"
        );

        // 2. Negative control: non-floating zero-height nested table still suppresses trailing empty <w:p>.
        let non_float_h = row_height(
            r#"<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/><w:hideMark/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#,
        );
        assert!(
            non_float_h < 1.0,
            "non-floating nested table must still suppress trailing empty paragraph, got {non_float_h:.2}"
        );

        // 3. Negative control: non-zero-height floating nested table (50pt) still suppresses trailing empty <w:p>.
        let nonzero_float_h = row_height(
            r#"<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="1000" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>H</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
        );
        assert!(
            (nonzero_float_h - 50.0).abs() < 1.0,
            "non-zero-height floating nested table must not add trailing paragraph height below float, got {nonzero_float_h:.2}"
        );

        // 4. D4: Side-by-side band combining a 50pt float and a 0pt float suppresses the trailing
        //    empty paragraph regardless of sibling order.
        let tall_left = r#"<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text"/><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="1000" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>L</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
        let zero_right = r#"<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" w:tblpXSpec="right"/><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/><w:hideMark/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#;
        let band_tall_then_zero = row_height(&format!("{tall_left}{zero_right}"));
        let band_zero_then_tall = row_height(&format!("{zero_right}{tall_left}"));
        assert!(
            (band_tall_then_zero - 50.0).abs() < 1.0 && (band_zero_then_tall - 50.0).abs() < 1.0,
            "mixed 50pt + 0pt side-by-side float band must suppress trailing paragraph in both orders, got {band_tall_then_zero:.2} vs {band_zero_then_tall:.2}"
        );
    }

    #[test]
    fn fx577_overlapping_vmerge_sorts_by_last_row_and_accounts_for_interior_border_bands() {
        let word = rdocx_oxml::namespace::W_NS;
        let styles = CT_Styles::from_xml(
            format!(
                r#"<w:styles xmlns:w="{word}">
                    <w:docDefaults>
                        <w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault>
                        <w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>
                    </w:docDefaults>
                    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
                </w:styles>"#
            )
            .as_bytes(),
        )
        .unwrap();

        // Overlapping vMerge: Col 0 spans rows 0..=2 (4 lines), Col 1 spans rows 0..=1 (4 lines),
        // Col 2 has single-line cells, with 1.5 pt (sz="12") horizontal borders.
        let xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr>
                        <w:tblW w:w="9000" w:type="dxa"/>
                        <w:tblBorders>
                            <w:top w:val="single" w:sz="12" w:color="000000"/>
                            <w:bottom w:val="single" w:sz="12" w:color="000000"/>
                            <w:insideH w:val="single" w:sz="12" w:color="000000"/>
                        </w:tblBorders>
                    </w:tblPr>
                    <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>C0_L1</w:t></w:r></w:p><w:p><w:r><w:t>C0_L2</w:t></w:r></w:p><w:p><w:r><w:t>C0_L3</w:t></w:r></w:p><w:p><w:r><w:t>C0_L4</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>C1_L1</w:t></w:r></w:p><w:p><w:r><w:t>C1_L2</w:t></w:r></w:p><w:p><w:r><w:t>C1_L3</w:t></w:r></w:p><w:p><w:r><w:t>C1_L4</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>R0C2</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>R1C2</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>R2C1</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>R2C2</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl) = doc.body.content[0].as_ref() else {
            panic!("expected table");
        };
        let block = layout_with_styles(tbl, 468.0, &styles);
        assert_eq!(block.rows.len(), 3);
        let one_line = block.rows[0].height - 1.5; // minus top 1.5pt border band
        // Row 2 must stay at 1 line + insideH(1.5) + bottom(1.5) with ZERO phantom growth from Col 0.
        assert!(
            (block.rows[2].height - (one_line + 3.0)).abs() < 0.1,
            "row 2 must stay at 1 line + 3pt borders ({}), got {}",
            one_line + 3.0,
            block.rows[2].height
        );
        // Combined rows 0..=1 minus top border band (1.5) must equal 4 lines exactly (no 1.5pt insideH double-count).
        let span_01_inner = block.rows[0].height + block.rows[1].height - 1.5;
        assert!(
            (span_01_inner - 4.0 * one_line).abs() < 0.1,
            "vMerge 0..=1 inner height must equal 4 lines ({}) without insideH double-count, got {}",
            4.0 * one_line,
            span_01_inner
        );

        // Negative control: exact row 1 does not add an interior band, so row 0 grows to cover full required height.
        let exact_xml = xml.replace(
            "<w:tr>\n                        <w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/><w:vMerge/></w:tcPr><w:p/></w:tc>",
            "<w:tr><w:trPr><w:trHeight w:val=\"300\" w:hRule=\"exact\"/></w:trPr>\n                        <w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/><w:vMerge/></w:tcPr><w:p/></w:tc>",
        );
        let exact_doc = rdocx_oxml::document::CT_Document::from_xml(exact_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(exact_tbl) =
            exact_doc.body.content[0].as_ref()
        else {
            panic!("expected exact table");
        };
        let exact_block = layout_with_styles(exact_tbl, 468.0, &styles);
        assert!(
            (exact_block.rows[1].height - 15.0).abs() < 0.05,
            "exact row 1 must stay 15pt, got {}",
            exact_block.rows[1].height
        );
        let exact_span_01_inner = exact_block.rows[0].height + exact_block.rows[1].height - 1.5;
        assert!(
            exact_span_01_inner >= 4.0 * one_line - 0.1,
            "vMerge with exact row 1 must not clip content due to phantom interior band credit: got {} vs {}",
            exact_span_01_inner,
            4.0 * one_line
        );

        // D3 regression control: overlapping vMerge where row 1 has `atLeast` height and
        // non-zero vertical cell margins (`row_v_margins > 0`) so row 1 is grown by Col 1
        // (`0..=1`) before Col 0 (`0..=2`, taller at 6 lines) evaluates `interior_bands`.
        let at_least_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr>
                        <w:tblW w:w="9000" w:type="dxa"/>
                        <w:tblCellMar><w:top w:w="10" w:type="dxa"/><w:bottom w:w="10" w:type="dxa"/></w:tblCellMar>
                        <w:tblBorders>
                            <w:top w:val="single" w:sz="16" w:color="000000"/>
                            <w:bottom w:val="single" w:sz="16" w:color="000000"/>
                            <w:insideH w:val="single" w:sz="16" w:color="000000"/>
                        </w:tblBorders>
                    </w:tblPr>
                    <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>A1</w:t></w:r></w:p><w:p><w:r><w:t>A2</w:t></w:r></w:p><w:p><w:r><w:t>A3</w:t></w:r></w:p><w:p><w:r><w:t>A4</w:t></w:r></w:p><w:p><w:r><w:t>A5</w:t></w:r></w:p><w:p><w:r><w:t>A6</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>B1</w:t></w:r></w:p><w:p><w:r><w:t>B2</w:t></w:r></w:p><w:p><w:r><w:t>B3</w:t></w:r></w:p><w:p><w:r><w:t>B4</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>R0C2</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:trPr><w:trHeight w:val="200" w:hRule="atLeast"/></w:trPr>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>R1C2</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>R2C1</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>R2C2</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let at_least_doc =
            rdocx_oxml::document::CT_Document::from_xml(at_least_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(at_least_tbl) =
            at_least_doc.body.content[0].as_ref()
        else {
            panic!("expected atLeast table");
        };
        let at_least_block = layout_with_styles(at_least_tbl, 468.0, &styles);
        // Combined rows 0..=2 minus outer top(2pt) and bottom(2pt) bands must equal
        // Col 0's exact 6 lines + 1pt cell vertical margins without double-counting row 1's 2pt insideH band.
        let total_inner = at_least_block.rows.iter().map(|r| r.height).sum::<f64>() - 4.0;
        let expected_c0 = 6.0 * one_line + 1.0;
        assert!(
            (total_inner - expected_c0).abs() < 0.15,
            "overlapping vMerge over grown atLeast row must not double-count row 1 insideH band: got {total_inner:.3} vs expected {expected_c0:.3}"
        );
    }

    #[test]
    fn fx583_autofit_grid_span_proportional_maxima_distribution() {
        let styles = rdocx_oxml::styles::CT_Styles::default();
        let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        // 1. Wide unbreakable gridSpan=2 banner over narrow "ID" + wide description
        //    distributes deficit proportionally to natural maxima instead of equal split.
        let xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr>
                        <w:tblW w:w="0" w:type="auto"/>
                        <w:tblLayout w:type="autofit"/>
                    </w:tblPr>
                    <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>BANNER_WIDE_TEXT_SPANNING_BOTH_COLUMNS_LONG_HEADER_LABEL</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>ID</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Much longer description column text that needs wider space</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let doc = rdocx_oxml::document::CT_Document::from_xml(xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(tbl) = doc.body.content[0].as_ref() else {
            panic!("expected table");
        };
        let block = layout_with_styles(tbl, 468.0, &styles);
        assert_eq!(block.col_widths.len(), 2);
        assert!(
            block.col_widths[0] < 60.0 && block.col_widths[1] > 300.0,
            "proportional maxima weighting must keep narrow ID column compact instead of equal split: {:?}",
            block.col_widths
        );

        // 2. When spanned columns have zero single-column maxima, fallback splits equally.
        let equal_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr>
                        <w:tblW w:w="0" w:type="auto"/>
                        <w:tblLayout w:type="autofit"/>
                    </w:tblPr>
                    <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>ONLY_SPANNED_BANNER_CONTENT</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:p/></w:tc>
                        <w:tc><w:p/></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let equal_doc = rdocx_oxml::document::CT_Document::from_xml(equal_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(equal_tbl) =
            equal_doc.body.content[0].as_ref()
        else {
            panic!("expected table");
        };
        let equal_block = layout_with_styles(equal_tbl, 468.0, &styles);
        assert!(
            (equal_block.col_widths[0] - equal_block.col_widths[1]).abs() < 0.01,
            "zero-maxima fallback must still split equally: {:?}",
            equal_block.col_widths
        );
    }

    #[test]
    fn fx585_auto_tblw_autofit_and_tracked_table_revisions() {
        let word = rdocx_oxml::namespace::W_NS;
        let styles = rdocx_oxml::styles::CT_Styles::default();

        // 1. W2: tblW="auto" + absent tblLayout + no dxa tcW autofits dummy 100pt grid
        //    to content width (matching Mac Word control TABLE_C_AUTO_GRIDSPAN), while
        //    explicit dxa tcW stays on declared grid.
        let auto_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>
                    <w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>WIDE_SPANNING_HEADER_LABEL_TEXT</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:p><w:r><w:t>ID</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>Long auto-fitted description column text that expands well past fifty points</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let auto_doc = rdocx_oxml::document::CT_Document::from_xml(auto_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(auto_tbl) = auto_doc.body.content[0].as_ref()
        else {
            panic!("expected table");
        };
        let auto_block = layout_with_styles(auto_tbl, 468.0, &styles);
        assert!(
            auto_block.col_widths[0] < 45.0 && auto_block.col_widths[1] > 280.0,
            "tblW=auto absent-tblLayout without dxa tcW must autofit to content: {:?}",
            auto_block.col_widths
        );

        // 2. W3b: Tracked tblW="pct" retries live-only rows when a deleted row carries
        //    conflicting old pct widths.
        let pct_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr>
                    <w:tblGrid><w:gridCol w:w="5000"/><w:gridCol w:w="5000"/></w:tblGrid>
                    <w:tr>
                        <w:trPr><w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:trPr>
                        <w:tc><w:tcPr><w:tcW w:w="2500" w:type="pct"/></w:tcPr><w:p><w:r><w:t>Old1</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="2500" w:type="pct"/></w:tcPr><w:p><w:r><w:t>Old2</w:t></w:r></w:p></w:tc>
                    </w:tr>
                    <w:tr>
                        <w:tc><w:tcPr><w:tcW w:w="1000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>Live1</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="4000" w:type="pct"/></w:tcPr><w:p><w:r><w:t>Live2</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let pct_doc = rdocx_oxml::document::CT_Document::from_xml(pct_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(pct_tbl) = pct_doc.body.content[0].as_ref()
        else {
            panic!("expected pct table");
        };
        let pct_rows: Vec<_> = pct_tbl
            .rows
            .iter()
            .enumerate()
            .map(|(i, row)| (row, vec![i]))
            .collect();
        let tracked_pct = compute_column_widths(
            pct_tbl.grid.as_ref(),
            500.0,
            pct_tbl,
            &pct_rows,
            Some("pct"),
            RevisionView::Tracked,
        );
        assert!(
            (tracked_pct[0] - 100.0).abs() < 0.5 && (tracked_pct[1] - 400.0).abs() < 0.5,
            "Tracked pct inference must fall back to live rows when deleted row conflicts: {tracked_pct:?}"
        );

        // 3. W3c: Empty active tblGrid with hist.len() < max_row_cols retains
        //    hist_grid_fallback in Tracked view (col 0/1 from hist, col 2 from tcW),
        //    and tblPrExChange emits a row revision change bar.
        let grid_ex_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr>
                    <w:tblGrid>
                        <w:tblGridChange w:id="2"><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="4000"/></w:tblGrid></w:tblGridChange>
                    </w:tblGrid>
                    <w:tr>
                        <w:tblPrEx><w:tblPrExChange w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"><w:tblPrEx/></w:tblPrExChange></w:tblPrEx>
                        <w:tc><w:p><w:r><w:t>C1</w:t></w:r></w:p></w:tc>
                        <w:tc><w:p><w:r><w:t>C2</w:t></w:r></w:p></w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:cellIns w:id="4" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:tcPr><w:p><w:r><w:t>C3</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let grid_ex_doc =
            rdocx_oxml::document::CT_Document::from_xml(grid_ex_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(grid_ex_tbl) =
            grid_ex_doc.body.content[0].as_ref()
        else {
            panic!("expected grid_ex table");
        };
        assert!(
            grid_ex_tbl.rows[0].has_tbl_pr_ex_change(),
            "CT_Row::has_tbl_pr_ex_change must detect w:tblPrExChange"
        );
        let input = LayoutInput {
            sequence_snapshot: None,
            revision_view: RevisionView::Tracked,
            revision_style: crate::input::RevisionStyle::WordAuthors,
            automatic_hyphenation: false,
            mirror_margins: false,
            gutter_at_top: false,
            do_not_use_html_paragraph_auto_spacing: false,
            do_not_expand_shift_return: false,
            display_background_shape: false,
            do_not_use_indent_as_numbering_tab_stop: false,
            allow_space_of_same_style_in_table: false,
            split_pg_break_and_para_mark: false,
            diagram_drawings: std::collections::HashMap::new(),
            basic_block_diagram_layouts: Default::default(),
            default_tab_stop: None,
            clamp_tabs_past_margin: false,
            wp_justification: false,
            legacy_table_positioning: false,
            modern_footnote_layout: false,
            footnote_layout_like_word8: false,
            math_properties: None,
            note_defaults: [None, None],
            document: grid_ex_doc,
            styles: styles.clone(),
            numbering: None,
            headers: std::collections::HashMap::new(),
            footers: std::collections::HashMap::new(),
            story_part_names: std::collections::HashMap::new(),
            story_bodies: std::collections::HashMap::new(),
            images: std::collections::HashMap::new(),
            charts: std::collections::HashMap::new(),
            chart_theme: oxml_drawing::theme::CT_OfficeStyleSheet::office_default(),
            chart_color_map: oxml_drawing::color::ColorMap::default(),
            core_properties: None,
            hyperlink_urls: std::collections::HashMap::new(),
            footnotes: None,
            endnotes: None,
            theme: None,
            fonts: Vec::new(),
            embedded_fonts: Vec::new(),
        };
        let empty_images = std::collections::HashMap::new();
        let media = crate::input::MediaRegistry::new(&empty_images);
        let mut fm = oxml_layout::FontManager::new_deterministic().unwrap();
        let mut num = crate::style_resolver::NumberingState::new();
        let mut diags = Vec::new();
        let rdocx_oxml::document::BodyContent::Table(grid_ex_tbl) =
            input.document.body.content[0].as_ref()
        else {
            panic!("expected grid_ex table");
        };
        let (tbl_block, sem) = layout_table_with_provenance(
            grid_ex_tbl,
            468.0,
            None,
            &styles,
            &input,
            &media,
            &mut fm,
            &mut num,
            &mut diags,
            None,
            &crate::WordStory::Document,
            &[0],
            None,
        )
        .unwrap();
        assert_eq!(tbl_block.col_widths.len(), 3);
        assert!(
            (tbl_block.col_widths[0] - 100.0).abs() < 0.5
                && (tbl_block.col_widths[1] - 200.0).abs() < 0.5
                && (tbl_block.col_widths[2] - 150.0).abs() < 0.5,
            "empty active tblGrid with hist.len()<max_row_cols must preserve hist_grid_fallback (100/200/150): {:?}",
            tbl_block.col_widths
        );
        assert!(
            sem.rows[0].has_revision_bar,
            "row with w:tblPrExChange must emit tracked row change bar"
        );

        // 4. W3c autofit aligned hist_grid_widths: inserted empty column 0 ahead of
        //    empty deleted column 1 and live column 2 aligns hist[0]=200pt onto
        //    deleted column 1 rather than flat-indexing hist[0] onto inserted column 0.
        let aligned_autofit_xml = format!(
            r#"<w:document xmlns:w="{word}"><w:body>
                <w:tbl>
                    <w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/></w:tblPr>
                    <w:tblGrid>
                        <w:gridCol w:w="1200"/><w:gridCol w:w="1600"/>
                        <w:tblGridChange w:id="5"><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="1600"/></w:tblGrid></w:tblGridChange>
                    </w:tblGrid>
                    <w:tr>
                        <w:tc><w:tcPr><w:cellIns w:id="6" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:tcPr><w:cellDel w:id="7" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:p><w:r><w:t>Live</w:t></w:r></w:p></w:tc>
                    </w:tr>
                </w:tbl>
            </w:body></w:document>"#
        );
        let aligned_doc =
            rdocx_oxml::document::CT_Document::from_xml(aligned_autofit_xml.as_bytes()).unwrap();
        let rdocx_oxml::document::BodyContent::Table(aligned_tbl) =
            aligned_doc.body.content[0].as_ref()
        else {
            panic!("expected aligned autofit table");
        };
        let aligned_block =
            layout_with_styles_and_view(aligned_tbl, 468.0, &styles, RevisionView::Tracked);
        assert_eq!(aligned_block.col_widths.len(), 3);
        assert!(
            aligned_block.col_widths[1] > aligned_block.col_widths[0] + 100.0
                && aligned_block.col_widths[1] > 180.0,
            "aligned autofit hist_grid_widths must assign 200pt historical width to deleted col 1 rather than inserted col 0: {:?}",
            aligned_block.col_widths
        );
    }
}
