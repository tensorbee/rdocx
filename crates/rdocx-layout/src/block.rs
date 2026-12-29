//! Block-level layout: paragraphs and tables as positioned blocks.

use crate::table::TableBlock;
use oxml_layout::{
    Align, Color, FontMetrics, GroupElement, InlineItem, LayoutError, LayoutLine, LineBreakParams,
    MediaId, PositionedElement, SourceNodeId, StructureId, TextDirection,
};
use rdocx_oxml::borders::CT_PBdr;
use rdocx_oxml::drawing::{
    AnchorAlignH, AnchorAlignV, ST_RelativeFromH, ST_RelativeFromV, WrapTextSide, WrapType,
};
use std::ops::Deref;
use std::sync::Arc;

/// A floating drawing anchored to a paragraph.
///
/// Offsets are kept in points alongside the frame they are measured from. A
/// `wp:anchor` offset is meaningless on its own: the same number means a
/// different place depending on whether it is relative to the page, the
/// margin, the text column or the paragraph.
#[derive(Debug, Clone)]
pub struct AnchoredDrawing {
    /// Rotation of a modeled shape around its own physical center.
    pub rotation_degrees: f64,
    /// Horizontal mirror flip around the drawing center (`a:xfrm/@flipH` or VML `flip:x`).
    pub flip_h: bool,
    /// Vertical mirror flip around the drawing center (`a:xfrm/@flipV` or VML `flip:y`).
    pub flip_v: bool,
    /// Render underneath the text rather than on top of it.
    pub behind_doc: bool,
    /// Whether an anchor inside a table cell lays out relative to that cell
    /// (`wp:anchor/@layoutInCell`: `"1"`/`"true"` -> `true`, `"0"`/`"false"` or
    /// omitted in XML -> `false`).
    pub layout_in_cell: bool,
    /// Frame the horizontal offset is measured from.
    pub rel_h: ST_RelativeFromH,
    /// Horizontal offset in points.
    pub off_h: f64,
    /// Frame the vertical offset is measured from.
    pub rel_v: ST_RelativeFromV,
    /// Vertical offset in points.
    pub off_v: f64,
    /// Width in points.
    pub width: f64,
    /// Height in points.
    pub height: f64,
    /// How text flows around the drawing.
    pub wrap: WrapType,
    /// Horizontal side(s) on which text may wrap (`@wrapText`).
    pub wrap_text: WrapTextSide,
    /// Space kept between the drawing and the text wrapping around it, in
    /// points.
    pub dist_top: f64,
    pub dist_bottom: f64,
    pub dist_left: f64,
    pub dist_right: f64,
    /// Horizontal alignment, used instead of the offset when present.
    pub align_h: Option<AnchorAlignH>,
    /// Optional `wp14:pctPosHOffset` in 1/1000th percent (`100_000 = 100%`) of
    /// the horizontal reference frame.
    pub pos_h_pct: Option<i32>,
    /// Vertical alignment, used instead of the offset when present.
    pub align_v: Option<AnchorAlignV>,
    /// Optional `wp14:pctPosVOffset` in 1/1000th percent (`100_000 = 100%`) of
    /// the vertical reference frame.
    pub pos_v_pct: Option<i32>,
    /// What the drawing actually holds.
    pub content: AnchoredContent,
    /// Source description for an informative drawing.
    pub alternate_text: Option<String>,
    /// Logical figure node allocated before pagination.
    pub structure_id: Option<StructureId>,
    /// Zero-based `<w:br w:type="page"/>` fragment index within the owning
    /// paragraph so split-paragraph drawings anchor to their own page.
    pub(crate) page_break_group: usize,
    /// Vertical offset in points from the owning paragraph fragment's top to
    /// the anchoring line box, used for `ST_RelativeFromV::Line`.
    pub(crate) anchor_line_y: f64,
    /// Projected visible character offset within `page_break_group`, retained
    /// so wrap reflow and split fragments can recompute `anchor_line_y`.
    pub(crate) anchor_char_offset: usize,
    /// Optional normalized `(x / 21600, y / 21600)` wrap contour polygon from
    /// `<wp:wrapPolygon>` for `WrapType::Tight` and `WrapType::Through`.
    pub(crate) wrap_polygon: Option<Arc<[(f64, f64)]>>,
    /// DrawingML z-order (`wp:anchor/@relativeHeight`) used to stably sort
    /// behind-doc and in-front anchored drawings on each page.
    pub(crate) relative_height: u32,
}

/// Resolve the vertical offset in points from the start of `break_group` to the
/// line box containing `char_offset`, incorporating optional `line_gaps` and
/// skipping synthetic list-suffix tabs immediately following a list marker.
pub(crate) fn resolve_anchor_line_y(
    lines: &[LayoutLine],
    line_gaps: &[f64],
    break_group: usize,
    char_offset: usize,
) -> f64 {
    let mut current_group = 0usize;
    let mut group_y = 0.0f64;
    let mut group_chars = 0usize;
    let mut last_y_in_group = 0.0f64;
    for (line_idx, line) in lines.iter().enumerate() {
        if current_group == break_group {
            group_y += line_gaps.get(line_idx).copied().unwrap_or(0.0);
            last_y_in_group = group_y;
            let mut line_chars = 0usize;
            let mut after_marker = false;
            for item in &line.items {
                match item {
                    oxml_layout::LineItem::Marker(_) => {
                        after_marker = true;
                    }
                    oxml_layout::LineItem::Tab { .. } => {
                        if after_marker {
                            after_marker = false;
                        } else {
                            line_chars += 1;
                        }
                    }
                    oxml_layout::LineItem::Text(seg) => {
                        after_marker = false;
                        line_chars += seg.text.chars().count();
                    }
                    oxml_layout::LineItem::MultilingualText(seg) => {
                        after_marker = false;
                        line_chars += seg.text().chars().count();
                    }
                    _ => {
                        after_marker = false;
                    }
                }
            }
            if matches!(
                line.forced_break_after,
                Some(
                    oxml_layout::ForcedBreakKind::Line
                        | oxml_layout::ForcedBreakKind::LineClear(_)
                        | oxml_layout::ForcedBreakKind::Column
                )
            ) {
                line_chars += 1;
            }
            if char_offset < group_chars + line_chars {
                return group_y;
            }
            group_chars += line_chars;
            group_y += line.height;
        }
        if line.forced_break_after == Some(oxml_layout::ForcedBreakKind::Page) {
            if current_group == break_group {
                break;
            }
            current_group += 1;
            group_y = 0.0;
            group_chars = 0;
        }
    }
    last_y_in_group
}

/// Vertical text alignment inside a Word shape text box (`wps:bodyPr/@anchor`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum ShapeTextAnchor {
    #[default]
    Top,
    Center,
    Bottom,
}

impl ShapeTextAnchor {
    pub(crate) fn from_attr(value: Option<&str>) -> Self {
        match value {
            Some("ctr") => Self::Center,
            Some("b") => Self::Bottom,
            _ => Self::Top,
        }
    }
}

/// One evaluated subpath from `oxml-drawing` (either a named ECMA-376 preset
/// beyond the 4 fast-path shapes, a `roundRect` with custom adjust values, or
/// `<a:custGeom>`), in shape-local `(0..width, 0..height)` coordinates.
#[derive(Debug, Clone)]
pub struct ShapeSubpath {
    pub path: oxml_layout::Path,
    pub fill: bool,
    pub stroke: bool,
}

/// The drawable content of an anchored drawing.
#[derive(Debug, Clone)]
pub enum AnchoredContent {
    /// A picture resolved to its content-addressed shared media identity.
    Image { media_id: MediaId },
    /// A backend-neutral group rendered in child-local chart coordinates.
    Group(GroupElement),
    /// A shape: preset geometry, an optional fill, and optional text.
    ///
    /// The text arrives already laid out, because breaking it into lines needs
    /// a font manager and that only exists in the engine.
    Shape {
        /// Preset geometry we recognise.
        preset: ShapePreset,
        /// Evaluated custom or extended ECMA-376 preset subpaths in local
        /// `(0..width, 0..height)` coordinates. Empty for the 4 fast-path
        /// presets (`Rect`, default `RoundRect`, `Ellipse`, `Line`).
        custom_paths: Vec<ShapeSubpath>,
        /// Fill colour, or `None` for `a:noFill` and for fills we cannot
        /// resolve. An unfilled shape draws no body, only its text.
        fill: Option<Color>,
        /// Optional gradient fill resolved from `wps:spPr/a:gradFill` in
        /// shape-local `(0..width, 0..height)` coordinates.
        gradient_fill: Option<Box<oxml_layout::Paint>>,
        /// Optional embedded picture fill from `wps:spPr/a:blipFill` with its
        /// optional precomputed local cropped image rectangle.
        image_fill: Option<(MediaId, Option<oxml_layout::Rect>)>,
        /// Outline stroke colour and width in points from `a:ln`.
        stroke: Option<(Color, f64)>,
        /// Optional outline dash array in points from `a:ln/a:prstDash` or VML
        /// `v:stroke/@dashstyle`.
        stroke_dash: Option<Vec<f64>>,
        /// Optional line-start arrowhead from `a:ln/a:headEnd` or VML `startarrow`.
        head_end: Option<ShapeLineEnd>,
        /// Optional line-end arrowhead from `a:ln/a:tailEnd` or VML `endarrow`.
        tail_end: Option<ShapeLineEnd>,
        /// Optional outer drop shadow from `spPr/a:effectLst/a:outerShdw`.
        outer_shadow: Option<Box<oxml_layout::Effect>>,
        /// Text box insets in points (`[left, top, right, bottom]`) from
        /// `<wps:bodyPr>`.
        text_insets: [f64; 4],
        /// Vertical text alignment from `<wps:bodyPr/@anchor>`.
        text_anchor: ShapeTextAnchor,
        /// Optional text rotation in degrees from `<wps:bodyPr/@vert>` (`90.0`
        /// for `vert`/`eaVert`/`mongolianVert`/`wordArtVert`, `-90.0` for
        /// `vert270`).
        text_rotation: Option<f64>,
        /// Laid-out paragraphs of the shape's text box.
        text: Vec<ParagraphBlock>,
    },
}

/// Preset arrowhead geometry from `<a:headEnd>` / `<a:tailEnd>` or VML
/// `<v:stroke startarrow/endarrow>`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ShapeLineEndKind {
    Triangle,
    Stealth,
    Diamond,
    Oval,
    Arrow,
}

/// Resolved line-end arrowhead size multipliers relative to stroke width.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ShapeLineEnd {
    pub kind: ShapeLineEndKind,
    pub width_mult: f64,
    pub length_mult: f64,
}

impl ShapeLineEnd {
    pub(crate) fn from_oxml(end: &rdocx_oxml::drawing::CT_LineEnd) -> Option<Self> {
        let kind = match end.kind.to_ascii_lowercase().as_str() {
            "triangle" => ShapeLineEndKind::Triangle,
            "stealth" => ShapeLineEndKind::Stealth,
            "diamond" => ShapeLineEndKind::Diamond,
            "oval" => ShapeLineEndKind::Oval,
            "arrow" => ShapeLineEndKind::Arrow,
            _ => return None,
        };
        let size_mult = |s: Option<&str>| match s.map(str::to_ascii_lowercase).as_deref() {
            Some("sm") => 2.0,
            Some("lg") => 5.0,
            _ => 3.0,
        };
        Some(Self {
            kind,
            width_mult: size_mult(end.width.as_deref()),
            length_mult: size_mult(end.length.as_deref()),
        })
    }

    fn dimensions(self, stroke_width: f64) -> (f64, f64) {
        let unit = stroke_width.max(1.0);
        (unit * self.width_mult, unit * self.length_mult)
    }

    fn trim_distance(self, stroke_width: f64) -> f64 {
        let (_, len) = self.dimensions(stroke_width);
        match self.kind {
            ShapeLineEndKind::Triangle => len * 0.85,
            ShapeLineEndKind::Stealth => len * 0.65,
            ShapeLineEndKind::Diamond | ShapeLineEndKind::Oval | ShapeLineEndKind::Arrow => 0.0,
        }
    }
}

fn build_single_line_end_element(
    tip: oxml_layout::Point,
    dir: (f64, f64),
    end: ShapeLineEnd,
    color: Color,
    stroke_width: f64,
) -> oxml_layout::PositionedElement {
    use oxml_layout::{
        FillRule, LineCap, LineJoin, Paint, Path, PathCommand, PathElement, Point,
        PositionedElement, Stroke,
    };
    let (ux, uy) = dir;
    let (px, py) = (-uy, ux);
    let (w, len) = end.dimensions(stroke_width);
    let half_w = w * 0.5;
    let base = Point {
        x: tip.x - ux * len,
        y: tip.y - uy * len,
    };
    let left = Point {
        x: base.x + px * half_w,
        y: base.y + py * half_w,
    };
    let right = Point {
        x: base.x - px * half_w,
        y: base.y - py * half_w,
    };
    match end.kind {
        ShapeLineEndKind::Triangle => PositionedElement::Path(PathElement {
            path: Path {
                commands: vec![
                    PathCommand::MoveTo(tip),
                    PathCommand::LineTo(left),
                    PathCommand::LineTo(right),
                    PathCommand::Close,
                ],
                fill_rule: FillRule::NonZero,
            },
            fill: Some(Paint::Solid(color)),
            stroke: None,
        }),
        ShapeLineEndKind::Stealth => {
            let notch = Point {
                x: tip.x - ux * (len * 0.72),
                y: tip.y - uy * (len * 0.72),
            };
            PositionedElement::Path(PathElement {
                path: Path {
                    commands: vec![
                        PathCommand::MoveTo(tip),
                        PathCommand::LineTo(left),
                        PathCommand::LineTo(notch),
                        PathCommand::LineTo(right),
                        PathCommand::Close,
                    ],
                    fill_rule: FillRule::NonZero,
                },
                fill: Some(Paint::Solid(color)),
                stroke: None,
            })
        }
        ShapeLineEndKind::Diamond => {
            let half_l = len * 0.5;
            let front = Point {
                x: tip.x + ux * half_l,
                y: tip.y + uy * half_l,
            };
            let back = Point {
                x: tip.x - ux * half_l,
                y: tip.y - uy * half_l,
            };
            let side_l = Point {
                x: tip.x + px * half_w,
                y: tip.y + py * half_w,
            };
            let side_r = Point {
                x: tip.x - px * half_w,
                y: tip.y - py * half_w,
            };
            PositionedElement::Path(PathElement {
                path: Path {
                    commands: vec![
                        PathCommand::MoveTo(front),
                        PathCommand::LineTo(side_l),
                        PathCommand::LineTo(back),
                        PathCommand::LineTo(side_r),
                        PathCommand::Close,
                    ],
                    fill_rule: FillRule::NonZero,
                },
                fill: Some(Paint::Solid(color)),
                stroke: None,
            })
        }
        ShapeLineEndKind::Oval => {
            let rx = len * 0.5;
            let ry = half_w;
            let k = 0.552_284_749_830_793_6;
            let pt = |a: f64, b: f64| Point {
                x: tip.x + ux * a + px * b,
                y: tip.y + uy * a + py * b,
            };
            PositionedElement::Path(PathElement {
                path: Path {
                    commands: vec![
                        PathCommand::MoveTo(pt(rx, 0.0)),
                        PathCommand::CurveTo {
                            c1: pt(rx, ry * k),
                            c2: pt(rx * k, ry),
                            to: pt(0.0, ry),
                        },
                        PathCommand::CurveTo {
                            c1: pt(-rx * k, ry),
                            c2: pt(-rx, ry * k),
                            to: pt(-rx, 0.0),
                        },
                        PathCommand::CurveTo {
                            c1: pt(-rx, -ry * k),
                            c2: pt(-rx * k, -ry),
                            to: pt(0.0, -ry),
                        },
                        PathCommand::CurveTo {
                            c1: pt(rx * k, -ry),
                            c2: pt(rx, -ry * k),
                            to: pt(rx, 0.0),
                        },
                        PathCommand::Close,
                    ],
                    fill_rule: FillRule::NonZero,
                },
                fill: Some(Paint::Solid(color)),
                stroke: None,
            })
        }
        ShapeLineEndKind::Arrow => PositionedElement::Path(PathElement {
            path: Path {
                commands: vec![
                    PathCommand::MoveTo(left),
                    PathCommand::LineTo(tip),
                    PathCommand::LineTo(right),
                ],
                fill_rule: FillRule::NonZero,
            },
            fill: None,
            stroke: Some(Stroke {
                paint: Paint::Solid(color),
                width: stroke_width,
                cap: LineCap::Round,
                join: LineJoin::Miter,
                dash: None,
            }),
        }),
    }
}

/// Trim a line segment for filled arrowheads and build positioned arrowhead
/// markers for `head_end` (at `start`) and `tail_end` (at `end`).
pub(crate) fn build_line_end_elements(
    start: oxml_layout::Point,
    end: oxml_layout::Point,
    color: Color,
    stroke_width: f64,
    head_end: Option<ShapeLineEnd>,
    tail_end: Option<ShapeLineEnd>,
) -> (
    oxml_layout::Point,
    oxml_layout::Point,
    Vec<oxml_layout::PositionedElement>,
) {
    let dx = end.x - start.x;
    let dy = end.y - start.y;
    let dist = dx.hypot(dy);
    if !dist.is_finite() || dist <= 1e-4 || (head_end.is_none() && tail_end.is_none()) {
        return (start, end, Vec::new());
    }
    let ux = dx / dist;
    let uy = dy / dist;
    let mut adj_start = start;
    let mut adj_end = end;
    let mut markers = Vec::new();
    let head_trim = head_end.map_or(0.0, |e| e.trim_distance(stroke_width));
    let tail_trim = tail_end.map_or(0.0, |e| e.trim_distance(stroke_width));
    if head_trim + tail_trim < dist {
        adj_start.x += ux * head_trim;
        adj_start.y += uy * head_trim;
        adj_end.x -= ux * tail_trim;
        adj_end.y -= uy * tail_trim;
    }
    if let Some(head) = head_end {
        markers.push(build_single_line_end_element(
            start,
            (-ux, -uy),
            head,
            color,
            stroke_width,
        ));
    }
    if let Some(tail) = tail_end {
        markers.push(build_single_line_end_element(
            end,
            (ux, uy),
            tail,
            color,
            stroke_width,
        ));
    }
    (adj_start, adj_end, markers)
}

/// Trim an open `Path` for filled arrowheads and build oriented arrowhead
/// markers at its start and end (e.g., bent/curved connectors or open
/// `<a:custGeom>` subpaths).
pub(crate) fn build_open_path_end_elements(
    path: &oxml_layout::Path,
    color: Color,
    stroke_width: f64,
    head_end: Option<ShapeLineEnd>,
    tail_end: Option<ShapeLineEnd>,
) -> (oxml_layout::Path, Vec<oxml_layout::PositionedElement>) {
    use oxml_layout::PathCommand;
    if (head_end.is_none() && tail_end.is_none())
        || path.commands.len() < 2
        || matches!(path.commands.last(), Some(PathCommand::Close))
    {
        return (path.clone(), Vec::new());
    }
    let mut trimmed = path.clone();
    let mut markers = Vec::new();

    // Locate the first non-degenerate outgoing segment from the initial MoveTo.
    let mut head_seg: Option<(usize, oxml_layout::Point, oxml_layout::Point, f64, bool)> = None;
    if let PathCommand::MoveTo(p0) = trimmed.commands[0] {
        for (idx, cmd) in trimmed.commands.iter().enumerate().skip(1) {
            match *cmd {
                PathCommand::LineTo(p1) => {
                    let dist = (p1.x - p0.x).hypot(p1.y - p0.y);
                    if dist > 1e-4 {
                        head_seg = Some((idx, p0, p1, dist, true));
                        break;
                    }
                }
                PathCommand::CurveTo { c1, c2, to } => {
                    let target = if (c1.x - p0.x).hypot(c1.y - p0.y) > 1e-4 {
                        c1
                    } else if (c2.x - p0.x).hypot(c2.y - p0.y) > 1e-4 {
                        c2
                    } else {
                        to
                    };
                    let dist = (target.x - p0.x).hypot(target.y - p0.y);
                    if dist > 1e-4 {
                        head_seg = Some((idx, p0, target, dist, false));
                        break;
                    }
                }
                PathCommand::MoveTo(_) | PathCommand::Close => break,
            }
        }
    }

    // Locate the last non-degenerate incoming segment along the path.
    let mut prev_pt = None;
    let mut tail_seg: Option<(usize, oxml_layout::Point, oxml_layout::Point, f64, bool)> = None;
    for (idx, cmd) in trimmed.commands.iter().enumerate() {
        match *cmd {
            PathCommand::MoveTo(p) => prev_pt = Some(p),
            PathCommand::LineTo(to) => {
                if let Some(from) = prev_pt {
                    let dist = (to.x - from.x).hypot(to.y - from.y);
                    if dist > 1e-4 {
                        tail_seg = Some((idx, from, to, dist, true));
                    }
                }
                prev_pt = Some(to);
            }
            PathCommand::CurveTo { c1, c2, to } => {
                let from = if (to.x - c2.x).hypot(to.y - c2.y) > 1e-4 {
                    c2
                } else if (to.x - c1.x).hypot(to.y - c1.y) > 1e-4 {
                    c1
                } else {
                    prev_pt.unwrap_or(to)
                };
                let dist = (to.x - from.x).hypot(to.y - from.y);
                if dist > 1e-4 {
                    tail_seg = Some((idx, from, to, dist, false));
                }
                prev_pt = Some(to);
            }
            PathCommand::Close => {}
        }
    }

    let head_trim = head_end.map_or(0.0, |e| e.trim_distance(stroke_width));
    let tail_trim = tail_end.map_or(0.0, |e| e.trim_distance(stroke_width));
    let same_segment = matches!(
        (head_seg, tail_seg),
        (Some((hi, _, _, _, true)), Some((ti, _, _, _, true))) if hi == ti
    );

    if let (Some(head), Some((hi, p0, p1, dist, is_line))) = (head_end, head_seg) {
        let ux = (p0.x - p1.x) / dist;
        let uy = (p0.y - p1.y) / dist;
        markers.push(build_single_line_end_element(
            p0,
            (ux, uy),
            head,
            color,
            stroke_width,
        ));
        let can_trim = if same_segment {
            head_trim + tail_trim < dist
        } else {
            head_trim < dist
        };
        if is_line && head_trim > 0.0 && can_trim {
            let new_start = oxml_layout::Point {
                x: p0.x - ux * head_trim,
                y: p0.y - uy * head_trim,
            };
            trimmed.commands[0] = PathCommand::MoveTo(new_start);
            for cmd in &mut trimmed.commands[1..hi] {
                if let PathCommand::LineTo(pt) = cmd {
                    *pt = new_start;
                }
            }
        }
    }

    if let (Some(tail), Some((ti, from, to, dist, is_line))) = (tail_end, tail_seg) {
        let ux = (to.x - from.x) / dist;
        let uy = (to.y - from.y) / dist;
        markers.push(build_single_line_end_element(
            to,
            (ux, uy),
            tail,
            color,
            stroke_width,
        ));
        let can_trim = if same_segment {
            head_trim + tail_trim < dist
        } else {
            tail_trim < dist
        };
        if is_line && tail_trim > 0.0 && can_trim {
            let new_end = oxml_layout::Point {
                x: to.x - ux * tail_trim,
                y: to.y - uy * tail_trim,
            };
            if let PathCommand::LineTo(pt) = &mut trimmed.commands[ti] {
                *pt = new_end;
            }
            for cmd in &mut trimmed.commands[ti + 1..] {
                if let PathCommand::LineTo(pt) = cmd {
                    *pt = new_end;
                }
            }
        }
    }

    (trimmed, markers)
}

/// The preset geometries we can draw.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ShapePreset {
    /// A rectangle, drawn as a filled box.
    Rect,
    /// A rounded rectangle (`a:prstGeom prst="roundRect"`).
    RoundRect,
    /// An ellipse or oval, drawn as a closed cubic Bezier path.
    Ellipse,
    /// A straight line, drawn along the diagonal or edge of the extent.
    Line,
    /// Anything else. The body is not drawn, but text still is.
    Unsupported,
}

impl ShapePreset {
    /// Map an `a:prstGeom@prst` value onto what we can draw.
    pub fn from_prst(prst: Option<&str>) -> Self {
        match prst {
            Some("rect") => ShapePreset::Rect,
            Some("roundRect") => ShapePreset::RoundRect,
            Some("ellipse") => ShapePreset::Ellipse,
            Some("line") | Some("straightConnector1") => ShapePreset::Line,
            _ => ShapePreset::Unsupported,
        }
    }
}

/// Construct a closed cubic-Bezier rounded-rectangle path fitting `rect` using
/// the OOXML default corner adjustment ratio (`16667 / 100000`).
pub(crate) fn round_rect_path(rect: oxml_layout::Rect) -> oxml_layout::Path {
    use oxml_layout::{FillRule, Path, PathCommand, Point};
    const KAPPA: f64 = 0.552_284_749_830_793_6;
    const DEFAULT_ADJ: f64 = 16_667.0 / 100_000.0;
    let r = (rect.width.min(rect.height) * DEFAULT_ADJ).max(0.0);
    if r <= 1e-6 {
        return Path::rect(rect);
    }
    let k = r * KAPPA;
    let x0 = rect.x;
    let y0 = rect.y;
    let x1 = rect.x + rect.width;
    let y1 = rect.y + rect.height;
    Path {
        commands: vec![
            PathCommand::MoveTo(Point { x: x0 + r, y: y0 }),
            PathCommand::LineTo(Point { x: x1 - r, y: y0 }),
            PathCommand::CurveTo {
                c1: Point {
                    x: x1 - r + k,
                    y: y0,
                },
                c2: Point {
                    x: x1,
                    y: y0 + r - k,
                },
                to: Point { x: x1, y: y0 + r },
            },
            PathCommand::LineTo(Point { x: x1, y: y1 - r }),
            PathCommand::CurveTo {
                c1: Point {
                    x: x1,
                    y: y1 - r + k,
                },
                c2: Point {
                    x: x1 - r + k,
                    y: y1,
                },
                to: Point { x: x1 - r, y: y1 },
            },
            PathCommand::LineTo(Point { x: x0 + r, y: y1 }),
            PathCommand::CurveTo {
                c1: Point {
                    x: x0 + r - k,
                    y: y1,
                },
                c2: Point {
                    x: x0,
                    y: y1 - r + k,
                },
                to: Point { x: x0, y: y1 - r },
            },
            PathCommand::LineTo(Point { x: x0, y: y0 + r }),
            PathCommand::CurveTo {
                c1: Point {
                    x: x0,
                    y: y0 + r - k,
                },
                c2: Point {
                    x: x0 + r - k,
                    y: y0,
                },
                to: Point { x: x0 + r, y: y0 },
            },
            PathCommand::Close,
        ],
        fill_rule: FillRule::NonZero,
    }
}

/// Construct a closed cubic-Bezier path for `RoundRect` or `Ellipse` presets.
pub(crate) fn closed_preset_path(
    preset: ShapePreset,
    rect: oxml_layout::Rect,
) -> Option<oxml_layout::Path> {
    match preset {
        ShapePreset::RoundRect => Some(round_rect_path(rect)),
        ShapePreset::Ellipse => Some(ellipse_path(rect)),
        _ => None,
    }
}

/// Translate every point in `path` by `(dx, dy)`.
pub(crate) fn translate_path(path: &oxml_layout::Path, dx: f64, dy: f64) -> oxml_layout::Path {
    use oxml_layout::{Path, PathCommand, Point};
    if dx == 0.0 && dy == 0.0 {
        return path.clone();
    }
    Path {
        commands: path
            .commands
            .iter()
            .map(|cmd| match *cmd {
                PathCommand::MoveTo(p) => PathCommand::MoveTo(Point {
                    x: p.x + dx,
                    y: p.y + dy,
                }),
                PathCommand::LineTo(p) => PathCommand::LineTo(Point {
                    x: p.x + dx,
                    y: p.y + dy,
                }),
                PathCommand::CurveTo { c1, c2, to } => PathCommand::CurveTo {
                    c1: Point {
                        x: c1.x + dx,
                        y: c1.y + dy,
                    },
                    c2: Point {
                        x: c2.x + dx,
                        y: c2.y + dy,
                    },
                    to: Point {
                        x: to.x + dx,
                        y: to.y + dy,
                    },
                },
                PathCommand::Close => PathCommand::Close,
            })
            .collect(),
        fill_rule: path.fill_rule,
    }
}

fn convert_evaluated_path(
    commands: &[oxml_drawing::geometry::EvaluatedPathCommand],
    scale_x: f64,
    scale_y: f64,
) -> Option<oxml_layout::Path> {
    use oxml_drawing::geometry::EvaluatedPathCommand;
    use oxml_layout::{FillRule, Path, PathCommand, Point};
    if commands.is_empty() || !scale_x.is_finite() || !scale_y.is_finite() {
        return None;
    }
    let mut out = Vec::with_capacity(commands.len());
    for cmd in commands {
        match *cmd {
            EvaluatedPathCommand::MoveTo { x, y } => {
                let (px, py) = (x * scale_x, y * scale_y);
                if !px.is_finite() || !py.is_finite() {
                    return None;
                }
                out.push(PathCommand::MoveTo(Point { x: px, y: py }));
            }
            EvaluatedPathCommand::LineTo { x, y } => {
                let (px, py) = (x * scale_x, y * scale_y);
                if !px.is_finite() || !py.is_finite() {
                    return None;
                }
                out.push(PathCommand::LineTo(Point { x: px, y: py }));
            }
            EvaluatedPathCommand::CubicTo {
                x1,
                y1,
                x2,
                y2,
                x,
                y,
            } => {
                let (c1x, c1y, c2x, c2y, tx, ty) = (
                    x1 * scale_x,
                    y1 * scale_y,
                    x2 * scale_x,
                    y2 * scale_y,
                    x * scale_x,
                    y * scale_y,
                );
                if !(c1x.is_finite()
                    && c1y.is_finite()
                    && c2x.is_finite()
                    && c2y.is_finite()
                    && tx.is_finite()
                    && ty.is_finite())
                {
                    return None;
                }
                out.push(PathCommand::CurveTo {
                    c1: Point { x: c1x, y: c1y },
                    c2: Point { x: c2x, y: c2y },
                    to: Point { x: tx, y: ty },
                });
            }
            EvaluatedPathCommand::Close => out.push(PathCommand::Close),
        }
    }
    Some(Path {
        commands: out,
        fill_rule: FillRule::NonZero,
    })
}

/// Evaluate `<a:custGeom>` or any ECMA-376 preset geometry not handled by the
/// 4 fast-path presets (`rect`, default `roundRect`, `ellipse`, `line`) into
/// shape-local `(0..width, 0..height)` subpaths.
pub(crate) fn evaluate_shape_paths(
    preset: Option<&str>,
    adjust_values: &[(String, String)],
    custom_geom_xml: Option<&str>,
    width: f64,
    height: f64,
) -> Vec<ShapeSubpath> {
    if !width.is_finite() || !height.is_finite() || width <= 0.0 || height <= 0.0 {
        return Vec::new();
    }
    if let Some(xml) = custom_geom_xml {
        let Ok(geom) = oxml_drawing::geometry::CT_CustomGeometry2D::from_xml(xml.as_bytes()) else {
            return Vec::new();
        };
        // ECMA-376 §20.1.9.15: omitted `a:path/@w` and `@h` default to the
        // shape extent in EMUs, so evaluate omitted axes in EMU space and scale
        // back to points by `1 / 12_700`.
        let emu_size = (width * 12_700.0, height * 12_700.0);
        let Ok(evaluated) = geom.evaluate_with_size(&std::collections::BTreeMap::new(), emu_size)
        else {
            return Vec::new();
        };
        let mut subpaths = Vec::with_capacity(evaluated.paths.len());
        for (commands, path_def) in evaluated.paths.iter().zip(geom.paths()) {
            let scale_x = path_def
                .width
                .filter(|&w| w > 0.0)
                .map_or(1.0 / 12_700.0, |pw| width / pw);
            let scale_y = path_def
                .height
                .filter(|&h| h > 0.0)
                .map_or(1.0 / 12_700.0, |ph| height / ph);
            if let Some(path) = convert_evaluated_path(commands, scale_x, scale_y) {
                subpaths.push(ShapeSubpath {
                    path,
                    fill: path_def.fill.as_deref() != Some("none"),
                    stroke: path_def.stroke.unwrap_or(true),
                });
            }
        }
        return subpaths;
    }
    let Some(name) = preset else {
        return Vec::new();
    };
    if matches!(name, "rect" | "ellipse" | "line" | "straightConnector1")
        || (name == "roundRect" && adjust_values.is_empty())
    {
        return Vec::new();
    }
    let Ok(mut prst) = oxml_drawing::geometry::CT_PresetGeometry2D::new(name) else {
        return Vec::new();
    };
    for (gd_name, fmla) in adjust_values {
        let trimmed = fmla.trim();
        let val_str = trimmed
            .strip_prefix("val")
            .map(str::trim)
            .unwrap_or(trimmed);
        if let Ok(val) = val_str.parse::<f64>()
            && val.is_finite()
        {
            let _ = prst.set_adjust_value(gd_name, val);
        }
    }
    let evaluated = prst
        .evaluate_subpaths((width, height))
        .ok()
        .flatten()
        .or_else(|| {
            oxml_drawing::geometry::CT_PresetGeometry2D::new(name)
                .ok()?
                .evaluate_subpaths((width, height))
                .ok()
                .flatten()
        });
    let Some(evaluated) = evaluated else {
        return Vec::new();
    };
    let mut subpaths = Vec::with_capacity(evaluated.len());
    for subpath in evaluated {
        if let Some(path) = convert_evaluated_path(&subpath.commands, 1.0, 1.0) {
            subpaths.push(ShapeSubpath {
                path,
                fill: subpath.fill,
                stroke: subpath.stroke,
            });
        }
    }
    subpaths
}

/// Build a closed clipping path from either evaluated custom/preset subpaths
/// (union of all fillable subpaths) or the fast-path `closed_preset_path`.
pub(crate) fn shape_clip_path(
    preset: ShapePreset,
    custom_paths: &[ShapeSubpath],
    rect: oxml_layout::Rect,
) -> Option<oxml_layout::Path> {
    if !custom_paths.is_empty() {
        let mut commands = Vec::new();
        for sp in custom_paths.iter().filter(|sp| sp.fill) {
            commands.extend(translate_path(&sp.path, rect.x, rect.y).commands);
        }
        if !commands.is_empty() {
            return Some(oxml_layout::Path {
                commands,
                fill_rule: oxml_layout::FillRule::NonZero,
            });
        }
    }
    closed_preset_path(preset, rect)
}

/// Map DrawingML `a:prstDash/@val` or VML `v:stroke/@dashstyle` to a PDF/raster
/// stroke dash array in points scaled by `stroke_width`.
pub(crate) fn shape_stroke_dash(spec: Option<&str>, stroke_width: f64) -> Option<Vec<f64>> {
    let spec = spec?.trim();
    if spec.is_empty() {
        return None;
    }
    let w = stroke_width.max(0.75);
    match spec.to_ascii_lowercase().as_str() {
        "solid" => None,
        "dot" | "sysdot" | "shortdot" => Some(vec![w, w]),
        "dash" | "sysdash" => Some(vec![4.0 * w, 3.0 * w]),
        "shortdash" => Some(vec![3.0 * w, 2.0 * w]),
        "lgdash" | "longdash" => Some(vec![8.0 * w, 3.0 * w]),
        "dashdot" | "sysdashdot" => Some(vec![4.0 * w, 3.0 * w, w, 3.0 * w]),
        "shortdashdot" => Some(vec![3.0 * w, 2.0 * w, w, 2.0 * w]),
        "lgdashdot" | "longdashdot" => Some(vec![8.0 * w, 3.0 * w, w, 3.0 * w]),
        "lgdashdotdot" | "longdashdotdot" => Some(vec![8.0 * w, 3.0 * w, w, 3.0 * w, w, 3.0 * w]),
        "sysdashdotdot" | "shortdashdotdot" => Some(vec![3.0 * w, 2.0 * w, w, 2.0 * w, w, 2.0 * w]),
        _ => None,
    }
}

/// Build an affine transform for flipping and rotating a box centered at
/// `(cx, cy)` in DrawingML order (flip first, then rotate).
pub(crate) fn centered_flip_rotate_transform(
    cx: f64,
    cy: f64,
    rotation_degrees: f64,
    flip_h: bool,
    flip_v: bool,
) -> oxml_layout::Transform {
    let mut transform = oxml_layout::Transform::IDENTITY;
    if flip_h {
        transform = transform.then(oxml_layout::Transform {
            a: -1.0,
            b: 0.0,
            c: 0.0,
            d: 1.0,
            e: 2.0 * cx,
            f: 0.0,
        });
    }
    if flip_v {
        transform = transform.then(oxml_layout::Transform {
            a: 1.0,
            b: 0.0,
            c: 0.0,
            d: -1.0,
            e: 0.0,
            f: 2.0 * cy,
        });
    }
    if rotation_degrees.is_finite() && rotation_degrees != 0.0 {
        transform = transform.then(oxml_layout::Transform::rotate_about(
            rotation_degrees,
            cx,
            cy,
        ));
    }
    transform
}

/// Construct a closed cubic-Bezier ellipse path fitting `rect`.
pub(crate) fn ellipse_path(rect: oxml_layout::Rect) -> oxml_layout::Path {
    use oxml_layout::{FillRule, Path, PathCommand, Point};
    const KAPPA: f64 = 0.552_284_749_830_793_6;
    let rx = rect.width * 0.5;
    let ry = rect.height * 0.5;
    let cx = rect.x + rx;
    let cy = rect.y + ry;
    let kx = rx * KAPPA;
    let ky = ry * KAPPA;
    Path {
        commands: vec![
            PathCommand::MoveTo(Point { x: cx, y: rect.y }),
            PathCommand::CurveTo {
                c1: Point {
                    x: cx + kx,
                    y: rect.y,
                },
                c2: Point {
                    x: rect.x + rect.width,
                    y: cy - ky,
                },
                to: Point {
                    x: rect.x + rect.width,
                    y: cy,
                },
            },
            PathCommand::CurveTo {
                c1: Point {
                    x: rect.x + rect.width,
                    y: cy + ky,
                },
                c2: Point {
                    x: cx + kx,
                    y: rect.y + rect.height,
                },
                to: Point {
                    x: cx,
                    y: rect.y + rect.height,
                },
            },
            PathCommand::CurveTo {
                c1: Point {
                    x: cx - kx,
                    y: rect.y + rect.height,
                },
                c2: Point {
                    x: rect.x,
                    y: cy + ky,
                },
                to: Point { x: rect.x, y: cy },
            },
            PathCommand::CurveTo {
                c1: Point {
                    x: rect.x,
                    y: cy - ky,
                },
                c2: Point {
                    x: cx - kx,
                    y: rect.y,
                },
                to: Point { x: cx, y: rect.y },
            },
            PathCommand::Close,
        ],
        fill_rule: FillRule::NonZero,
    }
}

/// A laid-out block element (paragraph or table).
#[derive(Debug, Clone)]
pub enum LayoutBlock {
    Paragraph(ParagraphBlock),
    Table(TableBlock),
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(crate) struct WordFieldOccurrence {
    pub source: oxml_layout::FieldSource,
    pub owner_id: Option<u64>,
    pub paint_scope: u64,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum WordAnnotationKind {
    EastAsian(rdocx_oxml::properties::CT_EastAsianLayout),
    Emphasis(rdocx_oxml::properties::ST_Em),
}

/// Resolved producer values use exact bits, with no style lookup after paint.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct WordAnnotationStyle {
    pub font_id: oxml_layout::FontId,
    pub font_size: u64,
    pub color: [u64; 4],
    pub bold: bool,
    pub italic: bool,
    pub baseline_offset: u64,
    pub spacing: u64,
    pub underline: Option<oxml_layout::Underline>,
    pub underline_color: Option<[u64; 4]>,
    pub strike: bool,
    pub dstrike: bool,
    pub highlight: Option<[u64; 4]>,
    pub font_family: Option<String>,
    pub kern: bool,
    pub ligatures: oxml_layout::OpenTypeLigatures,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct WordAnnotationRecipe {
    pub occurrence: WordFieldOccurrence,
    pub field_kind: Option<oxml_layout::FieldKind>,
    pub source_span: Option<oxml_layout::SourceSpan>,
    pub kind: WordAnnotationKind,
    pub fallback_emphasis: Option<rdocx_oxml::properties::ST_Em>,
    pub style: WordAnnotationStyle,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum WordAnnotationRootKind {
    Group,
    EmptySpan,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct WordInputAnnotation {
    pub slot: usize,
    pub recipe: Arc<WordAnnotationRecipe>,
    pub policies: PaintPolicies,
    pub kind: WordAnnotationRootKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct WordLineAnnotation {
    pub line: usize,
    pub item: usize,
    pub input: usize,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct PaintAnnotation {
    path: Vec<usize>,
    recipe: Arc<WordAnnotationRecipe>,
    kind: WordAnnotationRootKind,
    base_count: usize,
    placement: [u64; 4],
}

impl WordAnnotationRecipe {
    fn retained_bytes(&self) -> Option<usize> {
        let mut bytes = std::mem::size_of::<Self>()
            .checked_add(2 * std::mem::size_of::<usize>())?
            .checked_add(self.style.font_family.as_ref().map_or(0, String::capacity))?;
        match &self.kind {
            WordAnnotationKind::EastAsian(layout) => {
                bytes = bytes
                    .checked_add(layout.combine_brackets.as_ref().map_or(0, String::capacity))?
                    .checked_add(
                        layout
                            .extra_attributes
                            .capacity()
                            .checked_mul(std::mem::size_of::<(String, String)>())?,
                    )?;
                for (name, value) in &layout.extra_attributes {
                    bytes = bytes
                        .checked_add(name.capacity())?
                        .checked_add(value.capacity())?;
                }
            }
            WordAnnotationKind::Emphasis(rdocx_oxml::properties::ST_Em::Other(value)) => {
                bytes = bytes.checked_add(value.capacity())?
            }
            _ => {}
        }
        if let Some(rdocx_oxml::properties::ST_Em::Other(value)) = &self.fallback_emphasis {
            bytes = bytes.checked_add(value.capacity())?;
        }
        Some(bytes)
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct WordFormPaintOwner {
    pub node: SourceNodeId,
    pub first_run: usize,
    pub order_within_run: usize,
    pub tag: Option<String>,
    pub alias: Option<String>,
    pub kind: Option<rdocx_oxml::content_control::SdtType>,
    pub legacy_source: Option<oxml_layout::FieldSource>,
    pub legacy_name: Option<String>,
    pub help: Option<String>,
    pub value: crate::FormValue,
    pub spans: Vec<std::ops::Range<u32>>,
    pub caret: Option<(u32, bool)>,
}

impl WordFormPaintOwner {
    fn rebind(&mut self, node: SourceNodeId) {
        self.node = node;
        if let Some(source) = &mut self.legacy_source {
            source.node = node;
        }
    }

    fn retained_bytes(&self) -> Option<usize> {
        let mut bytes = std::mem::size_of::<Self>()
            .checked_add(2 * std::mem::size_of::<usize>())?
            .checked_add(
                self.spans
                    .capacity()
                    .checked_mul(std::mem::size_of::<std::ops::Range<u32>>())?,
            )?;
        for text in [&self.tag, &self.alias, &self.legacy_name, &self.help]
            .into_iter()
            .flatten()
        {
            bytes = bytes.checked_add(text.capacity())?;
        }
        match &self.value {
            crate::FormValue::Text {
                value, date_format, ..
            } => bytes
                .checked_add(value.capacity())?
                .checked_add(date_format.as_ref().map_or(0, String::capacity)),
            crate::FormValue::CheckBox { .. } => Some(bytes),
            crate::FormValue::Choice {
                options, selected, ..
            } => {
                bytes = bytes
                    .checked_add(
                        options
                            .capacity()
                            .checked_mul(std::mem::size_of::<(String, String)>())?,
                    )?
                    .checked_add(selected.as_ref().map_or(0, String::capacity))?;
                for (value, label) in options {
                    bytes = bytes
                        .checked_add(value.capacity())?
                        .checked_add(label.capacity())?;
                }
                Some(bytes)
            }
        }
    }
}

fn retained_form_owner_bytes<'a>(
    owners: impl Iterator<Item = &'a Arc<WordFormPaintOwner>>,
) -> Option<usize> {
    let mut seen = std::collections::HashSet::new();
    let mut bytes = 0usize;
    for owner in owners {
        let identity = Arc::as_ptr(owner);
        if !seen.contains(&identity) {
            seen.try_reserve(1).ok()?;
            seen.insert(identity);
            bytes = bytes.checked_add(owner.retained_bytes()?)?;
        }
    }
    Some(bytes)
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct WordLineGridPolicy {
    pub snap_text: bool,
    pub snap_other: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum HorizontalBodyBaseline {
    Exact(rdocx_oxml::units::Twips),
    Minimum,
    Compressed(rdocx_oxml::units::Twips),
}

/// Paint policies retained for one inline shape or group drawing slot.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct WordInputInlineGroup {
    pub slot: usize,
    pub policies: PaintPolicies,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct WordLineInlineGroup {
    pub line: usize,
    pub item: usize,
    pub input: usize,
}

/// Private source facts retained alongside the exact Word paragraph occurrence.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct WordParagraphPaint {
    pub rich_layout: bool,
    pub line_grid_policy: Option<WordLineGridPolicy>,
    pub horizontal_body_baseline: Option<HorizontalBodyBaseline>,
    pub word_change_text: String,
    pub word_change_ranges: Vec<std::ops::Range<usize>>,
    /// Zero-based ordinals among all non-text inline items (`Tab`, `Image`,
    /// `Group`, `Figure`) that belong to an edited run, so
    /// `bind_word_change_lines` marks only the lines carrying them without
    /// mis-attributing across unchanged items sharing a text offset.
    pub word_change_non_text_ordinals: Vec<usize>,
    /// Zero-based ordinals among all forced line breaks (`Line`, `LineClear`)
    /// that belong to an edited run.
    pub word_change_line_break_ordinals: Vec<usize>,
    pub word_change_mark_edited: bool,
    pub word_change_all_lines: bool,
    pub word_change_lines: Vec<bool>,
    pub input_annotations: Vec<WordInputAnnotation>,
    pub line_annotations: Vec<WordLineAnnotation>,
    pub input_inline_groups: Vec<WordInputInlineGroup>,
    pub line_inline_groups: Vec<WordLineInlineGroup>,
    pub field_occurrences: Vec<(usize, WordFieldOccurrence)>,
    pub small_caps_fields: Vec<(usize, u64)>,
    pub inline_forms: Vec<Arc<WordFormPaintOwner>>,
    pub logical_forms: Vec<(usize, Arc<WordFormPaintOwner>)>,
    pub block_forms: Vec<(SourceNodeId, Arc<WordFormPaintOwner>)>,
    pub anchors: Vec<WordAnchorPaint>,
    pub rows: Vec<WordRowPaint>,
    pub plain_field_policy: Option<(bool, bool)>,
    pub structural_count: usize,
    pub legacy_cache: Option<WordLegacyCache>,
}

impl WordParagraphPaint {
    pub(crate) fn bind_word_change_lines(&mut self, lines: &[LayoutLine]) {
        self.word_change_lines.clear();
        if self.word_change_all_lines {
            if !lines.is_empty() {
                self.word_change_lines = vec![true; lines.len()];
            }
            return;
        }
        if self.word_change_ranges.is_empty()
            && self.word_change_non_text_ordinals.is_empty()
            && self.word_change_line_break_ordinals.is_empty()
            && !self.word_change_mark_edited
        {
            return;
        }

        let mut cursor = 0;
        let mut range_index = 0;
        let mut nt_index = 0;
        let mut lb_index = 0;
        let mut non_text_ordinal = 0;
        let mut line_break_ordinal = 0;
        for line in lines {
            let mut edited = false;
            for item in &line.items {
                let text = match item {
                    oxml_layout::LineItem::Text(text) => text,
                    oxml_layout::LineItem::MultilingualText(text) => text.base(),
                    oxml_layout::LineItem::Tab { .. }
                    | oxml_layout::LineItem::Image { .. }
                    | oxml_layout::LineItem::Group { .. }
                    | oxml_layout::LineItem::Figure { .. } => {
                        if self.word_change_non_text_ordinals.get(nt_index)
                            == Some(&non_text_ordinal)
                        {
                            edited = true;
                            nt_index += 1;
                        }
                        non_text_ordinal += 1;
                        continue;
                    }
                    oxml_layout::LineItem::Marker(marker) => {
                        edited |= marker.underline.is_some() || marker.strike || marker.dstrike;
                        continue;
                    }
                    _ => {
                        self.word_change_lines.clear();
                        return;
                    }
                };
                let end = cursor + text.text.len();
                if self.word_change_text.get(cursor..end) != Some(text.text.as_str()) {
                    self.word_change_lines.clear();
                    return;
                }
                while self
                    .word_change_ranges
                    .get(range_index)
                    .is_some_and(|range| range.end <= cursor)
                {
                    range_index += 1;
                }
                edited |= !text.text.trim().is_empty()
                    && self
                        .word_change_ranges
                        .get(range_index)
                        .is_some_and(|range| range.start < end);
                cursor = end;
            }
            if matches!(
                line.forced_break_after,
                Some(
                    oxml_layout::ForcedBreakKind::Line | oxml_layout::ForcedBreakKind::LineClear(_)
                )
            ) {
                if self.word_change_line_break_ordinals.get(lb_index) == Some(&line_break_ordinal) {
                    edited = true;
                    lb_index += 1;
                }
                line_break_ordinal += 1;
            }
            self.word_change_lines.push(edited);
        }
        if cursor != self.word_change_text.len()
            || nt_index != self.word_change_non_text_ordinals.len()
            || lb_index != self.word_change_line_break_ordinals.len()
        {
            self.word_change_lines.clear();
            return;
        }
        if self.word_change_mark_edited
            && let Some(last) = self.word_change_lines.last_mut()
        {
            *last = true;
        }
        if !self.word_change_lines.iter().any(|&edited| edited) {
            self.word_change_lines.clear();
        }
    }

    pub(crate) fn bind_annotation_origins(
        &mut self,
        lines: &[LayoutLine],
        origins: &[(usize, usize, usize)],
    ) -> oxml_layout::Result<()> {
        if self
            .input_annotations
            .windows(2)
            .any(|pair| pair[0].slot >= pair[1].slot)
        {
            return Err(paint_error());
        }
        if self
            .input_inline_groups
            .windows(2)
            .any(|pair| pair[0].slot >= pair[1].slot)
        {
            return Err(paint_error());
        }
        let mut bound = Vec::new();
        bound
            .try_reserve_exact(self.input_annotations.len())
            .map_err(|_| paint_error())?;
        let mut bound_groups = Vec::new();
        bound_groups
            .try_reserve_exact(self.input_inline_groups.len())
            .map_err(|_| paint_error())?;
        for &(line, item, slot) in origins {
            if let Ok(input) = self
                .input_annotations
                .binary_search_by_key(&slot, |annotation| annotation.slot)
            {
                if !matches!(
                    lines.get(line).and_then(|line| line.items.get(item)),
                    Some(oxml_layout::LineItem::Group { .. })
                ) {
                    return Err(paint_error());
                }
                bound.push(WordLineAnnotation { line, item, input });
            }
            if let Ok(input) = self
                .input_inline_groups
                .binary_search_by_key(&slot, |group| group.slot)
            {
                if !matches!(
                    lines.get(line).and_then(|line| line.items.get(item)),
                    Some(
                        oxml_layout::LineItem::Group { .. } | oxml_layout::LineItem::Figure { .. }
                    )
                ) {
                    return Err(paint_error());
                }
                bound_groups.push(WordLineInlineGroup { line, item, input });
            }
        }
        if bound.len() != self.input_annotations.len()
            || bound_groups.len() != self.input_inline_groups.len()
        {
            return Err(paint_error());
        }
        self.line_annotations = bound;
        self.line_inline_groups = bound_groups;
        Ok(())
    }

    pub(crate) fn annotation_at(
        &self,
        line: usize,
        item: usize,
    ) -> oxml_layout::Result<Option<&WordInputAnnotation>> {
        let Some(bound) = self
            .line_annotations
            .iter()
            .find(|bound| bound.line == line && bound.item == item)
        else {
            return Ok(None);
        };
        self.input_annotations
            .get(bound.input)
            .map(Some)
            .ok_or_else(paint_error)
    }

    pub(crate) fn inline_group_at(
        &self,
        line: usize,
        item: usize,
    ) -> oxml_layout::Result<Option<&PaintPolicies>> {
        let Some(bound) = self
            .line_inline_groups
            .iter()
            .find(|bound| bound.line == line && bound.item == item)
        else {
            return Ok(None);
        };
        self.input_inline_groups
            .get(bound.input)
            .map(|group| Some(&group.policies))
            .ok_or_else(paint_error)
    }

    pub(crate) fn for_line_range(
        &self,
        lines: &[LayoutLine],
        range: std::ops::Range<usize>,
    ) -> oxml_layout::Result<Self> {
        if range.start > range.end || range.end > lines.len() {
            return Err(paint_error());
        }
        let mut selected = self.clone();
        if !self.word_change_lines.is_empty() {
            selected.word_change_lines = self
                .word_change_lines
                .get(range.clone())
                .ok_or_else(paint_error)?
                .to_vec();
        }
        selected
            .line_annotations
            .retain(|bound| range.contains(&bound.line));
        for bound in &mut selected.line_annotations {
            bound.line -= range.start;
        }
        selected
            .line_inline_groups
            .retain(|bound| range.contains(&bound.line));
        for bound in &mut selected.line_inline_groups {
            bound.line -= range.start;
        }
        selected.rows.retain(|row| range.contains(&row.line));
        for row in &mut selected.rows {
            row.line -= range.start;
        }
        selected.structural_count = lines[range]
            .iter()
            .flat_map(|line| &line.items)
            .filter(|item| match item {
                oxml_layout::LineItem::Text(base) | oxml_layout::LineItem::Marker(base) => {
                    base.field_kind.is_some() || base.field_source.is_some()
                }
                _ => false,
            })
            .count();
        Ok(selected)
    }

    pub(crate) fn retained_bytes(&self) -> Option<usize> {
        let mut bytes = std::mem::size_of::<Self>()
            .checked_add(
                self.anchors
                    .capacity()
                    .checked_mul(std::mem::size_of::<WordAnchorPaint>())?,
            )?
            .checked_add(
                self.rows
                    .capacity()
                    .checked_mul(std::mem::size_of::<WordRowPaint>())?,
            )?;
        bytes = bytes
            .checked_add(
                self.word_change_ranges
                    .capacity()
                    .checked_mul(std::mem::size_of::<std::ops::Range<usize>>())?,
            )?
            .checked_add(
                self.word_change_non_text_ordinals
                    .capacity()
                    .checked_mul(std::mem::size_of::<usize>())?,
            )?
            .checked_add(
                self.word_change_line_break_ordinals
                    .capacity()
                    .checked_mul(std::mem::size_of::<usize>())?,
            )?
            .checked_add(self.word_change_text.capacity())?
            .checked_add(self.word_change_lines.capacity())?
            .checked_add(
                self.input_annotations
                    .capacity()
                    .checked_mul(std::mem::size_of::<WordInputAnnotation>())?,
            )?
            .checked_add(
                self.line_annotations
                    .capacity()
                    .checked_mul(std::mem::size_of::<WordLineAnnotation>())?,
            )?
            .checked_add(
                self.input_inline_groups
                    .capacity()
                    .checked_mul(std::mem::size_of::<WordInputInlineGroup>())?,
            )?
            .checked_add(
                self.line_inline_groups
                    .capacity()
                    .checked_mul(std::mem::size_of::<WordLineInlineGroup>())?,
            )?
            .checked_add(
                self.field_occurrences
                    .capacity()
                    .checked_mul(std::mem::size_of::<(usize, WordFieldOccurrence)>())?,
            )?
            .checked_add(
                self.small_caps_fields
                    .capacity()
                    .checked_mul(std::mem::size_of::<(usize, u64)>())?,
            )?;
        bytes = bytes
            .checked_add(
                self.inline_forms
                    .capacity()
                    .checked_mul(std::mem::size_of::<Arc<WordFormPaintOwner>>())?,
            )?
            .checked_add(
                self.logical_forms
                    .capacity()
                    .checked_mul(std::mem::size_of::<(usize, Arc<WordFormPaintOwner>)>())?,
            )?
            .checked_add(
                self.block_forms
                    .capacity()
                    .checked_mul(std::mem::size_of::<(SourceNodeId, Arc<WordFormPaintOwner>)>())?,
            )?
            .checked_add(retained_form_owner_bytes(
                self.inline_forms
                    .iter()
                    .chain(self.logical_forms.iter().map(|(_, owner)| owner))
                    .chain(self.block_forms.iter().map(|(_, owner)| owner)),
            )?)?;
        for annotation in &self.input_annotations {
            bytes = bytes
                .checked_add(annotation.recipe.retained_bytes()?)?
                .checked_add(
                    annotation
                        .policies
                        .retained_bytes()?
                        .checked_sub(std::mem::size_of::<PaintPolicies>())?,
                )?;
        }
        for group in &self.input_inline_groups {
            bytes = bytes.checked_add(
                group
                    .policies
                    .retained_bytes()?
                    .checked_sub(std::mem::size_of::<PaintPolicies>())?,
            )?;
        }
        if let Some(proof) = &self.legacy_cache {
            bytes = bytes.checked_add(
                proof
                    .producers
                    .capacity()
                    .checked_mul(std::mem::size_of::<WordLegacyProducer>())?,
            )?;
            for producer in &proof.producers {
                bytes =
                    bytes.checked_add(producer.language.as_ref().map_or(0, String::capacity))?;
            }
        }
        for row in &self.rows {
            bytes = bytes.checked_add(
                row.policies
                    .retained_bytes()?
                    .checked_sub(std::mem::size_of::<PaintPolicies>())?,
            )?;
        }
        for anchor in &self.anchors {
            match anchor {
                WordAnchorPaint::Image => {}
                WordAnchorPaint::Group { policies } => {
                    bytes = bytes.checked_add(
                        policies
                            .retained_bytes()?
                            .checked_sub(std::mem::size_of::<PaintPolicies>())?,
                    )?
                }
                WordAnchorPaint::Shape { paragraphs } => {
                    bytes = bytes.checked_add(
                        paragraphs
                            .capacity()
                            .checked_mul(std::mem::size_of::<WordParagraphPaint>())?,
                    )?;
                    for paragraph in paragraphs {
                        bytes = bytes.checked_add(
                            paragraph
                                .retained_bytes()?
                                .checked_sub(std::mem::size_of::<WordParagraphPaint>())?,
                        )?;
                    }
                }
            }
        }
        Some(bytes)
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct WordLegacyCache {
    pub language_bytes_per_span: usize,
    pub producers: Vec<WordLegacyProducer>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct WordLegacyProducer {
    pub kern: bool,
    pub ligatures: oxml_layout::OpenTypeLigatures,
    pub language: Option<String>,
    pub structural: bool,
    pub atomic_marker: bool,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum WordAnchorPaint {
    Image,
    Group { policies: PaintPolicies },
    Shape { paragraphs: Vec<WordParagraphPaint> },
}

impl WordParagraphPaint {
    pub(crate) fn has_forms(&self) -> bool {
        !self.inline_forms.is_empty()
            || !self.logical_forms.is_empty()
            || !self.block_forms.is_empty()
            || self.anchors.iter().any(WordAnchorPaint::has_forms)
            || self
                .input_inline_groups
                .iter()
                .any(|group| group.policies.has_forms())
            || self.rows.iter().any(|row| row.policies.has_forms())
    }
}

impl WordAnchorPaint {
    pub(crate) fn has_forms(&self) -> bool {
        match self {
            Self::Image => false,
            Self::Group { policies } => policies.has_forms(),
            Self::Shape { paragraphs } => paragraphs.iter().any(WordParagraphPaint::has_forms),
        }
    }
}

impl PaintPolicies {
    pub(crate) fn has_forms(&self) -> bool {
        !self.form_lines.is_empty()
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct WordRowPaint {
    pub line: usize,
    pub item: usize,
    pub behind_end: usize,
    pub flow_end: usize,
    pub children_len: usize,
    pub policies: PaintPolicies,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct PaintEntry {
    path: Vec<usize>,
    policy: Option<(bool, bool)>,
    ligatures: oxml_layout::OpenTypeLigatures,
    small_caps_nominal_pt: Option<u64>,
    tab_aligned: Option<[u64; 4]>,
    occurrence: Option<WordFieldOccurrence>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct FormPaintLine {
    path: Vec<usize>,
    top_from_baseline: u64,
    height: u64,
    owner: Arc<WordFormPaintOwner>,
    caret: Option<(u64, u64, bool)>,
    decoration: bool,
    repeat_scope: Option<u64>,
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct PaintPolicies {
    entries: Vec<PaintEntry>,
    annotations: Vec<PaintAnnotation>,
    form_lines: Vec<FormPaintLine>,
}

#[derive(Debug, Clone, Default)]
pub(crate) struct PaintedElements {
    elements: Vec<PositionedElement>,
    policies: PaintPolicies,
}

#[derive(Clone, Copy)]
pub(crate) enum FieldPaintOwner {
    Word {
        kern: bool,
        legacy: bool,
        ligatures: oxml_layout::OpenTypeLigatures,
        small_caps_nominal_pt: Option<u64>,
        tab_aligned: Option<[u64; 4]>,
        occurrence: Option<WordFieldOccurrence>,
    },
    Neutral,
}

pub(crate) fn encode_tab_aligned(field: oxml_layout::TabAlignedField) -> [u64; 4] {
    [
        field.start.to_bits(),
        field.end.to_bits(),
        field.shift.to_bits(),
        field.gap.to_bits(),
    ]
}

fn decode_tab_aligned(bits: [u64; 4]) -> oxml_layout::TabAlignedField {
    oxml_layout::TabAlignedField {
        start: f64::from_bits(bits[0]),
        end: f64::from_bits(bits[1]),
        shift: f64::from_bits(bits[2]),
        gap: f64::from_bits(bits[3]),
    }
}

fn copy_paint_path(path: &[usize]) -> oxml_layout::Result<Vec<usize>> {
    let mut copied = Vec::new();
    copied
        .try_reserve_exact(path.len())
        .map_err(|_| paint_error())?;
    copied.extend_from_slice(path);
    Ok(copied)
}

fn paint_at_path<'a>(
    mut elements: &'a [PositionedElement],
    path: &[usize],
) -> Option<&'a PositionedElement> {
    let (last, parents) = path.split_last()?;
    for index in parents {
        elements = paint_children(elements.get(*index)?)?;
    }
    elements.get(*last)
}

fn paint_error() -> LayoutError {
    LayoutError::Layout("inconsistent positioned field paint ownership".to_owned())
}

fn paint_children(element: &PositionedElement) -> Option<&[PositionedElement]> {
    match element {
        PositionedElement::Group(group) => Some(&group.children),
        PositionedElement::MarkedContent { children, .. } => Some(children),
        _ => None,
    }
}

fn paint_children_mut(element: &mut PositionedElement) -> Option<&mut Vec<PositionedElement>> {
    match element {
        PositionedElement::Group(group) => Some(&mut group.children),
        PositionedElement::MarkedContent { children, .. } => Some(children),
        _ => None,
    }
}

fn paint_field(element: &PositionedElement) -> bool {
    match element {
        PositionedElement::Text(run) => run.field_kind.is_some() || run.field_source.is_some(),
        PositionedElement::MultilingualText(run) => {
            run.field_kind.is_some() || run.field_source.is_some()
        }
        _ => false,
    }
}

impl PaintPolicies {
    pub(crate) fn validate(&self, elements: &[PositionedElement]) -> oxml_layout::Result<()> {
        let mut stack = Vec::new();
        stack.try_reserve(1).map_err(|_| paint_error())?;
        stack.push((elements, 0usize));
        let mut path = Vec::new();
        let mut cursor = 0;
        while let Some((forest, next)) = stack.last_mut() {
            if *next == forest.len() {
                stack.pop();
                if !stack.is_empty() {
                    path.pop();
                }
                continue;
            }
            let index = *next;
            *next += 1;
            let element = &forest[index];
            path.try_reserve(1).map_err(|_| paint_error())?;
            path.push(index);
            if paint_field(element) {
                if self
                    .entries
                    .get(cursor)
                    .is_none_or(|entry| entry.path != path)
                {
                    return Err(paint_error());
                }
                cursor += 1;
            }
            if let Some(children) = paint_children(element) {
                stack.try_reserve(1).map_err(|_| paint_error())?;
                stack.push((children, 0));
            } else {
                path.pop();
            }
        }
        if cursor != self.entries.len() {
            return Err(paint_error());
        }
        if self
            .form_lines
            .windows(2)
            .any(|pair| pair[0].path > pair[1].path)
            || self.form_lines.iter().any(|line| {
                let leaf = paint_at_path(elements, &line.path);
                if line.decoration {
                    !matches!(
                        leaf,
                        Some(PositionedElement::Line { .. } | PositionedElement::FilledRect { .. })
                    )
                } else {
                    !matches!(
                        leaf,
                        Some(PositionedElement::Text(_) | PositionedElement::MultilingualText(_))
                    )
                }
            })
        {
            return Err(paint_error());
        }
        self.validate_annotations(elements)
    }

    /// Keep the actual line band relative to its paint leaf. Moving the leaf
    /// along with a table or frame also moves this rectangle.
    pub(crate) fn attach_form_line(
        &mut self,
        index: usize,
        top_from_baseline: f64,
        height: f64,
        owner: Arc<WordFormPaintOwner>,
        caret: Option<(f64, f64, bool)>,
    ) -> oxml_layout::Result<()> {
        if !top_from_baseline.is_finite() || !height.is_finite() || height <= 0.0 {
            return Err(paint_error());
        }
        self.form_lines.try_reserve(1).map_err(|_| paint_error())?;
        self.form_lines.push(FormPaintLine {
            path: copy_paint_path(&[index])?,
            top_from_baseline: top_from_baseline.to_bits(),
            height: height.to_bits(),
            owner,
            caret: caret.map(|(offset, width, after)| (offset.to_bits(), width.to_bits(), after)),
            decoration: false,
            repeat_scope: None,
        });
        Ok(())
    }

    pub(crate) fn attach_form_decoration(
        &mut self,
        index: usize,
        owner: Arc<WordFormPaintOwner>,
    ) -> oxml_layout::Result<()> {
        self.form_lines.try_reserve(1).map_err(|_| paint_error())?;
        self.form_lines.push(FormPaintLine {
            path: copy_paint_path(&[index])?,
            top_from_baseline: 0,
            height: 0,
            owner,
            caret: None,
            decoration: true,
            repeat_scope: None,
        });
        Ok(())
    }

    pub(crate) fn sort_form_lines(&mut self) {
        self.form_lines.sort_unstable_by(|a, b| a.path.cmp(&b.path));
    }

    pub(crate) fn nest_form_lines(&mut self, root: usize) -> oxml_layout::Result<()> {
        for line in &mut self.form_lines {
            line.path.try_reserve(1).map_err(|_| paint_error())?;
            line.path.insert(0, root);
        }
        Ok(())
    }

    pub(crate) fn remap_root(&mut self, index_map: &[usize]) {
        for entry in &mut self.entries {
            if let Some(first) = entry.path.first_mut()
                && let Some(&mapped) = index_map.get(*first)
            {
                *first = mapped;
            }
        }
        for annotation in &mut self.annotations {
            if let Some(first) = annotation.path.first_mut()
                && let Some(&mapped) = index_map.get(*first)
            {
                *first = mapped;
            }
        }
        for line in &mut self.form_lines {
            if let Some(first) = line.path.first_mut()
                && let Some(&mapped) = index_map.get(*first)
            {
                *first = mapped;
            }
        }
    }

    pub(crate) fn remap_child(&mut self, root_index: usize, child_map: &[usize]) {
        for entry in &mut self.entries {
            if entry.path.first() == Some(&root_index)
                && let Some(second) = entry.path.get_mut(1)
                && let Some(&mapped) = child_map.get(*second)
            {
                *second = mapped;
            }
        }
        for annotation in &mut self.annotations {
            if annotation.path.first() == Some(&root_index)
                && let Some(second) = annotation.path.get_mut(1)
                && let Some(&mapped) = child_map.get(*second)
            {
                *second = mapped;
            }
        }
        for line in &mut self.form_lines {
            if line.path.first() == Some(&root_index)
                && let Some(second) = line.path.get_mut(1)
                && let Some(&mapped) = child_map.get(*second)
            {
                *second = mapped;
            }
        }
    }

    fn form_lines(&self, path: &[usize]) -> &[FormPaintLine] {
        let first = self
            .form_lines
            .partition_point(|line| line.path.as_slice() < path);
        let count = self.form_lines[first..].partition_point(|line| line.path.as_slice() == path);
        &self.form_lines[first..first + count]
    }

    pub(crate) fn walk_form_lines<'a>(
        &'a self,
        elements: &[PositionedElement],
        visit: &mut impl FnMut(
            Option<usize>,
            Option<(usize, bool)>,
            &'a WordFormPaintOwner,
            Option<u64>,
            Option<(crate::Rect, oxml_layout::FontId)>,
        ),
    ) {
        fn walk<'a>(
            policies: &'a PaintPolicies,
            elements: &[PositionedElement],
            transform: oxml_layout::Transform,
            path: &mut Vec<usize>,
            leaf_index: &mut usize,
            visit: &mut impl FnMut(
                Option<usize>,
                Option<(usize, bool)>,
                &'a WordFormPaintOwner,
                Option<u64>,
                Option<(crate::Rect, oxml_layout::FontId)>,
            ),
        ) {
            use crate::{Point, Rect};

            for (index, element) in elements.iter().enumerate() {
                path.push(index);
                match element {
                    PositionedElement::Group(group) => walk(
                        policies,
                        &group.children,
                        group.transform.then(transform),
                        path,
                        leaf_index,
                        visit,
                    ),
                    PositionedElement::MarkedContent { children, .. } => {
                        walk(policies, children, transform, path, leaf_index, visit)
                    }
                    leaf => {
                        let current = *leaf_index;
                        *leaf_index += 1;
                        for line in policies.form_lines(path) {
                            if line.decoration {
                                visit(
                                    Some(current),
                                    None,
                                    line.owner.as_ref(),
                                    line.repeat_scope,
                                    None,
                                );
                                continue;
                            }
                            let (origin, advances, font) = match leaf {
                                PositionedElement::Text(run) => {
                                    (run.origin, &run.advances, run.font_id)
                                }
                                PositionedElement::MultilingualText(run) => {
                                    (run.origin, &run.x_advances, run.font_id)
                                }
                                _ => unreachable!("validated form geometry leaf"),
                            };
                            let glyph_advance: f64 = advances.iter().sum();
                            let (offset, advance) =
                                line.caret
                                    .map_or((0.0, glyph_advance), |(offset, width, _)| {
                                        (f64::from_bits(offset), f64::from_bits(width))
                                    });
                            let origin = Point {
                                x: origin.x + offset,
                                ..origin
                            };
                            let top = origin.y + f64::from_bits(line.top_from_baseline);
                            let height = f64::from_bits(line.height);
                            let corners = [
                                Point {
                                    x: origin.x,
                                    y: top,
                                },
                                Point {
                                    x: origin.x + advance,
                                    y: top,
                                },
                                Point {
                                    x: origin.x + advance,
                                    y: top + height,
                                },
                                Point {
                                    x: origin.x,
                                    y: top + height,
                                },
                            ]
                            .map(|point| transform.apply(point));
                            let (mut left, mut right) = (corners[0].x, corners[0].x);
                            let (mut top, mut bottom) = (corners[0].y, corners[0].y);
                            for corner in &corners[1..] {
                                left = left.min(corner.x);
                                right = right.max(corner.x);
                                top = top.min(corner.y);
                                bottom = bottom.max(corner.y);
                            }
                            if [left, top, right, bottom]
                                .iter()
                                .all(|value| value.is_finite())
                                && right > left
                                && bottom > top
                            {
                                visit(
                                    line.caret.is_none().then_some(current),
                                    line.caret.map(|(_, _, after)| (current, after)),
                                    line.owner.as_ref(),
                                    line.repeat_scope,
                                    Some((
                                        Rect {
                                            x: left,
                                            y: top,
                                            width: right - left,
                                            height: bottom - top,
                                        },
                                        font,
                                    )),
                                );
                            }
                        }
                    }
                }
                path.pop();
            }
        }

        if !self.form_lines.is_empty() {
            walk(
                self,
                elements,
                oxml_layout::Transform::IDENTITY,
                &mut Vec::new(),
                &mut 0,
                visit,
            );
        }
    }

    pub(crate) fn field_occurrence(
        &self,
        path: &[usize],
    ) -> oxml_layout::Result<Option<WordFieldOccurrence>> {
        let index = self
            .entries
            .binary_search_by(|entry| entry.path.as_slice().cmp(path))
            .map_err(|_| paint_error())?;
        Ok(self.entries[index].occurrence)
    }

    pub(crate) fn field_count(&self) -> usize {
        self.entries.len()
    }

    pub(crate) fn annotation(
        &self,
        path: &[usize],
    ) -> Option<(Arc<WordAnnotationRecipe>, WordAnnotationRootKind, [u64; 4])> {
        self.annotations
            .binary_search_by(|annotation| annotation.path.as_slice().cmp(path))
            .ok()
            .map(|index| {
                let annotation = &self.annotations[index];
                (
                    Arc::clone(&annotation.recipe),
                    annotation.kind,
                    annotation.placement,
                )
            })
    }

    pub(crate) fn annotation_occurrences(&self) -> oxml_layout::Result<Vec<WordFieldOccurrence>> {
        let mut occurrences = Vec::new();
        occurrences
            .try_reserve_exact(self.annotations.len())
            .map_err(|_| paint_error())?;
        occurrences.extend(
            self.annotations
                .iter()
                .map(|annotation| annotation.recipe.occurrence),
        );
        Ok(occurrences)
    }

    pub(crate) fn attach_annotation(
        &mut self,
        elements: &[PositionedElement],
        path: &[usize],
        recipe: Arc<WordAnnotationRecipe>,
        kind: WordAnnotationRootKind,
        base_count: usize,
        placement: [u64; 4],
    ) -> oxml_layout::Result<()> {
        self.validate(elements)?;
        let annotation = PaintAnnotation {
            path: copy_paint_path(path)?,
            recipe,
            kind,
            base_count,
            placement,
        };
        self.annotations.try_reserve(1).map_err(|_| paint_error())?;
        let index = self
            .annotations
            .binary_search_by(|annotation| annotation.path.as_slice().cmp(path))
            .err()
            .ok_or_else(paint_error)?;
        self.annotations.insert(index, annotation);
        if let Err(error) = self.validate_annotations(elements) {
            self.annotations.remove(index);
            return Err(error);
        }
        Ok(())
    }

    pub(crate) fn retire_annotations(&mut self) {
        self.annotations = Vec::new();
    }

    fn validate_annotations(&self, elements: &[PositionedElement]) -> oxml_layout::Result<()> {
        if self
            .annotations
            .windows(2)
            .any(|pair| pair[1].path.starts_with(&pair[0].path) || pair[0].path >= pair[1].path)
        {
            return Err(paint_error());
        }
        for annotation in &self.annotations {
            let root = paint_at_path(elements, &annotation.path).ok_or_else(paint_error)?;
            if !matches!(root, PositionedElement::Group(_)) || annotation.base_count == 0 {
                return Err(paint_error());
            }
            let mut count = 0usize;
            for entry in self
                .entries
                .iter()
                .filter(|entry| entry.path.starts_with(&annotation.path))
            {
                let leaf = paint_at_path(elements, &entry.path).ok_or_else(paint_error)?;
                let (source, kind, empty) = match leaf {
                    PositionedElement::Text(run) => (
                        run.field_source,
                        run.field_kind,
                        run.text.is_empty() && run.glyph_ids.is_empty(),
                    ),
                    PositionedElement::MultilingualText(run) => (
                        run.field_source,
                        run.field_kind,
                        run.logical_text.is_empty() && run.glyph_ids.is_empty(),
                    ),
                    _ => return Err(paint_error()),
                };
                if source != Some(annotation.recipe.occurrence.source)
                    || kind != annotation.recipe.field_kind
                    || entry.policy != Some((annotation.recipe.style.kern, true))
                    || entry.occurrence != Some(annotation.recipe.occurrence)
                    || annotation.kind == WordAnnotationRootKind::EmptySpan && !empty
                {
                    return Err(paint_error());
                }
                count = count.checked_add(1).ok_or_else(paint_error)?;
            }
            if count != annotation.base_count
                || annotation
                    .placement
                    .iter()
                    .any(|bits| !f64::from_bits(*bits).is_finite())
            {
                return Err(paint_error());
            }
        }
        Ok(())
    }

    pub(crate) fn translate_annotation_roots(
        &mut self,
        elements: &[PositionedElement],
        dx: f64,
        dy: f64,
    ) -> oxml_layout::Result<()> {
        self.validate(elements)?;
        for annotation in &mut self.annotations {
            let nested_group = (1..annotation.path.len()).any(|length| {
                matches!(
                    paint_at_path(elements, &annotation.path[..length]),
                    Some(PositionedElement::Group(_))
                )
            });
            if !nested_group {
                annotation.placement[0] = (f64::from_bits(annotation.placement[0]) + dx).to_bits();
                annotation.placement[1] = (f64::from_bits(annotation.placement[1]) + dy).to_bits();
                annotation.placement[2] = (f64::from_bits(annotation.placement[2]) + dy).to_bits();
            }
        }
        self.validate_annotations(elements)
    }

    pub(crate) fn required(&self, path: &[usize]) -> oxml_layout::Result<Option<(bool, bool)>> {
        let index = self
            .entries
            .binary_search_by(|entry| entry.path.as_slice().cmp(path))
            .map_err(|_| paint_error())?;
        Ok(self.entries[index].policy)
    }

    pub(crate) fn field_ligatures(
        &self,
        path: &[usize],
    ) -> oxml_layout::Result<oxml_layout::OpenTypeLigatures> {
        let index = self
            .entries
            .binary_search_by(|entry| entry.path.as_slice().cmp(path))
            .map_err(|_| paint_error())?;
        Ok(self.entries[index].ligatures)
    }

    pub(crate) fn field_small_caps_nominal(
        &self,
        path: &[usize],
    ) -> oxml_layout::Result<Option<f64>> {
        let index = self
            .entries
            .binary_search_by(|entry| entry.path.as_slice().cmp(path))
            .map_err(|_| paint_error())?;
        Ok(self.entries[index]
            .small_caps_nominal_pt
            .map(f64::from_bits))
    }

    pub(crate) fn field_tab_aligned(
        &self,
        path: &[usize],
    ) -> oxml_layout::Result<Option<oxml_layout::TabAlignedField>> {
        let index = self
            .entries
            .binary_search_by(|entry| entry.path.as_slice().cmp(path))
            .map_err(|_| paint_error())?;
        Ok(self.entries[index].tab_aligned.map(decode_tab_aligned))
    }

    pub(crate) fn retained_bytes(&self) -> Option<usize> {
        let mut bytes = std::mem::size_of::<Self>()
            .checked_add(
                self.entries
                    .capacity()
                    .checked_mul(std::mem::size_of::<PaintEntry>())?,
            )?
            .checked_add(
                self.annotations
                    .capacity()
                    .checked_mul(std::mem::size_of::<PaintAnnotation>())?,
            )?;
        for entry in &self.entries {
            bytes = bytes.checked_add(
                entry
                    .path
                    .capacity()
                    .checked_mul(std::mem::size_of::<usize>())?,
            )?;
        }
        for annotation in &self.annotations {
            bytes = bytes
                .checked_add(
                    annotation
                        .path
                        .capacity()
                        .checked_mul(std::mem::size_of::<usize>())?,
                )?
                .checked_add(annotation.recipe.retained_bytes()?)?;
        }
        bytes = bytes.checked_add(
            self.form_lines
                .capacity()
                .checked_mul(std::mem::size_of::<FormPaintLine>())?,
        )?;
        for line in &self.form_lines {
            bytes = bytes.checked_add(
                line.path
                    .capacity()
                    .checked_mul(std::mem::size_of::<usize>())?,
            )?;
        }
        bytes.checked_add(retained_form_owner_bytes(
            self.form_lines.iter().map(|line| &line.owner),
        )?)
    }
}

impl PaintedElements {
    pub(crate) fn from_parts(
        elements: Vec<PositionedElement>,
        policies: PaintPolicies,
    ) -> oxml_layout::Result<Self> {
        policies.validate(&elements)?;
        Ok(Self { elements, policies })
    }

    pub(crate) fn into_parts(self) -> oxml_layout::Result<(Vec<PositionedElement>, PaintPolicies)> {
        self.policies.validate(&self.elements)?;
        Ok((self.elements, self.policies))
    }

    pub(crate) fn non_field(elements: Vec<PositionedElement>) -> oxml_layout::Result<Self> {
        Self::from_parts(elements, PaintPolicies::default())
    }

    /// Only the public neutral compatibility boundary may identify neutral fields.
    pub(crate) fn neutral(elements: Vec<PositionedElement>) -> oxml_layout::Result<Self> {
        fn collect(
            elements: &[PositionedElement],
            path: &mut Vec<usize>,
            entries: &mut Vec<PaintEntry>,
        ) -> oxml_layout::Result<()> {
            for (index, element) in elements.iter().enumerate() {
                path.try_reserve(1).map_err(|_| paint_error())?;
                path.push(index);
                if paint_field(element) {
                    entries.try_reserve(1).map_err(|_| paint_error())?;
                    entries.push(PaintEntry {
                        path: copy_paint_path(path)?,
                        policy: None,
                        ligatures: oxml_layout::OpenTypeLigatures::NONE,
                        small_caps_nominal_pt: None,
                        tab_aligned: None,
                        occurrence: None,
                    });
                }
                if let Some(children) = paint_children(element) {
                    collect(children, path, entries)?;
                }
                path.pop();
            }
            Ok(())
        }
        let mut policies = PaintPolicies::default();
        collect(&elements, &mut Vec::new(), &mut policies.entries)?;
        Self::from_parts(elements, policies)
    }

    pub(crate) fn push_non_field(&mut self, element: PositionedElement) -> oxml_layout::Result<()> {
        PaintPolicies::default().validate(std::slice::from_ref(&element))?;
        self.elements.try_reserve(1).map_err(|_| paint_error())?;
        self.elements.push(element);
        Ok(())
    }

    pub(crate) fn push_field(
        &mut self,
        element: PositionedElement,
        owner: FieldPaintOwner,
    ) -> oxml_layout::Result<()> {
        if !paint_field(&element) {
            return Err(paint_error());
        }
        let mut path = Vec::new();
        path.try_reserve_exact(1).map_err(|_| paint_error())?;
        path.push(self.elements.len());
        self.elements.try_reserve(1).map_err(|_| paint_error())?;
        self.policies
            .entries
            .try_reserve(1)
            .map_err(|_| paint_error())?;
        let (policy, ligatures, small_caps_nominal_pt, tab_aligned, occurrence) = match owner {
            FieldPaintOwner::Word {
                kern,
                legacy,
                ligatures,
                small_caps_nominal_pt,
                tab_aligned,
                occurrence,
            } => (
                Some((kern, legacy)),
                ligatures,
                small_caps_nominal_pt,
                tab_aligned,
                occurrence,
            ),
            FieldPaintOwner::Neutral => {
                (None, oxml_layout::OpenTypeLigatures::NONE, None, None, None)
            }
        };
        self.elements.push(element);
        self.policies.entries.push(PaintEntry {
            path,
            policy,
            ligatures,
            small_caps_nominal_pt,
            tab_aligned,
            occurrence,
        });
        Ok(())
    }

    pub(crate) fn len(&self) -> usize {
        self.elements.len()
    }
    pub(crate) fn elements(&self) -> &[PositionedElement] {
        &self.elements
    }
    pub(crate) fn coordinate_elements_mut(&mut self) -> &mut [PositionedElement] {
        &mut self.elements
    }
    pub(crate) fn policies(&self) -> &PaintPolicies {
        &self.policies
    }

    /// Checked child-forest surgery. All fallible allocation and path work precedes moving glyph storage.
    pub(crate) fn splice_at(
        &mut self,
        parent: &[usize],
        range: std::ops::Range<usize>,
        replacement: &mut Self,
    ) -> oxml_layout::Result<Self> {
        self.policies.validate(&self.elements)?;
        replacement.policies.validate(&replacement.elements)?;
        let mut children = self.elements.as_slice();
        for index in parent {
            children = children
                .get(*index)
                .and_then(paint_children)
                .ok_or_else(paint_error)?;
        }
        if range.start > range.end || range.end > children.len() {
            return Err(paint_error());
        }
        if self
            .policies
            .annotations
            .iter()
            .any(|annotation| parent.starts_with(&annotation.path))
        {
            return Err(paint_error());
        }
        let removed_len = range.end - range.start;
        let replacement_len = replacement.len();
        let final_len = children
            .len()
            .checked_sub(removed_len)
            .and_then(|n| n.checked_add(replacement_len))
            .ok_or_else(paint_error)?;
        let mut retained = Vec::new();
        let mut removed = Vec::new();
        retained
            .try_reserve(
                self.policies
                    .entries
                    .len()
                    .checked_add(replacement.policies.entries.len())
                    .ok_or_else(paint_error)?,
            )
            .map_err(|_| paint_error())?;
        removed
            .try_reserve(self.policies.entries.len())
            .map_err(|_| paint_error())?;
        for entry in &self.policies.entries {
            let mut next = PaintEntry {
                path: copy_paint_path(&entry.path)?,
                policy: entry.policy,
                ligatures: entry.ligatures,
                small_caps_nominal_pt: entry.small_caps_nominal_pt,
                tab_aligned: entry.tab_aligned,
                occurrence: entry.occurrence,
            };
            if entry.path.starts_with(parent) && entry.path.len() > parent.len() {
                let slot = entry.path[parent.len()];
                if range.contains(&slot) {
                    next.path.drain(..parent.len());
                    next.path[0] -= range.start;
                    removed.push(next);
                    continue;
                }
                if slot >= range.end {
                    next.path[parent.len()] = slot
                        .checked_sub(removed_len)
                        .and_then(|n| n.checked_add(replacement_len))
                        .ok_or_else(paint_error)?;
                }
            }
            retained.push(next);
        }
        for entry in &replacement.policies.entries {
            let mut path = Vec::new();
            path.try_reserve_exact(
                parent
                    .len()
                    .checked_add(entry.path.len())
                    .ok_or_else(paint_error)?,
            )
            .map_err(|_| paint_error())?;
            path.extend_from_slice(parent);
            path.push(
                entry.path[0]
                    .checked_add(range.start)
                    .ok_or_else(paint_error)?,
            );
            path.extend_from_slice(&entry.path[1..]);
            retained.push(PaintEntry {
                path,
                policy: entry.policy,
                ligatures: entry.ligatures,
                small_caps_nominal_pt: entry.small_caps_nominal_pt,
                tab_aligned: entry.tab_aligned,
                occurrence: entry.occurrence,
            });
        }
        retained.sort_unstable_by(|a, b| a.path.cmp(&b.path));
        if retained.windows(2).any(|pair| pair[0].path >= pair[1].path) {
            return Err(paint_error());
        }
        let mut retained_annotations = Vec::new();
        let mut removed_annotations = Vec::new();
        retained_annotations
            .try_reserve(
                self.policies
                    .annotations
                    .len()
                    .checked_add(replacement.policies.annotations.len())
                    .ok_or_else(paint_error)?,
            )
            .map_err(|_| paint_error())?;
        removed_annotations
            .try_reserve(self.policies.annotations.len())
            .map_err(|_| paint_error())?;
        for annotation in &self.policies.annotations {
            let mut next = PaintAnnotation {
                path: copy_paint_path(&annotation.path)?,
                recipe: Arc::clone(&annotation.recipe),
                kind: annotation.kind,
                base_count: annotation.base_count,
                placement: annotation.placement,
            };
            if annotation.path.starts_with(parent) && annotation.path.len() > parent.len() {
                let slot = annotation.path[parent.len()];
                if range.contains(&slot) {
                    next.path.drain(..parent.len());
                    next.path[0] -= range.start;
                    removed_annotations.push(next);
                    continue;
                }
                if slot >= range.end {
                    next.path[parent.len()] = slot
                        .checked_sub(removed_len)
                        .and_then(|n| n.checked_add(replacement_len))
                        .ok_or_else(paint_error)?;
                }
            }
            retained_annotations.push(next);
        }
        for annotation in &replacement.policies.annotations {
            let mut path = Vec::new();
            path.try_reserve_exact(
                parent
                    .len()
                    .checked_add(annotation.path.len())
                    .ok_or_else(paint_error)?,
            )
            .map_err(|_| paint_error())?;
            path.extend_from_slice(parent);
            path.push(
                annotation.path[0]
                    .checked_add(range.start)
                    .ok_or_else(paint_error)?,
            );
            path.extend_from_slice(&annotation.path[1..]);
            retained_annotations.push(PaintAnnotation {
                path,
                recipe: Arc::clone(&annotation.recipe),
                kind: annotation.kind,
                base_count: annotation.base_count,
                placement: annotation.placement,
            });
        }
        retained_annotations.sort_unstable_by(|a, b| a.path.cmp(&b.path));
        let mut retained_form_lines = Vec::new();
        let mut removed_form_lines = Vec::new();
        retained_form_lines
            .try_reserve(
                self.policies
                    .form_lines
                    .len()
                    .checked_add(replacement.policies.form_lines.len())
                    .ok_or_else(paint_error)?,
            )
            .map_err(|_| paint_error())?;
        removed_form_lines
            .try_reserve(self.policies.form_lines.len())
            .map_err(|_| paint_error())?;
        for line in &self.policies.form_lines {
            let mut next = FormPaintLine {
                path: copy_paint_path(&line.path)?,
                ..line.clone()
            };
            if next.path.starts_with(parent)
                && let Some(slot) = next.path.get(parent.len()).copied()
            {
                if range.contains(&slot) {
                    next.path.drain(..parent.len());
                    next.path[0] -= range.start;
                    removed_form_lines.push(next);
                    continue;
                }
                if slot >= range.end {
                    next.path[parent.len()] = slot
                        .checked_sub(removed_len)
                        .and_then(|n| n.checked_add(replacement_len))
                        .ok_or_else(paint_error)?;
                }
            }
            retained_form_lines.push(next);
        }
        for line in &replacement.policies.form_lines {
            let length = parent
                .len()
                .checked_add(line.path.len())
                .ok_or_else(paint_error)?;
            let mut path = Vec::new();
            path.try_reserve_exact(length).map_err(|_| paint_error())?;
            path.extend_from_slice(parent);
            path.push(
                line.path[0]
                    .checked_add(range.start)
                    .ok_or_else(paint_error)?,
            );
            path.extend_from_slice(&line.path[1..]);
            retained_form_lines.push(FormPaintLine {
                path,
                ..line.clone()
            });
        }
        retained_form_lines.sort_unstable_by(|a, b| a.path.cmp(&b.path));
        let mut final_elements = Vec::new();
        let mut removed_elements = Vec::new();
        final_elements
            .try_reserve_exact(final_len)
            .map_err(|_| paint_error())?;
        removed_elements
            .try_reserve_exact(removed_len)
            .map_err(|_| paint_error())?;
        let mut destination = &mut self.elements;
        for index in parent {
            destination =
                paint_children_mut(&mut destination[*index]).expect("validated child forest");
        }
        for (index, element) in std::mem::take(destination).into_iter().enumerate() {
            if index == range.start {
                final_elements.append(&mut replacement.elements);
            }
            if range.contains(&index) {
                removed_elements.push(element);
            } else {
                final_elements.push(element);
            }
        }
        if range.start == children_len_before(final_len, removed_len, replacement_len) {
            final_elements.append(&mut replacement.elements);
        }
        *destination = final_elements;
        self.policies.entries = retained;
        self.policies.annotations = retained_annotations;
        self.policies.form_lines = retained_form_lines;
        replacement.policies.form_lines.clear();
        replacement.policies.entries.clear();
        replacement.policies.annotations.clear();
        Ok(Self {
            elements: removed_elements,
            policies: PaintPolicies {
                entries: removed,
                annotations: removed_annotations,
                form_lines: removed_form_lines,
            },
        })
    }

    pub(crate) fn append(&mut self, other: &mut Self) -> oxml_layout::Result<()> {
        self.splice_at(&[], self.len()..self.len(), other)?;
        Ok(())
    }

    pub(crate) fn split_off(&mut self, index: usize) -> oxml_layout::Result<Self> {
        self.splice_at(&[], index..self.len(), &mut Self::default())
    }

    pub(crate) fn permute_at(
        &mut self,
        parent: &[usize],
        positions: &[usize],
        old_for_destination: &[usize],
    ) -> oxml_layout::Result<()> {
        self.policies.validate(&self.elements)?;
        if self
            .policies
            .annotations
            .iter()
            .any(|annotation| parent.starts_with(&annotation.path))
        {
            return Err(paint_error());
        }
        let mut children = self.elements.as_slice();
        for index in parent {
            children = children
                .get(*index)
                .and_then(paint_children)
                .ok_or_else(paint_error)?;
        }
        if positions.len() != old_for_destination.len()
            || positions.windows(2).any(|p| p[0] >= p[1])
            || positions.last().is_some_and(|i| *i >= children.len())
        {
            return Err(paint_error());
        }
        let mut inverse = Vec::new();
        inverse
            .try_reserve_exact(positions.len())
            .map_err(|_| paint_error())?;
        inverse.resize(positions.len(), usize::MAX);
        for (destination, old) in old_for_destination.iter().copied().enumerate() {
            if old >= inverse.len() || inverse[old] != usize::MAX {
                return Err(paint_error());
            }
            inverse[old] = destination;
        }
        let mut entries = Vec::new();
        entries
            .try_reserve_exact(self.policies.entries.len())
            .map_err(|_| paint_error())?;
        for entry in &self.policies.entries {
            entries.push(PaintEntry {
                path: copy_paint_path(&entry.path)?,
                policy: entry.policy,
                ligatures: entry.ligatures,
                small_caps_nominal_pt: entry.small_caps_nominal_pt,
                tab_aligned: entry.tab_aligned,
                occurrence: entry.occurrence,
            });
        }
        for entry in &mut entries {
            if entry.path.starts_with(parent)
                && entry.path.len() > parent.len()
                && let Ok(old) = positions.binary_search(&entry.path[parent.len()])
            {
                entry.path[parent.len()] = positions[inverse[old]];
            }
        }
        entries.sort_unstable_by(|a, b| a.path.cmp(&b.path));
        let mut annotations = Vec::new();
        annotations
            .try_reserve_exact(self.policies.annotations.len())
            .map_err(|_| paint_error())?;
        for annotation in &self.policies.annotations {
            let mut path = copy_paint_path(&annotation.path)?;
            if path.starts_with(parent)
                && path.len() > parent.len()
                && let Ok(old) = positions.binary_search(&path[parent.len()])
            {
                path[parent.len()] = positions[inverse[old]];
            }
            annotations.push(PaintAnnotation {
                path,
                recipe: Arc::clone(&annotation.recipe),
                kind: annotation.kind,
                base_count: annotation.base_count,
                placement: annotation.placement,
            });
        }
        annotations.sort_unstable_by(|a, b| a.path.cmp(&b.path));
        let mut form_lines = Vec::new();
        form_lines
            .try_reserve_exact(self.policies.form_lines.len())
            .map_err(|_| paint_error())?;
        for line in &self.policies.form_lines {
            let mut path = copy_paint_path(&line.path)?;
            if path.starts_with(parent)
                && let Some(slot) = path.get(parent.len()).copied()
                && let Ok(old) = positions.binary_search(&slot)
            {
                path[parent.len()] = positions[inverse[old]];
            }
            form_lines.push(FormPaintLine {
                path,
                ..line.clone()
            });
        }
        form_lines.sort_unstable_by(|a, b| a.path.cmp(&b.path));
        let mut slots = Vec::new();
        slots
            .try_reserve_exact(positions.len())
            .map_err(|_| paint_error())?;
        let mut destination = &mut self.elements;
        for index in parent {
            destination =
                paint_children_mut(&mut destination[*index]).expect("validated child forest");
        }
        for position in positions {
            slots.push(Some(std::mem::replace(
                &mut destination[*position],
                PositionedElement::MarkedContent {
                    structure: None,
                    children: Vec::new(),
                },
            )));
        }
        for (position, old) in positions.iter().zip(old_for_destination) {
            destination[*position] = slots[*old].take().expect("validated permutation");
        }
        self.policies.entries = entries;
        self.policies.annotations = annotations;
        self.policies.form_lines = form_lines;
        Ok(())
    }

    pub(crate) fn wrap(mut self, mut shell: PositionedElement) -> oxml_layout::Result<Self> {
        self.policies.validate(&self.elements)?;
        if paint_children(&shell).is_none_or(|children| !children.is_empty()) {
            return Err(paint_error());
        }
        for entry in &mut self.policies.entries {
            entry.path.try_reserve(1).map_err(|_| paint_error())?;
            entry.path.insert(0, 0);
        }
        for annotation in &mut self.policies.annotations {
            annotation.path.try_reserve(1).map_err(|_| paint_error())?;
            annotation.path.insert(0, 0);
        }
        for line in &mut self.policies.form_lines {
            line.path.try_reserve(1).map_err(|_| paint_error())?;
            line.path.insert(0, 0);
        }
        let mut roots = Vec::new();
        roots.try_reserve_exact(1).map_err(|_| paint_error())?;
        *paint_children_mut(&mut shell).expect("validated wrapper") = self.elements;
        roots.push(shell);
        self.elements = roots;
        Ok(self)
    }
}

impl PaintPolicies {
    /// Emit from a known producer before its private context is erased.
    pub(crate) fn emit(
        &mut self,
        elements: &mut Vec<PositionedElement>,
        element: PositionedElement,
        owner: FieldPaintOwner,
    ) -> oxml_layout::Result<()> {
        self.validate(elements)?;
        let mut output = PaintedElements {
            elements: std::mem::take(elements),
            policies: std::mem::take(self),
        };
        let result = if paint_field(&element) {
            output.push_field(element, owner)
        } else {
            output.push_non_field(element)
        };
        *elements = output.elements;
        *self = output.policies;
        result
    }

    pub(crate) fn append(
        &mut self,
        elements: &mut Vec<PositionedElement>,
        mut other: PaintedElements,
    ) -> oxml_layout::Result<()> {
        self.validate(elements)?;
        let mut output = PaintedElements {
            elements: std::mem::take(elements),
            policies: std::mem::take(self),
        };
        let result = output.append(&mut other);
        *elements = output.elements;
        *self = output.policies;
        result
    }

    /// Wrap every top-level element that is neither `MarkedContent` nor
    /// `LinkAnnotation` inside an artifact `MarkedContent` shell in a single
    /// linear pass, updating every tracked policy path from `[i, ..]` to
    /// `[i, 0, ..]`.
    pub(crate) fn wrap_top_level_artifacts(
        &mut self,
        elements: &mut [PositionedElement],
    ) -> oxml_layout::Result<()> {
        self.validate(elements)?;
        let mut wrapped = Vec::new();
        wrapped
            .try_reserve_exact(elements.len())
            .map_err(|_| paint_error())?;
        let mut wrapped_count = 0usize;
        for element in elements.iter() {
            let is_wrapped = !matches!(
                element,
                PositionedElement::MarkedContent { .. } | PositionedElement::LinkAnnotation { .. }
            );
            wrapped.push(is_wrapped);
            if is_wrapped {
                wrapped_count += 1;
            }
        }
        if wrapped_count == 0 {
            return Ok(());
        }
        let mut child_vecs: Vec<Vec<PositionedElement>> = Vec::new();
        child_vecs
            .try_reserve_exact(wrapped_count)
            .map_err(|_| paint_error())?;
        for _ in 0..wrapped_count {
            let mut children = Vec::new();
            children.try_reserve_exact(1).map_err(|_| paint_error())?;
            child_vecs.push(children);
        }
        for entry in &mut self.entries {
            if entry
                .path
                .first()
                .copied()
                .is_some_and(|index| wrapped[index])
            {
                entry.path.try_reserve(1).map_err(|_| paint_error())?;
            }
        }
        for annotation in &mut self.annotations {
            if annotation
                .path
                .first()
                .copied()
                .is_some_and(|index| wrapped[index])
            {
                annotation.path.try_reserve(1).map_err(|_| paint_error())?;
            }
        }
        for line in &mut self.form_lines {
            if line
                .path
                .first()
                .copied()
                .is_some_and(|index| wrapped[index])
            {
                line.path.try_reserve(1).map_err(|_| paint_error())?;
            }
        }
        // All fallible allocations succeeded; mutate elements and policy paths
        // infallibly so they stay synchronized.
        let mut child_iter = child_vecs.into_iter();
        for (slot, is_wrapped) in elements.iter_mut().zip(wrapped.iter().copied()) {
            if !is_wrapped {
                continue;
            }
            let mut children = child_iter
                .next()
                .expect("pre-allocated child vector for each wrapped artifact");
            let original = std::mem::replace(
                slot,
                PositionedElement::MarkedContent {
                    structure: None,
                    children: Vec::new(),
                },
            );
            children.push(original);
            if let PositionedElement::MarkedContent {
                children: shell_children,
                ..
            } = slot
            {
                *shell_children = children;
            }
        }
        for entry in &mut self.entries {
            if entry
                .path
                .first()
                .copied()
                .is_some_and(|index| wrapped[index])
            {
                entry.path.insert(1, 0);
            }
        }
        for annotation in &mut self.annotations {
            if annotation
                .path
                .first()
                .copied()
                .is_some_and(|index| wrapped[index])
            {
                annotation.path.insert(1, 0);
            }
        }
        for line in &mut self.form_lines {
            if line
                .path
                .first()
                .copied()
                .is_some_and(|index| wrapped[index])
            {
                line.path.insert(1, 0);
            }
        }
        self.validate(elements)?;
        Ok(())
    }

    pub(crate) fn permute(
        &mut self,
        elements: &mut Vec<PositionedElement>,
        positions: &[usize],
        old_for_destination: &[usize],
    ) -> oxml_layout::Result<()> {
        self.validate(elements)?;
        let mut output = PaintedElements {
            elements: std::mem::take(elements),
            policies: std::mem::take(self),
        };
        let result = output.permute_at(&[], positions, old_for_destination);
        *elements = output.elements;
        *self = output.policies;
        result
    }
}

#[derive(Debug, Clone, Default)]
pub(crate) struct PaintLayers {
    pub behind: PaintedElements,
    pub regular: PaintedElements,
    pub front: PaintedElements,
    /// Per-anchor `(relative_height, PaintedElements)` batches stably sorted
    /// in ascending z-order before flattening into `behind` / `front`.
    pub behind_z: Vec<(u32, PaintedElements)>,
    pub front_z: Vec<(u32, PaintedElements)>,
}

impl PaintLayers {
    pub(crate) fn scope_repeated_forms(&mut self, scope: u64) -> bool {
        let mut scoped = false;
        for layer in [&mut self.behind, &mut self.regular, &mut self.front]
            .into_iter()
            .chain(self.behind_z.iter_mut().map(|(_, layer)| layer))
            .chain(self.front_z.iter_mut().map(|(_, layer)| layer))
        {
            for line in &mut layer.policies.form_lines {
                line.repeat_scope = Some(scope);
                scoped = true;
            }
        }
        scoped
    }

    pub(crate) fn accept_note(
        &mut self,
        note: oxml_layout::Result<(f64, PaintLayers)>,
    ) -> oxml_layout::Result<f64> {
        let (height, mut layers) = note?;
        self.append(&mut layers)?;
        Ok(height)
    }

    pub(crate) fn append(&mut self, other: &mut Self) -> oxml_layout::Result<()> {
        self.behind.append(&mut other.behind)?;
        self.regular.append(&mut other.regular)?;
        self.front.append(&mut other.front)?;
        self.behind_z.append(&mut other.behind_z);
        self.front_z.append(&mut other.front_z);
        Ok(())
    }

    pub(crate) fn flush_z_layers(&mut self) -> oxml_layout::Result<()> {
        if !self.behind_z.is_empty() {
            let mut batches = std::mem::take(&mut self.behind_z);
            batches.sort_by_key(|(z, _)| *z);
            for (_, mut produced) in batches {
                self.behind.append(&mut produced)?;
            }
        }
        if !self.front_z.is_empty() {
            let mut batches = std::mem::take(&mut self.front_z);
            batches.sort_by_key(|(z, _)| *z);
            for (_, mut produced) in batches {
                self.front.append(&mut produced)?;
            }
        }
        Ok(())
    }

    pub(crate) fn flatten(mut self) -> oxml_layout::Result<PaintedElements> {
        self.flush_z_layers()?;
        self.behind.append(&mut self.regular)?;
        self.behind.append(&mut self.front)?;
        Ok(self.behind)
    }
}

impl WordParagraphPaint {
    pub(crate) fn remap_sources(
        &mut self,
        nodes: &std::collections::HashMap<SourceNodeId, SourceNodeId>,
    ) -> oxml_layout::Result<()> {
        for form in self
            .inline_forms
            .iter_mut()
            .chain(self.logical_forms.iter_mut().map(|(_, owner)| owner))
        {
            let node = *nodes.get(&form.node).ok_or_else(paint_error)?;
            Arc::make_mut(form).rebind(node);
        }
        for (paragraph, form) in &mut self.block_forms {
            *paragraph = *nodes.get(paragraph).ok_or_else(paint_error)?;
            let node = *nodes.get(&form.node).ok_or_else(paint_error)?;
            Arc::make_mut(form).rebind(node);
        }
        for (_, occurrence) in &mut self.field_occurrences {
            occurrence.source.node = *nodes.get(&occurrence.source.node).ok_or_else(paint_error)?;
        }
        for annotation in &mut self.input_annotations {
            let recipe = Arc::make_mut(&mut annotation.recipe);
            recipe.occurrence.source.node = *nodes
                .get(&recipe.occurrence.source.node)
                .ok_or_else(paint_error)?;
            if let Some(span) = &mut recipe.source_span {
                span.node = *nodes.get(&span.node).ok_or_else(paint_error)?;
            }
            annotation.policies.remap_sources(nodes)?;
        }
        for group in &mut self.input_inline_groups {
            group.policies.remap_sources(nodes)?;
        }
        for row in &mut self.rows {
            row.policies.remap_sources(nodes)?;
        }
        for anchor in &mut self.anchors {
            match anchor {
                WordAnchorPaint::Image => {}
                WordAnchorPaint::Group { policies } => policies.remap_sources(nodes)?,
                WordAnchorPaint::Shape { paragraphs } => {
                    for paragraph in paragraphs {
                        paragraph.remap_sources(nodes)?;
                    }
                }
            }
        }
        Ok(())
    }

    pub(crate) fn rebind_source(&mut self, node: Option<SourceNodeId>) -> oxml_layout::Result<()> {
        let Some(node) = node else {
            if !self.input_annotations.is_empty()
                || self.input_inline_groups.iter().any(|group| {
                    group.policies.has_forms() || !group.policies.annotations.is_empty()
                })
                || self.anchors.iter().any(|anchor| {
                    matches!(
                        anchor,
                        WordAnchorPaint::Group { policies }
                            if policies.has_forms() || !policies.annotations.is_empty()
                    )
                })
            {
                return Err(paint_error());
            }
            self.field_occurrences.clear();
            return Ok(());
        };
        for form in self
            .inline_forms
            .iter_mut()
            .chain(self.logical_forms.iter_mut().map(|(_, owner)| owner))
        {
            Arc::make_mut(form).rebind(node);
        }
        for (_, occurrence) in &mut self.field_occurrences {
            occurrence.source.node = node;
        }
        for annotation in &mut self.input_annotations {
            let recipe = Arc::make_mut(&mut annotation.recipe);
            recipe.occurrence.source.node = node;
            if let Some(span) = &mut recipe.source_span {
                span.node = node;
            }
            annotation.policies.rebind_source(node);
        }
        for group in &mut self.input_inline_groups {
            group.policies.rebind_source(node);
        }
        for row in &mut self.rows {
            row.policies.rebind_source(node);
        }
        for anchor in &mut self.anchors {
            match anchor {
                WordAnchorPaint::Image | WordAnchorPaint::Shape { .. } => {}
                WordAnchorPaint::Group { policies } => policies.rebind_source(node),
            }
        }
        Ok(())
    }
}

impl PaintPolicies {
    fn remap_sources(
        &mut self,
        nodes: &std::collections::HashMap<SourceNodeId, SourceNodeId>,
    ) -> oxml_layout::Result<()> {
        for line in &mut self.form_lines {
            let node = *nodes.get(&line.owner.node).ok_or_else(paint_error)?;
            Arc::make_mut(&mut line.owner).rebind(node);
        }
        for entry in &mut self.entries {
            if let Some(occurrence) = &mut entry.occurrence {
                occurrence.source.node =
                    *nodes.get(&occurrence.source.node).ok_or_else(paint_error)?;
            }
        }
        for annotation in &mut self.annotations {
            let recipe = Arc::make_mut(&mut annotation.recipe);
            recipe.occurrence.source.node = *nodes
                .get(&recipe.occurrence.source.node)
                .ok_or_else(paint_error)?;
            if let Some(span) = &mut recipe.source_span {
                span.node = *nodes.get(&span.node).ok_or_else(paint_error)?;
            }
        }
        Ok(())
    }

    fn rebind_source(&mut self, node: SourceNodeId) {
        for line in &mut self.form_lines {
            Arc::make_mut(&mut line.owner).rebind(node);
        }
        for entry in &mut self.entries {
            if let Some(occurrence) = &mut entry.occurrence {
                occurrence.source.node = node;
            }
        }
        for annotation in &mut self.annotations {
            let recipe = Arc::make_mut(&mut annotation.recipe);
            recipe.occurrence.source.node = node;
            if let Some(span) = &mut recipe.source_span {
                span.node = node;
            }
        }
    }
}

impl PaintedElements {
    pub(crate) fn clear_annotation_kind(&mut self, path: &[usize]) -> oxml_layout::Result<()> {
        self.policies.validate(&self.elements)?;
        let index = self
            .policies
            .annotations
            .binary_search_by(|annotation| annotation.path.as_slice().cmp(path))
            .map_err(|_| paint_error())?;
        let mut recipe = self.policies.annotations[index].recipe.as_ref().clone();
        recipe.field_kind = None;
        let recipe = Arc::new(recipe);
        for entry in self
            .policies
            .entries
            .iter()
            .filter(|entry| entry.path.starts_with(path))
        {
            match paint_at_path_mut(&mut self.elements, &entry.path)
                .expect("validated annotation base leaf")
            {
                PositionedElement::Text(run) => run.field_kind = None,
                PositionedElement::MultilingualText(run) => run.field_kind = None,
                _ => unreachable!("validated annotation base kind"),
            }
        }
        self.policies.annotations[index].recipe = recipe;
        Ok(())
    }
}

fn paint_at_path_mut<'a>(
    mut elements: &'a mut Vec<PositionedElement>,
    path: &[usize],
) -> Option<&'a mut PositionedElement> {
    let (last, parents) = path.split_last()?;
    for index in parents {
        elements = paint_children_mut(elements.get_mut(*index)?)?;
    }
    elements.get_mut(*last)
}

impl RowSemantics {
    pub(crate) fn with_repetition_scope(&self, scope: u64) -> oxml_layout::Result<Option<Self>> {
        let mut owners = std::collections::HashSet::new();
        collect_row_annotation_owners(self, &mut owners)?;
        if owners.is_empty() {
            return Ok(None);
        }
        let mut repeated = self.clone();
        rescope_row_annotations(&mut repeated, &owners, scope);
        Ok(Some(repeated))
    }
}

fn collect_row_annotation_owners(
    row: &RowSemantics,
    owners: &mut std::collections::HashSet<WordFieldOccurrence>,
) -> oxml_layout::Result<()> {
    for cell in &row.cells {
        for block in &cell.blocks {
            match block {
                CellBlockSemantics::Paragraph(paragraph) => {
                    collect_paint_annotation_owners(&paragraph.paint, owners)?
                }
                CellBlockSemantics::Table(table) => {
                    for row in &table.rows {
                        collect_row_annotation_owners(row, owners)?;
                    }
                }
            }
        }
    }
    Ok(())
}

fn collect_paint_annotation_owners(
    paint: &WordParagraphPaint,
    owners: &mut std::collections::HashSet<WordFieldOccurrence>,
) -> oxml_layout::Result<()> {
    owners
        .try_reserve(paint.input_annotations.len())
        .map_err(|_| paint_error())?;
    owners.extend(
        paint
            .input_annotations
            .iter()
            .map(|annotation| annotation.recipe.occurrence),
    );
    for group in &paint.input_inline_groups {
        let occurrences = group.policies.annotation_occurrences()?;
        owners
            .try_reserve(occurrences.len())
            .map_err(|_| paint_error())?;
        owners.extend(occurrences);
    }
    for row in &paint.rows {
        let occurrences = row.policies.annotation_occurrences()?;
        owners
            .try_reserve(occurrences.len())
            .map_err(|_| paint_error())?;
        owners.extend(occurrences);
    }
    for anchor in &paint.anchors {
        match anchor {
            WordAnchorPaint::Image => {}
            WordAnchorPaint::Group { policies } => {
                let occurrences = policies.annotation_occurrences()?;
                owners
                    .try_reserve(occurrences.len())
                    .map_err(|_| paint_error())?;
                owners.extend(occurrences);
            }
            WordAnchorPaint::Shape { paragraphs } => {
                for paragraph in paragraphs {
                    collect_paint_annotation_owners(paragraph, owners)?;
                }
            }
        }
    }
    Ok(())
}

fn rescope_row_annotations(
    row: &mut RowSemantics,
    owners: &std::collections::HashSet<WordFieldOccurrence>,
    scope: u64,
) {
    for cell in &mut row.cells {
        for block in &mut cell.blocks {
            match block {
                CellBlockSemantics::Paragraph(paragraph) => {
                    rescope_paint_annotations(Arc::make_mut(&mut paragraph.paint), owners, scope)
                }
                CellBlockSemantics::Table(table) => {
                    for row in &mut table.rows {
                        rescope_row_annotations(row, owners, scope);
                    }
                }
            }
        }
    }
}

fn rescope_paint_annotations(
    paint: &mut WordParagraphPaint,
    owners: &std::collections::HashSet<WordFieldOccurrence>,
    scope: u64,
) {
    for (_, occurrence) in &mut paint.field_occurrences {
        if owners.contains(occurrence) {
            occurrence.paint_scope = scope;
        }
    }
    for annotation in &mut paint.input_annotations {
        if owners.contains(&annotation.recipe.occurrence) {
            Arc::make_mut(&mut annotation.recipe).occurrence.paint_scope = scope;
        }
        annotation.policies.rescope_annotations(owners, scope);
    }
    for group in &mut paint.input_inline_groups {
        group.policies.rescope_annotations(owners, scope);
    }
    for row in &mut paint.rows {
        row.policies.rescope_annotations(owners, scope);
    }
    for anchor in &mut paint.anchors {
        match anchor {
            WordAnchorPaint::Image => {}
            WordAnchorPaint::Group { policies } => policies.rescope_annotations(owners, scope),
            WordAnchorPaint::Shape { paragraphs } => {
                for paragraph in paragraphs {
                    rescope_paint_annotations(paragraph, owners, scope);
                }
            }
        }
    }
}

impl PaintPolicies {
    fn rescope_annotations(
        &mut self,
        owners: &std::collections::HashSet<WordFieldOccurrence>,
        scope: u64,
    ) {
        for entry in &mut self.entries {
            if let Some(occurrence) = &mut entry.occurrence
                && owners.contains(occurrence)
            {
                occurrence.paint_scope = scope;
            }
        }
        for annotation in &mut self.annotations {
            if owners.contains(&annotation.recipe.occurrence) {
                Arc::make_mut(&mut annotation.recipe).occurrence.paint_scope = scope;
            }
        }
    }
}

fn children_len_before(final_len: usize, removed_len: usize, replacement_len: usize) -> usize {
    final_len - replacement_len + removed_len
}

#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ParagraphSemantics {
    pub paint: Arc<WordParagraphPaint>,
    pub tb_rl_exact_baseline: Option<(f64, bool)>,
    // Facing group edges are removed only on transient layout clones.
    pub border_group_before: bool,
    pub source_node: Option<Option<SourceNodeId>>,
    pub structure_id: Option<StructureId>,
    pub reflow_direction: TextDirection,
}

#[derive(Debug, Clone, PartialEq)]
pub(crate) enum CellBlockSemantics {
    Paragraph(ParagraphSemantics),
    Table(TableSemantics),
}

#[derive(Debug, Clone, PartialEq)]
pub(crate) struct CellSemantics {
    pub blocks: Vec<CellBlockSemantics>,
}

#[derive(Debug, Clone, PartialEq)]
pub(crate) struct RowSemantics {
    pub cells: Vec<CellSemantics>,
    pub has_revision_bar: bool,
    pub deleted_cell_authors: Vec<String>,
    pub inserted_cell_authors: Vec<String>,
}

#[derive(Debug, Clone, PartialEq)]
pub(crate) struct TableSemantics {
    pub rows: Vec<RowSemantics>,
}

#[derive(Debug, Clone)]
pub(crate) enum SharedLayoutBlock {
    Owned {
        semantics: Option<ParagraphSemantics>,
        border_group_before: bool,
        block: Box<LayoutBlock>,
        reflow_direction: TextDirection,
        body_index: Option<usize>,
    },
    Paragraph {
        block: Arc<ParagraphBlock>,
        semantics: ParagraphSemantics,
        body_index: Option<usize>,
    },
    Table {
        block: Arc<TableBlock>,
        semantics: TableSemantics,
        body_index: Option<usize>,
    },
}

impl SharedLayoutBlock {
    pub(crate) fn set_body_index(&mut self, body_index: usize) {
        match self {
            Self::Owned {
                body_index: owner, ..
            }
            | Self::Paragraph {
                body_index: owner, ..
            }
            | Self::Table {
                body_index: owner, ..
            } => *owner = Some(body_index),
        }
    }
}

/// Actual private paint authorities. Ordinary frames depend on authored exact
/// height, while rotated body text also requires the existing face metric.
#[derive(Clone, Copy)]
pub(crate) enum ParagraphPaintBaseline<'a> {
    RotatedExact {
        height: f64,
        central: bool,
        fm: &'a oxml_layout::FontManager,
    },
    OrdinaryFrameExact {
        height: f64,
    },
    HorizontalBody(HorizontalBodyBaseline),
}

#[derive(Clone, Copy)]
pub(crate) struct ParagraphView<'a> {
    pub line_start: usize,
    pub paint: Option<&'a WordParagraphPaint>,
    pub baseline_policy: Option<ParagraphPaintBaseline<'a>>,
    pub line_gaps: &'a [f64],
    pub border_group_before: bool,
    pub block: &'a ParagraphBlock,
    pub semantics: Option<&'a ParagraphSemantics>,
    pub reflow_direction: TextDirection,
    pub reflow_allowed: bool,
    pub even_page: bool,
}

impl Deref for ParagraphView<'_> {
    type Target = ParagraphBlock;

    fn deref(&self) -> &Self::Target {
        self.block
    }
}

impl ParagraphView<'_> {
    pub fn content_height(self) -> f64 {
        self.block.content_height() + self.line_gaps.iter().sum::<f64>()
    }

    pub fn source_node(self) -> Option<Option<SourceNodeId>> {
        self.semantics.and_then(|semantics| semantics.source_node)
    }

    pub fn structure_id(self) -> Option<StructureId> {
        self.semantics
            .map_or(self.block.structure_id, |semantics| semantics.structure_id)
    }
}

#[derive(Clone, Copy)]
pub(crate) struct TableView<'a> {
    pub block: &'a TableBlock,
    pub semantics: Option<&'a TableSemantics>,
}

impl Deref for TableView<'_> {
    type Target = TableBlock;

    fn deref(&self) -> &Self::Target {
        self.block
    }
}

pub(crate) trait LayoutBlockLike {
    fn paragraph(&self) -> Option<ParagraphView<'_>>;
    fn table(&self) -> Option<TableView<'_>>;

    fn body_index(&self) -> Option<usize> {
        None
    }

    fn paint_owner_valid(&self) -> bool {
        true
    }

    fn content_height(&self) -> f64 {
        self.paragraph().map_or_else(
            || self.table().unwrap().content_height(),
            |p| p.content_height(),
        )
    }

    fn space_before(&self) -> f64 {
        self.paragraph()
            .map_or(0.0, |paragraph| paragraph.space_before)
    }

    fn space_after(&self) -> f64 {
        self.paragraph()
            .map_or(0.0, |paragraph| paragraph.space_after)
    }

    fn page_break_before(&self) -> bool {
        self.paragraph()
            .is_some_and(|paragraph| paragraph.page_break_before)
    }
}

impl LayoutBlockLike for LayoutBlock {
    fn paragraph(&self) -> Option<ParagraphView<'_>> {
        match self {
            Self::Paragraph(block) => Some(ParagraphView {
                line_start: 0,
                paint: None,
                baseline_policy: None,
                line_gaps: &[],
                border_group_before: false,
                block,
                semantics: None,
                reflow_direction: TextDirection::Auto,
                reflow_allowed: true,
                even_page: false,
            }),
            Self::Table(_) => None,
        }
    }

    fn table(&self) -> Option<TableView<'_>> {
        match self {
            Self::Paragraph(_) => None,
            Self::Table(block) => Some(TableView {
                block,
                semantics: None,
            }),
        }
    }
}

impl LayoutBlockLike for SharedLayoutBlock {
    fn paint_owner_valid(&self) -> bool {
        match self {
            Self::Owned {
                block, semantics, ..
            } => block.paragraph().is_some() == semantics.is_some(),
            Self::Paragraph { .. } | Self::Table { .. } => true,
        }
    }

    fn paragraph(&self) -> Option<ParagraphView<'_>> {
        match self {
            Self::Owned {
                block,
                border_group_before,
                reflow_direction,
                semantics,
                ..
            } => block.paragraph().map(|mut paragraph| {
                paragraph.semantics = semantics.as_ref();
                paragraph.reflow_direction = *reflow_direction;
                paragraph.border_group_before = *border_group_before;
                paragraph
            }),
            Self::Paragraph {
                block, semantics, ..
            } => Some(ParagraphView {
                line_start: 0,
                paint: None,
                baseline_policy: None,
                line_gaps: &[],
                border_group_before: semantics.border_group_before,
                block,
                semantics: Some(semantics),
                reflow_direction: semantics.reflow_direction,
                reflow_allowed: true,
                even_page: false,
            }),
            Self::Table { .. } => None,
        }
    }

    fn table(&self) -> Option<TableView<'_>> {
        match self {
            Self::Owned { block, .. } => block.table(),
            Self::Paragraph { .. } => None,
            Self::Table {
                block, semantics, ..
            } => Some(TableView {
                block,
                semantics: Some(semantics),
            }),
        }
    }

    fn body_index(&self) -> Option<usize> {
        match self {
            Self::Owned { body_index, .. }
            | Self::Paragraph { body_index, .. }
            | Self::Table { body_index, .. } => *body_index,
        }
    }
}

impl LayoutBlock {
    /// Total height including spacing.
    pub fn total_height(&self) -> f64 {
        match self {
            LayoutBlock::Paragraph(p) => p.total_height(),
            LayoutBlock::Table(t) => t.total_height(),
        }
    }

    /// Content height without spacing.
    pub fn content_height(&self) -> f64 {
        match self {
            LayoutBlock::Paragraph(p) => p.content_height(),
            LayoutBlock::Table(t) => t.content_height(),
        }
    }

    pub fn space_before(&self) -> f64 {
        match self {
            LayoutBlock::Paragraph(p) => p.space_before,
            LayoutBlock::Table(_) => 0.0,
        }
    }

    pub fn space_after(&self) -> f64 {
        match self {
            LayoutBlock::Paragraph(p) => p.space_after,
            LayoutBlock::Table(_) => 0.0,
        }
    }

    pub fn keep_next(&self) -> bool {
        match self {
            LayoutBlock::Paragraph(p) => p.keep_next,
            LayoutBlock::Table(_) => false,
        }
    }

    pub fn keep_lines(&self) -> bool {
        match self {
            LayoutBlock::Paragraph(p) => p.keep_lines,
            LayoutBlock::Table(_) => false,
        }
    }

    pub fn page_break_before(&self) -> bool {
        match self {
            LayoutBlock::Paragraph(p) => p.page_break_before,
            LayoutBlock::Table(_) => false,
        }
    }

    pub fn widow_control(&self) -> bool {
        match self {
            LayoutBlock::Paragraph(p) => p.widow_control,
            LayoutBlock::Table(_) => false,
        }
    }
}

/// What a paragraph needs in order to be broken into lines again.
///
/// Whether a floating drawing overlaps a line is only known once the paragraph
/// has a position on a page, which is after layout and during pagination. The
/// inputs to line breaking therefore have to survive that far.
///
/// `InlineItem::Text` holds the same shaped glyphs `LayoutLine` already holds,
/// so this roughly doubles a paragraph's text memory. It is carried only when
/// the document contains a drawing that wraps, which nearly none do.
#[derive(Debug, Clone)]
pub struct ParagraphReflow {
    pub items: Vec<InlineItem>,
    pub params: LineBreakParams,
    /// The section grid pitch this paragraph's line advance snaps to.
    ///
    /// `LineBreakParams` has no grid, so a re-break around a float would
    /// leave the grid without this. It is `None` for every paragraph off the
    /// grid, including one on an exact `w:lineRule`, so an ungridded reflow
    /// takes the arithmetic it always took.
    pub grid_line_pitch_pt: Option<f64>,
    /// Word's measure of the paragraph mark, which a re-broken line holding
    /// only inline objects takes its proportional spacing from.
    pub paragraph_mark: Option<FontMetrics>,
}

/// A laid-out paragraph with its lines and spacing.
#[derive(Debug, Clone)]
pub struct ParagraphBlock {
    /// Laid-out lines.
    pub lines: Vec<LayoutLine>,
    /// The colour of the change bar the tracked projection draws beside the
    /// paragraph, `None` when it shows no revision.
    pub change_bar: Option<Color>,
    /// Floating drawings anchored to this paragraph.
    ///
    /// These travel with the paragraph so the paginator can resolve a
    /// paragraph-relative or line-relative offset once it knows where the
    /// paragraph actually landed.
    pub anchored: Vec<AnchoredDrawing>,
    /// Space before the paragraph in points.
    pub space_before: f64,
    /// Space after the paragraph in points.
    pub space_after: f64,
    /// Paragraph borders.
    pub borders: Option<CT_PBdr>,
    /// Background shading color.
    pub shading: Option<Color>,
    /// Left indent in points.
    pub indent_left: f64,
    /// Right indent in points.
    pub indent_right: f64,
    /// Paragraph justification.
    pub jc: Option<Align>,
    /// Keep with next paragraph.
    pub keep_next: bool,
    /// Keep all lines together on one page.
    pub keep_lines: bool,
    /// Force page break before this paragraph.
    pub page_break_before: bool,
    /// Widow/orphan control.
    pub widow_control: bool,
    /// Heading level (1-9) if this is a heading paragraph, for outline generation.
    pub heading_level: Option<u32>,
    /// Heading text for outline generation.
    pub heading_text: Option<String>,
    /// Numbering instance and zero-based nesting level for semantic lists.
    pub list: Option<(u32, u8)>,
    /// Logical paragraph node allocated before pagination.
    pub structure_id: Option<StructureId>,
    /// Inputs for re-breaking this paragraph around a floating drawing.
    ///
    /// `None` unless the document holds a drawing that wraps.
    pub reflow: Option<Box<ParagraphReflow>>,
    /// Vertical space kept clear above the first line, for a drawing this
    /// paragraph must clear rather than flow beside.
    pub content_offset_top: f64,
    /// Word paragraph spacing metadata used across adjacent paragraphs
    /// (`beforeAutospacing`, `afterAutospacing`, `contextualSpacing` and
    /// canonical resolved paragraph style ID).
    pub(crate) spacing_context: ParagraphSpacingContext,
    /// Comment anchors recorded within this paragraph in tracked view.
    pub(crate) comment_anchors: Vec<CommentAnchor>,
    /// Word `w:framePr` positioning properties for a framed body paragraph.
    pub(crate) frame: Option<Box<rdocx_oxml::CT_FramePr>>,
}

/// A comment anchor recorded within a paragraph during tracked layout.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct CommentAnchor {
    pub id: i32,
    pub body_paragraph_index: Option<usize>,
    pub line_index: usize,
    pub start_x: f64,
    pub end_x: f64,
    pub is_interior: bool,
    pub is_same_para_end: bool,
    pub is_range_end: bool,
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct ParagraphSpacingContext {
    pub before_autospacing: bool,
    pub after_autospacing: bool,
    pub contextual_spacing: bool,
    pub suppress_overlap: bool,
    pub word_numbered_body: bool,
    /// Resolved `w:abstractNumId` for HTML list autospacing collapse (valid only
    /// when `word_numbered_body` is true; kept as `u32` rather than `Option<u32>`
    /// to avoid tripping `clippy::large_enum_variant` on `LayoutBlock`).
    pub list_abstract_num_id: u32,
    pub empty_section_break: bool,
    pub exact_line_spacing: bool,
    pub style_id: Option<String>,
    /// True when `lineRule="auto"` has a multiplier > 1.0 (ungridded), so
    /// trailing inter-line leading sits below the last line on a page and does
    /// not push that line onto the next page.
    pub multiple_line_spacing: bool,
    /// True when the paragraph resolved explicit `<w:bidi/>` (`RightToLeft`).
    pub bidi_rtl: bool,
    /// Positive hanging indent in twips (`w:ind/@w:hanging`), used to compute
    /// paragraph shading and border box bounds independently of floating wraps.
    pub hanging_indent_twips: i32,
    /// Resolved `w:tab w:val="bar"` positions in twips (ECMA-376 §17.18.84)
    /// painted as vertical bar rules across every line of the paragraph.
    pub bar_tab_positions_twips: Option<Box<[i32]>>,
    /// True when `<w:suppressLineNumbers/>` is enabled on this paragraph
    /// (ECMA-376 §17.3.1.35).
    pub suppress_line_numbers: bool,
    /// True when the immediately preceding paragraph shares identical
    /// paragraph shading and box indents (and this paragraph has no
    /// `page_break_before`), so shading bridges the collapsed vertical gap.
    pub shading_group_before: bool,
    /// True when `remove_group_border_edges` replaced `borders.top` with
    /// `<w:between/>` top padding baked into `lines[0]`.
    pub between_border_padding: bool,
    /// True when `<w:mirrorIndents/>` swaps inside/outside paragraph indents
    /// on facing even pages (ECMA-376 §17.3.1.18).
    pub mirror_indents: bool,
}

impl ParagraphBlock {
    /// Effective `(left, right)` paragraph indents for the current page parity.
    pub(crate) fn effective_indents(&self, even_page: bool) -> (f64, f64) {
        if even_page && self.spacing_context.mirror_indents {
            (self.indent_right, self.indent_left)
        } else {
            (self.indent_left, self.indent_right)
        }
    }

    /// Horizontal shift applied to pre-broken line indents on mirrored even pages.
    pub(crate) fn mirror_shift(&self, even_page: bool) -> f64 {
        if even_page && self.spacing_context.mirror_indents {
            self.indent_right - self.indent_left
        } else {
            0.0
        }
    }

    /// Effective `(box_left, box_right)` shading/border box indents for the current page parity.
    pub(crate) fn effective_box_indents(&self, even_page: bool) -> (f64, f64) {
        let (ind_left, ind_right) = self.effective_indents(even_page);
        let hanging = if self.spacing_context.hanging_indent_twips > 0 {
            f64::from(self.spacing_context.hanging_indent_twips) / 20.0
        } else {
            0.0
        };
        if self.spacing_context.bidi_rtl {
            (ind_left, ind_right - hanging)
        } else {
            (ind_left - hanging, ind_right)
        }
    }
    /// Left edge of this paragraph's shading and border box relative to `margin_left`.
    pub(crate) fn box_indent_left(&self) -> f64 {
        if self.spacing_context.bidi_rtl || self.spacing_context.hanging_indent_twips <= 0 {
            self.indent_left
        } else {
            self.indent_left - f64::from(self.spacing_context.hanging_indent_twips) / 20.0
        }
    }

    /// Right indent of this paragraph's shading and border box relative to `margin_right`.
    pub(crate) fn box_indent_right(&self) -> f64 {
        if self.spacing_context.bidi_rtl && self.spacing_context.hanging_indent_twips > 0 {
            self.indent_right - f64::from(self.spacing_context.hanging_indent_twips) / 20.0
        } else {
            self.indent_right
        }
    }
}

/// Complete painted width of a supported paragraph border edge.
pub(crate) fn paragraph_border_width(edge: Option<&rdocx_oxml::borders::CT_BorderEdge>) -> f64 {
    let Some(edge) = edge.filter(|edge| {
        !edge.val.is_none() && !matches!(edge.val, rdocx_oxml::shared::ST_Border::Art(_))
    }) else {
        return 0.0;
    };
    // ECMA-376 section 17.18.23: Word clamps visible border width to at least sz=2 (0.25 pt).
    let width = (edge.sz.unwrap_or(4) as f64 / 8.0).max(0.25);
    if edge.val == rdocx_oxml::shared::ST_Border::Double {
        width * 3.0
    } else {
        width
    }
}

pub(crate) fn paragraph_border_padding(edge: Option<&rdocx_oxml::borders::CT_BorderEdge>) -> f64 {
    let width = paragraph_border_width(edge);
    if width == 0.0 {
        0.0
    } else {
        width + edge.and_then(|edge| edge.space).unwrap_or(0) as f64
    }
}

/// Facing edges of identical adjacent frames belong to the outer group only.
pub(crate) fn paragraph_border_groups(paragraphs: &[Option<&ParagraphBlock>]) -> Vec<(bool, bool)> {
    let joins = |left: Option<&ParagraphBlock>, right: Option<&ParagraphBlock>| {
        matches!((left,right), (Some(left),Some(right)) if !right.page_break_before
            && left.borders.is_some() && left.borders == right.borders
            && (left.box_indent_left() - right.box_indent_left()).abs() < 1e-6
            && (left.box_indent_right() - right.box_indent_right()).abs() < 1e-6)
    };
    (0..paragraphs.len())
        .map(|index| {
            (
                index > 0 && joins(paragraphs[index - 1], paragraphs[index]),
                index + 1 < paragraphs.len() && joins(paragraphs[index], paragraphs[index + 1]),
            )
        })
        .collect()
}

/// Detect consecutive paragraphs sharing identical non-empty shading, box
/// indents, and frame membership (with no `page_break_before` on the follower),
/// so their vertical spacing gap bridges continuously.
pub(crate) fn paragraph_shading_groups(paragraphs: &[Option<&ParagraphBlock>]) -> Vec<bool> {
    let joins = |left: Option<&ParagraphBlock>, right: Option<&ParagraphBlock>| {
        matches!(
            (left, right),
            (Some(left), Some(right))
                if !right.page_break_before
                    && left.shading.is_some()
                    && left.shading == right.shading
                    && left.frame == right.frame
                    && (left.box_indent_left() - right.box_indent_left()).abs() < 1e-6
                    && (left.box_indent_right() - right.box_indent_right()).abs() < 1e-6
        )
    };
    (0..paragraphs.len())
        .map(|index| index > 0 && joins(paragraphs[index - 1], paragraphs[index]))
        .collect()
}

/// Suppress spacing between adjacent paragraphs of the same style when
/// `w:contextualSpacing` is active (ECMA-376 §17.3.1.9).
///
/// Returns `(suppress_before, suppress_after)` for each entry.
pub(crate) fn paragraph_contextual_spacing(
    paragraphs: &[Option<&ParagraphBlock>],
) -> Vec<(bool, bool)> {
    let same_style = |left: Option<&ParagraphBlock>, right: Option<&ParagraphBlock>| {
        matches!(
            (left, right),
            (Some(left), Some(right))
                if !right.page_break_before
                    && left.spacing_context.style_id == right.spacing_context.style_id
        )
    };
    (0..paragraphs.len())
        .map(|index| {
            let cur = paragraphs[index];
            let suppress_before = index > 0
                && cur.is_some_and(|p| p.spacing_context.contextual_spacing)
                && same_style(paragraphs[index - 1], cur);
            let suppress_after = index + 1 < paragraphs.len()
                && cur.is_some_and(|p| p.spacing_context.contextual_spacing)
                && same_style(cur, paragraphs[index + 1]);
            (suppress_before, suppress_after)
        })
        .collect()
}

/// Unmutated neighbor snapshot for body border and spacing collapse.
#[derive(Clone)]
pub(crate) struct ParagraphNeighborKey {
    borders: Option<CT_PBdr>,
    shading: Option<oxml_layout::Color>,
    frame: Option<rdocx_oxml::CT_FramePr>,
    indent_left: f64,
    indent_right: f64,
    box_indent_left: f64,
    box_indent_right: f64,
    page_break_before: bool,
    style_id: Option<String>,
    contextual_spacing: bool,
    list_auto_spacing: Option<(u32, bool, bool)>,
}

impl ParagraphNeighborKey {
    pub(crate) fn from_block(block: &SharedLayoutBlock, horizontal_body: bool) -> Option<Self> {
        let paragraph = block.paragraph()?;
        let spacing = &paragraph.spacing_context;
        Some(Self {
            borders: paragraph.borders.clone(),
            shading: paragraph.shading,
            frame: paragraph.frame.as_deref().cloned(),
            indent_left: paragraph.indent_left,
            indent_right: paragraph.indent_right,
            box_indent_left: paragraph.box_indent_left(),
            box_indent_right: paragraph.box_indent_right(),
            page_break_before: paragraph.page_break_before,
            style_id: spacing.style_id.clone(),
            contextual_spacing: spacing.contextual_spacing,
            list_auto_spacing: (horizontal_body && spacing.word_numbered_body).then_some((
                spacing.list_abstract_num_id,
                spacing.before_autospacing,
                spacing.after_autospacing,
            )),
        })
    }

    fn borders_join(left: Option<&Self>, right: Option<&Self>) -> bool {
        matches!(
            (left, right),
            (Some(left), Some(right))
                if !right.page_break_before
                    && left.borders.is_some()
                    && left.borders == right.borders
                    && left.indent_left == right.indent_left
                    && left.indent_right == right.indent_right
        )
    }

    fn shading_join(left: Option<&Self>, right: Option<&Self>) -> bool {
        matches!(
            (left, right),
            (Some(left), Some(right))
                if !right.page_break_before
                    && left.shading.is_some()
                    && left.shading == right.shading
                    && left.frame == right.frame
                    && (left.box_indent_left - right.box_indent_left).abs() < 1e-6
                    && (left.box_indent_right - right.box_indent_right).abs() < 1e-6
        )
    }

    fn list_spacing(left: Option<&Self>, right: Option<&Self>) -> (bool, bool) {
        if let (Some(left), Some(right)) = (left, right)
            && !right.page_break_before
            && let (Some((left_abs_id, _, after)), Some((right_abs_id, before, _))) =
                (left.list_auto_spacing, right.list_auto_spacing)
            && left_abs_id == right_abs_id
        {
            return (after, before);
        }
        (false, false)
    }

    fn same_style(left: Option<&Self>, right: Option<&Self>) -> bool {
        matches!(
            (left, right),
            (Some(left), Some(right))
                if !right.page_break_before && left.style_id == right.style_id
        )
    }
}

fn apply_block_collapse_flags(
    block: &mut SharedLayoutBlock,
    top: bool,
    bottom: bool,
    shading_before: bool,
    suppress_before: bool,
    suppress_after: bool,
) {
    if !top && !bottom && !shading_before && !suppress_before && !suppress_after {
        return;
    }
    match block {
        SharedLayoutBlock::Paragraph {
            block, semantics, ..
        } => {
            if top || bottom {
                semantics.border_group_before = top;
                Arc::make_mut(block).remove_group_border_edges(top, bottom);
            }
            if shading_before {
                Arc::make_mut(block).spacing_context.shading_group_before = true;
            }
            if suppress_before {
                let para = Arc::make_mut(block);
                para.space_before = 0.0;
                para.spacing_context.before_autospacing = false;
            }
            if suppress_after {
                let para = Arc::make_mut(block);
                para.space_after = 0.0;
                para.spacing_context.after_autospacing = false;
            }
        }
        SharedLayoutBlock::Owned {
            block,
            border_group_before,
            ..
        } => {
            if top || bottom {
                *border_group_before = top;
            }
            if let LayoutBlock::Paragraph(paragraph) = block.as_mut() {
                if top || bottom {
                    paragraph.remove_group_border_edges(top, bottom);
                }
                if shading_before {
                    paragraph.spacing_context.shading_group_before = true;
                }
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
        SharedLayoutBlock::Table { .. } => {}
    }
}

/// Collapse facing borders and spacing using the original neighboring blocks.
pub(crate) fn apply_body_neighbor_collapse(
    block: &mut SharedLayoutBlock,
    prev: Option<&ParagraphNeighborKey>,
    cur: Option<&ParagraphNeighborKey>,
    next: Option<&ParagraphNeighborKey>,
) {
    let Some(cur_key) = cur else {
        return;
    };
    let top = ParagraphNeighborKey::borders_join(prev, cur);
    let bottom = ParagraphNeighborKey::borders_join(cur, next);
    let shading_before = ParagraphNeighborKey::shading_join(prev, cur);
    let (_, auto_before) = ParagraphNeighborKey::list_spacing(prev, cur);
    let (auto_after, _) = ParagraphNeighborKey::list_spacing(cur, next);
    let suppress_before =
        auto_before || (cur_key.contextual_spacing && ParagraphNeighborKey::same_style(prev, cur));
    let suppress_after =
        auto_after || (cur_key.contextual_spacing && ParagraphNeighborKey::same_style(cur, next));
    apply_block_collapse_flags(
        block,
        top,
        bottom,
        shading_before,
        suppress_before,
        suppress_after,
    );
}

pub(crate) fn collapse_body_neighbors(blocks: &mut [SharedLayoutBlock], horizontal_body: bool) {
    if !blocks.iter().any(|block| {
        block.paragraph().is_some_and(|paragraph| {
            let spacing = &paragraph.spacing_context;
            paragraph.borders.is_some()
                || paragraph.shading.is_some()
                || spacing.contextual_spacing
                || (horizontal_body
                    && spacing.word_numbered_body
                    && (spacing.before_autospacing || spacing.after_autospacing))
        })
    }) {
        return;
    }
    let keys: Vec<_> = blocks
        .iter()
        .map(|block| ParagraphNeighborKey::from_block(block, horizontal_body))
        .collect();
    for (index, block) in blocks.iter_mut().enumerate() {
        let prev = index.checked_sub(1).and_then(|i| keys[i].as_ref());
        let cur = keys[index].as_ref();
        let next = keys.get(index + 1).and_then(Option::as_ref);
        apply_body_neighbor_collapse(block, prev, cur, next);
    }
}

impl ParagraphBlock {
    /// Price frame bands into the existing line stream, so every height
    /// consumer, including note flattening and cell splitting, sees them.
    pub(crate) fn add_border_padding(&mut self) {
        let Some(borders) = &self.borders else {
            return;
        };
        let top = paragraph_border_padding(borders.top.as_ref());
        let bottom = paragraph_border_padding(borders.bottom.as_ref());
        if let Some(first) = self.lines.first_mut() {
            first.height += top;
            first.ascent += top;
        }
        if let Some(last) = self.lines.last_mut() {
            last.height += bottom;
        }
    }

    pub(crate) fn remove_group_border_edges(&mut self, top: bool, bottom: bool) {
        if !top && !bottom {
            return;
        }
        let Some(borders) = &mut self.borders else {
            return;
        };
        if top {
            let old_padding = paragraph_border_padding(borders.top.as_ref());
            let new_padding = paragraph_border_padding(borders.between.as_ref());
            let delta = new_padding - old_padding;
            if let Some(first) = self.lines.first_mut() {
                first.height += delta;
                first.ascent += delta;
            }
            borders.top = None;
            self.spacing_context.between_border_padding = new_padding > 0.0;
        }
        if bottom {
            let padding = paragraph_border_padding(borders.bottom.as_ref());
            if let Some(last) = self.lines.last_mut() {
                last.height -= padding;
            }
            borders.bottom = None;
        }
    }

    /// Total height of the paragraph lines (not including before/after spacing).
    pub fn content_height(&self) -> f64 {
        self.content_offset_top + self.lines.iter().map(|l| l.height).sum::<f64>()
    }

    /// Total height including spacing.
    pub fn total_height(&self) -> f64 {
        self.space_before + self.content_height() + self.space_after
    }

    /// Number of lines.
    pub fn line_count(&self) -> usize {
        self.lines.len()
    }
}

/// Build a ParagraphBlock from resolved properties and layout lines.
pub fn build_paragraph_block(
    lines: Vec<LayoutLine>,
    space_before: f64,
    space_after: f64,
    borders: Option<CT_PBdr>,
    shading: Option<Color>,
    indent_left: f64,
    indent_right: f64,
    jc: Option<Align>,
    keep_next: bool,
    keep_lines: bool,
    page_break_before: bool,
    widow_control: bool,
) -> ParagraphBlock {
    let mut block = ParagraphBlock {
        lines,
        change_bar: None,
        anchored: Vec::new(),
        space_before,
        space_after,
        borders,
        shading,
        indent_left,
        indent_right,
        jc,
        keep_next,
        keep_lines,
        page_break_before,
        widow_control,
        heading_level: None,
        heading_text: None,
        list: None,
        structure_id: None,
        reflow: None,
        content_offset_top: 0.0,
        spacing_context: ParagraphSpacingContext::default(),
        comment_anchors: Vec::new(),
        frame: None,
    };
    block.add_border_padding();
    block
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn fx242_retained_form_bytes_include_shared_choice_label_capacity() {
        let bytes = |capacity| {
            let mut label = String::with_capacity(capacity);
            label.push_str("same visible label");
            let owner = Arc::new(WordFormPaintOwner {
                node: SourceNodeId::new(1).unwrap(),
                first_run: 0,
                order_within_run: 0,
                tag: Some("field".into()),
                alias: None,
                kind: None,
                legacy_source: None,
                legacy_name: None,
                help: None,
                value: crate::FormValue::Choice {
                    editable: false,
                    options: vec![("a".into(), label)],
                    selected: None,
                },
                spans: vec![0..1, 2..3],
                caret: None,
            });
            let paragraph = WordParagraphPaint {
                inline_forms: vec![Arc::clone(&owner)],
                logical_forms: vec![(0, Arc::clone(&owner))],
                ..WordParagraphPaint::default()
            };
            let mut page = PaintPolicies::default();
            page.attach_form_line(0, -3.0, 10.0, Arc::clone(&owner), None)
                .unwrap();
            page.attach_form_line(1, -3.0, 10.0, owner, None).unwrap();
            (
                paragraph.retained_bytes().unwrap(),
                page.retained_bytes().unwrap(),
            )
        };
        let small = bytes(32);
        let large = bytes(4096);
        assert_eq!(large.0 - small.0, 4096 - 32);
        assert_eq!(large.1 - small.1, 4096 - 32);
    }

    #[test]
    fn paragraph_block_height() {
        let block = ParagraphBlock {
            anchored: Vec::new(),
            change_bar: None,
            lines: vec![
                LayoutLine {
                    items: vec![],
                    width: 0.0,
                    ascent: 10.0,
                    descent: 3.0,
                    line_gap: 0.0,
                    height: 13.0,
                    indent_left: 0.0,
                    available_width: 468.0,
                    is_last: false,
                    forced_break_after: None,
                },
                LayoutLine {
                    items: vec![],
                    width: 0.0,
                    ascent: 10.0,
                    descent: 3.0,
                    line_gap: 0.0,
                    height: 13.0,
                    indent_left: 0.0,
                    available_width: 468.0,
                    is_last: true,
                    forced_break_after: None,
                },
            ],
            space_before: 6.0,
            space_after: 8.0,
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
            spacing_context: ParagraphSpacingContext::default(),
            comment_anchors: Vec::new(),
            frame: None,
        };
        assert!((block.content_height() - 26.0).abs() < 0.01);
        assert!((block.total_height() - 40.0).abs() < 0.01);
    }

    /// Only the presets we can actually draw map to a drawable body. Anything
    /// else still renders its text, so it must not be treated as a rectangle.
    #[test]
    fn shape_presets_map_to_what_we_can_draw() {
        assert_eq!(ShapePreset::from_prst(Some("rect")), ShapePreset::Rect);
        assert_eq!(
            ShapePreset::from_prst(Some("ellipse")),
            ShapePreset::Ellipse
        );
        assert_eq!(ShapePreset::from_prst(Some("line")), ShapePreset::Line);
        assert_eq!(
            ShapePreset::from_prst(Some("straightConnector1")),
            ShapePreset::Line
        );
        assert_eq!(
            ShapePreset::from_prst(Some("roundRect")),
            ShapePreset::RoundRect
        );
        assert_eq!(
            ShapePreset::from_prst(Some("triangle")),
            ShapePreset::Unsupported,
            "an unhandled preset must not silently draw as a plain rectangle"
        );
        assert_eq!(ShapePreset::from_prst(None), ShapePreset::Unsupported);
    }

    #[test]
    fn fx536_wrap_top_level_artifacts_reindexes_entries_annotations_and_form_lines() {
        let mut field_run = oxml_layout::GlyphRun {
            origin: oxml_layout::Point { x: 10.0, y: 20.0 },
            font_id: oxml_layout::FontId(0),
            font_size: 12.0,
            glyph_ids: vec![1],
            advances: vec![6.0],
            text: "1".into(),
            source: None,
            color: oxml_layout::Color::BLACK,
            bold: false,
            italic: false,
            field_kind: Some(oxml_layout::FieldKind::Page),
            field_source: None,
            note: None,
            note_reference_source: None,
            tab_aligned: None,
            horizontal_scale: None,
        };
        let marked_field_run = field_run.clone();
        field_run.origin.x = 40.0;

        let form_owner = Arc::new(WordFormPaintOwner {
            node: SourceNodeId::new(1).unwrap(),
            first_run: 0,
            order_within_run: 0,
            tag: None,
            alias: None,
            kind: None,
            legacy_source: None,
            legacy_name: None,
            help: None,
            value: crate::FormValue::Text {
                value: "v".into(),
                multiline: false,
                date_format: None,
            },
            spans: vec![0..1, 2..3],
            caret: None,
        });
        let field_source = oxml_layout::FieldSource {
            node: SourceNodeId::new(1).unwrap(),
            index: 0,
        };
        let occurrence = WordFieldOccurrence {
            source: field_source,
            owner_id: None,
            paint_scope: 0,
        };
        let annotation_recipe = Arc::new(WordAnnotationRecipe {
            occurrence,
            field_kind: Some(oxml_layout::FieldKind::Page),
            source_span: None,
            kind: WordAnnotationKind::Emphasis(rdocx_oxml::properties::ST_Em::Dot),
            fallback_emphasis: None,
            style: WordAnnotationStyle {
                font_id: oxml_layout::FontId(0),
                font_size: 12.0f64.to_bits(),
                color: [0; 4],
                bold: false,
                italic: false,
                baseline_offset: 0.0f64.to_bits(),
                spacing: 0.0f64.to_bits(),
                underline: None,
                underline_color: None,
                strike: false,
                dstrike: false,
                highlight: None,
                font_family: None,
                kern: false,
                ligatures: oxml_layout::OpenTypeLigatures::NONE,
            },
        });
        let mut annotated_field_run = field_run.clone();
        annotated_field_run.field_source = Some(field_source);
        let mut elements = vec![
            // Index 0: already MarkedContent containing a field run -> must stay unwrapped.
            PositionedElement::MarkedContent {
                structure: None,
                children: vec![PositionedElement::Text(marked_field_run)],
            },
            // Index 1: bare field run -> wraps to [1, 0].
            PositionedElement::Text(field_run),
            // Index 2: bare LinkAnnotation -> must stay unwrapped.
            PositionedElement::LinkAnnotation {
                rect: oxml_layout::Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 10.0,
                    height: 10.0,
                },
                url: "https://example.com".into(),
            },
            // Index 3: bare Group holding an annotated field run and form decoration -> wraps to [3, 0].
            PositionedElement::Group(oxml_layout::GroupElement {
                transform: oxml_layout::Transform::IDENTITY,
                clip: None,
                opacity: 1.0,
                effects: Vec::new(),
                children: vec![
                    PositionedElement::Text(annotated_field_run),
                    PositionedElement::Line {
                        start: oxml_layout::Point { x: 0.0, y: 0.0 },
                        end: oxml_layout::Point { x: 10.0, y: 0.0 },
                        width: 1.0,
                        color: oxml_layout::Color::BLACK,
                        dash_pattern: None,
                    },
                ],
            }),
        ];
        let mut policies = PaintPolicies {
            entries: vec![
                PaintEntry {
                    path: vec![0, 0],
                    policy: None,
                    ligatures: oxml_layout::OpenTypeLigatures::NONE,
                    small_caps_nominal_pt: None,
                    tab_aligned: None,
                    occurrence: None,
                },
                PaintEntry {
                    path: vec![1],
                    policy: None,
                    ligatures: oxml_layout::OpenTypeLigatures::NONE,
                    small_caps_nominal_pt: None,
                    tab_aligned: None,
                    occurrence: None,
                },
                PaintEntry {
                    path: vec![3, 0],
                    policy: Some((false, true)),
                    ligatures: oxml_layout::OpenTypeLigatures::NONE,
                    small_caps_nominal_pt: None,
                    tab_aligned: None,
                    occurrence: Some(occurrence),
                },
            ],
            annotations: vec![PaintAnnotation {
                path: vec![3],
                recipe: annotation_recipe,
                kind: WordAnnotationRootKind::Group,
                base_count: 1,
                placement: [0; 4],
            }],
            form_lines: vec![FormPaintLine {
                path: vec![3, 1],
                top_from_baseline: 0.0f64.to_bits(),
                height: 10.0f64.to_bits(),
                owner: form_owner,
                caret: None,
                decoration: true,
                repeat_scope: None,
            }],
        };

        policies.wrap_top_level_artifacts(&mut elements).unwrap();

        assert!(matches!(
            elements[0],
            PositionedElement::MarkedContent {
                structure: None,
                ..
            }
        ));
        assert!(matches!(
            &elements[1],
            PositionedElement::MarkedContent { structure: None, children }
                if matches!(children.as_slice(), [PositionedElement::Text(_)])
        ));
        assert!(matches!(
            elements[2],
            PositionedElement::LinkAnnotation { .. }
        ));
        assert!(matches!(
            &elements[3],
            PositionedElement::MarkedContent { structure: None, children }
                if matches!(children.as_slice(), [PositionedElement::Group(_)])
        ));
        assert_eq!(policies.entries[0].path, vec![0, 0]);
        assert_eq!(policies.entries[1].path, vec![1, 0]);
        assert_eq!(policies.entries[2].path, vec![3, 0, 0]);
        assert_eq!(policies.annotations[0].path, vec![3, 0]);
        assert_eq!(policies.form_lines[0].path, vec![3, 0, 1]);

        // Second call is an idempotent no-op.
        policies.wrap_top_level_artifacts(&mut elements).unwrap();
        assert_eq!(policies.entries[1].path, vec![1, 0]);
        assert_eq!(policies.entries[2].path, vec![3, 0, 0]);
        assert_eq!(policies.annotations[0].path, vec![3, 0]);
        assert_eq!(policies.form_lines[0].path, vec![3, 0, 1]);
    }
}
