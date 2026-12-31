//! Drawing elements for inline and anchor images: `CT_Drawing`, `CT_Inline`, `CT_Anchor`.

use std::ops::Range;

use quick_xml::events::{BytesEnd, BytesStart, BytesText, Event};
use quick_xml::name::{Namespace, PrefixDeclaration, ResolveResult};
use quick_xml::reader::NsReader;
use quick_xml::{Reader, Writer, XmlVersion};

use crate::error::Result;
use crate::namespace::matches_local_name;
use crate::numbering::namespace_bindings;
use crate::raw_xml::capture_element;
use crate::units::Emu;

#[cfg(test)]
thread_local! {
    pub(crate) static FX211_DRAWING_READS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// Namespaces used in drawing markup.
pub mod drawing_ns {
    pub const WP: &str = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    pub const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
    pub const PIC: &str = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    pub const C: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    pub const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    pub const WPS: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    pub const WPG: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
}

/// Horizontal relative-from for anchor positioning.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ST_RelativeFromH {
    Page,
    Margin,
    Column,
    Character,
    LeftMargin,
    RightMargin,
    InsideMargin,
    OutsideMargin,
}

impl ST_RelativeFromH {
    pub fn from_str(s: &str) -> Self {
        match s {
            "page" => Self::Page,
            "margin" => Self::Margin,
            "column" => Self::Column,
            "character" => Self::Character,
            "leftMargin" => Self::LeftMargin,
            "rightMargin" => Self::RightMargin,
            "insideMargin" => Self::InsideMargin,
            "outsideMargin" => Self::OutsideMargin,
            _ => Self::Page,
        }
    }

    pub fn to_str(self) -> &'static str {
        match self {
            Self::Page => "page",
            Self::Margin => "margin",
            Self::Column => "column",
            Self::Character => "character",
            Self::LeftMargin => "leftMargin",
            Self::RightMargin => "rightMargin",
            Self::InsideMargin => "insideMargin",
            Self::OutsideMargin => "outsideMargin",
        }
    }
}

/// Vertical relative-from for anchor positioning.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ST_RelativeFromV {
    Page,
    Margin,
    Paragraph,
    Line,
    TopMargin,
    BottomMargin,
    InsideMargin,
    OutsideMargin,
}

impl ST_RelativeFromV {
    pub fn from_str(s: &str) -> Self {
        match s {
            "page" => Self::Page,
            "margin" => Self::Margin,
            "paragraph" => Self::Paragraph,
            "line" => Self::Line,
            "topMargin" => Self::TopMargin,
            "bottomMargin" => Self::BottomMargin,
            "insideMargin" => Self::InsideMargin,
            "outsideMargin" => Self::OutsideMargin,
            _ => Self::Page,
        }
    }

    pub fn to_str(self) -> &'static str {
        match self {
            Self::Page => "page",
            Self::Margin => "margin",
            Self::Paragraph => "paragraph",
            Self::Line => "line",
            Self::TopMargin => "topMargin",
            Self::BottomMargin => "bottomMargin",
            Self::InsideMargin => "insideMargin",
            Self::OutsideMargin => "outsideMargin",
        }
    }
}

/// Wrapping type for anchored drawings.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum WrapType {
    /// Text flows over or under the drawing without reserving space.
    #[default]
    None,
    /// Text keeps clear of the drawing's frame.
    Square,
    /// Text clears the drawing above and below, using the full width.
    TopAndBottom,
    /// Text follows the drawing's outline.
    Tight,
    /// Text follows the outline and may enter its concave regions.
    Through,
}

/// Picture source rectangle in DrawingML thousandths of one percent.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct SourceRect {
    pub left: i32,
    pub top: i32,
    pub right: i32,
    pub bottom: i32,
}

impl WrapType {
    /// The wrapping element's qualified name.
    fn element_name(self) -> &'static str {
        match self {
            WrapType::None => "wp:wrapNone",
            WrapType::Square => "wp:wrapSquare",
            WrapType::TopAndBottom => "wp:wrapTopAndBottom",
            WrapType::Tight => "wp:wrapTight",
            WrapType::Through => "wp:wrapThrough",
        }
    }
}

/// The extension URI Word writes around `adec:decorative`.
const DECORATIVE_EXTENSION_URI: &str = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}";
/// The namespace of Word's decorative-drawing marker.
pub(crate) const DECORATIVE_NAMESPACE: &str =
    "http://schemas.microsoft.com/office/drawing/2017/decorative";

pub(crate) struct DecorativeChildPlan {
    pub(crate) admitted: bool,
    decorative: bool,
}

impl DecorativeChildPlan {
    pub(crate) fn read(
        element: &BytesStart<'_>,
        depth: usize,
        parent_admitted: bool,
        drawing_namespace: bool,
        decorative_namespace: bool,
        decoder: quick_xml::encoding::Decoder,
    ) -> Result<Self> {
        let local = element.local_name();
        let admitted = match depth {
            0 => drawing_namespace && local.as_ref() == b"extLst",
            1 => {
                parent_admitted
                    && drawing_namespace
                    && local.as_ref() == b"ext"
                    && element
                        .try_get_attribute("uri")?
                        .map(|attribute| {
                            attribute
                                .decoded_and_normalized_value(XmlVersion::Implicit1_0, decoder)
                                .map(|value| value == DECORATIVE_EXTENSION_URI)
                        })
                        .transpose()?
                        .unwrap_or(false)
            }
            2 => parent_admitted && decorative_namespace && local.as_ref() == b"decorative",
            _ => false,
        };
        let mut decorative = false;
        if depth == 2 && admitted {
            for attribute in element.attributes() {
                let attribute = attribute?;
                if attribute.key.as_ref() == b"val" {
                    let value =
                        attribute.decoded_and_normalized_value(XmlVersion::Implicit1_0, decoder)?;
                    decorative |= matches!(value.as_ref(), "1" | "true" | "on");
                }
            }
        }
        Ok(Self {
            admitted,
            decorative,
        })
    }
}

/// Read the rest of a `wp:docPr` element and report whether its extension
/// list marks the drawing decorative, as Word writes it.
fn read_doc_pr_decorative(reader: &mut NsReader<&[u8]>) -> Result<bool> {
    let mut path = Vec::<bool>::new();
    let mut decorative = false;
    let mut buffer = Vec::new();
    loop {
        let event = reader.read_event_into(&mut buffer)?;
        let is_start = matches!(event, Event::Start(_));
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                let (namespace, _) = reader.resolver().resolve_element(element.name());
                let plan = DecorativeChildPlan::read(
                    element,
                    path.len(),
                    path.last().copied().unwrap_or(true),
                    matches!(namespace, ResolveResult::Bound(Namespace(uri)) if oxml_core::xml::is_same_ooxml_namespace(uri, drawing_ns::A)),
                    matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == DECORATIVE_NAMESPACE.as_bytes()),
                    reader.decoder(),
                )?;
                let admitted = plan.admitted;
                decorative |= plan.decorative;
                if is_start {
                    path.push(admitted);
                }
            }
            Event::End(_) if path.is_empty() => break,
            Event::End(_) => {
                path.pop();
            }
            Event::Eof => {
                return Err(crate::OxmlError::MissingElement(
                    "wp:docPr closing element".into(),
                ));
            }
            _ => {}
        }
        buffer.clear();
    }
    Ok(decorative)
}

/// Write `wp:docPr` with its accessibility attributes, and the decorative
/// marker as Word writes it when the drawing is decorative.
fn write_doc_pr<W: std::io::Write>(
    writer: &mut Writer<W>,
    id: u32,
    name: Option<&str>,
    description: Option<&str>,
    title: Option<&str>,
    decorative: bool,
    emission: Option<&crate::text::FieldXmlEmission>,
) -> Result<()> {
    let mut buf = itoa::Buffer::new();
    let mut doc_pr = crate::text::FieldXmlStart::new("wp:docPr", emission)?;
    doc_pr.push("id", buf.format(id))?;
    doc_pr.push("name", name.unwrap_or("Picture"))?;
    if let Some(description) = description {
        doc_pr.push("descr", description)?;
    }
    if let Some(title) = title {
        doc_pr.push("title", title)?;
    }
    if !decorative {
        doc_pr.write(writer, true)?;
        return Ok(());
    }
    doc_pr.write(writer, false)?;
    let mut list = crate::text::FieldXmlStart::new("a:extLst", emission)?;
    list.push("xmlns:a", drawing_ns::A)?;
    list.write(writer, false)?;
    let mut extension = crate::text::FieldXmlStart::new("a:ext", emission)?;
    extension.push("uri", DECORATIVE_EXTENSION_URI)?;
    extension.write(writer, false)?;
    let mut marker = crate::text::FieldXmlStart::new("adec:decorative", emission)?;
    marker.push("xmlns:adec", DECORATIVE_NAMESPACE)?;
    marker.push("val", "1")?;
    marker.write(writer, true)?;
    writer.write_event(Event::End(BytesEnd::new("a:ext")))?;
    writer.write_event(Event::End(BytesEnd::new("a:extLst")))?;
    writer.write_event(Event::End(BytesEnd::new("wp:docPr")))?;
    Ok(())
}

/// Horizontal side(s) on which body text may wrap around a side-wrapping
/// DrawingML anchor (`wp:wrapSquare/@wrapText`, `wp:wrapTight/@wrapText`,
/// `wp:wrapThrough/@wrapText`).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum WrapTextSide {
    #[default]
    BothSides,
    Left,
    Right,
    Largest,
}

impl WrapTextSide {
    pub fn parse(value: &str) -> Self {
        match value {
            "left" => Self::Left,
            "right" => Self::Right,
            "largest" => Self::Largest,
            _ => Self::BothSides,
        }
    }

    pub fn as_str(self) -> &'static str {
        match self {
            Self::BothSides => "bothSides",
            Self::Left => "left",
            Self::Right => "right",
            Self::Largest => "largest",
        }
    }
}

fn parse_wrap_text_side(e: &BytesStart) -> Result<WrapTextSide> {
    for attr in e.attributes() {
        let attr = attr?;
        if matches_local_name(attr.key.as_ref(), b"wrapText") {
            let value = attr.decoded_and_normalized_value(XmlVersion::Implicit1_0, e.decoder())?;
            return Ok(WrapTextSide::parse(value.trim()));
        }
    }
    Ok(WrapTextSide::BothSides)
}

fn write_wrap_element<W: std::io::Write>(
    writer: &mut Writer<W>,
    wrap: WrapType,
    wrap_text: WrapTextSide,
    emission: Option<&crate::text::FieldXmlEmission>,
) -> Result<()> {
    match wrap {
        WrapType::None | WrapType::TopAndBottom => {
            crate::text::FieldXmlStart::new(wrap.element_name(), emission)?.write(writer, true)?;
        }
        WrapType::Square => {
            let mut element = crate::text::FieldXmlStart::new(wrap.element_name(), emission)?;
            element.push("wrapText", wrap_text.as_str())?;
            element.write(writer, true)?;
        }
        WrapType::Tight | WrapType::Through => {
            let mut element = crate::text::FieldXmlStart::new(wrap.element_name(), emission)?;
            element.push("wrapText", wrap_text.as_str())?;
            element.write(writer, false)?;
            let mut polygon = crate::text::FieldXmlStart::new("wp:wrapPolygon", emission)?;
            polygon.push("edited", "0")?;
            polygon.write(writer, false)?;
            for (name, x, y) in [
                ("wp:start", "0", "0"),
                ("wp:lineTo", "0", "21600"),
                ("wp:lineTo", "21600", "21600"),
                ("wp:lineTo", "21600", "0"),
                ("wp:lineTo", "0", "0"),
            ] {
                let mut point = crate::text::FieldXmlStart::new(name, emission)?;
                point.push("x", x)?;
                point.push("y", y)?;
                point.write(writer, true)?;
            }
            writer.write_event(Event::End(BytesEnd::new("wp:wrapPolygon")))?;
            writer.write_event(Event::End(BytesEnd::new(wrap.element_name())))?;
        }
    }
    Ok(())
}

/// The wrap mode a wrapping element names, or `None` if it is not one.
fn wrap_type_of(name: &[u8]) -> Option<WrapType> {
    if matches_local_name(name, b"wrapNone") {
        Some(WrapType::None)
    } else if matches_local_name(name, b"wrapSquare") {
        Some(WrapType::Square)
    } else if matches_local_name(name, b"wrapTopAndBottom") {
        Some(WrapType::TopAndBottom)
    } else if matches_local_name(name, b"wrapTight") {
        Some(WrapType::Tight)
    } else if matches_local_name(name, b"wrapThrough") {
        Some(WrapType::Through)
    } else {
        None
    }
}

/// Horizontal alignment for an anchored drawing.
///
/// An anchor positions itself either by an offset or by an alignment. When an
/// alignment is given the offset is not used.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum AnchorAlignH {
    Left,
    Center,
    Right,
    Inside,
    Outside,
}

impl AnchorAlignH {
    /// Parse an alignment. An unrecognised value reads as no alignment, which
    /// falls back to the offset rather than inventing a position.
    pub fn parse(s: &str) -> Option<Self> {
        match s {
            "left" => Some(Self::Left),
            "center" => Some(Self::Center),
            "right" => Some(Self::Right),
            "inside" => Some(Self::Inside),
            "outside" => Some(Self::Outside),
            _ => None,
        }
    }

    pub fn to_str(self) -> &'static str {
        match self {
            Self::Left => "left",
            Self::Center => "center",
            Self::Right => "right",
            Self::Inside => "inside",
            Self::Outside => "outside",
        }
    }
}

/// Vertical alignment for an anchored drawing.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum AnchorAlignV {
    Top,
    Center,
    Bottom,
    Inside,
    Outside,
}

impl AnchorAlignV {
    /// Parse an alignment. An unrecognised value reads as no alignment.
    pub fn parse(s: &str) -> Option<Self> {
        match s {
            "top" => Some(Self::Top),
            "center" => Some(Self::Center),
            "bottom" => Some(Self::Bottom),
            "inside" => Some(Self::Inside),
            "outside" => Some(Self::Outside),
            _ => None,
        }
    }

    pub fn to_str(self) -> &'static str {
        match self {
            Self::Top => "top",
            Self::Center => "center",
            Self::Bottom => "bottom",
            Self::Inside => "inside",
            Self::Outside => "outside",
        }
    }
}

/// `CT_Anchor` — An anchored (floating) drawing element.
#[derive(Debug, Clone, PartialEq)]
pub struct CT_Anchor {
    /// Non-visual drawing properties identifier (`wp:docPr/@id`).
    pub doc_pr_id: u32,
    /// Whether the drawing is behind document text.
    pub behind_doc: bool,
    /// Whether an anchor inside a table cell lays out relative to the cell
    /// (`wp:anchor/@layoutInCell`: `"1"`/`"true"` -> `true`, `"0"`/`"false"` or
    /// omitted in XML -> `false`; programmatic `CT_Anchor::background` sets
    /// `true` to preserve serialized `layoutInCell="1"`).
    pub layout_in_cell: bool,
    /// Horizontal position offset in EMUs.
    pub pos_h_offset: Emu,
    /// Horizontal relative-from.
    pub pos_h_relative_from: ST_RelativeFromH,
    /// Horizontal alignment, used instead of the offset when present.
    pub pos_h_align: Option<AnchorAlignH>,
    /// Optional `wp14:pctPosHOffset` in 1/1000th percent (`100_000 = 100%`) of
    /// the horizontal reference frame.
    pub pos_h_pct: Option<i32>,
    /// Vertical position offset in EMUs.
    pub pos_v_offset: Emu,
    /// Vertical relative-from.
    pub pos_v_relative_from: ST_RelativeFromV,
    /// Vertical alignment, used instead of the offset when present.
    pub pos_v_align: Option<AnchorAlignV>,
    /// Optional `wp14:pctPosVOffset` in 1/1000th percent (`100_000 = 100%`) of
    /// the vertical reference frame.
    pub pos_v_pct: Option<i32>,
    /// Width in EMUs.
    pub extent_cx: Emu,
    /// Height in EMUs.
    pub extent_cy: Emu,
    /// Optional active `wp14:sizeRelH` override (`pct > 0` in 1/1000th percent).
    pub size_rel_h: Option<(ST_RelativeFromH, u32)>,
    /// Optional active `wp14:sizeRelV` override (`pct > 0` in 1/1000th percent).
    pub size_rel_v: Option<(ST_RelativeFromV, u32)>,
    /// Space kept between the drawing and the text wrapping around it.
    pub dist_t: Emu,
    pub dist_b: Emu,
    pub dist_l: Emu,
    pub dist_r: Emu,
    /// Wrapping type.
    pub wrap: WrapType,
    /// Horizontal side(s) on which body text may wrap (`@wrapText`).
    pub wrap_text: WrapTextSide,
    /// Optional tight/through wrap contour polygon in `0..=21600` normalized
    /// Word wrap units (`<wp:wrapPolygon>` `<wp:start>` / `<wp:lineTo>`).
    pub wrap_polygon: Option<Vec<(i64, i64)>>,
    /// Relationship ID referencing the image part.
    pub embed_id: String,
    /// Relationship ID referencing an externally linked image.
    pub link_id: Option<String>,
    /// Relationship ID referencing a ChartML part.
    pub chart_rel_id: Option<String>,
    /// Relationship ID referencing a SmartArt diagram data part (`dgm:relIds/@r:dm`).
    pub diagram_data_rel_id: Option<String>,
    /// Z-order relative height.
    pub relative_height: u32,
    /// Optional description/alt text.
    pub description: Option<String>,
    /// Optional accessibility title.
    pub title: Option<String>,
    /// Whether the qualified decorative extension marks this drawing.
    pub decorative: bool,
    /// Optional name.
    pub name: Option<String>,
    /// Optional crop rectangle applied before scaling the picture.
    pub source_rect: Option<SourceRect>,
    /// Raw XML bytes for the entire wp:anchor element (used for round-trip preservation).
    /// When present, to_xml uses this instead of structured serialization.
    pub raw_xml: Option<Vec<u8>>,
    /// Inherited scope used only for semantic projection, never emitted over raw source.
    #[doc(hidden)]
    pub source_namespace_bindings: Vec<(String, String)>,
    /// Shape content, when the anchor holds a `wps:wsp` rather than a picture.
    pub shape: Option<CT_Shape>,
    /// Grouped DrawingML shapes, when the anchor holds a `wpg:wgp`.
    pub group: Option<CT_GroupShape>,
}

/// Parsed 2D transform (`a:xfrm`) for a grouped DrawingML object.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub struct GroupTransform {
    pub off_x: Emu,
    pub off_y: Emu,
    pub ext_cx: Emu,
    pub ext_cy: Emu,
    /// Clockwise rotation in 1/60,000ths of a degree (`a:xfrm/@rot`).
    pub rot_60k: i64,
    pub flip_h: bool,
    pub flip_v: bool,
}

/// A single child inside a DrawingML `<wpg:wgp>` group.
#[derive(Debug, Clone, PartialEq)]
pub enum GroupChild {
    Picture {
        xfrm: GroupTransform,
        embed_id: String,
        source_rect: Option<SourceRect>,
        preset: Option<String>,
        adjust_values: Vec<(String, String)>,
        custom_geom_xml: Option<String>,
        stroke_color: Option<String>,
        stroke_color_spec: Option<CT_ShapeColor>,
        explicit_no_stroke: bool,
        stroke_width_emu: Option<i64>,
        stroke_dash: Option<String>,
    },
    Shape {
        xfrm: GroupTransform,
        shape: CT_Shape,
    },
    Group(CT_GroupShape),
}

/// A DrawingML `<wpg:wgp>` grouped shape container.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct CT_GroupShape {
    pub xfrm: GroupTransform,
    pub ch_off_x: Emu,
    pub ch_off_y: Emu,
    pub ch_ext_cx: Emu,
    pub ch_ext_cy: Emu,
    pub children: Vec<GroupChild>,
}

impl CT_GroupShape {
    pub(crate) fn collect_shapes<'a>(&'a self, out: &mut Vec<&'a CT_Shape>) {
        fn walk<'a>(group: &'a CT_GroupShape, out: &mut Vec<&'a CT_Shape>, depth: usize) {
            if depth >= MAX_GROUP_SHAPE_DEPTH {
                return;
            }
            for child in &group.children {
                match child {
                    GroupChild::Shape { shape, .. } => out.push(shape),
                    GroupChild::Group(nested) => walk(nested, out, depth + 1),
                    GroupChild::Picture { .. } => {}
                }
            }
        }
        walk(self, out, 0);
    }

    pub(crate) fn has_text_box_content(&self) -> bool {
        let mut shapes = Vec::new();
        self.collect_shapes(&mut shapes);
        shapes
            .into_iter()
            .any(|shape| shape.text_body.is_some() || !shape.text.is_empty())
    }

    /// Scope every image relationship ID inside this group with `"{prefix}\0{id}"`
    /// so part-local `.rels` IDs (for example SmartArt `drawing*.xml.rels`) never
    /// collide with document body or sibling diagram images.
    pub fn prefix_image_embed_ids(&mut self, prefix: &str) {
        fn walk(group: &mut CT_GroupShape, prefix: &str, depth: usize) {
            if depth >= MAX_GROUP_SHAPE_DEPTH {
                return;
            }
            for child in &mut group.children {
                match child {
                    GroupChild::Picture { embed_id, .. } => {
                        if !embed_id.is_empty() {
                            *embed_id = format!("{prefix}\0{embed_id}");
                        }
                    }
                    GroupChild::Shape { shape, .. } => {
                        if let Some(embed_id) = shape.image_fill_embed_id.as_mut()
                            && !embed_id.is_empty()
                        {
                            *embed_id = format!("{prefix}\0{embed_id}");
                        }
                    }
                    GroupChild::Group(nested) => walk(nested, prefix, depth + 1),
                }
            }
        }
        walk(self, prefix, 0);
    }
}

/// WordprocessingML shape text body properties from `<wps:bodyPr>`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CT_TextBodyPr {
    /// Left text inset in EMUs (ECMA-376 default: 91440 = 7.2 pt).
    pub l_ins_emu: i64,
    /// Top text inset in EMUs (ECMA-376 default: 45720 = 3.6 pt).
    pub t_ins_emu: i64,
    /// Right text inset in EMUs (ECMA-376 default: 91440 = 7.2 pt).
    pub r_ins_emu: i64,
    /// Bottom text inset in EMUs (ECMA-376 default: 45720 = 3.6 pt).
    pub b_ins_emu: i64,
    /// Vertical text anchor (`"t"`, `"ctr"`, `"b"`).
    pub anchor: Option<String>,
    /// Text orientation (`"horz"`, `"vert"`, `"vert270"`, `"eaVert"`,
    /// `"mongolianVert"`, `"wordArtVert"`).
    pub vert: Option<String>,
    /// Whether `<a:spAutoFit/>` resizes the shape vertically to fit its text.
    pub sp_auto_fit: bool,
    /// Whether `<wps:bodyPr wrap="none"/>` disables line wrapping inside the shape.
    pub wrap_none: bool,
    /// Optional `<a:normAutofit fontScale="..."/>` in 1/1000th-percent units (`1000..=100000`).
    pub norm_autofit_font_scale: Option<u32>,
    /// Optional `<a:normAutofit lnSpcReduction="..."/>` in 1/1000th-percent units (`0..=100000`).
    pub norm_autofit_ln_spc_reduction: Option<u32>,
}

impl Default for CT_TextBodyPr {
    fn default() -> Self {
        Self {
            l_ins_emu: 91_440,
            t_ins_emu: 45_720,
            r_ins_emu: 91_440,
            b_ins_emu: 45_720,
            anchor: None,
            vert: None,
            sp_auto_fit: false,
            wrap_none: false,
            norm_autofit_font_scale: None,
            norm_autofit_ln_spc_reduction: None,
        }
    }
}

/// Line-end arrowhead specification from `<a:ln><a:headEnd/>` / `<a:tailEnd/>`
/// or VML `<v:stroke startarrow/endarrow/>`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CT_LineEnd {
    /// Arrowhead kind (`"triangle"`, `"stealth"`, `"diamond"`, `"oval"`, `"arrow"`).
    pub kind: String,
    /// Width size (`"sm"`, `"med"`, `"lg"`).
    pub width: Option<String>,
    /// Length size (`"sm"`, `"med"`, `"lg"`).
    pub length: Option<String>,
}

/// Ordered DrawingML color transform child inside `<a:srgbClr>`, `<a:sysClr>`,
/// `<a:prstClr>`, or `<a:schemeClr>` (values in 1/1000th-percent units, e.g.
/// `50000` = 50%).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ShapeColorTransform {
    Tint(u32),
    Shade(u32),
    LumMod(u32),
    LumOff(i32),
}

/// DrawingML color specification for `<wps:wsp>` fill or outline stroke,
/// supporting literal RGB (`srgbClr`, `sysClr`, `prstClr`), theme scheme
/// colors (`schemeClr`), ordered luminance/tint/shade transforms, and optional
/// alpha opacity (`a:alpha/@val` in thousandths of a percent, `0..=100_000`).
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct CT_ShapeColor {
    /// Literal 6-hex RRGGBB when resolved from `srgbClr`, `sysClr`, or `prstClr`.
    pub srgb: Option<String>,
    /// Theme scheme color name from `a:schemeClr/@val` (e.g. `"dk1"`, `"accent1"`).
    pub scheme: Option<String>,
    /// Ordered DrawingML color transforms in XML child order.
    pub transforms: Vec<ShapeColorTransform>,
    /// Optional opacity in 1/1000 percent (`0..=100_000`) from `<a:alpha>`.
    pub alpha: Option<u32>,
}

/// Outer drop shadow from `<a:effectLst><a:outerShdw>` (ECMA-376 section 20.1.8.49).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CT_OuterShadow {
    /// Blur radius in EMUs (`@blurRad`).
    pub blur_rad_emu: i64,
    /// Offset distance in EMUs (`@dist`).
    pub dist_emu: i64,
    /// Offset direction angle in 1/60,000 degrees (`@dir`).
    pub dir_60k: i64,
    /// Shadow color and optional alpha opacity.
    pub color: CT_ShapeColor,
}

#[doc(hidden)]
#[non_exhaustive]
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PictureShadowTransform {
    pub scale_x: i64,
    pub scale_y: i64,
    pub skew_x_60k: i64,
    pub skew_y_60k: i64,
    pub alignment: oxml_drawing::effect::RectAlignment,
    pub rotate_with_shape: bool,
}

impl Default for PictureShadowTransform {
    fn default() -> Self {
        Self {
            scale_x: 100_000,
            scale_y: 100_000,
            skew_x_60k: 0,
            skew_y_60k: 0,
            alignment: oxml_drawing::effect::RectAlignment::Bottom,
            rotate_with_shape: true,
        }
    }
}

#[doc(hidden)]
#[non_exhaustive]
#[derive(Debug)]
pub struct PictureSourceStyle {
    pub line: Option<Box<PictureLineStyle>>,
    pub shadow: Option<CT_OuterShadow>,
    pub shadow_transform: PictureShadowTransform,
}

impl CT_ShapeColor {
    pub fn has_transforms(&self) -> bool {
        !self.transforms.is_empty()
    }
}

/// One color stop inside a DrawingML shape `<a:gradFill>/<a:gsLst>`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CT_ShapeGradientStop {
    /// Stop position in 1/1000th-percent (`0..=100000`).
    pub pos: u32,
    /// Stop color specification.
    pub color: CT_ShapeColor,
}

/// Parsed DrawingML gradient fill from `wps:spPr/a:gradFill`.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct CT_ShapeGradient {
    /// Ordered gradient stops from `<a:gsLst>`.
    pub stops: Vec<CT_ShapeGradientStop>,
    /// Linear angle in 60,000ths of a degree (`<a:lin ang="..."/>`).
    pub linear_angle_60k: Option<i32>,
    /// Whether `<a:lin scaled="1"/>` scales angle with box aspect ratio.
    pub linear_scaled: bool,
    /// Path gradient kind (`"circle"`, `"rect"`, `"shape"`) from `<a:path path="..."/>`.
    pub path_kind: Option<String>,
}

/// Pattern fill (`<a:pattFill prst="..."><a:fgClr/><a:bgClr/></a:pattFill>`).
#[derive(Debug, Clone, PartialEq)]
pub struct CT_ShapePatternFill {
    pub preset: String,
    pub fg_color: Option<CT_ShapeColor>,
    pub bg_color: Option<CT_ShapeColor>,
}

/// Additional picture outline properties projected from `pic:spPr/a:ln`.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct PictureLineStyle {
    pub gradient: Option<CT_ShapeGradient>,
    pub pattern: Option<CT_ShapePatternFill>,
    pub cap: Option<String>,
    pub join: Option<String>,
}

/// A `wps:wsp` shape: preset geometry, an optional fill, and optional text.
///
/// Word writes these inside `mc:AlternateContent`, with a VML fallback beside
/// them. Only what we can actually draw is modelled here.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct CT_Shape {
    /// Preset geometry name from `a:prstGeom@prst`, e.g. "rect" or "line".
    pub preset: Option<String>,
    /// Preset geometry adjust values from `a:prstGeom/a:avLst/a:gd` as
    /// `(name, fmla)` pairs.
    pub adjust_values: Vec<(String, String)>,
    /// Raw `<a:custGeom>...</a:custGeom>` XML when the shape uses custom
    /// DrawingML geometry instead of a preset.
    pub custom_geom_xml: Option<String>,
    /// Local transform from `spPr/a:xfrm` (`rot`, `flipH`, `flipV`, `off`, `ext`).
    pub xfrm: Option<GroupTransform>,
    /// Solid fill colour as RRGGBB when resolved directly without theme or
    /// transform modifiers.
    pub solid_fill: Option<String>,
    /// Rich DrawingML fill colour (scheme colour or colour with transforms,
    /// from `wps:spPr/a:solidFill` or `wps:style/a:fillRef`).
    pub fill_color: Option<CT_ShapeColor>,
    /// Gradient fill from `wps:spPr/a:gradFill`.
    pub gradient_fill: Option<CT_ShapeGradient>,
    /// Pattern fill from `wps:spPr/a:pattFill`.
    pub pattern_fill: Option<CT_ShapePatternFill>,
    /// Whether `wps:spPr` explicitly declared `<a:noFill/>`.
    pub explicit_no_fill: bool,
    /// Embedded picture relationship ID from a direct `a:blipFill/a:blip/@r:embed`
    /// inside `wps:spPr`.
    pub image_fill_embed_id: Option<String>,
    /// Optional crop rectangle from `a:blipFill/a:srcRect` inside `wps:spPr`.
    pub image_fill_source_rect: Option<SourceRect>,
    /// Solid outline stroke colour as RRGGBB when resolved directly without
    /// theme or transform modifiers.
    pub stroke_color: Option<String>,
    /// Rich DrawingML outline colour (scheme colour or colour with transforms,
    /// from `wps:spPr/a:ln/a:solidFill` or `wps:style/a:lnRef`).
    pub stroke_color_spec: Option<CT_ShapeColor>,
    /// Whether `wps:spPr/a:ln` explicitly declared `<a:noFill/>`.
    pub explicit_no_stroke: bool,
    /// Outline stroke width in EMUs from `a:ln/@w` (default 9525 = 0.75 pt when
    /// stroke_color is present).
    pub stroke_width_emu: Option<i64>,
    /// Outline preset dash style from `a:ln/a:prstDash/@val` or VML
    /// `v:stroke/@dashstyle`.
    pub stroke_dash: Option<String>,
    /// Line-start arrowhead from `a:ln/a:headEnd` or VML `v:stroke/@startarrow`.
    pub head_end: Option<CT_LineEnd>,
    /// Line-end arrowhead from `a:ln/a:tailEnd` or VML `v:stroke/@endarrow`.
    pub tail_end: Option<CT_LineEnd>,
    /// Optional outer drop shadow from `spPr/a:effectLst/a:outerShdw`.
    pub outer_shadow: Option<CT_OuterShadow>,
    /// Text body insets, vertical anchor, and autofit from `<wps:bodyPr>`.
    pub body_pr: Option<CT_TextBodyPr>,
    /// Paragraphs of the shape's text box, from `wps:txbx/w:txbxContent`.
    pub text: Vec<crate::text::CT_P>,
    /// Authoritative parsed block body, including tables and modeled controls.
    /// The paragraph-only projection is used for authored legacy shapes when absent.
    pub text_body: Option<crate::document::CT_Body>,
    /// Physical selected text-box owner ordinal in the source OPC part.
    /// Assigned by the document projection, never by renderer traversal order.
    pub source_text_box_owner: Option<usize>,
}

fn valid_hex6(value: &str) -> Option<String> {
    let hex = value.trim().trim_start_matches('#');
    (hex.len() == 6 && hex.bytes().all(|b| b.is_ascii_hexdigit())).then(|| hex.to_ascii_uppercase())
}

fn sys_clr_fallback_hex(val: &str) -> Option<&'static str> {
    match val {
        "windowText" | "btnText" | "captionText" | "infoText" | "menuText" | "3dDkShadow" => {
            Some("000000")
        }
        "window" | "btnHighlight" | "highlightText" => Some("FFFFFF"),
        "grayText" | "btnShadow" | "appWorkspace" => Some("808080"),
        "btnFace" | "menu" | "menuBar" | "3dLight" => Some("F0F0F0"),
        "windowFrame" => Some("646464"),
        "highlight" | "menuHighlight" => Some("3399FF"),
        "infoBk" => Some("FFFFE1"),
        _ => None,
    }
}

fn prst_clr_hex(val: &str) -> Option<&'static str> {
    match val {
        "black" => Some("000000"),
        "white" => Some("FFFFFF"),
        "red" => Some("FF0000"),
        "lime" => Some("00FF00"),
        "green" => Some("008000"),
        "blue" => Some("0000FF"),
        "yellow" => Some("FFFF00"),
        "cyan" | "aqua" => Some("00FFFF"),
        "magenta" | "fuchsia" => Some("FF00FF"),
        "silver" => Some("C0C0C0"),
        "gray" | "grey" => Some("808080"),
        "dkGray" | "darkGray" | "dkGrey" | "darkGrey" => Some("A9A9A9"),
        "ltGray" | "lightGray" | "ltGrey" | "lightGrey" => Some("D3D3D3"),
        "dimGray" | "dimGrey" => Some("696969"),
        "maroon" => Some("800000"),
        "olive" => Some("808000"),
        "purple" => Some("800080"),
        "teal" => Some("008080"),
        "navy" => Some("000080"),
        "orange" => Some("FFA500"),
        "darkRed" => Some("8B0000"),
        "darkBlue" => Some("00008B"),
        "darkGreen" => Some("006400"),
        "gold" => Some("FFD700"),
        "brown" => Some("A52A2A"),
        "tan" => Some("D2B48C"),
        "pink" => Some("FFC0CB"),
        "violet" => Some("EE82EE"),
        "indigo" => Some("4B0082"),
        "slateGray" | "slateGrey" => Some("708090"),
        "steelBlue" => Some("4682B4"),
        "cornflowerBlue" => Some("6495ED"),
        "royalBlue" => Some("4169E1"),
        "skyBlue" => Some("87CEEB"),
        "crimson" => Some("DC143C"),
        "coral" => Some("FF7F50"),
        "tomato" => Some("FF6347"),
        "gainsboro" => Some("DCDCDC"),
        "whiteSmoke" => Some("F5F5F5"),
        "ivory" => Some("FFFFF0"),
        "beige" => Some("F5F5DC"),
        _ => None,
    }
}

fn parse_drawingml_color(
    reader: &mut NsReader<&[u8]>,
    start: &BytesStart,
    is_start: bool,
) -> Result<Option<CT_ShapeColor>> {
    let local = start.local_name();
    let mut color = CT_ShapeColor::default();
    let mut valid = false;
    match local.as_ref() {
        b"srgbClr" => {
            for attr in start.attributes().flatten() {
                if attr.key.as_ref() == b"val"
                    && let Ok(s) = std::str::from_utf8(&attr.value)
                    && let Some(hex) = valid_hex6(s)
                {
                    color.srgb = Some(hex);
                    valid = true;
                }
            }
        }
        b"sysClr" => {
            let mut last_clr = None;
            let mut val_name = None;
            for attr in start.attributes().flatten() {
                if attr.key.as_ref() == b"lastClr"
                    && let Ok(s) = std::str::from_utf8(&attr.value)
                {
                    last_clr = valid_hex6(s);
                } else if attr.key.as_ref() == b"val"
                    && let Ok(s) = std::str::from_utf8(&attr.value)
                {
                    val_name = Some(s.to_owned());
                }
            }
            if let Some(hex) = last_clr.or_else(|| {
                val_name
                    .as_deref()
                    .and_then(sys_clr_fallback_hex)
                    .map(str::to_owned)
            }) {
                color.srgb = Some(hex);
                valid = true;
            }
        }
        b"prstClr" => {
            for attr in start.attributes().flatten() {
                if attr.key.as_ref() == b"val"
                    && let Ok(s) = std::str::from_utf8(&attr.value)
                    && let Some(hex) = prst_clr_hex(s.trim())
                {
                    color.srgb = Some(hex.to_owned());
                    valid = true;
                }
            }
        }
        b"schemeClr" => {
            for attr in start.attributes().flatten() {
                if attr.key.as_ref() == b"val"
                    && let Ok(s) = std::str::from_utf8(&attr.value)
                {
                    let trimmed = s.trim();
                    if !trimmed.is_empty() {
                        color.scheme = Some(trimmed.to_owned());
                        valid = true;
                    }
                }
            }
        }
        _ => {}
    }

    if is_start {
        let mut buf = Vec::new();
        let mut depth = 0usize;
        loop {
            let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
            match event {
                Event::Start(ref e) | Event::Empty(ref e) => {
                    let child_is_start = matches!(event, Event::Start(_));
                    if depth == 0 && namespace_matches(&ns, drawing_ns::A, b"a") {
                        let clocal = e.local_name();
                        let val_str = e.attributes().flatten().find_map(|attr| {
                            (attr.key.as_ref() == b"val")
                                .then(|| std::str::from_utf8(&attr.value).ok().map(str::to_owned))
                                .flatten()
                        });
                        if let Some(v) = val_str {
                            let trimmed = v.trim();
                            match clocal.as_ref() {
                                b"tint" => {
                                    if let Some(n) = parse_percent_100k(trimmed) {
                                        color
                                            .transforms
                                            .push(ShapeColorTransform::Tint(n.min(100_000)));
                                    }
                                }
                                b"shade" => {
                                    if let Some(n) = parse_percent_100k(trimmed) {
                                        color
                                            .transforms
                                            .push(ShapeColorTransform::Shade(n.min(100_000)));
                                    }
                                }
                                b"lumMod" => {
                                    if let Some(n) = parse_percent_100k(trimmed) {
                                        color.transforms.push(ShapeColorTransform::LumMod(n));
                                    }
                                }
                                b"lumOff" => {
                                    if let Some(n) = parse_signed_percent_100k(trimmed) {
                                        color.transforms.push(ShapeColorTransform::LumOff(n));
                                    }
                                }
                                b"alpha" => {
                                    if let Some(a) = parse_percent_100k(trimmed) {
                                        color.alpha = Some(a.min(100_000));
                                    }
                                }
                                _ => {}
                            }
                        }
                    }
                    if child_is_start {
                        depth += 1;
                    }
                }
                Event::End(_) => {
                    if depth == 0 {
                        break;
                    }
                    depth -= 1;
                }
                Event::Eof => break,
                _ => {}
            }
            buf.clear();
        }
    }

    Ok(valid.then_some(color))
}

#[derive(Default)]
struct ParsedWpsStyle {
    fill_color: Option<CT_ShapeColor>,
    ln_color: Option<CT_ShapeColor>,
    ln_width_emu: Option<i64>,
    font_color: Option<CT_ShapeColor>,
    font_theme_idx: Option<String>,
}

fn parse_wps_style(reader: &mut NsReader<&[u8]>) -> Result<ParsedWpsStyle> {
    let mut style = ParsedWpsStyle::default();
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut in_fill_ref = false;
    let mut in_ln_ref = false;
    let mut in_font_ref = false;

    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let is_start = matches!(event, Event::Start(_));
                let local = e.local_name();
                if depth == 0 && namespace_matches(&ns, drawing_ns::A, b"a") {
                    let idx = parse_i64_attr(e, b"idx").unwrap_or(0);
                    if local.as_ref() == b"fillRef" && is_start {
                        in_fill_ref = idx > 0;
                    } else if local.as_ref() == b"lnRef" && is_start {
                        in_ln_ref = idx > 0;
                        if idx > 0 {
                            style.ln_width_emu = Some(match idx {
                                1 => 9_525,
                                2 => 19_050,
                                _ => 28_575,
                            });
                        }
                    } else if local.as_ref() == b"fontRef" {
                        if let Some(theme_idx) = attr_value_local(e, b"idx")
                            && !theme_idx.is_empty()
                            && !theme_idx.eq_ignore_ascii_case("none")
                        {
                            style.font_theme_idx = Some(theme_idx);
                        }
                        if is_start {
                            in_font_ref = true;
                        }
                    }
                    if is_start {
                        depth += 1;
                    }
                } else if depth == 1
                    && (in_fill_ref || in_ln_ref || in_font_ref)
                    && namespace_matches(&ns, drawing_ns::A, b"a")
                    && matches!(
                        local.as_ref(),
                        b"srgbClr" | b"sysClr" | b"prstClr" | b"schemeClr"
                    )
                {
                    if let Some(color) = parse_drawingml_color(reader, e, is_start)? {
                        if in_fill_ref && style.fill_color.is_none() {
                            style.fill_color = Some(color);
                        } else if in_ln_ref && style.ln_color.is_none() {
                            style.ln_color = Some(color);
                        } else if in_font_ref && style.font_color.is_none() {
                            style.font_color = Some(color);
                        }
                    }
                } else if is_start {
                    depth += 1;
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
                if depth == 0 {
                    in_fill_ref = false;
                    in_ln_ref = false;
                    in_font_ref = false;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok(style)
}

fn apply_wps_style(shape: &mut CT_Shape, style: ParsedWpsStyle) {
    if !shape.explicit_no_fill
        && shape.solid_fill.is_none()
        && shape.fill_color.is_none()
        && shape.gradient_fill.is_none()
        && shape.pattern_fill.is_none()
        && shape.image_fill_embed_id.is_none()
        && let Some(color) = style.fill_color
    {
        if !color.has_transforms()
            && color.scheme.is_none()
            && let Some(hex) = color.srgb.clone()
        {
            shape.solid_fill = Some(hex);
        }
        shape.fill_color = Some(color);
    }
    if !shape.explicit_no_stroke
        && shape.stroke_color.is_none()
        && shape.stroke_color_spec.is_none()
        && let Some(color) = style.ln_color
    {
        if !color.has_transforms()
            && color.scheme.is_none()
            && let Some(hex) = color.srgb.clone()
        {
            shape.stroke_color = Some(hex);
        }
        shape.stroke_color_spec = Some(color);
        if shape.stroke_width_emu.is_none() {
            shape.stroke_width_emu = style.ln_width_emu;
        }
    }
}

fn parse_wps_body_pr_attrs(e: &BytesStart) -> Result<CT_TextBodyPr> {
    let mut props = CT_TextBodyPr::default();
    for attr in e.attributes() {
        let attr = attr?;
        let key = attr.key.as_ref();
        let val = attr.decoded_and_normalized_value(XmlVersion::Implicit1_0, e.decoder())?;
        let trimmed = val.trim();
        match key {
            b"lIns" => {
                if let Ok(n) = trimmed.parse::<i64>() {
                    props.l_ins_emu = n.max(0);
                }
            }
            b"tIns" => {
                if let Ok(n) = trimmed.parse::<i64>() {
                    props.t_ins_emu = n.max(0);
                }
            }
            b"rIns" => {
                if let Ok(n) = trimmed.parse::<i64>() {
                    props.r_ins_emu = n.max(0);
                }
            }
            b"bIns" => {
                if let Ok(n) = trimmed.parse::<i64>() {
                    props.b_ins_emu = n.max(0);
                }
            }
            b"anchor" if !trimmed.is_empty() => {
                props.anchor = Some(trimmed.to_owned());
            }
            b"vert" if !trimmed.is_empty() => {
                props.vert = Some(trimmed.to_owned());
            }
            b"wrap" => {
                props.wrap_none = trimmed.eq_ignore_ascii_case("none");
            }
            _ => {}
        }
    }
    Ok(props)
}

fn parse_percent_100k(raw: &str) -> Option<u32> {
    let trimmed = raw.trim();
    if let Some(pct_str) = trimmed.strip_suffix('%') {
        let pct = pct_str.trim().parse::<f64>().ok()?;
        if !pct.is_finite() || pct < 0.0 {
            return None;
        }
        let scaled = (pct * 1000.0).round();
        if scaled < 0.0 || scaled > f64::from(u32::MAX) {
            return None;
        }
        Some(scaled as u32)
    } else {
        trimmed.parse::<u32>().ok()
    }
}

fn parse_signed_percent_100k(raw: &str) -> Option<i32> {
    let trimmed = raw.trim();
    if let Some(pct_str) = trimmed.strip_suffix('%') {
        let pct = pct_str.trim().parse::<f64>().ok()?;
        if !pct.is_finite() {
            return None;
        }
        let scaled = (pct * 1000.0).round();
        if scaled < f64::from(i32::MIN) || scaled > f64::from(i32::MAX) {
            return None;
        }
        Some(scaled as i32)
    } else {
        trimmed.parse::<i32>().ok()
    }
}

fn parse_norm_autofit_attrs(e: &BytesStart, props: &mut CT_TextBodyPr) {
    for attr in e.attributes().flatten() {
        let Ok(val) = attr.decoded_and_normalized_value(XmlVersion::Implicit1_0, e.decoder())
        else {
            continue;
        };
        match attr.key.as_ref() {
            b"fontScale" => {
                if let Some(v) = parse_percent_100k(&val)
                    && (1_000..=100_000).contains(&v)
                {
                    props.norm_autofit_font_scale = Some(v);
                }
            }
            b"lnSpcReduction" => {
                if let Some(v) = parse_percent_100k(&val)
                    && v <= 100_000
                {
                    props.norm_autofit_ln_spc_reduction = Some(v);
                }
            }
            _ => {}
        }
    }
}

fn parse_wps_body_pr_from_start(
    reader: &mut NsReader<&[u8]>,
    start: &BytesStart,
) -> Result<CT_TextBodyPr> {
    let mut props = parse_wps_body_pr_attrs(start)?;
    let mut buf = Vec::new();
    let mut depth = 0usize;
    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Empty(ref e) => {
                if depth == 0 && namespace_matches(&ns, drawing_ns::A, b"a") {
                    match e.local_name().as_ref() {
                        b"spAutoFit" => props.sp_auto_fit = true,
                        b"normAutofit" => parse_norm_autofit_attrs(e, &mut props),
                        _ => {}
                    }
                }
            }
            Event::Start(ref e) => {
                if depth == 0 && namespace_matches(&ns, drawing_ns::A, b"a") {
                    match e.local_name().as_ref() {
                        b"spAutoFit" => props.sp_auto_fit = true,
                        b"normAutofit" => parse_norm_autofit_attrs(e, &mut props),
                        _ => {}
                    }
                }
                depth += 1;
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok(props)
}

/// Parse a supported DrawingML branch inside a captured `mc:AlternateContent`.
///
/// The branch must declare an understood namespace for every Requires token.
/// The run's legacy drawing projection handles a VML fallback separately.
///
/// The caller keeps the raw bytes for write back, so whatever comes out of
/// here must not be serialised again or the element ends up duplicated.
pub fn parse_alternate_content(raw: &[u8], inherited_prefixes: &[String]) -> Option<CT_Drawing> {
    crate::document::admit_word_xml(raw, inherited_prefixes, None).ok()?;
    parse_alternate_content_admitted(raw, inherited_prefixes, None)
}

pub(crate) fn parse_alternate_content_admitted(
    raw: &[u8],
    inherited_prefixes: &[String],
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> Option<CT_Drawing> {
    parse_alternate_content_admitted_depth(raw, inherited_prefixes, capture, 0)
        .map(|branch| branch.drawing)
}

const MAX_ALT_CONTENT_DEPTH: usize = 4;

struct AlternateDrawingBranch {
    drawing: CT_Drawing,
    bindings: Vec<(String, String)>,
}

fn parse_alternate_content_admitted_depth(
    raw: &[u8],
    inherited_prefixes: &[String],
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
    alt_depth: usize,
) -> Option<AlternateDrawingBranch> {
    if alt_depth > MAX_ALT_CONTENT_DEPTH {
        return None;
    }
    let raw = crate::text::raw_with_external_bindings_and_map(
        raw,
        &namespace_bindings(inherited_prefixes),
        None,
        None,
        capture,
    )
    .ok()?
    .0;
    let mut reader = NsReader::from_reader(raw.as_slice());
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    let mut depth = 0_usize;
    let mut in_choice = false;
    let mut in_fallback = false;
    let mut branch_prefixes = Vec::new();
    let mut fallback_drawing = None;
    loop {
        let offset = reader.buffer_position() as usize;
        let (namespace, event) = reader.read_resolved_event_into(&mut buffer).ok()?;
        match event {
            Event::Start(ref element) => {
                let name = element.name();
                let local = name.local_name();
                if depth == 0
                    && !(namespace_matches(&namespace, crate::namespace::MC_NS, b"mc")
                        && local.as_ref() == b"AlternateContent")
                {
                    return None;
                }
                let qualified_drawing = namespace_matches(&namespace, crate::namespace::W_NS, b"w")
                    && local.as_ref() == b"drawing";
                let qualified_alt = namespace_matches(&namespace, crate::namespace::MC_NS, b"mc")
                    && local.as_ref() == b"AlternateContent";
                if depth == 1 {
                    let compatibility =
                        namespace_matches(&namespace, crate::namespace::MC_NS, b"mc");
                    in_choice = compatibility
                        && local.as_ref() == b"Choice"
                        && (drawing_choice_supported(&reader, element)
                            || word2018_watermark_choice(&reader, element, &raw[offset..])
                                .is_some());
                    in_fallback = compatibility && local.as_ref() == b"Fallback";
                    if in_choice || in_fallback {
                        // Snapshot the actual qualified branch parent once.
                        // A later sibling End can leave a pending resolver pop,
                        // so pre-read resolver state is not parent authority.
                        branch_prefixes.clear();
                        for (prefix, namespace) in reader.resolver().bindings() {
                            let prefix = match prefix {
                                PrefixDeclaration::Default => "",
                                PrefixDeclaration::Named(prefix) => {
                                    std::str::from_utf8(prefix).ok()?
                                }
                            };
                            let namespace = quick_xml::escape::unescape(
                                std::str::from_utf8(namespace.as_ref()).ok()?,
                            )
                            .ok()?;
                            branch_prefixes
                                .push(crate::numbering::namespace_binding(prefix, &namespace));
                        }
                    }
                }
                if depth == 2 && (in_choice || in_fallback) && qualified_alt {
                    let mut nested_prefixes = Vec::new();
                    for (prefix, namespace) in reader.resolver().bindings() {
                        let prefix = match prefix {
                            PrefixDeclaration::Default => "",
                            PrefixDeclaration::Named(prefix) => std::str::from_utf8(prefix).ok()?,
                        };
                        let namespace = quick_xml::escape::unescape(
                            std::str::from_utf8(namespace.as_ref()).ok()?,
                        )
                        .ok()?;
                        nested_prefixes
                            .push(crate::numbering::namespace_binding(prefix, &namespace));
                    }
                    let name = element.name().as_ref().to_vec();
                    reader
                        .read_to_end_into(quick_xml::name::QName(&name), &mut Vec::new())
                        .ok()?;
                    let physical = &raw[offset..reader.buffer_position() as usize];
                    if let Some(drawing) = parse_alternate_content_admitted_depth(
                        physical,
                        &nested_prefixes,
                        capture,
                        alt_depth + 1,
                    ) {
                        if in_choice {
                            return Some(drawing);
                        }
                        if fallback_drawing.is_none() {
                            fallback_drawing = Some(drawing);
                        }
                    }
                    buffer.clear();
                    continue;
                }
                if depth == 2 && (in_choice || in_fallback) && qualified_drawing {
                    let mut bindings = Vec::new();
                    for (prefix, namespace) in reader.resolver().bindings() {
                        let prefix = match prefix {
                            PrefixDeclaration::Default => "",
                            PrefixDeclaration::Named(prefix) => std::str::from_utf8(prefix).ok()?,
                        };
                        let namespace = quick_xml::escape::unescape(
                            std::str::from_utf8(namespace.as_ref()).ok()?,
                        )
                        .ok()?;
                        bindings.push((prefix.to_owned(), namespace.into_owned()));
                    }
                    let name = element.name().as_ref().to_vec();
                    reader
                        .read_to_end_into(quick_xml::name::QName(&name), &mut Vec::new())
                        .ok()?;
                    let physical = &raw[offset..reader.buffer_position() as usize];
                    let scoped = crate::text::raw_with_external_bindings_and_map(
                        physical, &bindings, None, None, capture,
                    )
                    .ok()?
                    .0;
                    let mut qualified = NsReader::from_reader(scoped.as_slice());
                    let mut owner_buffer = Vec::new();
                    let mut owner_depth = 0_usize;
                    let mut owners = 0_usize;
                    let mut invalid_owner = false;
                    loop {
                        let (owner_namespace, owner_event) =
                            qualified.read_resolved_event_into(&mut owner_buffer).ok()?;
                        match owner_event {
                            Event::Start(ref owner) | Event::Empty(ref owner)
                                if owner_depth == 1
                                    && matches!(
                                        owner.local_name().as_ref(),
                                        b"anchor" | b"inline"
                                    ) =>
                            {
                                if !namespace_matches(&owner_namespace, drawing_ns::WP, b"wp") {
                                    invalid_owner = true;
                                    break;
                                }
                                owners += 1;
                                if matches!(owner_event, Event::Start(_)) {
                                    owner_depth += 1;
                                }
                            }
                            Event::Start(_) => owner_depth += 1,
                            Event::End(_) => owner_depth = owner_depth.saturating_sub(1),
                            Event::Eof => break,
                            _ => {}
                        }
                        owner_buffer.clear();
                    }
                    if invalid_owner || owners != 1 {
                        buffer.clear();
                        continue;
                    }
                    let prefixes: Vec<_> = bindings
                        .iter()
                        .map(|(prefix, namespace)| {
                            crate::numbering::namespace_binding(prefix, namespace)
                        })
                        .collect();
                    let mut projection = Reader::from_reader(physical);
                    let mut start_buffer = Vec::new();
                    let Event::Start(start) = projection.read_event_into(&mut start_buffer).ok()?
                    else {
                        return None;
                    };
                    let drawing_prefixes =
                        crate::numbering::word_prefixes_at(&start, &prefixes, None).ok()?;
                    if let Ok(drawing) = CT_Drawing::from_xml_with_prefixes_in(
                        &mut projection,
                        &drawing_prefixes,
                        &branch_prefixes,
                        None,
                        None,
                        capture,
                    ) && (drawing.anchor.is_some() || drawing.inline.is_some())
                    {
                        let branch = AlternateDrawingBranch { drawing, bindings };
                        if in_choice {
                            return Some(branch);
                        }
                        if fallback_drawing.is_none() {
                            fallback_drawing = Some(branch);
                        }
                    }
                    buffer.clear();
                    continue;
                }
                depth += 1;
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 1 {
                    in_choice = false;
                    in_fallback = false;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buffer.clear();
    }
    fallback_drawing
}

const WP14_NS: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
const W16_NS: &str = "http://schemas.microsoft.com/office/word/2018/wordml";

const WPS_NS: &str = drawing_ns::WPS;
const WPG_NS: &str = drawing_ns::WPG;
const WPC_NS: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas";
const DGM_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
const DGM_STRICT_NS: &str = "http://purl.oclc.org/ooxml/drawingml/diagram";
const DSP_NS: &str = "http://schemas.microsoft.com/office/drawing/2008/diagram";
/// Maximum number of WordprocessingGroup owners on one drawing path.
pub const MAX_GROUP_SHAPE_DEPTH: usize = 8;
const MAX_DIAGRAM_SHAPES: usize = 256;

fn is_diagram_ns(ns: &ResolveResult<'_>) -> bool {
    namespace_matches(ns, DGM_NS, b"dgm") || namespace_matches(ns, DGM_STRICT_NS, b"dgm")
}

fn is_dsp_ns(ns: &ResolveResult<'_>) -> bool {
    namespace_matches(ns, DSP_NS, b"dsp")
}

fn is_rel_attr_ns(ns: &ResolveResult<'_>) -> bool {
    namespace_matches(ns, drawing_ns::R, b"r")
}

fn attr_value_local(e: &BytesStart, local: &[u8]) -> Option<String> {
    e.attributes().flatten().find_map(|attr| {
        if attr.key.as_ref() == local {
            crate::properties::attribute_text(&attr, e.decoder()).ok()
        } else {
            None
        }
    })
}

fn decoded_namespace_uri(uri: &[u8]) -> Option<std::borrow::Cow<'_, str>> {
    quick_xml::escape::unescape(std::str::from_utf8(uri).ok()?).ok()
}

fn decoded_namespace_matches(namespace: &ResolveResult<'_>, expected: &str) -> bool {
    let ResolveResult::Bound(namespace) = namespace else {
        return false;
    };
    decoded_namespace_uri(namespace.as_ref())
        .is_some_and(|uri| oxml_core::xml::is_same_ooxml_namespace(uri.as_bytes(), expected))
}

fn drawing_choice_supported(reader: &NsReader<&[u8]>, element: &BytesStart<'_>) -> bool {
    let Some(requires) = attr_value_local(element, b"Requires") else {
        return false;
    };
    let mut prefixes = requires.split_ascii_whitespace().peekable();
    let supported = [
        crate::namespace::W_NS,
        drawing_ns::A,
        drawing_ns::WP,
        drawing_ns::PIC,
        drawing_ns::C,
        DGM_NS,
        WPS_NS,
        WPG_NS,
        WPC_NS,
        WP14_NS,
        "http://schemas.microsoft.com/office/drawing/2010/main",
        "http://schemas.microsoft.com/office/word/2010/wordml",
        "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
        "http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas",
    ];
    prefixes.peek().is_some()
        && prefixes.all(|prefix| {
            reader.resolver().bindings().any(|(declaration, namespace)| {
                if !matches!(declaration, PrefixDeclaration::Named(name) if name == prefix.as_bytes()) {
                    return false;
                }
                decoded_namespace_uri(namespace.as_ref()).is_some_and(|uri| {
                        supported.iter().any(|known| {
                            oxml_core::xml::is_same_ooxml_namespace(uri.as_bytes(), known)
                        })
                    })
            })
        })
}

// Word's paired watermark writer uses W16 as a capability discriminator.
// The supported anchored WPS text still uses only the existing layout grammar.
fn word2018_watermark_choice(
    reader: &NsReader<&[u8]>,
    choice: &BytesStart<'_>,
    source: &[u8],
) -> Option<()> {
    let requires = attr_value_local(choice, b"Requires")?;
    let mut tokens = requires.split_ascii_whitespace();
    let (Some(first), Some(second), None) = (tokens.next(), tokens.next(), tokens.next()) else {
        return None;
    };
    let resolve = |token: &str| {
        reader
            .resolver()
            .bindings()
            .find_map(|(prefix, namespace)| {
                matches!(prefix, PrefixDeclaration::Named(name) if name == token.as_bytes())
                    .then(|| decoded_namespace_uri(namespace.0))
                    .flatten()
            })
    };
    if !matches!(
        (resolve(first)?.as_ref(), resolve(second)?.as_ref()),
        (WPS_NS, W16_NS) | (W16_NS, WPS_NS)
    ) {
        return None;
    }

    // Inspect the complete physical Choice before the normal projection can
    // return its first drawing. Retain the source and use this copy only for
    // namespace-aware validation, including declarations local to descendants.
    let mut physical = Reader::from_reader(source);
    let Event::Start(start) = physical.read_event().ok()? else {
        return None;
    };
    physical.read_to_end(start.name()).ok()?;
    let bindings = reader
        .resolver()
        .bindings()
        .map(|(prefix, namespace)| {
            let prefix = match prefix {
                PrefixDeclaration::Default => "",
                PrefixDeclaration::Named(name) => std::str::from_utf8(name).ok()?,
            };
            Some((
                prefix.to_owned(),
                decoded_namespace_uri(namespace.0)?.into_owned(),
            ))
        })
        .collect::<Option<Vec<_>>>()?;
    let closed = crate::text::raw_with_external_bindings_and_map(
        &source[..physical.buffer_position() as usize],
        &bindings,
        None,
        None,
        None,
    )
    .ok()?
    .0;
    qualify_word2018_watermark_payload(&closed)
}

fn word2018_watermark_payload_namespace(namespace: &ResolveResult<'_>) -> bool {
    let ResolveResult::Bound(namespace) = namespace else {
        return false;
    };
    let Some(uri) = decoded_namespace_uri(namespace.0) else {
        return false;
    };
    [
        crate::namespace::W_NS,
        crate::text::W14_NS,
        drawing_ns::WP,
        drawing_ns::A,
        WPS_NS,
        "http://www.w3.org/XML/1998/namespace",
    ]
    .iter()
    .any(|expected| oxml_core::xml::is_same_ooxml_namespace(uri.as_bytes(), expected))
}

fn qualify_word2018_watermark_payload(choice: &[u8]) -> Option<()> {
    const PATH: &[(&str, &[u8])] = &[
        (crate::namespace::MC_NS, b"Choice"),
        (crate::namespace::W_NS, b"drawing"),
        (drawing_ns::WP, b"anchor"),
        (drawing_ns::A, b"graphic"),
        (drawing_ns::A, b"graphicData"),
        (WPS_NS, b"wsp"),
        (WPS_NS, b"bodyPr"),
        (drawing_ns::A, b"prstTxWarp"),
    ];
    let mut reader = NsReader::from_reader(choice);
    let mut depth = 0_usize;
    let mut matching_depth = 0;
    let mut selected_path = [false; PATH.len()];
    let mut marker = false;
    let mut saw_text_box = false;
    let mut text_box_open = false;
    let mut saw_text_story = false;
    loop {
        let (namespace, event) = reader.read_resolved_event().ok()?;
        match &event {
            Event::Start(element) | Event::Empty(element) => {
                let local = element.local_name();
                let on_path = depth == matching_depth
                    && PATH.get(depth).is_some_and(|(uri, name)| {
                        local.as_ref() == *name && decoded_namespace_matches(&namespace, uri)
                    });
                let doc_properties = depth == 3
                    && matching_depth == 3
                    && local.as_ref() == b"docPr"
                    && decoded_namespace_matches(&namespace, drawing_ns::WP);
                let is_text_box =
                    local.as_ref() == b"txbx" && decoded_namespace_matches(&namespace, WPS_NS);
                let is_text_story = local.as_ref() == b"txbxContent"
                    && decoded_namespace_matches(&namespace, crate::namespace::W_NS);
                if is_text_box {
                    if depth != 6
                        || matching_depth != 6
                        || std::mem::replace(&mut saw_text_box, true)
                        || !matches!(event, Event::Start(_))
                    {
                        return None;
                    }
                    text_box_open = true;
                }
                if is_text_story
                    && (depth != 7
                        || !text_box_open
                        || std::mem::replace(&mut saw_text_story, true))
                {
                    return None;
                }
                if (depth == 0 && !on_path)
                    || (depth > 0 && !word2018_watermark_payload_namespace(&namespace))
                {
                    return None;
                }
                if !on_path
                    && ((matches!(depth, 1 | 2 | 4 | 5) && depth == matching_depth)
                        || PATH.iter().any(|(uri, name)| {
                            local.as_ref() == *name && decoded_namespace_matches(&namespace, uri)
                        }))
                {
                    return None;
                }
                for attribute in element.attributes() {
                    let attribute = attribute.ok()?;
                    if attribute.key.as_ref() == b"xmlns"
                        || attribute.key.as_ref().starts_with(b"xmlns:")
                    {
                        continue;
                    }
                    let (namespace, _) = reader.resolver().resolve_attribute(attribute.key);
                    if !matches!(namespace, ResolveResult::Unbound)
                        && !word2018_watermark_payload_namespace(&namespace)
                    {
                        return None;
                    }
                }
                if on_path {
                    if std::mem::replace(&mut selected_path[depth], true) {
                        return None;
                    }
                    match depth {
                        2 if !matches!(
                            attr_value_local(element, b"behindDoc").as_deref(),
                            Some("1" | "true")
                        ) =>
                        {
                            return None;
                        }
                        4 if attr_value_local(element, b"uri").as_deref() != Some(WPS_NS) => {
                            return None;
                        }
                        7 if attr_value_local(element, b"prst").as_deref() != Some("textPlain") => {
                            return None;
                        }
                        _ => {}
                    }
                }
                if doc_properties
                    && (std::mem::replace(&mut marker, true)
                        || attr_value_local(element, b"name").as_deref()
                            != Some("RDOCX DrawingML Watermark")
                        || !attr_value_local(element, b"descr").is_some_and(|description| {
                            description
                                .strip_prefix("rdocx-watermark-text-v1:")
                                .is_some_and(|value| value.parse::<u64>().is_ok())
                        }))
                {
                    return None;
                }
                if matches!(event, Event::Start(_)) {
                    depth += 1;
                    matching_depth += usize::from(on_path);
                }
            }
            Event::End(_) => {
                depth = depth.checked_sub(1)?;
                matching_depth = matching_depth.min(depth);
                if depth == 6 {
                    text_box_open = false;
                }
            }
            Event::Text(text) if depth < 3 && !text.iter().all(u8::is_ascii_whitespace) => {
                return None;
            }
            Event::CData(_) | Event::GeneralRef(_) if depth < 3 => return None,
            Event::Eof => {
                return (marker && saw_text_story && selected_path.into_iter().all(|seen| seen))
                    .then_some(());
            }
            _ => {}
        }
    }
}

fn graphic_data_uri_is_diagram(element: &BytesStart) -> Result<bool> {
    for attr in element.attributes() {
        let attr = attr?;
        if attr.key.as_ref() == b"uri" {
            let value = crate::properties::attribute_text(&attr, element.decoder())?;
            return Ok(value.as_str() == DGM_NS || value.as_str() == DGM_STRICT_NS);
        }
    }
    Ok(false)
}

fn diagram_role_attribute(
    reader: &NsReader<&[u8]>,
    element: &BytesStart,
    role: &[u8],
) -> Result<Option<String>> {
    let mut found = None;
    for attr in element.attributes() {
        let attr = attr?;
        let (ns, local) = reader.resolver().resolve_attribute(attr.key);
        let relationship_namespace = if role == b"lo" {
            decoded_namespace_matches(&ns, drawing_ns::R)
        } else {
            is_rel_attr_ns(&ns)
        };
        if relationship_namespace && local.as_ref() == role {
            let value = crate::properties::attribute_text(&attr, element.decoder())?;
            let value = (!value.trim().is_empty()).then(|| value.trim().to_owned());
            if role == b"dm" {
                if value.is_some() {
                    return Ok(value);
                }
                continue;
            }
            if found.replace(value).is_some() {
                return Ok(None);
            }
        }
    }
    Ok(found.flatten())
}

fn diagram_relationship_id(xml: &[u8], role: &[u8]) -> Result<Option<String>> {
    let mut reader = NsReader::from_reader(xml);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut graphic = false;
    let mut saw_graphic = false;
    let mut saw_graphic_data = false;
    let mut diagram_graphic_data_depth = None;
    let mut layout_relationship = None;
    loop {
        let (namespace, event) = reader.read_resolved_event_into(&mut buffer)?;
        let (drawing_namespace, diagram_namespace) = if role == b"lo" {
            (
                decoded_namespace_matches(&namespace, drawing_ns::A),
                decoded_namespace_matches(&namespace, DGM_NS),
            )
        } else {
            (
                namespace_matches(&namespace, drawing_ns::A, b"a"),
                is_diagram_ns(&namespace),
            )
        };
        if role == b"lo"
            && let Event::Start(element) | Event::Empty(element) = &event
            && drawing_namespace
        {
            let local = element.local_name();
            if depth == 1 && local.as_ref() == b"graphic" {
                if std::mem::replace(&mut saw_graphic, true) {
                    return Ok(None);
                }
            } else if depth == 2
                && graphic
                && local.as_ref() == b"graphicData"
                && std::mem::replace(&mut saw_graphic_data, true)
            {
                return Ok(None);
            }
        }
        if let Event::Start(element) | Event::Empty(element) = &event
            && diagram_graphic_data_depth.is_some_and(|parent| depth == parent + 1)
            && diagram_namespace
            && matches_local_name(element.name().as_ref(), b"relIds")
        {
            let relationship = diagram_role_attribute(&reader, element, role)?;
            if role == b"dm" {
                return Ok(relationship);
            }
            if layout_relationship.replace(relationship).is_some() {
                return Ok(None);
            }
        }
        match event {
            Event::Start(ref element) => {
                // A diagram inside a text box belongs to that inner story,
                // not to the outer drawing frame that carries the box.
                if depth == 1 {
                    graphic = drawing_namespace
                        && matches_local_name(element.name().as_ref(), b"graphic");
                }
                if depth == 2
                    && graphic
                    && drawing_namespace
                    && matches_local_name(element.name().as_ref(), b"graphicData")
                    && graphic_data_uri_is_diagram(element)?
                {
                    diagram_graphic_data_depth = Some(depth);
                }
                depth = depth.checked_add(1).ok_or_else(|| {
                    crate::OxmlError::InvalidValue("drawing XML depth overflow".to_owned())
                })?;
            }
            Event::End(ref element) => {
                depth = depth.saturating_sub(1);
                if diagram_graphic_data_depth == Some(depth)
                    && drawing_namespace
                    && matches_local_name(element.name().as_ref(), b"graphicData")
                {
                    diagram_graphic_data_depth = None;
                }
            }
            Event::Eof => return Ok(layout_relationship.flatten()),
            _ => {}
        }
        buffer.clear();
    }
}

/// Extract the `<dsp:dataModelExt relId="..."/>` relationship ID pointing to a
/// SmartArt pre-rendered `word/diagrams/drawing*.xml` part from `data*.xml`.
pub fn extract_diagram_drawing_rel_id(data_xml: &[u8]) -> Option<String> {
    diagram_drawing_relationship_marker(data_xml).map(|(id, _)| id)
}

/// Find the unique Word diagram cache relationship and its original opening tag.
pub fn diagram_drawing_relationship_marker(data_xml: &[u8]) -> Option<(String, Range<usize>)> {
    let mut reader = NsReader::from_reader(data_xml);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut path = [false; 3];
    let mut root_seen = false;
    let mut extension_list_seen = false;
    let mut drawing = None;
    loop {
        let event_start = reader.buffer_position() as usize;
        let (namespace, event) = reader.read_resolved_event_into(&mut buffer).ok()?;
        let opens = matches!(event, Event::Start(_));
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                let local = element.local_name();
                match depth {
                    0 => {
                        if root_seen || local.as_ref() != b"dataModel" || !is_diagram_ns(&namespace)
                        {
                            return None;
                        }
                        root_seen = true;
                        path[0] = true;
                    }
                    1 => {
                        path[1] =
                            path[0] && local.as_ref() == b"extLst" && is_diagram_ns(&namespace);
                        if path[1] && std::mem::replace(&mut extension_list_seen, true) {
                            return None;
                        }
                    }
                    2 => {
                        // Existing Word caches also use the diagram namespace on this wrapper.
                        path[2] = path[1]
                            && local.as_ref() == b"ext"
                            && (is_diagram_ns(&namespace)
                                || namespace_matches(&namespace, drawing_ns::A, b"a"))
                            && attr_value_local(element, b"uri").as_deref() == Some(DSP_NS);
                    }
                    3 if path[2] && local.as_ref() == b"dataModelExt" && is_dsp_ns(&namespace) => {
                        let id = attr_value_local(element, b"relId")?;
                        let id = id.trim();
                        if id.is_empty() || drawing.is_some() {
                            return None;
                        }
                        drawing = Some((
                            id.to_owned(),
                            event_start..reader.buffer_position() as usize,
                        ));
                    }
                    _ => {}
                }
                if opens {
                    depth = depth.checked_add(1)?;
                }
            }
            Event::End(_) => depth = depth.checked_sub(1)?,
            Event::Eof => return if depth == 0 { drawing } else { None },
            _ => {}
        }
        buffer.clear();
    }
}

fn parse_drawingml_pct_ratio(raw: &str) -> Option<f64> {
    let trimmed = raw.trim();
    let ratio = if let Some(pct) = trimmed.strip_suffix('%') {
        pct.trim().parse::<f64>().ok().map(|v| v / 100.0)
    } else {
        trimmed.parse::<f64>().ok().map(|v| v / 100_000.0)
    }?;
    (ratio.is_finite() && ratio >= 0.0).then_some(ratio)
}

fn parse_drawingml_bool_attr(raw: &str) -> bool {
    !matches!(
        raw.trim().to_ascii_lowercase().as_str(),
        "0" | "false" | "off"
    )
}

fn apply_shape_color_to_rpr(rpr: &mut crate::properties::CT_RPr, color: &CT_ShapeColor) {
    if let Some(hex) = color.srgb.as_deref() {
        rpr.color = Some(hex.to_owned());
        rpr.color_theme = None;
    } else if let Some(scheme) = color.scheme.as_deref() {
        rpr.color_theme = Some(scheme.to_owned());
        for transform in &color.transforms {
            match *transform {
                ShapeColorTransform::Tint(v) => {
                    rpr.color_theme_tint = Some(
                        ((f64::from(v) / 100_000.0) * 255.0)
                            .round()
                            .clamp(0.0, 255.0) as u8,
                    );
                }
                ShapeColorTransform::Shade(v) => {
                    rpr.color_theme_shade = Some(
                        ((f64::from(v) / 100_000.0) * 255.0)
                            .round()
                            .clamp(0.0, 255.0) as u8,
                    );
                }
                _ => {}
            }
        }
    }
}

fn apply_drawingml_typeface(
    slot: &mut Option<String>,
    theme_slot: &mut Option<String>,
    typeface: &str,
    minor_theme: &str,
    major_theme: &str,
) {
    match typeface.trim() {
        "" => {}
        "+mn-lt" | "+mn-ea" | "+mn-cs" => {
            *theme_slot = Some(minor_theme.to_owned());
        }
        "+mj-lt" | "+mj-ea" | "+mj-cs" => {
            *theme_slot = Some(major_theme.to_owned());
        }
        other => {
            *slot = Some(other.to_owned());
        }
    }
}

fn apply_dsp_font_defaults_to_rpr(
    rpr: &mut crate::properties::CT_RPr,
    default_font_color: Option<&CT_ShapeColor>,
    default_font_theme_idx: Option<&str>,
) {
    if rpr.color.is_none()
        && rpr.color_theme.is_none()
        && let Some(color) = default_font_color
    {
        apply_shape_color_to_rpr(rpr, color);
    }
    if rpr.font_ascii.is_none()
        && rpr.font_ascii_theme.is_none()
        && let Some(idx) = default_font_theme_idx
    {
        let theme = if idx.eq_ignore_ascii_case("major") {
            Some("majorHAnsi")
        } else if idx.eq_ignore_ascii_case("minor") {
            Some("minorHAnsi")
        } else {
            None
        };
        if let Some(theme) = theme {
            rpr.font_ascii_theme = Some(theme.to_owned());
            rpr.font_hansi_theme = Some(theme.to_owned());
        }
    }
}

fn apply_dsp_font_defaults_to_body(
    body: &mut crate::document::CT_Body,
    default_font_color: Option<&CT_ShapeColor>,
    default_font_theme_idx: Option<&str>,
) {
    if default_font_color.is_none() && default_font_theme_idx.is_none() {
        return;
    }
    for item in &mut body.content {
        if let crate::document::BodyContent::Paragraph(para) = std::sync::Arc::make_mut(item) {
            if let Some(ppr) = para.properties.as_mut()
                && let Some(rpr) = ppr.rpr.as_mut()
            {
                apply_dsp_font_defaults_to_rpr(rpr, default_font_color, default_font_theme_idx);
            }
            for run in &mut para.runs {
                let rpr = run
                    .properties
                    .get_or_insert_with(crate::properties::CT_RPr::default);
                apply_dsp_font_defaults_to_rpr(rpr, default_font_color, default_font_theme_idx);
            }
        }
    }
}

fn parse_drawingml_rpr(
    reader: &mut NsReader<&[u8]>,
    start: &BytesStart,
    is_start: bool,
) -> Result<crate::properties::CT_RPr> {
    let mut rpr = crate::properties::CT_RPr::default();
    if let Some(sz) = parse_i64_attr(start, b"sz")
        && sz > 0
    {
        let half_pts = ((sz as f64 / 50.0).round() as u32).clamp(2, 3276);
        rpr.sz = Some(crate::units::HalfPoint(half_pts));
        rpr.sz_cs = Some(crate::units::HalfPoint(half_pts));
    }
    if let Some(b) = attr_value_local(start, b"b") {
        let flag = parse_drawingml_bool_attr(&b);
        rpr.bold = Some(flag);
        rpr.bold_cs = Some(flag);
    }
    if let Some(i) = attr_value_local(start, b"i") {
        let flag = parse_drawingml_bool_attr(&i);
        rpr.italic = Some(flag);
        rpr.italic_cs = Some(flag);
    }
    if let Some(u) = attr_value_local(start, b"u") {
        rpr.underline = if u.eq_ignore_ascii_case("none") {
            Some(crate::shared::ST_Underline::None)
        } else {
            Some(crate::shared::ST_Underline::Single)
        };
    }
    if let Some(strike) = attr_value_local(start, b"strike") {
        rpr.strike = Some(!strike.eq_ignore_ascii_case("noStrike"));
    }

    if is_start {
        let mut buf = Vec::new();
        let mut depth = 0usize;
        let mut in_solid_fill = false;
        loop {
            let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
            match event {
                Event::Start(ref e) | Event::Empty(ref e) => {
                    let child_is_start = matches!(event, Event::Start(_));
                    let local = e.local_name();
                    if depth == 0 && namespace_matches(&ns, drawing_ns::A, b"a") {
                        match local.as_ref() {
                            b"solidFill" if child_is_start => {
                                in_solid_fill = true;
                                depth += 1;
                            }
                            b"latin" => {
                                if let Some(tf) = attr_value_local(e, b"typeface") {
                                    apply_drawingml_typeface(
                                        &mut rpr.font_ascii,
                                        &mut rpr.font_ascii_theme,
                                        &tf,
                                        "minorHAnsi",
                                        "majorHAnsi",
                                    );
                                    apply_drawingml_typeface(
                                        &mut rpr.font_hansi,
                                        &mut rpr.font_hansi_theme,
                                        &tf,
                                        "minorHAnsi",
                                        "majorHAnsi",
                                    );
                                }
                                if child_is_start {
                                    depth += 1;
                                }
                            }
                            b"ea" => {
                                if let Some(tf) = attr_value_local(e, b"typeface") {
                                    apply_drawingml_typeface(
                                        &mut rpr.font_east_asia,
                                        &mut rpr.font_east_asia_theme,
                                        &tf,
                                        "minorEastAsia",
                                        "majorEastAsia",
                                    );
                                }
                                if child_is_start {
                                    depth += 1;
                                }
                            }
                            b"cs" => {
                                if let Some(tf) = attr_value_local(e, b"typeface") {
                                    apply_drawingml_typeface(
                                        &mut rpr.font_cs,
                                        &mut rpr.font_cs_theme,
                                        &tf,
                                        "minorBidi",
                                        "majorBidi",
                                    );
                                }
                                if child_is_start {
                                    depth += 1;
                                }
                            }
                            _ if child_is_start => depth += 1,
                            _ => {}
                        }
                    } else if depth == 1
                        && in_solid_fill
                        && namespace_matches(&ns, drawing_ns::A, b"a")
                        && matches!(
                            local.as_ref(),
                            b"srgbClr" | b"sysClr" | b"prstClr" | b"schemeClr"
                        )
                    {
                        if let Some(color) = parse_drawingml_color(reader, e, child_is_start)? {
                            apply_shape_color_to_rpr(&mut rpr, &color);
                        }
                    } else if child_is_start {
                        depth += 1;
                    }
                }
                Event::End(_) => {
                    if depth == 0 {
                        break;
                    }
                    depth -= 1;
                    if depth == 0 {
                        in_solid_fill = false;
                    }
                }
                Event::Eof => break,
                _ => {}
            }
            buf.clear();
        }
    }

    Ok(rpr)
}

fn parse_drawingml_paragraph(reader: &mut NsReader<&[u8]>) -> Result<crate::text::CT_P> {
    let mut ppr = crate::properties::CT_PPr {
        space_before: Some(crate::units::Twips(0)),
        space_after: Some(crate::units::Twips(0)),
        line_spacing: Some(crate::units::Twips(240)),
        line_rule: Some("auto".to_owned()),
        ..Default::default()
    };
    let mut spc_bef_pct: Option<f64> = None;
    let mut spc_aft_pct: Option<f64> = None;
    let mut runs: Vec<crate::text::CT_R> = Vec::new();
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut in_ppr = false;
    let mut spacing_slot: Option<u8> = None;
    let mut in_run = false;
    let mut in_text = false;
    let mut current_rpr: Option<crate::properties::CT_RPr> = None;
    let mut current_text = String::new();
    let mut max_font_pt: f64 = 11.0;

    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let is_start = matches!(event, Event::Start(_));
                let local = e.local_name();
                if depth == 0 && namespace_matches(&ns, drawing_ns::A, b"a") {
                    match local.as_ref() {
                        b"pPr" => {
                            if let Some(algn) = attr_value_local(e, b"algn") {
                                ppr.jc = match algn.as_str() {
                                    "l" => Some(crate::shared::ST_Jc::Left),
                                    "ctr" => Some(crate::shared::ST_Jc::Center),
                                    "r" => Some(crate::shared::ST_Jc::Right),
                                    "just" | "justLow" | "dist" => Some(crate::shared::ST_Jc::Both),
                                    _ => None,
                                };
                            }
                            if let Some(mar_l) = parse_i64_attr(e, b"marL")
                                && mar_l != 0
                            {
                                let tw = ((mar_l as f64) / 635.0).round().clamp(-31_680.0, 31_680.0)
                                    as i32;
                                ppr.ind_left = Some(crate::units::Twips(tw));
                            }
                            if let Some(indent) = parse_i64_attr(e, b"indent")
                                && indent != 0
                            {
                                let tw =
                                    ((indent as f64) / 635.0).round().clamp(-31_680.0, 31_680.0)
                                        as i32;
                                if tw < 0 {
                                    ppr.ind_hanging =
                                        Some(crate::units::Twips(tw.saturating_neg()));
                                } else {
                                    ppr.ind_first_line = Some(crate::units::Twips(tw));
                                }
                            }
                            if is_start {
                                in_ppr = true;
                                depth += 1;
                            }
                        }
                        b"r" | b"fld" if is_start => {
                            in_run = true;
                            current_rpr = None;
                            current_text.clear();
                            depth += 1;
                        }
                        b"br" => {
                            let mut r = crate::text::CT_R::new("");
                            r.content.clear();
                            r.content
                                .push(crate::text::RunContent::Break(crate::text::BreakType::Line));
                            runs.push(r);
                            if is_start {
                                depth += 1;
                            }
                        }
                        b"endParaRPr" => {
                            let rpr = parse_drawingml_rpr(reader, e, is_start)?;
                            if let Some(sz) = rpr.sz {
                                max_font_pt = max_font_pt.max(sz.to_pt());
                            }
                            ppr.rpr = Some(rpr);
                        }
                        _ if is_start => depth += 1,
                        _ => {}
                    }
                } else if in_ppr && depth == 1 && namespace_matches(&ns, drawing_ns::A, b"a") {
                    match local.as_ref() {
                        b"lnSpc" if is_start => {
                            spacing_slot = Some(0);
                            depth += 1;
                        }
                        b"spcBef" if is_start => {
                            spacing_slot = Some(1);
                            depth += 1;
                        }
                        b"spcAft" if is_start => {
                            spacing_slot = Some(2);
                            depth += 1;
                        }
                        _ if is_start => depth += 1,
                        _ => {}
                    }
                } else if in_ppr
                    && depth == 2
                    && let Some(slot) = spacing_slot
                    && namespace_matches(&ns, drawing_ns::A, b"a")
                {
                    if local.as_ref() == b"spcPct"
                        && let Some(val) = attr_value_local(e, b"val")
                        && let Some(ratio) = parse_drawingml_pct_ratio(&val)
                    {
                        match slot {
                            0 => {
                                ppr.line_spacing = Some(crate::units::Twips(
                                    (ratio * 240.0).round().clamp(12.0, 24_000.0) as i32,
                                ));
                                ppr.line_rule = Some("auto".to_owned());
                            }
                            1 => spc_bef_pct = Some(ratio),
                            2 => spc_aft_pct = Some(ratio),
                            _ => {}
                        }
                    } else if local.as_ref() == b"spcPts"
                        && let Some(val) = parse_i64_attr(e, b"val")
                        && val >= 0
                    {
                        let tw = crate::units::Twips(
                            ((val as f64) / 5.0).round().clamp(0.0, 31_680.0) as i32,
                        );
                        match slot {
                            0 => {
                                ppr.line_spacing = Some(tw);
                                ppr.line_rule = Some("exact".to_owned());
                            }
                            1 => {
                                ppr.space_before = Some(tw);
                                spc_bef_pct = None;
                            }
                            2 => {
                                ppr.space_after = Some(tw);
                                spc_aft_pct = None;
                            }
                            _ => {}
                        }
                    }
                    if is_start {
                        depth += 1;
                    }
                } else if in_run && depth == 1 && namespace_matches(&ns, drawing_ns::A, b"a") {
                    match local.as_ref() {
                        b"rPr" => {
                            let rpr = parse_drawingml_rpr(reader, e, is_start)?;
                            if let Some(sz) = rpr.sz {
                                max_font_pt = max_font_pt.max(sz.to_pt());
                            }
                            current_rpr = Some(rpr);
                        }
                        b"t" if is_start => {
                            in_text = true;
                            depth += 1;
                        }
                        _ if is_start => depth += 1,
                        _ => {}
                    }
                } else if is_start {
                    depth += 1;
                }
            }
            Event::Text(ref e) if in_text => {
                if let Ok(text) = e.decode() {
                    current_text.push_str(&text);
                }
            }
            Event::CData(ref e) if in_text => {
                if let Ok(text) = e.decode() {
                    current_text.push_str(&text);
                }
            }
            Event::GeneralRef(ref e) if in_text => {
                if let Ok(Some(ch)) = e.resolve_char_ref() {
                    current_text.push(ch);
                } else if let Ok(raw) = e.decode() {
                    match raw.as_ref() {
                        "amp" => current_text.push('&'),
                        "lt" => current_text.push('<'),
                        "gt" => current_text.push('>'),
                        "quot" => current_text.push('"'),
                        "apos" => current_text.push('\''),
                        _ => {}
                    }
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                if in_text && depth == 2 {
                    in_text = false;
                } else if in_run && depth == 1 {
                    if !current_text.is_empty() {
                        let mut run = crate::text::CT_R::new(&current_text);
                        run.properties = Some(current_rpr.take().unwrap_or_default());
                        runs.push(run);
                    }
                    current_text.clear();
                    current_rpr = None;
                    in_run = false;
                } else if in_ppr && depth == 2 {
                    spacing_slot = None;
                } else if in_ppr && depth == 1 {
                    in_ppr = false;
                }
                depth -= 1;
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    if let Some(pct) = spc_bef_pct {
        ppr.space_before = Some(crate::units::Twips(
            (pct * max_font_pt * 20.0).round().clamp(0.0, 24_000.0) as i32,
        ));
    }
    if let Some(pct) = spc_aft_pct {
        ppr.space_after = Some(crate::units::Twips(
            (pct * max_font_pt * 20.0).round().clamp(0.0, 24_000.0) as i32,
        ));
    }

    Ok(crate::text::CT_P {
        properties: Some(ppr),
        runs,
        ..Default::default()
    })
}

fn parse_dsp_text_body(
    reader: &mut NsReader<&[u8]>,
) -> Result<(Option<CT_TextBodyPr>, Option<crate::document::CT_Body>)> {
    let mut body_pr: Option<CT_TextBodyPr> = None;
    let mut paragraphs: Vec<std::sync::Arc<crate::document::BodyContent>> = Vec::new();
    let mut has_any_text = false;
    let mut buf = Vec::new();
    let mut depth = 0usize;

    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let is_start = matches!(event, Event::Start(_));
                let local = e.local_name();
                if depth == 0 && namespace_matches(&ns, drawing_ns::A, b"a") {
                    if local.as_ref() == b"bodyPr" {
                        let parsed = if is_start {
                            parse_wps_body_pr_from_start(reader, e)?
                        } else {
                            parse_wps_body_pr_attrs(e)?
                        };
                        if body_pr.is_none() {
                            body_pr = Some(parsed);
                        }
                        buf.clear();
                        continue;
                    } else if local.as_ref() == b"p" && is_start {
                        let para = parse_drawingml_paragraph(reader)?;
                        if !para.runs.is_empty() {
                            has_any_text = true;
                        }
                        paragraphs.push(std::sync::Arc::new(
                            crate::document::BodyContent::Paragraph(Box::new(para)),
                        ));
                        buf.clear();
                        continue;
                    }
                }
                if is_start {
                    depth += 1;
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    let text_body = if has_any_text {
        Some(crate::document::CT_Body {
            content: paragraphs,
            ..Default::default()
        })
    } else {
        None
    };
    Ok((body_pr, text_body))
}

fn parse_dsp_shape(
    reader: &mut NsReader<&[u8]>,
    out: &mut Vec<GroupChild>,
    remaining: &mut usize,
) -> Result<()> {
    let mut shape = CT_Shape::default();
    let mut wps_style: Option<ParsedWpsStyle> = None;
    let mut sp_xfrm = GroupTransform::default();
    let mut tx_xfrm: Option<GroupTransform> = None;
    let mut tx_body_parsed: Option<(Option<CT_TextBodyPr>, Option<crate::document::CT_Body>)> =
        None;
    let mut buf = Vec::new();
    let mut depth = 0usize;

    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let is_start = matches!(event, Event::Start(_));
                let local = e.local_name();
                if depth == 0 && is_dsp_ns(&ns) {
                    if local.as_ref() == b"spPr" && is_start {
                        let props = parse_shape_props_ns(reader, true)?;
                        shape.preset = props.preset;
                        shape.adjust_values = props.adjust_values;
                        shape.custom_geom_xml = props.custom_geom_xml;
                        shape.xfrm = props.xfrm;
                        shape.solid_fill = props.solid_fill;
                        shape.fill_color = props.fill_color;
                        shape.gradient_fill = props.gradient_fill;
                        shape.pattern_fill = props.pattern_fill;
                        shape.explicit_no_fill = props.explicit_no_fill;
                        shape.image_fill_embed_id = props.image_fill_embed_id;
                        shape.image_fill_source_rect = props.image_fill_source_rect;
                        shape.stroke_color = props.stroke_color;
                        shape.stroke_color_spec = props.stroke_color_spec;
                        shape.explicit_no_stroke = props.explicit_no_stroke;
                        shape.stroke_width_emu = props.stroke_width_emu;
                        shape.stroke_dash = props.stroke_dash;
                        shape.head_end = props.head_end;
                        shape.tail_end = props.tail_end;
                        shape.outer_shadow = props.outer_shadow;
                        if let Some(parsed_xfrm) = props.xfrm {
                            sp_xfrm = parsed_xfrm;
                        }
                        buf.clear();
                        continue;
                    } else if local.as_ref() == b"style" && is_start {
                        let parsed = parse_wps_style(reader)?;
                        if wps_style.is_none() {
                            wps_style = Some(parsed);
                        }
                        buf.clear();
                        continue;
                    } else if local.as_ref() == b"txXfrm" {
                        let (parsed, ..) = parse_xfrm_element(reader, e, is_start, false)?;
                        tx_xfrm = Some(parsed);
                        buf.clear();
                        continue;
                    } else if local.as_ref() == b"txBody" && is_start {
                        tx_body_parsed = Some(parse_dsp_text_body(reader)?);
                        buf.clear();
                        continue;
                    }
                }
                if is_start {
                    depth += 1;
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    let (body_pr, mut text_body) = tx_body_parsed.unwrap_or((None, None));
    if let Some(style) = wps_style {
        if let Some(body) = text_body.as_mut() {
            apply_dsp_font_defaults_to_body(
                body,
                style.font_color.as_ref(),
                style.font_theme_idx.as_deref(),
            );
        }
        apply_wps_style(&mut shape, style);
    }

    if let (Some(tx), Some(body)) = (tx_xfrm, text_body.as_ref()) {
        let has_geom_visual = !shape.explicit_no_fill
            && (shape.solid_fill.is_some()
                || shape.fill_color.is_some()
                || shape.gradient_fill.is_some()
                || shape.pattern_fill.is_some()
                || shape.image_fill_embed_id.is_some())
            || (!shape.explicit_no_stroke
                && (shape.stroke_color.is_some() || shape.stroke_color_spec.is_some()));
        if has_geom_visual && *remaining > 0 {
            *remaining -= 1;
            out.push(GroupChild::Shape {
                xfrm: sp_xfrm,
                shape,
            });
        }
        let (off_x, off_y, ext_cx, ext_cy) = if tx.ext_cx.0 > 0 && tx.ext_cy.0 > 0 {
            (tx.off_x, tx.off_y, tx.ext_cx, tx.ext_cy)
        } else {
            (sp_xfrm.off_x, sp_xfrm.off_y, sp_xfrm.ext_cx, sp_xfrm.ext_cy)
        };
        if *remaining > 0 && ext_cx.0 > 0 && ext_cy.0 > 0 {
            *remaining -= 1;
            let combined_rot = sp_xfrm
                .rot_60k
                .rem_euclid(21_600_000)
                .wrapping_add(tx.rot_60k.rem_euclid(21_600_000))
                .rem_euclid(21_600_000);
            let text_xfrm = GroupTransform {
                off_x,
                off_y,
                ext_cx,
                ext_cy,
                rot_60k: combined_rot,
                flip_h: tx.flip_h,
                flip_v: tx.flip_v,
            };
            let text_shape = CT_Shape {
                explicit_no_fill: true,
                explicit_no_stroke: true,
                xfrm: Some(text_xfrm),
                body_pr,
                text_body: Some(body.clone()),
                ..Default::default()
            };
            out.push(GroupChild::Shape {
                xfrm: text_xfrm,
                shape: text_shape,
            });
        }
    } else if *remaining > 0 {
        shape.body_pr = body_pr;
        shape.text_body = text_body;
        *remaining -= 1;
        out.push(GroupChild::Shape {
            xfrm: sp_xfrm,
            shape,
        });
    }
    Ok(())
}

fn parse_dsp_group_tree(
    reader: &mut NsReader<&[u8]>,
    group_depth: usize,
    remaining: &mut usize,
) -> Result<CT_GroupShape> {
    let mut group = CT_GroupShape::default();
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut in_grp_sp_pr_depth: Option<usize> = None;

    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let is_start = matches!(event, Event::Start(_));
                let local = e.local_name();
                if group_depth >= MAX_GROUP_SHAPE_DEPTH {
                    if is_start {
                        depth += 1;
                    }
                    buf.clear();
                    continue;
                }
                if depth == 0 && is_start && is_dsp_ns(&ns) && local.as_ref() == b"grpSpPr" {
                    in_grp_sp_pr_depth = Some(depth);
                } else if in_grp_sp_pr_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&ns, drawing_ns::A, b"a")
                    && local.as_ref() == b"xfrm"
                {
                    let (xfrm, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy) =
                        parse_xfrm_element(reader, e, is_start, true)?;
                    group.xfrm = xfrm;
                    group.ch_off_x = ch_off_x;
                    group.ch_off_y = ch_off_y;
                    group.ch_ext_cx = ch_ext_cx;
                    group.ch_ext_cy = ch_ext_cy;
                    buf.clear();
                    continue;
                } else if depth == 0
                    && is_start
                    && is_dsp_ns(&ns)
                    && matches!(local.as_ref(), b"sp" | b"cxnSp")
                {
                    parse_dsp_shape(reader, &mut group.children, remaining)?;
                    buf.clear();
                    continue;
                } else if depth == 0 && is_start && is_dsp_ns(&ns) && local.as_ref() == b"grpSp" {
                    let nested = parse_dsp_group_tree(reader, group_depth + 1, remaining)?;
                    if !nested.children.is_empty() {
                        group.children.push(GroupChild::Group(nested));
                    }
                    buf.clear();
                    continue;
                }
                if is_start {
                    depth += 1;
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
                if in_grp_sp_pr_depth == Some(depth) {
                    in_grp_sp_pr_depth = None;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok(group)
}

/// Parse a pre-rendered SmartArt `word/diagrams/drawing*.xml` (`<dsp:drawing>`)
/// into a `CT_GroupShape` for layout rendering.
pub fn parse_diagram_drawing(xml: &[u8]) -> Result<CT_GroupShape> {
    let mut reader = NsReader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut buf = Vec::new();
    let mut remaining = MAX_DIAGRAM_SHAPES;
    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) if is_dsp_ns(&ns) && e.local_name().as_ref() == b"spTree" => {
                return parse_dsp_group_tree(&mut reader, 0, &mut remaining);
            }
            Event::Eof => return Ok(CT_GroupShape::default()),
            _ => {}
        }
        buf.clear();
    }
}

#[derive(Default)]
struct ParsedShapeProps {
    preset: Option<String>,
    adjust_values: Vec<(String, String)>,
    custom_geom_xml: Option<String>,
    solid_fill: Option<String>,
    fill_color: Option<CT_ShapeColor>,
    gradient_fill: Option<CT_ShapeGradient>,
    pattern_fill: Option<CT_ShapePatternFill>,
    explicit_no_fill: bool,
    image_fill_embed_id: Option<String>,
    image_fill_source_rect: Option<SourceRect>,
    stroke_color: Option<String>,
    stroke_color_spec: Option<CT_ShapeColor>,
    picture_line: Option<Box<PictureLineStyle>>,
    explicit_no_stroke: bool,
    stroke_width_emu: Option<i64>,
    stroke_dash: Option<String>,
    head_end: Option<CT_LineEnd>,
    tail_end: Option<CT_LineEnd>,
    outer_shadow: Option<CT_OuterShadow>,
    shadow_transform: PictureShadowTransform,
    xfrm: Option<GroupTransform>,
}

fn parse_pattern_fill(
    reader: &mut NsReader<&[u8]>,
    start: &BytesStart<'_>,
) -> Result<Option<CT_ShapePatternFill>> {
    let mut preset = String::new();
    for attr in start.attributes().flatten() {
        if attr.key.as_ref() == b"prst"
            && let Ok(val) =
                attr.decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder())
        {
            preset = val.trim().to_owned();
        }
    }
    let mut fg_color: Option<CT_ShapeColor> = None;
    let mut bg_color: Option<CT_ShapeColor> = None;
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut slot: Option<bool> = None;
    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let is_start = matches!(event, Event::Start(_));
                let local = e.local_name();
                if depth == 0 && namespace_matches(&ns, drawing_ns::A, b"a") {
                    if local.as_ref() == b"fgClr" && is_start {
                        slot = Some(true);
                    } else if local.as_ref() == b"bgClr" && is_start {
                        slot = Some(false);
                    }
                } else if depth == 1
                    && let Some(is_fg) = slot
                    && namespace_matches(&ns, drawing_ns::A, b"a")
                    && matches!(
                        local.as_ref(),
                        b"srgbClr" | b"sysClr" | b"prstClr" | b"schemeClr"
                    )
                {
                    if let Some(color) = parse_drawingml_color(reader, e, is_start)? {
                        if is_fg {
                            fg_color = Some(color);
                        } else {
                            bg_color = Some(color);
                        }
                    }
                    buf.clear();
                    continue;
                }
                if is_start {
                    depth += 1;
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
                if depth == 0 {
                    slot = None;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    if fg_color.is_none() && bg_color.is_none() {
        return Ok(None);
    }
    Ok(Some(CT_ShapePatternFill {
        preset,
        fg_color,
        bg_color,
    }))
}

fn parse_effect_lst_outer_shadow(
    reader: &mut NsReader<&[u8]>,
) -> Result<Option<(CT_OuterShadow, PictureShadowTransform)>> {
    let mut shadow = None;
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut pending_shadow = None;
    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let is_start = matches!(event, Event::Start(_));
                let local = e.local_name();
                if depth == 0
                    && shadow.is_none()
                    && namespace_matches(&ns, drawing_ns::A, b"a")
                    && local.as_ref() == b"outerShdw"
                {
                    let parsed = CT_OuterShadow {
                        blur_rad_emu: parse_i64_attr(e, b"blurRad").unwrap_or(0).max(0),
                        dist_emu: parse_i64_attr(e, b"dist").unwrap_or(0).max(0),
                        dir_60k: parse_i64_attr(e, b"dir").unwrap_or(0),
                        color: CT_ShapeColor {
                            srgb: Some("000000".to_owned()),
                            ..CT_ShapeColor::default()
                        },
                    };
                    let mut transform = PictureShadowTransform {
                        skew_x_60k: parse_i64_attr(e, b"kx").unwrap_or(0),
                        skew_y_60k: parse_i64_attr(e, b"ky").unwrap_or(0),
                        ..PictureShadowTransform::default()
                    };
                    for attr in e.attributes().flatten() {
                        let Ok(value) = std::str::from_utf8(&attr.value) else {
                            continue;
                        };
                        let value = value.trim();
                        match attr.key.as_ref() {
                            b"sx" | b"sy" => {
                                let scale = if let Some(percent) = value.strip_suffix('%') {
                                    percent.parse::<f64>().ok().and_then(|v| {
                                        let v = (v * 1000.0).round();
                                        (v >= f64::from(i32::MIN) && v <= f64::from(i32::MAX))
                                            .then_some(v as i64)
                                    })
                                } else {
                                    value.parse::<i32>().ok().map(i64::from)
                                };
                                if let Some(scale) = scale {
                                    if attr.key.as_ref() == b"sx" {
                                        transform.scale_x = scale;
                                    } else {
                                        transform.scale_y = scale;
                                    }
                                }
                            }
                            b"algn" => {
                                if let Some(alignment) =
                                    oxml_drawing::effect::RectAlignment::parse(value)
                                {
                                    transform.alignment = alignment;
                                }
                            }
                            b"rotWithShape" => {
                                transform.rotate_with_shape = !matches!(value, "0" | "false")
                            }
                            _ => {}
                        }
                    }
                    if is_start {
                        pending_shadow = Some((parsed, transform));
                    } else {
                        shadow = Some((parsed, transform));
                    }
                } else if depth == 1
                    && pending_shadow.is_some()
                    && shadow.is_none()
                    && namespace_matches(&ns, drawing_ns::A, b"a")
                    && matches!(
                        local.as_ref(),
                        b"srgbClr" | b"sysClr" | b"prstClr" | b"schemeClr"
                    )
                {
                    if let Some(color) = parse_drawingml_color(reader, e, is_start)?
                        && let Some((mut parsed, transform)) = pending_shadow.take()
                    {
                        parsed.color = color;
                        shadow = Some((parsed, transform));
                    }
                    buf.clear();
                    continue;
                }
                if is_start {
                    depth += 1;
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
                if depth == 0 {
                    shadow = shadow.or_else(|| pending_shadow.take());
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok(shadow)
}

fn parse_line_end_attrs(e: &BytesStart<'_>) -> Option<CT_LineEnd> {
    let mut kind = None;
    let mut width = None;
    let mut length = None;
    for attr in e.attributes().flatten() {
        let Ok(val) = attr.decoded_and_normalized_value(XmlVersion::Implicit1_0, e.decoder())
        else {
            continue;
        };
        let trimmed = val.trim();
        match attr.key.as_ref() {
            b"type" => {
                if !trimmed.is_empty() && !trimmed.eq_ignore_ascii_case("none") {
                    kind = Some(trimmed.to_ascii_lowercase());
                }
            }
            b"w" if !trimmed.is_empty() => width = Some(trimmed.to_ascii_lowercase()),
            b"len" if !trimmed.is_empty() => length = Some(trimmed.to_ascii_lowercase()),
            _ => {}
        }
    }
    kind.map(|kind| CT_LineEnd {
        kind,
        width,
        length,
    })
}

fn parse_xml_bool_attr(bytes: &[u8]) -> bool {
    matches!(bytes, b"1" | b"true" | b"TRUE" | b"True")
}

fn parse_i64_attr(element: &BytesStart<'_>, name: &[u8]) -> Option<i64> {
    element.attributes().flatten().find_map(|attr| {
        (attr.key.as_ref() == name)
            .then(|| {
                std::str::from_utf8(&attr.value)
                    .ok()
                    .and_then(|s| s.trim().parse::<i64>().ok())
            })
            .flatten()
    })
}

/// Parse an `<a:xfrm>` element (and when `is_group`, its `<a:chOff>` and `<a:chExt>`).
fn parse_xfrm_element(
    reader: &mut NsReader<&[u8]>,
    start: &BytesStart<'_>,
    is_start: bool,
    is_group: bool,
) -> Result<(GroupTransform, Emu, Emu, Emu, Emu)> {
    let mut xfrm = GroupTransform::default();
    let mut ch_off_x = Emu(0);
    let mut ch_off_y = Emu(0);
    let mut ch_ext_cx = Emu(0);
    let mut ch_ext_cy = Emu(0);
    for attr in start.attributes().flatten() {
        match attr.key.as_ref() {
            b"rot" => {
                if let Some(v) = std::str::from_utf8(&attr.value)
                    .ok()
                    .and_then(|s| s.trim().parse::<i64>().ok())
                {
                    xfrm.rot_60k = v;
                }
            }
            b"flipH" => xfrm.flip_h = parse_xml_bool_attr(&attr.value),
            b"flipV" => xfrm.flip_v = parse_xml_bool_attr(&attr.value),
            _ => {}
        }
    }
    if !is_start {
        return Ok((xfrm, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy));
    }
    let mut buf = Vec::new();
    let mut depth = 0usize;
    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let child_is_start = matches!(event, Event::Start(_));
                if depth == 0 && namespace_matches(&ns, drawing_ns::A, b"a") {
                    let local = e.local_name();
                    match local.as_ref() {
                        b"off" => {
                            xfrm.off_x = Emu(parse_i64_attr(e, b"x").unwrap_or(0));
                            xfrm.off_y = Emu(parse_i64_attr(e, b"y").unwrap_or(0));
                        }
                        b"ext" => {
                            xfrm.ext_cx = Emu(parse_i64_attr(e, b"cx").unwrap_or(0));
                            xfrm.ext_cy = Emu(parse_i64_attr(e, b"cy").unwrap_or(0));
                        }
                        b"chOff" if is_group => {
                            ch_off_x = Emu(parse_i64_attr(e, b"x").unwrap_or(0));
                            ch_off_y = Emu(parse_i64_attr(e, b"y").unwrap_or(0));
                        }
                        b"chExt" if is_group => {
                            ch_ext_cx = Emu(parse_i64_attr(e, b"cx").unwrap_or(0));
                            ch_ext_cy = Emu(parse_i64_attr(e, b"cy").unwrap_or(0));
                        }
                        _ => {}
                    }
                }
                if child_is_start {
                    depth += 1;
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok((xfrm, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy))
}

fn parse_group_picture(reader: &mut NsReader<&[u8]>) -> Result<Option<GroupChild>> {
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut in_blip_fill_depth: Option<usize> = None;
    let mut embed_id = String::new();
    let mut blip_count = 0usize;
    let mut blip_ambiguous = false;
    let mut source_rect = None;
    let mut xfrm = GroupTransform::default();
    let mut preset = None;
    let mut adjust_values = Vec::new();
    let mut custom_geom_xml = None;
    let mut stroke_color = None;
    let mut stroke_color_spec = None;
    let mut explicit_no_stroke = false;
    let mut stroke_width_emu = None;
    let mut stroke_dash = None;

    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let is_start = matches!(event, Event::Start(_));
                let local = e.local_name();
                if depth == 0
                    && is_start
                    && namespace_matches(&ns, drawing_ns::PIC, b"pic")
                    && local.as_ref() == b"blipFill"
                {
                    in_blip_fill_depth = Some(depth);
                } else if depth == 0
                    && is_start
                    && namespace_matches(&ns, drawing_ns::PIC, b"pic")
                    && local.as_ref() == b"spPr"
                {
                    let props = parse_shape_props_ns(reader, false)?;
                    if let Some(parsed_xfrm) = props.xfrm {
                        xfrm = parsed_xfrm;
                    }
                    preset = props.preset;
                    adjust_values = props.adjust_values;
                    custom_geom_xml = props.custom_geom_xml;
                    stroke_color = props.stroke_color;
                    stroke_color_spec = props.stroke_color_spec;
                    explicit_no_stroke = props.explicit_no_stroke;
                    stroke_width_emu = props.stroke_width_emu;
                    stroke_dash = props.stroke_dash;
                    buf.clear();
                    continue;
                } else if in_blip_fill_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&ns, drawing_ns::A, b"a")
                    && local.as_ref() == b"blip"
                {
                    blip_count += 1;
                    if blip_count > 1 {
                        blip_ambiguous = true;
                        embed_id.clear();
                    } else {
                        match blip_relationship_ids(reader, e)? {
                            Some((embed, _)) if !embed.is_empty() => embed_id = embed,
                            Some(_) => {}
                            None => blip_ambiguous = true,
                        }
                    }
                } else if in_blip_fill_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&ns, drawing_ns::A, b"a")
                    && local.as_ref() == b"srcRect"
                {
                    source_rect = parse_shape_source_rect(e);
                }
                if is_start {
                    depth += 1;
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
                if in_blip_fill_depth == Some(depth) {
                    in_blip_fill_depth = None;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    if blip_ambiguous || embed_id.is_empty() {
        Ok(None)
    } else {
        Ok(Some(GroupChild::Picture {
            xfrm,
            embed_id,
            source_rect,
            preset,
            adjust_values,
            custom_geom_xml,
            stroke_color,
            stroke_color_spec,
            explicit_no_stroke,
            stroke_width_emu,
            stroke_dash,
        }))
    }
}

fn parse_group_wsp(
    reader: &mut NsReader<&[u8]>,
    cursor: Option<&crate::document::ControlSourceCursor<'_>>,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> Result<GroupChild> {
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut in_txbx_depth: Option<usize> = None;
    let mut shape = CT_Shape::default();
    let mut wps_style: Option<ParsedWpsStyle> = None;
    let mut xfrm = GroupTransform::default();

    loop {
        let event_start = reader.buffer_position();
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) => {
                let local = e.local_name();
                if depth == 0
                    && (namespace_matches(&ns, WPS_NS, b"wps")
                        || namespace_matches(&ns, drawing_ns::A, b"a"))
                    && local.as_ref() == b"spPr"
                {
                    let props = parse_shape_props_ns(reader, true)?;
                    shape.preset = props.preset;
                    shape.adjust_values = props.adjust_values;
                    shape.custom_geom_xml = props.custom_geom_xml;
                    shape.xfrm = props.xfrm;
                    shape.solid_fill = props.solid_fill;
                    shape.fill_color = props.fill_color;
                    shape.gradient_fill = props.gradient_fill;
                    shape.pattern_fill = props.pattern_fill;
                    shape.explicit_no_fill = props.explicit_no_fill;
                    shape.image_fill_embed_id = props.image_fill_embed_id;
                    shape.image_fill_source_rect = props.image_fill_source_rect;
                    shape.stroke_color = props.stroke_color;
                    shape.stroke_color_spec = props.stroke_color_spec;
                    shape.explicit_no_stroke = props.explicit_no_stroke;
                    shape.stroke_width_emu = props.stroke_width_emu;
                    shape.stroke_dash = props.stroke_dash;
                    shape.head_end = props.head_end;
                    shape.tail_end = props.tail_end;
                    shape.outer_shadow = props.outer_shadow;
                    if let Some(parsed_xfrm) = props.xfrm {
                        xfrm = parsed_xfrm;
                    }
                } else if depth == 0
                    && (namespace_matches(&ns, WPS_NS, b"wps")
                        || namespace_matches(&ns, drawing_ns::A, b"a"))
                    && local.as_ref() == b"style"
                {
                    let parsed = parse_wps_style(reader)?;
                    if wps_style.is_none() {
                        wps_style = Some(parsed);
                    }
                } else if depth == 0
                    && namespace_matches(&ns, WPS_NS, b"wps")
                    && local.as_ref() == b"txbx"
                {
                    in_txbx_depth = Some(depth);
                    depth += 1;
                } else if in_txbx_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&ns, crate::namespace::W_NS, b"w")
                    && local.as_ref() == b"txbxContent"
                {
                    let body = text_box_body(reader, e, cursor, event_start, capture)?;
                    if shape.text_body.is_none() {
                        shape.text_body = Some(body);
                    }
                } else if depth == 0
                    && namespace_matches(&ns, WPS_NS, b"wps")
                    && local.as_ref() == b"bodyPr"
                {
                    let parsed = parse_wps_body_pr_from_start(reader, e)?;
                    if shape.body_pr.is_none() {
                        shape.body_pr = Some(parsed);
                    }
                } else {
                    depth += 1;
                }
            }
            Event::Empty(ref e) => {
                if depth == 0
                    && namespace_matches(&ns, WPS_NS, b"wps")
                    && e.local_name().as_ref() == b"bodyPr"
                    && shape.body_pr.is_none()
                {
                    shape.body_pr = Some(parse_wps_body_pr_attrs(e)?);
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
                if in_txbx_depth == Some(depth) {
                    in_txbx_depth = None;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    if let Some(style) = wps_style {
        apply_wps_style(&mut shape, style);
    }
    Ok(GroupChild::Shape { xfrm, shape })
}

fn parse_group_shape(
    reader: &mut NsReader<&[u8]>,
    cursor: Option<&crate::document::ControlSourceCursor<'_>>,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
    group_depth: usize,
) -> Result<CT_GroupShape> {
    let mut group = CT_GroupShape::default();
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut in_grp_sp_pr_depth: Option<usize> = None;

    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let is_start = matches!(event, Event::Start(_));
                let local = e.local_name();
                if group_depth >= MAX_GROUP_SHAPE_DEPTH {
                    if is_start {
                        depth += 1;
                    }
                    buf.clear();
                    continue;
                }
                if depth == 0
                    && is_start
                    && namespace_matches(&ns, WPG_NS, b"wpg")
                    && local.as_ref() == b"grpSpPr"
                {
                    in_grp_sp_pr_depth = Some(depth);
                } else if in_grp_sp_pr_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&ns, drawing_ns::A, b"a")
                    && local.as_ref() == b"xfrm"
                {
                    let (xfrm, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy) =
                        parse_xfrm_element(reader, e, is_start, true)?;
                    group.xfrm = xfrm;
                    group.ch_off_x = ch_off_x;
                    group.ch_off_y = ch_off_y;
                    group.ch_ext_cx = ch_ext_cx;
                    group.ch_ext_cy = ch_ext_cy;
                    buf.clear();
                    continue;
                } else if depth == 0
                    && is_start
                    && namespace_matches(&ns, drawing_ns::PIC, b"pic")
                    && local.as_ref() == b"pic"
                {
                    if let Some(pic) = parse_group_picture(reader)? {
                        group.children.push(pic);
                    }
                    buf.clear();
                    continue;
                } else if depth == 0
                    && is_start
                    && ((namespace_matches(&ns, WPS_NS, b"wps")
                        && matches!(local.as_ref(), b"wsp" | b"cxnSp"))
                        || (namespace_matches(&ns, drawing_ns::A, b"a")
                            && local.as_ref() == b"cxnSp"))
                {
                    group
                        .children
                        .push(parse_group_wsp(reader, cursor, capture)?);
                    buf.clear();
                    continue;
                } else if depth == 0
                    && is_start
                    && namespace_matches(&ns, WPC_NS, b"wpc")
                    && matches!(local.as_ref(), b"bg" | b"whole")
                {
                    let props = parse_shape_props_ns(reader, true)?;
                    let has_visual = !props.explicit_no_fill
                        && (props.solid_fill.is_some()
                            || props.fill_color.is_some()
                            || props.gradient_fill.is_some()
                            || props.pattern_fill.is_some()
                            || props.image_fill_embed_id.is_some())
                        || (!props.explicit_no_stroke
                            && (props.stroke_color.is_some() || props.stroke_color_spec.is_some()))
                        || props.outer_shadow.is_some();
                    if has_visual {
                        let canvas_shape = CT_Shape {
                            preset: Some("rect".to_owned()),
                            solid_fill: props.solid_fill,
                            fill_color: props.fill_color,
                            gradient_fill: props.gradient_fill,
                            pattern_fill: props.pattern_fill,
                            explicit_no_fill: props.explicit_no_fill,
                            image_fill_embed_id: props.image_fill_embed_id,
                            image_fill_source_rect: props.image_fill_source_rect,
                            stroke_color: props.stroke_color,
                            stroke_color_spec: props.stroke_color_spec,
                            explicit_no_stroke: props.explicit_no_stroke,
                            stroke_width_emu: props.stroke_width_emu,
                            stroke_dash: props.stroke_dash,
                            outer_shadow: props.outer_shadow,
                            ..CT_Shape::default()
                        };
                        let child = GroupChild::Shape {
                            xfrm: GroupTransform::default(),
                            shape: canvas_shape,
                        };
                        if local.as_ref() == b"bg" {
                            group.children.insert(0, child);
                        } else {
                            group.children.push(child);
                        }
                    }
                    buf.clear();
                    continue;
                } else if depth == 0
                    && is_start
                    && namespace_matches(&ns, WPG_NS, b"wpg")
                    && matches!(local.as_ref(), b"grpSp" | b"wgp")
                {
                    let nested = parse_group_shape(reader, cursor, capture, group_depth + 1)?;
                    if !nested.children.is_empty() {
                        group.children.push(GroupChild::Group(nested));
                    }
                    buf.clear();
                    continue;
                } else if depth == 0
                    && is_start
                    && namespace_matches(&ns, crate::namespace::MC_NS, b"mc")
                    && local.as_ref() == b"AlternateContent"
                {
                    let alt_children =
                        parse_group_alternate_content(reader, cursor, capture, group_depth + 1)?;
                    group.children.extend(alt_children);
                    buf.clear();
                    continue;
                }
                if is_start {
                    depth += 1;
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
                if in_grp_sp_pr_depth == Some(depth) {
                    in_grp_sp_pr_depth = None;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    Ok(group)
}

fn parse_group_alternate_content(
    reader: &mut NsReader<&[u8]>,
    cursor: Option<&crate::document::ControlSourceCursor<'_>>,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
    group_depth: usize,
) -> Result<Vec<GroupChild>> {
    let mut choice_children = Vec::new();
    let mut fallback_children = Vec::new();
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut branch: Option<bool> = None; // Some(true) = Choice, Some(false) = Fallback
    let mut choice_locked = false;

    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let is_start = matches!(event, Event::Start(_));
                let local = e.local_name();
                if group_depth >= MAX_GROUP_SHAPE_DEPTH {
                    if is_start {
                        depth += 1;
                    }
                    buf.clear();
                    continue;
                }
                if depth == 0 && is_start && namespace_matches(&ns, crate::namespace::MC_NS, b"mc")
                {
                    if local.as_ref() == b"Choice" {
                        branch =
                            (!choice_locked && drawing_choice_supported(reader, e)).then_some(true);
                        depth += 1;
                        buf.clear();
                        continue;
                    } else if local.as_ref() == b"Fallback" {
                        branch = (!choice_locked).then_some(false);
                        depth += 1;
                        buf.clear();
                        continue;
                    }
                }
                if depth == 1
                    && is_start
                    && let Some(is_choice) = branch
                {
                    let target = if is_choice {
                        &mut choice_children
                    } else {
                        &mut fallback_children
                    };
                    if namespace_matches(&ns, drawing_ns::PIC, b"pic") && local.as_ref() == b"pic" {
                        if let Some(pic) = parse_group_picture(reader)? {
                            target.push(pic);
                        }
                        buf.clear();
                        continue;
                    } else if namespace_matches(&ns, WPS_NS, b"wps") && local.as_ref() == b"wsp" {
                        target.push(parse_group_wsp(reader, cursor, capture)?);
                        buf.clear();
                        continue;
                    } else if namespace_matches(&ns, WPG_NS, b"wpg")
                        && matches!(local.as_ref(), b"grpSp" | b"wgp")
                    {
                        let nested = parse_group_shape(reader, cursor, capture, group_depth + 1)?;
                        if !nested.children.is_empty() {
                            target.push(GroupChild::Group(nested));
                        }
                        buf.clear();
                        continue;
                    } else if namespace_matches(&ns, crate::namespace::MC_NS, b"mc")
                        && local.as_ref() == b"AlternateContent"
                    {
                        let nested = parse_group_alternate_content(
                            reader,
                            cursor,
                            capture,
                            group_depth + 1,
                        )?;
                        target.extend(nested);
                        buf.clear();
                        continue;
                    }
                }
                if is_start {
                    depth += 1;
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
                if depth == 0 {
                    if branch == Some(true) && !choice_children.is_empty() {
                        choice_locked = true;
                    }
                    branch = None;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    if !choice_children.is_empty() {
        Ok(choice_children)
    } else {
        Ok(fallback_children)
    }
}

/// Leniently parse `a:srcRect` attributes inside `wps:spPr/a:blipFill`:
/// ignore `xmlns` declarations and return `None` if an integer attribute is
/// malformed instead of aborting document parsing.
fn parse_shape_source_rect(element: &BytesStart<'_>) -> Option<SourceRect> {
    let mut rect = SourceRect::default();
    for attr in element.attributes().flatten() {
        let key = attr.key.as_ref();
        if key == b"xmlns" || key.starts_with(b"xmlns:") {
            continue;
        }
        let target = match key {
            b"l" => &mut rect.left,
            b"t" => &mut rect.top,
            b"r" => &mut rect.right,
            b"b" => &mut rect.bottom,
            _ => continue,
        };
        let value = std::str::from_utf8(&attr.value).ok()?.parse::<i32>().ok()?;
        *target = value;
    }
    Some(rect)
}

/// Pull the preset geometry, fill (solid or direct `a:blipFill`) and outline
/// out of a `spPr` using the live namespace-resolving reader.
///
/// Only qualified `wps:spPr` binds direct `a:blipFill` `r:embed` and optional
/// `a:srcRect`, ignoring `pic:spPr`, foreign `spPr`, and `a:blipFill` nested
/// inside `a:ln` or `a:extLst`.
fn parse_shape_props_ns(
    reader: &mut NsReader<&[u8]>,
    allow_blip_fill: bool,
) -> Result<ParsedShapeProps> {
    let mut buf = Vec::new();
    let mut props = ParsedShapeProps::default();
    let mut stroke_no_fill = false;
    let mut depth = 0usize;
    let mut ln_depth = 0usize;
    let mut solid_fill_depth: Option<usize> = None;
    let mut blip_fill_depth: Option<usize> = None;
    let mut prst_geom_depth: Option<usize> = None;
    let mut av_lst_depth: Option<usize> = None;
    let mut blip_count = 0usize;
    let mut blip_ambiguous = false;

    loop {
        let (namespace, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let is_start = matches!(event, Event::Start(_));
                let name = e.name();
                let local = name.as_ref();
                if depth == 0
                    && ln_depth == 0
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"xfrm")
                {
                    let (xfrm, _, _, _, _) = parse_xfrm_element(reader, e, is_start, false)?;
                    props.xfrm = Some(xfrm);
                    buf.clear();
                    continue;
                } else if depth == 0
                    && ln_depth == 0
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"ln")
                {
                    if is_start {
                        ln_depth = 1;
                    }
                    for attr in e.attributes().flatten() {
                        match attr.key.as_ref() {
                            b"w" => {
                                props.stroke_width_emu = std::str::from_utf8(&attr.value)
                                    .ok()
                                    .and_then(|s| s.parse::<i64>().ok());
                            }
                            b"cap" => {
                                if let Ok(cap) = std::str::from_utf8(&attr.value) {
                                    props.picture_line.get_or_insert_with(Box::default).cap =
                                        Some(cap.to_owned());
                                }
                            }
                            _ => {}
                        }
                    }
                } else if is_start
                    && ln_depth > 0
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"ln")
                {
                    ln_depth += 1;
                } else if is_start
                    && allow_blip_fill
                    && depth == 0
                    && ln_depth == 0
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"blipFill")
                {
                    blip_fill_depth = Some(depth);
                } else if blip_fill_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"blip")
                {
                    blip_count += 1;
                    if blip_count > 1 {
                        blip_ambiguous = true;
                        props.image_fill_embed_id = None;
                    } else {
                        match blip_relationship_ids(reader, e)? {
                            Some((embed, _)) if !embed.is_empty() => {
                                props.image_fill_embed_id = Some(embed);
                            }
                            Some(_) => {}
                            None => blip_ambiguous = true,
                        }
                    }
                } else if blip_fill_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"srcRect")
                {
                    props.image_fill_source_rect = parse_shape_source_rect(e);
                } else if is_start
                    && ((depth == 0 && ln_depth == 0) || (depth == 1 && ln_depth == 1))
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"gradFill")
                {
                    if let Some(gradient) = parse_grad_fill_ns(reader)? {
                        let target = if ln_depth == 1 {
                            &mut props.picture_line.get_or_insert_with(Box::default).gradient
                        } else {
                            &mut props.gradient_fill
                        };
                        target.get_or_insert(gradient);
                    }
                    buf.clear();
                    continue;
                } else if is_start
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"solidFill")
                    && ((depth == 0 && ln_depth == 0) || (depth == 1 && ln_depth == 1))
                {
                    solid_fill_depth = Some(depth);
                } else if namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"noFill")
                {
                    if depth == 0 && ln_depth == 0 {
                        props.explicit_no_fill = true;
                    } else if depth == 1 && ln_depth == 1 {
                        stroke_no_fill = true;
                    }
                } else if depth == 0 && ln_depth == 0 && matches_local_name(local, b"prstGeom") {
                    for attr in e.attributes().flatten() {
                        if attr.key.as_ref() == b"prst" {
                            props.preset =
                                std::str::from_utf8(&attr.value).ok().map(str::to_string);
                        }
                    }
                    if is_start {
                        prst_geom_depth = Some(depth);
                    }
                } else if is_start
                    && prst_geom_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"avLst")
                {
                    av_lst_depth = Some(depth);
                } else if av_lst_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"gd")
                {
                    let mut name_attr = None;
                    let mut fmla_attr = None;
                    for attr in e.attributes().flatten() {
                        match attr.key.as_ref() {
                            b"name" => {
                                name_attr =
                                    std::str::from_utf8(&attr.value).ok().map(str::to_string);
                            }
                            b"fmla" => {
                                fmla_attr =
                                    std::str::from_utf8(&attr.value).ok().map(str::to_string);
                            }
                            _ => {}
                        }
                    }
                    if let (Some(n), Some(f)) = (name_attr, fmla_attr) {
                        props.adjust_values.push((n, f));
                    }
                } else if is_start
                    && depth == 0
                    && ln_depth == 0
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"custGeom")
                {
                    let captured = capture_ns_element(reader, e)?;
                    if props.custom_geom_xml.is_none() {
                        props.custom_geom_xml = String::from_utf8(captured).ok();
                    }
                    buf.clear();
                    continue;
                } else if is_start
                    && ((depth == 0 && ln_depth == 0) || (depth == 1 && ln_depth == 1))
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"pattFill")
                {
                    if let Some(pattern) = parse_pattern_fill(reader, e)? {
                        if ln_depth == 1 {
                            props.picture_line.get_or_insert_with(Box::default).pattern =
                                Some(pattern);
                        } else {
                            props.pattern_fill = Some(pattern);
                            props.explicit_no_fill = false;
                        }
                    }
                    buf.clear();
                    continue;
                } else if is_start
                    && depth == 0
                    && ln_depth == 0
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"effectLst")
                {
                    if let Some((shadow, transform)) = parse_effect_lst_outer_shadow(reader)?
                        && props.outer_shadow.is_none()
                    {
                        props.outer_shadow = Some(shadow);
                        props.shadow_transform = transform;
                    }
                    buf.clear();
                    continue;
                } else if depth == 1
                    && ln_depth == 1
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches!(e.local_name().as_ref(), b"round" | b"bevel" | b"miter")
                {
                    if let Ok(join) = std::str::from_utf8(e.local_name().as_ref()) {
                        props.picture_line.get_or_insert_with(Box::default).join =
                            Some(join.to_owned());
                    }
                } else if depth == 1
                    && ln_depth == 1
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"prstDash")
                {
                    for attr in e.attributes().flatten() {
                        if attr.key.as_ref() == b"val" {
                            props.stroke_dash =
                                std::str::from_utf8(&attr.value).ok().map(str::to_string);
                        }
                    }
                } else if depth == 1
                    && ln_depth == 1
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"headEnd")
                {
                    props.head_end = parse_line_end_attrs(e);
                } else if depth == 1
                    && ln_depth == 1
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"tailEnd")
                {
                    props.tail_end = parse_line_end_attrs(e);
                } else if solid_fill_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches!(
                        e.local_name().as_ref(),
                        b"srgbClr" | b"sysClr" | b"prstClr" | b"schemeClr"
                    )
                {
                    if let Some(color) = parse_drawingml_color(reader, e, is_start)? {
                        let plain_hex = (!color.has_transforms() && color.scheme.is_none())
                            .then(|| color.srgb.clone())
                            .flatten();
                        if ln_depth == 0 && props.fill_color.is_none() {
                            props.solid_fill = plain_hex;
                            props.fill_color = Some(color);
                        } else if ln_depth == 1
                            && !stroke_no_fill
                            && props.stroke_color_spec.is_none()
                        {
                            props.stroke_color = plain_hex;
                            props.stroke_color_spec = Some(color);
                        }
                    }
                    buf.clear();
                    continue;
                }
                if is_start {
                    depth += 1;
                }
            }
            Event::End(ref e) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
                let name = e.name();
                let local = name.as_ref();
                if namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"ln")
                {
                    ln_depth = ln_depth.saturating_sub(1);
                } else if solid_fill_depth == Some(depth)
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"solidFill")
                {
                    solid_fill_depth = None;
                } else if blip_fill_depth == Some(depth)
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"blipFill")
                {
                    blip_fill_depth = None;
                } else if av_lst_depth == Some(depth)
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(local, b"avLst")
                {
                    av_lst_depth = None;
                } else if prst_geom_depth == Some(depth) && matches_local_name(local, b"prstGeom") {
                    prst_geom_depth = None;
                    av_lst_depth = None;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    if props.explicit_no_fill {
        props.solid_fill = None;
        props.fill_color = None;
        props.gradient_fill = None;
        props.pattern_fill = None;
    }
    if stroke_no_fill {
        props.stroke_color = None;
        props.stroke_color_spec = None;
        props.picture_line = None;
        props.stroke_width_emu = None;
        props.stroke_dash = None;
        props.head_end = None;
        props.tail_end = None;
        props.explicit_no_stroke = true;
    }
    if blip_ambiguous {
        props.image_fill_embed_id = None;
        props.image_fill_source_rect = None;
    }
    Ok(props)
}

const MAX_GRADIENT_STOPS: usize = 256;
const MAX_WRAP_POLYGON_VERTICES: usize = 4_096;

fn parse_grad_fill_ns(reader: &mut NsReader<&[u8]>) -> Result<Option<CT_ShapeGradient>> {
    let mut grad = CT_ShapeGradient::default();
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut gs_lst_depth: Option<usize> = None;
    let mut current_gs: Option<(usize, u32)> = None;
    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let is_start = matches!(event, Event::Start(_));
                let local = e.local_name();
                if depth == 0
                    && namespace_matches(&ns, drawing_ns::A, b"a")
                    && local.as_ref() == b"gsLst"
                    && is_start
                {
                    gs_lst_depth = Some(depth);
                } else if gs_lst_depth.is_some_and(|p| depth == p + 1)
                    && namespace_matches(&ns, drawing_ns::A, b"a")
                    && local.as_ref() == b"gs"
                    && is_start
                {
                    let pos = e
                        .attributes()
                        .flatten()
                        .find_map(|a| {
                            (a.key.as_ref() == b"pos")
                                .then(|| {
                                    std::str::from_utf8(&a.value)
                                        .ok()
                                        .and_then(parse_percent_100k)
                                })
                                .flatten()
                        })
                        .unwrap_or(0)
                        .min(100_000);
                    current_gs = Some((depth, pos));
                } else if let Some((gs_depth, pos)) = current_gs
                    && depth == gs_depth + 1
                    && namespace_matches(&ns, drawing_ns::A, b"a")
                    && matches!(
                        local.as_ref(),
                        b"srgbClr" | b"sysClr" | b"prstClr" | b"schemeClr"
                    )
                {
                    if let Some(color) = parse_drawingml_color(reader, e, is_start)?
                        && grad.stops.len() < MAX_GRADIENT_STOPS
                    {
                        grad.stops.push(CT_ShapeGradientStop { pos, color });
                    }
                    buf.clear();
                    continue;
                } else if depth == 0
                    && namespace_matches(&ns, drawing_ns::A, b"a")
                    && local.as_ref() == b"lin"
                {
                    let mut ang = 0i32;
                    let mut scaled = false;
                    for attr in e.attributes().flatten() {
                        match attr.key.as_ref() {
                            b"ang" => {
                                if let Some(v) = std::str::from_utf8(&attr.value)
                                    .ok()
                                    .and_then(|s| s.trim().parse::<i32>().ok())
                                {
                                    ang = v;
                                }
                            }
                            b"scaled" => {
                                scaled = parse_xml_bool_attr(&attr.value);
                            }
                            _ => {}
                        }
                    }
                    grad.linear_angle_60k = Some(ang);
                    grad.linear_scaled = scaled;
                } else if depth == 0
                    && namespace_matches(&ns, drawing_ns::A, b"a")
                    && local.as_ref() == b"path"
                {
                    let mut path_kind = "rect".to_owned();
                    for attr in e.attributes().flatten() {
                        if attr.key.as_ref() == b"path"
                            && let Ok(val) = std::str::from_utf8(&attr.value)
                        {
                            let trimmed = val.trim();
                            if !trimmed.is_empty() {
                                path_kind = trimmed.to_owned();
                            }
                        }
                    }
                    grad.path_kind = Some(path_kind);
                }
                if is_start {
                    depth += 1;
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
                if current_gs.is_some_and(|(d, _)| d == depth) {
                    current_gs = None;
                }
                if gs_lst_depth == Some(depth) {
                    gs_lst_depth = None;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok((!grad.stops.is_empty()).then_some(grad))
}

fn parse_wrap_polygon_from_wrap(reader: &mut NsReader<&[u8]>) -> Result<Option<Vec<(i64, i64)>>> {
    let mut points = Vec::new();
    let mut buf = Vec::new();
    let mut depth = 0usize;
    let mut polygon_depth: Option<usize> = None;
    loop {
        let (ns, event) = reader.read_resolved_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let is_start = matches!(event, Event::Start(_));
                let local = e.local_name();
                if depth == 0
                    && namespace_matches(&ns, drawing_ns::WP, b"wp")
                    && local.as_ref() == b"wrapPolygon"
                    && is_start
                {
                    polygon_depth = Some(depth);
                } else if polygon_depth.is_some_and(|p| depth == p + 1)
                    && namespace_matches(&ns, drawing_ns::WP, b"wp")
                    && matches!(local.as_ref(), b"start" | b"lineTo")
                    && let (Some(x), Some(y)) = (parse_i64_attr(e, b"x"), parse_i64_attr(e, b"y"))
                    && points.len() < MAX_WRAP_POLYGON_VERTICES
                {
                    points.push((x, y));
                }
                if is_start {
                    depth += 1;
                }
            }
            Event::End(_) => {
                if depth == 0 {
                    break;
                }
                depth -= 1;
                if polygon_depth == Some(depth) {
                    polygon_depth = None;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok((points.len() >= 3).then_some(points))
}

// Shape effects are a rendering projection of the physical picture. Keeping
// them here leaves the public, exhaustively constructible shape model stable.
fn picture_source_style(xml: &[u8], owner: &[u8]) -> Result<Option<PictureSourceStyle>> {
    let path = [
        (drawing_ns::WP, b"wp".as_slice(), owner),
        (drawing_ns::A, b"a".as_slice(), b"graphic".as_slice()),
        (drawing_ns::A, b"a".as_slice(), b"graphicData".as_slice()),
        (drawing_ns::PIC, b"pic".as_slice(), b"pic".as_slice()),
        (drawing_ns::PIC, b"pic".as_slice(), b"spPr".as_slice()),
    ];
    let mut reader = NsReader::from_reader(xml);
    let mut depth = 0;
    let mut matched = 0;
    let mut style = None;
    loop {
        let (namespace, event) = reader.read_resolved_event()?;
        match event {
            Event::Start(element) => {
                if depth == matched
                    && let Some(&(expected_namespace, prefix, local)) = path.get(depth)
                    && element.local_name().as_ref() == local
                    && namespace_matches(&namespace, expected_namespace, prefix)
                    && (local != b"graphicData" || graphic_data_uri_is_picture(&element)?)
                {
                    if depth + 1 == path.len() {
                        let props = parse_shape_props_ns(&mut reader, false)?;
                        style = Some(PictureSourceStyle {
                            line: props.picture_line,
                            shadow: props.outer_shadow,
                            shadow_transform: props.shadow_transform,
                        });
                        continue;
                    }
                    matched += 1;
                }
                depth += 1;
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                matched = matched.min(depth);
            }
            Event::Eof => return Ok(style),
            _ => {}
        }
    }
}

impl CT_Anchor {
    #[doc(hidden)]
    pub fn picture_source_style(&self) -> Option<PictureSourceStyle> {
        let xml = crate::text::raw_with_external_bindings(
            self.raw_xml.as_deref()?,
            &self.source_namespace_bindings,
        )
        .ok()?;
        picture_source_style(&xml, b"anchor").ok()?
    }

    /// Read only the selected qualified WPS shape transform, without guessing
    /// rotations from extension or picture payloads.
    pub fn shape_rotation_degrees(&self) -> Option<f64> {
        let scoped = crate::text::raw_with_external_bindings(
            self.raw_xml.as_deref()?,
            &self.source_namespace_bindings,
        )
        .ok()?;
        let mut reader = NsReader::from_reader(scoped.as_slice());
        let mut path = Vec::new();
        let expected = [
            (drawing_ns::WP, "anchor"),
            (drawing_ns::A, "graphic"),
            (drawing_ns::A, "graphicData"),
            (
                "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
                "wsp",
            ),
            (
                "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
                "spPr",
            ),
            (drawing_ns::A, "xfrm"),
        ];
        let mut rotation = None;
        loop {
            let (namespace, event) = reader.read_resolved_event().ok()?;
            match event {
                Event::Start(ref element) | Event::Empty(ref element) => {
                    let namespace = match namespace {
                        ResolveResult::Bound(namespace) => namespace.as_ref().to_vec(),
                        _ => Vec::new(),
                    };
                    path.push((namespace, element.local_name().as_ref().to_vec()));
                    if path.len() == expected.len()
                        && path
                            .iter()
                            .zip(expected)
                            .all(|((namespace, local), (uri, name))| {
                                namespace == uri.as_bytes() && local == name.as_bytes()
                            })
                    {
                        for attribute in element.attributes() {
                            let attribute = attribute.ok()?;
                            if attribute.key.as_ref() == b"rot" {
                                if rotation.is_some() {
                                    return None;
                                }
                                let amount: i32 = attribute
                                    .decoded_and_normalized_value(
                                        XmlVersion::Implicit1_0,
                                        element.decoder(),
                                    )
                                    .ok()?
                                    .parse()
                                    .ok()?;
                                rotation = Some(f64::from(amount) / 60_000.0);
                            }
                        }
                    }
                    if matches!(event, Event::Empty(_)) {
                        path.pop();
                    }
                }
                Event::End(_) => {
                    path.pop();
                }
                Event::Eof => break,
                _ => {}
            }
        }
        rotation
    }

    /// Resolve effects only from this anchor's qualified physical picture owner.
    /// Missing effects keep the ordinary image path unchanged.
    pub fn picture_effects(&self) -> Option<(f64, f64)> {
        let scoped = crate::text::raw_with_external_bindings(
            self.raw_xml.as_deref()?,
            &self.source_namespace_bindings,
        )
        .ok()?;
        let mut reader = NsReader::from_reader(scoped.as_slice());
        let mut path = Vec::new();
        let mut opacity = None;
        let mut rotation = None;
        loop {
            let (namespace, event) = reader.read_resolved_event().ok()?;
            match event {
                Event::Start(ref element) | Event::Empty(ref element) => {
                    let uri = match namespace {
                        ResolveResult::Bound(uri) => uri.as_ref().to_vec(),
                        _ => Vec::new(),
                    };
                    path.push((uri, element.local_name().as_ref().to_vec()));
                    let matches = |expected: &[(&str, &str)]| {
                        path.len() == expected.len()
                            && path.iter().zip(expected).all(
                                |((uri, local), (expected_uri, expected_local))| {
                                    uri == expected_uri.as_bytes()
                                        && local == expected_local.as_bytes()
                                },
                            )
                    };
                    let prefix = &[
                        (
                            "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
                            "anchor",
                        ),
                        (
                            "http://schemas.openxmlformats.org/drawingml/2006/main",
                            "graphic",
                        ),
                        (
                            "http://schemas.openxmlformats.org/drawingml/2006/main",
                            "graphicData",
                        ),
                        (
                            "http://schemas.openxmlformats.org/drawingml/2006/picture",
                            "pic",
                        ),
                    ];
                    let alpha_path = [
                        prefix[0],
                        prefix[1],
                        prefix[2],
                        prefix[3],
                        (
                            "http://schemas.openxmlformats.org/drawingml/2006/picture",
                            "blipFill",
                        ),
                        (
                            "http://schemas.openxmlformats.org/drawingml/2006/main",
                            "blip",
                        ),
                        (
                            "http://schemas.openxmlformats.org/drawingml/2006/main",
                            "alphaModFix",
                        ),
                    ];
                    let transform_path = [
                        prefix[0],
                        prefix[1],
                        prefix[2],
                        prefix[3],
                        (
                            "http://schemas.openxmlformats.org/drawingml/2006/picture",
                            "spPr",
                        ),
                        (
                            "http://schemas.openxmlformats.org/drawingml/2006/main",
                            "xfrm",
                        ),
                    ];
                    let alpha = matches(&alpha_path);
                    let transform = matches(&transform_path);
                    if alpha || transform {
                        for attribute in element.attributes() {
                            let attribute = attribute.ok()?;
                            if alpha && attribute.key.as_ref() == b"amt" {
                                if opacity.is_some() {
                                    return None;
                                }
                                let amount: u32 = attribute
                                    .decoded_and_normalized_value(
                                        XmlVersion::Implicit1_0,
                                        element.decoder(),
                                    )
                                    .ok()?
                                    .parse()
                                    .ok()?;
                                if amount > 100_000 {
                                    return None;
                                }
                                opacity = Some(f64::from(amount) / 100_000.0);
                            } else if transform && attribute.key.as_ref() == b"rot" {
                                if rotation.is_some() {
                                    return None;
                                }
                                let amount: i32 = attribute
                                    .decoded_and_normalized_value(
                                        XmlVersion::Implicit1_0,
                                        element.decoder(),
                                    )
                                    .ok()?
                                    .parse()
                                    .ok()?;
                                rotation = Some(f64::from(amount) / 60_000.0);
                            }
                        }
                    }
                    if matches!(event, Event::Empty(_)) {
                        path.pop();
                    }
                }
                Event::End(_) => {
                    path.pop();
                }
                Event::Eof => break,
                _ => {}
            }
        }
        (opacity.is_some() || rotation.is_some())
            .then_some((opacity.unwrap_or(1.0), rotation.unwrap_or(0.0)))
    }

    /// Create an anchor for a full-page background image.
    pub fn background(embed_id: &str, page_width_emu: i64, page_height_emu: i64) -> Self {
        CT_Anchor {
            doc_pr_id: 1,
            behind_doc: true,
            layout_in_cell: true,
            pos_h_offset: Emu(0),
            pos_h_relative_from: ST_RelativeFromH::Page,
            pos_h_align: None,
            pos_h_pct: None,
            pos_v_offset: Emu(0),
            pos_v_relative_from: ST_RelativeFromV::Page,
            pos_v_align: None,
            pos_v_pct: None,
            extent_cx: Emu(page_width_emu),
            extent_cy: Emu(page_height_emu),
            size_rel_h: None,
            size_rel_v: None,
            dist_t: Emu(0),
            dist_b: Emu(0),
            dist_l: Emu(0),
            dist_r: Emu(0),
            wrap: WrapType::None,
            wrap_text: WrapTextSide::BothSides,
            wrap_polygon: None,
            embed_id: embed_id.to_string(),
            link_id: None,
            chart_rel_id: None,
            diagram_data_rel_id: None,
            relative_height: 0,
            description: Some("Background".to_string()),
            title: None,
            decorative: false,
            name: Some("Background".to_string()),
            source_rect: None,
            raw_xml: None,
            source_namespace_bindings: Vec::new(),
            shape: None,
            group: None,
        }
    }

    /// Create an anchored drawing whose payload is a native Word chart.
    pub fn new_chart(chart_rel_id: &str, width_emu: i64, height_emu: i64) -> Self {
        let mut anchor = Self::background("", width_emu, height_emu);
        anchor.behind_doc = false;
        anchor.chart_rel_id = Some(chart_rel_id.to_owned());
        anchor.description = None;
        anchor.name = Some("Chart".to_owned());
        anchor
    }

    pub fn from_xml(reader: &mut NsReader<&[u8]>, start: &BytesStart) -> Result<Self> {
        let prefixes: Vec<String> = reader
            .resolver()
            .bindings()
            .map(|(prefix, uri)| {
                let name = match prefix {
                    PrefixDeclaration::Default => "",
                    PrefixDeclaration::Named(name) => std::str::from_utf8(name).unwrap_or(""),
                };
                format!("\0{name}\0{}", String::from_utf8_lossy(uri.as_ref()))
            })
            .collect();
        crate::document::admit_word_reader(reader, &prefixes, b"anchor", Some(drawing_ns::WP))?;
        Self::from_xml_admitted(reader, start)
    }

    fn from_xml_admitted(reader: &mut NsReader<&[u8]>, start: &BytesStart) -> Result<Self> {
        Self::from_xml_admitted_in(reader, start, None, None)
    }

    fn from_xml_admitted_in(
        reader: &mut NsReader<&[u8]>,
        start: &BytesStart,
        mapped: Option<(&crate::document::WordFieldInput, &[u8])>,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> Result<Self> {
        let cursor = mapped.map(|(input, raw)| input.cursor(raw)).transpose()?;
        let AnchorAttributes {
            behind_doc,
            simple_pos,
            layout_in_cell,
            relative_height,
            dist_t,
            dist_b,
            dist_l,
            dist_r,
        } = AnchorAttributes::read(start)?;

        let mut simple_pos_x = Emu(0);
        let mut simple_pos_y = Emu(0);
        let mut pos_h_offset = Emu(0);
        let mut pos_h_relative_from = ST_RelativeFromH::Page;
        let mut pos_h_align = None;
        let mut pos_h_pct: Option<i32> = None;
        let mut pos_v_offset = Emu(0);
        let mut pos_v_relative_from = ST_RelativeFromV::Page;
        let mut pos_v_align = None;
        let mut pos_v_pct: Option<i32> = None;
        let mut wrap = WrapType::None;
        let mut wrap_text = WrapTextSide::BothSides;
        let mut wrap_polygon = None;
        let mut extent_cx = Emu(0);
        let mut extent_cy = Emu(0);
        let mut size_rel_h: Option<(ST_RelativeFromH, u32)> = None;
        let mut size_rel_v: Option<(ST_RelativeFromV, u32)> = None;
        let mut shape: Option<CT_Shape> = None;
        let mut wps_style: Option<ParsedWpsStyle> = None;
        let mut group: Option<CT_GroupShape> = None;
        let mut elem_depth: usize = 0;
        let mut graphic_depth: Option<usize> = None;
        let mut graphic_data_depth: Option<usize> = None;
        let mut wsp_depth: Option<usize> = None;
        let mut group_graphic_data_depth: Option<usize> = None;
        let mut canvas_graphic_data_depth: Option<usize> = None;
        let mut description = None;
        let mut title = None;
        let mut decorative = false;
        let mut name = None;
        let mut source_rect = None;
        let mut doc_pr_id = None;
        let mut buf = Vec::new();

        loop {
            let event_start = reader.buffer_position();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Empty(ref e)) => {
                    let ename = e.name();
                    let action = DrawingChildAction::for_name(
                        DrawingContainerKind::Anchor,
                        ename.as_ref(),
                        true,
                        canonical_wp_element(reader, e, b"docPr"),
                        false,
                    );
                    if action == DrawingChildAction::Extent {
                        read_extent(e, &mut extent_cx, &mut extent_cy)?;
                    } else if action == DrawingChildAction::DocPr {
                        for attr in e.attributes() {
                            let attr = attr?;
                            match DrawingDocPrAttribute::read(&attr, e.decoder())? {
                                DrawingDocPrAttribute::Description(value) => {
                                    description = Some(value.into_owned())
                                }
                                DrawingDocPrAttribute::Title(value) => {
                                    title = Some(value.into_owned())
                                }
                                DrawingDocPrAttribute::Name(value) => {
                                    name = Some(value.into_owned())
                                }
                                DrawingDocPrAttribute::Id(value) => doc_pr_id = Some(value),
                                DrawingDocPrAttribute::Ignored => {}
                            }
                        }
                    } else if action == DrawingChildAction::SourceRect {
                        source_rect = Some(parse_source_rect(e)?);
                    } else if elem_depth == 0 && matches_local_name(ename.as_ref(), b"simplePos") {
                        let (x, y) = parse_simple_pos_coords(e)?;
                        simple_pos_x = x;
                        simple_pos_y = y;
                    } else if let DrawingChildAction::Wrap(parsed) = action {
                        wrap = parsed;
                        wrap_text = parse_wrap_text_side(e)?;
                    } else if wsp_depth.is_some_and(|parent| elem_depth == parent + 1) {
                        let (resolved_ns, resolved_local) =
                            reader.resolver().resolve_element(ename);
                        if namespace_matches(&resolved_ns, WPS_NS, b"wps")
                            && resolved_local.as_ref() == b"bodyPr"
                        {
                            let parsed = parse_wps_body_pr_attrs(e)?;
                            let s = shape.get_or_insert_with(CT_Shape::default);
                            if s.body_pr.is_none() {
                                s.body_pr = Some(parsed);
                            }
                        }
                    }
                }
                Ok(Event::Start(ref e)) => {
                    let ename = e.name();
                    let (resolved_ns, resolved_local) = reader.resolver().resolve_element(ename);
                    let is_a_graphic = elem_depth == 0
                        && namespace_matches(&resolved_ns, drawing_ns::A, b"a")
                        && resolved_local.as_ref() == b"graphic";
                    let is_a_graphic_data = graphic_depth == Some(0)
                        && elem_depth == 1
                        && namespace_matches(&resolved_ns, drawing_ns::A, b"a")
                        && resolved_local.as_ref() == b"graphicData";
                    let is_qualified_word_group = group_graphic_data_depth == Some(1)
                        && elem_depth == 2
                        && namespace_matches(&resolved_ns, WPG_NS, b"wpg")
                        && resolved_local.as_ref() == b"wgp";
                    let is_qualified_word_canvas = canvas_graphic_data_depth == Some(1)
                        && elem_depth == 2
                        && namespace_matches(&resolved_ns, WPC_NS, b"wpc")
                        && resolved_local.as_ref() == b"wpc";
                    if is_qualified_word_group || is_qualified_word_canvas {
                        if group.is_none() {
                            let mut parsed =
                                parse_group_shape(reader, cursor.as_ref(), capture, 0)?;
                            if is_qualified_word_canvas && !parsed.children.is_empty() {
                                normalize_canvas_group_extents(&mut parsed, extent_cx, extent_cy);
                            }
                            if !parsed.children.is_empty() {
                                group = Some(parsed);
                            }
                        } else {
                            reader.read_to_end_into(ename, &mut Vec::new())?;
                        }
                        buf.clear();
                        continue;
                    }
                    let is_word_text_box =
                        namespace_matches(&resolved_ns, crate::namespace::W_NS, b"w")
                            && resolved_local.as_ref() == b"txbxContent";
                    let action = DrawingChildAction::for_name(
                        DrawingContainerKind::Anchor,
                        ename.as_ref(),
                        false,
                        canonical_wp_element(reader, e, b"docPr"),
                        is_word_text_box,
                    );
                    if action == DrawingChildAction::SourceRect {
                        source_rect = Some(parse_source_rect(e)?);
                        reader.read_to_end_into(ename, &mut Vec::new())?;
                    } else if elem_depth == 0 && matches_local_name(ename.as_ref(), b"simplePos") {
                        let (x, y) = parse_simple_pos_coords(e)?;
                        simple_pos_x = x;
                        simple_pos_y = y;
                        reader.read_to_end_into(ename, &mut Vec::new())?;
                    } else if elem_depth == 0
                        && namespace_matches(&resolved_ns, WP14_NS, b"wp14")
                        && resolved_local.as_ref() == b"sizeRelH"
                    {
                        let rel = match DrawingPositionReference::read(e, true)? {
                            Some(DrawingPositionReference::Horizontal(v)) => v,
                            _ => ST_RelativeFromH::Margin,
                        };
                        if let Some(pct) =
                            parse_wp14_size_rel_pct(reader, b"sizeRelH", b"pctWidth")?
                            && pct > 0
                        {
                            size_rel_h = Some((rel, pct));
                        }
                    } else if elem_depth == 0
                        && namespace_matches(&resolved_ns, WP14_NS, b"wp14")
                        && resolved_local.as_ref() == b"sizeRelV"
                    {
                        let rel = match DrawingPositionReference::read(e, false)? {
                            Some(DrawingPositionReference::Vertical(v)) => v,
                            _ => ST_RelativeFromV::Margin,
                        };
                        if let Some(pct) =
                            parse_wp14_size_rel_pct(reader, b"sizeRelV", b"pctHeight")?
                            && pct > 0
                        {
                            size_rel_v = Some((rel, pct));
                        }
                    } else if action == DrawingChildAction::PositionH {
                        if let Some(DrawingPositionReference::Horizontal(value)) =
                            DrawingPositionReference::read(e, true)?
                        {
                            pos_h_relative_from = value;
                        }
                        // Read child <wp:posOffset>, <wp:align>, or <wp14:pctPosHOffset>
                        let mut inner_buf = Vec::new();
                        loop {
                            match reader.read_event_into(&mut inner_buf) {
                                Ok(Event::Start(ref ie))
                                    if matches_local_name(ie.name().as_ref(), b"posOffset") =>
                                {
                                    let text = reader
                                        .read_text(ie.name())
                                        .map(|t| crate::xml_text::decode_escaped(&t))
                                        .unwrap_or_default();
                                    pos_h_offset = Emu(text.trim().parse().unwrap_or(0));
                                }
                                Ok(Event::Start(ref ie))
                                    if matches_local_name(ie.name().as_ref(), b"align") =>
                                {
                                    let text = reader
                                        .read_text(ie.name())
                                        .map(|t| crate::xml_text::decode_escaped(&t))
                                        .unwrap_or_default();
                                    pos_h_align = AnchorAlignH::parse(text.trim());
                                }
                                Ok(Event::Start(ref ie)) => {
                                    let (ins, ilocal) =
                                        reader.resolver().resolve_element(ie.name());
                                    if namespace_matches(&ins, WP14_NS, b"wp14")
                                        && ilocal.as_ref() == b"pctPosHOffset"
                                    {
                                        let text = reader
                                            .read_text(ie.name())
                                            .map(|t| crate::xml_text::decode_escaped(&t))
                                            .unwrap_or_default();
                                        if let Ok(pct) = text.trim().parse::<i32>() {
                                            pos_h_pct = Some(pct);
                                        }
                                    }
                                }
                                Ok(Event::End(ref ie))
                                    if matches_local_name(ie.name().as_ref(), b"positionH") =>
                                {
                                    break;
                                }
                                Ok(Event::Eof) => break,
                                Err(e) => return Err(e.into()),
                                _ => {}
                            }
                            inner_buf.clear();
                        }
                    } else if let DrawingChildAction::Wrap(parsed) = action {
                        wrap = parsed;
                        wrap_text = parse_wrap_text_side(e)?;
                        if matches!(parsed, WrapType::Tight | WrapType::Through) {
                            wrap_polygon = parse_wrap_polygon_from_wrap(reader)?;
                        } else {
                            reader.read_to_end_into(ename, &mut Vec::new())?;
                        }
                    } else if action == DrawingChildAction::PositionV {
                        if let Some(DrawingPositionReference::Vertical(value)) =
                            DrawingPositionReference::read(e, false)?
                        {
                            pos_v_relative_from = value;
                        }
                        let mut inner_buf = Vec::new();
                        loop {
                            match reader.read_event_into(&mut inner_buf) {
                                Ok(Event::Start(ref ie))
                                    if matches_local_name(ie.name().as_ref(), b"posOffset") =>
                                {
                                    let text = reader
                                        .read_text(ie.name())
                                        .map(|t| crate::xml_text::decode_escaped(&t))
                                        .unwrap_or_default();
                                    pos_v_offset = Emu(text.trim().parse().unwrap_or(0));
                                }
                                Ok(Event::Start(ref ie))
                                    if matches_local_name(ie.name().as_ref(), b"align") =>
                                {
                                    let text = reader
                                        .read_text(ie.name())
                                        .map(|t| crate::xml_text::decode_escaped(&t))
                                        .unwrap_or_default();
                                    pos_v_align = AnchorAlignV::parse(text.trim());
                                }
                                Ok(Event::Start(ref ie)) => {
                                    let (ins, ilocal) =
                                        reader.resolver().resolve_element(ie.name());
                                    if namespace_matches(&ins, WP14_NS, b"wp14")
                                        && ilocal.as_ref() == b"pctPosVOffset"
                                    {
                                        let text = reader
                                            .read_text(ie.name())
                                            .map(|t| crate::xml_text::decode_escaped(&t))
                                            .unwrap_or_default();
                                        if let Ok(pct) = text.trim().parse::<i32>() {
                                            pos_v_pct = Some(pct);
                                        }
                                    }
                                }
                                Ok(Event::End(ref ie))
                                    if matches_local_name(ie.name().as_ref(), b"positionV") =>
                                {
                                    break;
                                }
                                Ok(Event::Eof) => break,
                                Err(e) => return Err(e.into()),
                                _ => {}
                            }
                            inner_buf.clear();
                        }
                    } else if action == DrawingChildAction::ShapeProperties {
                        let is_wps_sp_pr = {
                            let (namespace, _) = reader.resolver().resolve_element(e.name());
                            namespace_matches(&namespace, WPS_NS, b"wps")
                        };
                        let props = parse_shape_props_ns(reader, is_wps_sp_pr)?;
                        let s = shape.get_or_insert_with(CT_Shape::default);
                        s.preset = props.preset;
                        s.adjust_values = props.adjust_values;
                        s.custom_geom_xml = props.custom_geom_xml;
                        s.xfrm = props.xfrm;
                        s.solid_fill = props.solid_fill;
                        s.fill_color = props.fill_color;
                        s.gradient_fill = props.gradient_fill;
                        s.pattern_fill = props.pattern_fill;
                        s.explicit_no_fill = props.explicit_no_fill;
                        s.image_fill_embed_id = props.image_fill_embed_id;
                        s.image_fill_source_rect = props.image_fill_source_rect;
                        s.stroke_color = props.stroke_color;
                        s.stroke_color_spec = props.stroke_color_spec;
                        s.explicit_no_stroke = props.explicit_no_stroke;
                        s.stroke_width_emu = props.stroke_width_emu;
                        s.stroke_dash = props.stroke_dash;
                        s.head_end = props.head_end;
                        s.tail_end = props.tail_end;
                        s.outer_shadow = props.outer_shadow;
                    } else if wsp_depth.is_some_and(|parent| elem_depth == parent + 1)
                        && namespace_matches(&resolved_ns, WPS_NS, b"wps")
                        && resolved_local.as_ref() == b"style"
                    {
                        let parsed = parse_wps_style(reader)?;
                        if wps_style.is_none() {
                            wps_style = Some(parsed);
                        }
                    } else if action == DrawingChildAction::TextBox {
                        let body = text_box_body(reader, e, cursor.as_ref(), event_start, capture)?;
                        let shape = shape.get_or_insert_with(CT_Shape::default);
                        shape.text_body = Some(body);
                    } else if wsp_depth.is_some_and(|parent| elem_depth == parent + 1)
                        && namespace_matches(&resolved_ns, WPS_NS, b"wps")
                        && resolved_local.as_ref() == b"bodyPr"
                    {
                        let parsed = parse_wps_body_pr_from_start(reader, e)?;
                        let s = shape.get_or_insert_with(CT_Shape::default);
                        if s.body_pr.is_none() {
                            s.body_pr = Some(parsed);
                        }
                    } else if action == DrawingChildAction::Blip {
                        reader.read_to_end_into(ename, &mut Vec::new())?;
                    } else if action == DrawingChildAction::DocPr {
                        for attr in e.attributes() {
                            let attr = attr?;
                            match DrawingDocPrAttribute::read(&attr, e.decoder())? {
                                DrawingDocPrAttribute::Description(value) => {
                                    description = Some(value.into_owned())
                                }
                                DrawingDocPrAttribute::Title(value) => {
                                    title = Some(value.into_owned())
                                }
                                DrawingDocPrAttribute::Name(value) => {
                                    name = Some(value.into_owned())
                                }
                                DrawingDocPrAttribute::Id(value) => doc_pr_id = Some(value),
                                DrawingDocPrAttribute::Ignored => {}
                            }
                        }
                        decorative = read_doc_pr_decorative(reader)?;
                    } else {
                        if is_a_graphic {
                            graphic_depth = Some(elem_depth);
                        } else if is_a_graphic_data {
                            graphic_data_depth = Some(elem_depth);
                            if graphic_data_uri_is_group(e)? {
                                group_graphic_data_depth = Some(elem_depth);
                            } else if graphic_data_uri_is_canvas(e)? {
                                canvas_graphic_data_depth = Some(elem_depth);
                            }
                        } else if graphic_data_depth == Some(1)
                            && elem_depth == 2
                            && namespace_matches(&resolved_ns, WPS_NS, b"wps")
                            && resolved_local.as_ref() == b"wsp"
                        {
                            wsp_depth = Some(elem_depth);
                        }
                        elem_depth += 1;
                    }
                }
                Ok(Event::End(ref e)) => {
                    if DrawingContainerKind::Anchor.matches_end(e.name().as_ref()) {
                        break;
                    }
                    elem_depth = elem_depth.saturating_sub(1);
                    if wsp_depth == Some(elem_depth) {
                        wsp_depth = None;
                    }
                    if graphic_data_depth == Some(elem_depth) {
                        graphic_data_depth = None;
                    }
                    if group_graphic_data_depth == Some(elem_depth) {
                        group_graphic_data_depth = None;
                    }
                    if canvas_graphic_data_depth == Some(elem_depth) {
                        canvas_graphic_data_depth = None;
                    }
                    if graphic_depth == Some(elem_depth) {
                        graphic_depth = None;
                    }
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        if let Some(style) = wps_style {
            apply_wps_style(shape.get_or_insert_with(CT_Shape::default), style);
        }
        if simple_pos {
            pos_h_relative_from = ST_RelativeFromH::Page;
            pos_h_align = None;
            pos_h_offset = simple_pos_x;
            pos_h_pct = None;
            pos_v_relative_from = ST_RelativeFromV::Page;
            pos_v_align = None;
            pos_v_offset = simple_pos_y;
            pos_v_pct = None;
        }

        Ok(CT_Anchor {
            doc_pr_id: doc_pr_id
                .ok_or_else(|| crate::OxmlError::MissingElement("wp:docPr/@id".to_owned()))?,
            behind_doc,
            layout_in_cell,
            pos_h_offset,
            pos_h_relative_from,
            pos_h_align,
            pos_h_pct,
            pos_v_offset,
            pos_v_relative_from,
            pos_v_align,
            pos_v_pct,
            extent_cx,
            extent_cy,
            size_rel_h,
            size_rel_v,
            dist_t,
            dist_b,
            dist_l,
            dist_r,
            wrap,
            wrap_text,
            wrap_polygon,
            embed_id: String::new(),
            link_id: None,
            chart_rel_id: None,
            diagram_data_rel_id: None,
            relative_height,
            description,
            title,
            decorative,
            name,
            source_rect,
            raw_xml: None, // Will be set by CT_Drawing::from_xml
            source_namespace_bindings: Vec::new(),
            shape,
            group,
        })
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.to_xml_in(writer, None, None, None)
    }

    #[doc(hidden)]
    pub fn to_xml_with_body_work<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        capture: &crate::document::ParseCaptureWork<'_>,
    ) -> Result<()> {
        self.to_xml_in(writer, None, Some(capture), None)
    }

    fn to_xml_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        emission: Option<&crate::text::FieldXmlEmission>,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
        style: Option<PictureWriteStyle<'_>>,
    ) -> Result<()> {
        crate::document::admit_word_model(crate::document::WordOwner::Anchor(self))?;
        // If we have raw XML from parsing, use it for perfect round-trip
        if let Some(ref raw) = self.raw_xml {
            if let Some(capture) = capture {
                capture.admit_namespace(0)?;
            }
            writer.write_indent()?;
            writer.get_mut().write_all(raw)?;
            return Ok(());
        }

        let payload = match style.and_then(|style| style.word_payload) {
            Some(payload) => payload,
            None => drawing_payload(&self.embed_id, self.chart_rel_id.as_deref())?,
        };
        if let Some(capture) = capture {
            capture.admit_namespace(0)?;
        }

        let mut buf = itoa::Buffer::new();
        let mut anchor = crate::text::FieldXmlStart::new("wp:anchor", emission)?;
        anchor.push("behindDoc", if self.behind_doc { "1" } else { "0" })?;
        anchor.push("simplePos", "0")?;
        anchor.push("relativeHeight", buf.format(self.relative_height))?;
        // A zero distance is the default, and an absent attribute means the
        // same thing. Emitting zeros would change the bytes of every anchor
        // that never asked for a wrap distance, for no difference in meaning.
        if self.dist_t.0 != 0 {
            anchor.push("distT", buf.format(self.dist_t.0))?;
        }
        if self.dist_b.0 != 0 {
            anchor.push("distB", buf.format(self.dist_b.0))?;
        }
        if self.dist_l.0 != 0 {
            anchor.push("distL", buf.format(self.dist_l.0))?;
        }
        if self.dist_r.0 != 0 {
            anchor.push("distR", buf.format(self.dist_r.0))?;
        }
        anchor.push("locked", "0")?;
        anchor.push("layoutInCell", if self.layout_in_cell { "1" } else { "0" })?;
        anchor.push(
            "allowOverlap",
            if style.and_then(|style| style.allow_overlap).unwrap_or(true) {
                "1"
            } else {
                "0"
            },
        )?;
        if style.is_some()
            || emission.is_some_and(crate::text::FieldXmlEmission::note_drawing_bindings)
        {
            anchor.push("xmlns:r", drawing_ns::R)?;
            anchor.push("xmlns:wp", drawing_ns::WP)?;
        }
        anchor.write(writer, false)?;

        // wp:simplePos
        let mut sp = crate::text::FieldXmlStart::new("wp:simplePos", emission)?;
        sp.push("x", "0")?;
        sp.push("y", "0")?;
        sp.write(writer, true)?;

        // wp:positionH
        let mut pos_h = crate::text::FieldXmlStart::new("wp:positionH", emission)?;
        pos_h.push("relativeFrom", self.pos_h_relative_from.to_str())?;
        pos_h.write(writer, false)?;
        // An anchor positions by an alignment or by an offset, never both.
        if let Some(align) = self.pos_h_align {
            crate::text::FieldXmlStart::new("wp:align", emission)?.write(writer, false)?;
            if let Some(emission) = emission {
                emission.write_text(writer, align.to_str(), None)?;
            } else {
                writer.write_event(Event::Text(BytesText::new(align.to_str())))?;
            }
            writer.write_event(Event::End(BytesEnd::new("wp:align")))?;
        } else {
            crate::text::FieldXmlStart::new("wp:posOffset", emission)?.write(writer, false)?;
            if let Some(emission) = emission {
                emission.write_text(writer, buf.format(self.pos_h_offset.0), None)?;
            } else {
                writer.write_event(Event::Text(BytesText::new(buf.format(self.pos_h_offset.0))))?;
            }
            writer.write_event(Event::End(BytesEnd::new("wp:posOffset")))?;
        }
        writer.write_event(Event::End(BytesEnd::new("wp:positionH")))?;

        // wp:positionV
        let mut pos_v = crate::text::FieldXmlStart::new("wp:positionV", emission)?;
        pos_v.push("relativeFrom", self.pos_v_relative_from.to_str())?;
        pos_v.write(writer, false)?;
        if let Some(align) = self.pos_v_align {
            crate::text::FieldXmlStart::new("wp:align", emission)?.write(writer, false)?;
            if let Some(emission) = emission {
                emission.write_text(writer, align.to_str(), None)?;
            } else {
                writer.write_event(Event::Text(BytesText::new(align.to_str())))?;
            }
            writer.write_event(Event::End(BytesEnd::new("wp:align")))?;
        } else {
            crate::text::FieldXmlStart::new("wp:posOffset", emission)?.write(writer, false)?;
            if let Some(emission) = emission {
                emission.write_text(writer, buf.format(self.pos_v_offset.0), None)?;
            } else {
                writer.write_event(Event::Text(BytesText::new(buf.format(self.pos_v_offset.0))))?;
            }
            writer.write_event(Event::End(BytesEnd::new("wp:posOffset")))?;
        }
        writer.write_event(Event::End(BytesEnd::new("wp:positionV")))?;

        // wp:extent
        let mut extent = crate::text::FieldXmlStart::new("wp:extent", emission)?;
        extent.push("cx", buf.format(self.extent_cx.0))?;
        extent.push("cy", buf.format(self.extent_cy.0))?;
        extent.write(writer, true)?;

        // The wrapping element, in the sequence position wp:wrapNone held.
        write_wrap_element(writer, self.wrap, self.wrap_text, emission)?;

        // wp:docPr
        write_doc_pr(
            writer,
            self.doc_pr_id,
            self.name.as_deref(),
            self.description.as_deref(),
            self.title.as_deref(),
            self.decorative,
            emission,
        )?;

        write_graphic_element(
            writer,
            payload,
            self.extent_cx,
            self.extent_cy,
            self.name.as_deref(),
            self.source_rect,
            emission,
            style.and_then(|style| style.properties),
            style.and_then(|style| style.svg_relationship),
        )?;

        writer.write_event(Event::End(BytesEnd::new("wp:anchor")))?;
        Ok(())
    }
}

/// `CT_Inline` — An inline drawing (image) element.
#[derive(Debug, Clone, PartialEq)]
pub struct CT_Inline {
    /// Non-visual drawing properties identifier (`wp:docPr/@id`).
    pub doc_pr_id: u32,
    /// Width in EMUs
    pub extent_cx: Emu,
    /// Height in EMUs
    pub extent_cy: Emu,
    /// Relationship ID referencing the image part
    pub embed_id: String,
    /// Relationship ID referencing an externally linked image.
    pub link_id: Option<String>,
    /// Relationship ID referencing a ChartML part.
    pub chart_rel_id: Option<String>,
    /// Relationship ID referencing a SmartArt diagram data part (`dgm:relIds/@r:dm`).
    pub diagram_data_rel_id: Option<String>,
    /// Optional description/alt text
    pub description: Option<String>,
    /// Optional accessibility title.
    pub title: Option<String>,
    /// Whether the qualified decorative extension marks this drawing.
    pub decorative: bool,
    /// Optional name
    pub name: Option<String>,
    /// Optional crop rectangle applied before scaling the picture.
    pub source_rect: Option<SourceRect>,
    /// Raw XML bytes for the entire wp:inline element (used for round-trip preservation).
    /// When present, to_xml uses this instead of structured serialization.
    pub raw_xml: Option<Vec<u8>>,
    /// Shape content, when the inline drawing holds a `wps:wsp` rather than a picture.
    pub shape: Option<CT_Shape>,
    /// Grouped DrawingML shapes, when the inline drawing holds a `wpg:wgp`.
    pub group: Option<CT_GroupShape>,
}

impl CT_Inline {
    fn scoped_source(
        &self,
        run: &crate::text::CT_R,
        alternate_index: Option<usize>,
    ) -> Option<Vec<u8>> {
        let raw = self.raw_xml.as_deref()?;
        let mut bindings = run.drawing_source_namespace_bindings().ok()?;
        if let Some(index) = alternate_index
            && let Some(alternate) = run.alternate_drawing_source(index)
        {
            // The selected Choice may shadow a binding from the run. Recover
            // that branch's scope from its published XML before using raw bytes.
            // Run records omit canonical w because the writer supplies it.
            if !bindings.iter().any(|(prefix, _)| prefix == "w") {
                bindings.push(("w".to_owned(), crate::namespace::W_NS.to_owned()));
            }
            let prefixes: Vec<_> = bindings
                .iter()
                .map(|(prefix, namespace)| crate::numbering::namespace_binding(prefix, namespace))
                .collect();
            let branch = parse_alternate_content_admitted_depth(alternate, &prefixes, None, 0)?;
            let selected_raw = branch.drawing.inline.as_ref()?.raw_xml.as_deref()?;
            if selected_raw != raw {
                return None;
            }
            bindings = branch.bindings;
        }
        crate::text::raw_with_external_bindings(raw, &bindings).ok()
    }

    #[doc(hidden)]
    pub fn picture_source_style(
        &self,
        run: &crate::text::CT_R,
        alternate_index: Option<usize>,
    ) -> Option<PictureSourceStyle> {
        picture_source_style(&self.scoped_source(run, alternate_index)?, b"inline").ok()?
    }

    #[doc(hidden)]
    pub fn diagram_layout_relationship(
        &self,
        run: &crate::text::CT_R,
        alternate_index: Option<usize>,
    ) -> Option<String> {
        self.diagram_data_rel_id.as_ref()?;
        diagram_relationship_id(&self.scoped_source(run, alternate_index)?, b"lo").ok()?
    }

    pub fn new(embed_id: &str, width_emu: i64, height_emu: i64) -> Self {
        CT_Inline {
            doc_pr_id: 1,
            extent_cx: Emu(width_emu),
            extent_cy: Emu(height_emu),
            embed_id: embed_id.to_string(),
            link_id: None,
            chart_rel_id: None,
            diagram_data_rel_id: None,
            description: None,
            title: None,
            decorative: false,
            name: None,
            source_rect: None,
            raw_xml: None,
            shape: None,
            group: None,
        }
    }

    /// Create an inline drawing whose payload is a native Word chart.
    pub fn new_chart(chart_rel_id: &str, width_emu: i64, height_emu: i64) -> Self {
        CT_Inline {
            doc_pr_id: 1,
            extent_cx: Emu(width_emu),
            extent_cy: Emu(height_emu),
            embed_id: String::new(),
            link_id: None,
            chart_rel_id: Some(chart_rel_id.to_owned()),
            diagram_data_rel_id: None,
            description: None,
            title: None,
            decorative: false,
            name: Some("Chart".to_owned()),
            source_rect: None,
            raw_xml: None,
            shape: None,
            group: None,
        }
    }

    pub fn from_xml(reader: &mut NsReader<&[u8]>) -> Result<Self> {
        let prefixes: Vec<String> = reader
            .resolver()
            .bindings()
            .map(|(prefix, uri)| {
                let name = match prefix {
                    PrefixDeclaration::Default => "",
                    PrefixDeclaration::Named(name) => std::str::from_utf8(name).unwrap_or(""),
                };
                format!("\0{name}\0{}", String::from_utf8_lossy(uri.as_ref()))
            })
            .collect();
        let admitted =
            crate::document::admit_word_reader(reader, &prefixes, b"inline", Some(drawing_ns::WP))?;
        let capture = admitted.body_capture().ok_or_else(|| {
            crate::OxmlError::InvalidValue("Body raw namespace accounting state unavailable".into())
        })?;
        let inline = Self::from_xml_admitted(reader, Some(&capture))?;
        capture.finish()?;
        Ok(inline)
    }

    fn from_xml_admitted(
        reader: &mut NsReader<&[u8]>,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> Result<Self> {
        let mut cx = Emu(0);
        let mut cy = Emu(0);
        let mut description = None;
        let mut title = None;
        let mut decorative = false;
        let mut name = None;
        let mut source_rect = None;
        let mut doc_pr_id = None;
        let mut shape: Option<CT_Shape> = None;
        let mut wps_style: Option<ParsedWpsStyle> = None;
        let mut group: Option<CT_GroupShape> = None;
        let mut elem_depth: usize = 0;
        let mut graphic_depth: Option<usize> = None;
        let mut graphic_data_depth: Option<usize> = None;
        let mut wsp_depth: Option<usize> = None;
        let mut group_graphic_data_depth: Option<usize> = None;
        let mut canvas_graphic_data_depth: Option<usize> = None;
        let mut buf = Vec::new();

        loop {
            let event_start = reader.buffer_position();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Empty(ref e)) => {
                    let ename = e.name();
                    let action = DrawingChildAction::for_name(
                        DrawingContainerKind::Inline,
                        ename.as_ref(),
                        true,
                        canonical_wp_element(reader, e, b"docPr"),
                        false,
                    );
                    if action == DrawingChildAction::Extent {
                        read_extent(e, &mut cx, &mut cy)?;
                    } else if action == DrawingChildAction::DocPr {
                        for attr in e.attributes() {
                            let attr = attr?;
                            match DrawingDocPrAttribute::read(&attr, e.decoder())? {
                                DrawingDocPrAttribute::Description(value) => {
                                    description = Some(value.into_owned())
                                }
                                DrawingDocPrAttribute::Title(value) => {
                                    title = Some(value.into_owned())
                                }
                                DrawingDocPrAttribute::Name(value) => {
                                    name = Some(value.into_owned())
                                }
                                DrawingDocPrAttribute::Id(value) => doc_pr_id = Some(value),
                                DrawingDocPrAttribute::Ignored => {}
                            }
                        }
                    } else if action == DrawingChildAction::SourceRect {
                        source_rect = Some(parse_source_rect(e)?);
                    } else if wsp_depth.is_some_and(|parent| elem_depth == parent + 1) {
                        let (resolved_ns, resolved_local) =
                            reader.resolver().resolve_element(ename);
                        if namespace_matches(&resolved_ns, WPS_NS, b"wps")
                            && resolved_local.as_ref() == b"bodyPr"
                        {
                            let parsed = parse_wps_body_pr_attrs(e)?;
                            let s = shape.get_or_insert_with(CT_Shape::default);
                            if s.body_pr.is_none() {
                                s.body_pr = Some(parsed);
                            }
                        }
                    }
                }
                Ok(Event::Start(ref e)) => {
                    let ename = e.name();
                    let (resolved_ns, resolved_local) = reader.resolver().resolve_element(ename);
                    let is_a_graphic = elem_depth == 0
                        && namespace_matches(&resolved_ns, drawing_ns::A, b"a")
                        && resolved_local.as_ref() == b"graphic";
                    let is_a_graphic_data = graphic_depth == Some(0)
                        && elem_depth == 1
                        && namespace_matches(&resolved_ns, drawing_ns::A, b"a")
                        && resolved_local.as_ref() == b"graphicData";
                    let is_qualified_word_group = group_graphic_data_depth == Some(1)
                        && elem_depth == 2
                        && namespace_matches(&resolved_ns, WPG_NS, b"wpg")
                        && resolved_local.as_ref() == b"wgp";
                    let is_qualified_word_canvas = canvas_graphic_data_depth == Some(1)
                        && elem_depth == 2
                        && namespace_matches(&resolved_ns, WPC_NS, b"wpc")
                        && resolved_local.as_ref() == b"wpc";
                    if is_qualified_word_group || is_qualified_word_canvas {
                        if group.is_none() {
                            let mut parsed = parse_group_shape(reader, None, capture, 0)?;
                            if is_qualified_word_canvas && !parsed.children.is_empty() {
                                normalize_canvas_group_extents(&mut parsed, cx, cy);
                            }
                            if !parsed.children.is_empty() {
                                group = Some(parsed);
                            }
                        } else {
                            reader.read_to_end_into(ename, &mut Vec::new())?;
                        }
                        buf.clear();
                        continue;
                    }
                    let is_word_text_box =
                        namespace_matches(&resolved_ns, crate::namespace::W_NS, b"w")
                            && resolved_local.as_ref() == b"txbxContent";
                    let action = DrawingChildAction::for_name(
                        DrawingContainerKind::Inline,
                        ename.as_ref(),
                        false,
                        canonical_wp_element(reader, e, b"docPr"),
                        is_word_text_box,
                    );
                    if action == DrawingChildAction::SourceRect {
                        source_rect = Some(parse_source_rect(e)?);
                        reader.read_to_end_into(ename, &mut Vec::new())?;
                    } else if action == DrawingChildAction::ShapeProperties {
                        let is_wps_sp_pr = {
                            let (namespace, _) = reader.resolver().resolve_element(e.name());
                            namespace_matches(&namespace, WPS_NS, b"wps")
                        };
                        let props = parse_shape_props_ns(reader, is_wps_sp_pr)?;
                        let s = shape.get_or_insert_with(CT_Shape::default);
                        s.preset = props.preset;
                        s.adjust_values = props.adjust_values;
                        s.custom_geom_xml = props.custom_geom_xml;
                        s.xfrm = props.xfrm;
                        s.solid_fill = props.solid_fill;
                        s.fill_color = props.fill_color;
                        s.gradient_fill = props.gradient_fill;
                        s.pattern_fill = props.pattern_fill;
                        s.explicit_no_fill = props.explicit_no_fill;
                        s.image_fill_embed_id = props.image_fill_embed_id;
                        s.image_fill_source_rect = props.image_fill_source_rect;
                        s.stroke_color = props.stroke_color;
                        s.stroke_color_spec = props.stroke_color_spec;
                        s.explicit_no_stroke = props.explicit_no_stroke;
                        s.stroke_width_emu = props.stroke_width_emu;
                        s.stroke_dash = props.stroke_dash;
                        s.head_end = props.head_end;
                        s.tail_end = props.tail_end;
                        s.outer_shadow = props.outer_shadow;
                    } else if wsp_depth.is_some_and(|parent| elem_depth == parent + 1)
                        && namespace_matches(&resolved_ns, WPS_NS, b"wps")
                        && resolved_local.as_ref() == b"style"
                    {
                        let parsed = parse_wps_style(reader)?;
                        if wps_style.is_none() {
                            wps_style = Some(parsed);
                        }
                    } else if action == DrawingChildAction::TextBox {
                        let body = text_box_body(reader, e, None, event_start, capture)?;
                        let s = shape.get_or_insert_with(CT_Shape::default);
                        s.text_body = Some(body);
                    } else if wsp_depth.is_some_and(|parent| elem_depth == parent + 1)
                        && namespace_matches(&resolved_ns, WPS_NS, b"wps")
                        && resolved_local.as_ref() == b"bodyPr"
                    {
                        let parsed = parse_wps_body_pr_from_start(reader, e)?;
                        let s = shape.get_or_insert_with(CT_Shape::default);
                        if s.body_pr.is_none() {
                            s.body_pr = Some(parsed);
                        }
                    } else if action == DrawingChildAction::Blip {
                        reader.read_to_end_into(ename, &mut Vec::new())?;
                    } else if action == DrawingChildAction::DocPr {
                        for attr in e.attributes() {
                            let attr = attr?;
                            match DrawingDocPrAttribute::read(&attr, e.decoder())? {
                                DrawingDocPrAttribute::Description(value) => {
                                    description = Some(value.into_owned())
                                }
                                DrawingDocPrAttribute::Title(value) => {
                                    title = Some(value.into_owned())
                                }
                                DrawingDocPrAttribute::Name(value) => {
                                    name = Some(value.into_owned())
                                }
                                DrawingDocPrAttribute::Id(value) => doc_pr_id = Some(value),
                                DrawingDocPrAttribute::Ignored => {}
                            }
                        }
                        decorative = read_doc_pr_decorative(reader)?;
                    } else if !matches_local_name(ename.as_ref(), b"inline") {
                        if is_a_graphic {
                            graphic_depth = Some(elem_depth);
                        } else if is_a_graphic_data {
                            graphic_data_depth = Some(elem_depth);
                            if graphic_data_uri_is_group(e)? {
                                group_graphic_data_depth = Some(elem_depth);
                            } else if graphic_data_uri_is_canvas(e)? {
                                canvas_graphic_data_depth = Some(elem_depth);
                            }
                        } else if graphic_data_depth == Some(1)
                            && elem_depth == 2
                            && namespace_matches(&resolved_ns, WPS_NS, b"wps")
                            && resolved_local.as_ref() == b"wsp"
                        {
                            wsp_depth = Some(elem_depth);
                        }
                        elem_depth += 1;
                    }
                }
                Ok(Event::End(ref e)) => {
                    if DrawingContainerKind::Inline.matches_end(e.name().as_ref()) {
                        break;
                    }
                    elem_depth = elem_depth.saturating_sub(1);
                    if wsp_depth == Some(elem_depth) {
                        wsp_depth = None;
                    }
                    if graphic_data_depth == Some(elem_depth) {
                        graphic_data_depth = None;
                    }
                    if group_graphic_data_depth == Some(elem_depth) {
                        group_graphic_data_depth = None;
                    }
                    if canvas_graphic_data_depth == Some(elem_depth) {
                        canvas_graphic_data_depth = None;
                    }
                    if graphic_depth == Some(elem_depth) {
                        graphic_depth = None;
                    }
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        if let Some(style) = wps_style {
            apply_wps_style(shape.get_or_insert_with(CT_Shape::default), style);
        }

        Ok(CT_Inline {
            doc_pr_id: doc_pr_id
                .ok_or_else(|| crate::OxmlError::MissingElement("wp:docPr/@id".to_owned()))?,
            extent_cx: cx,
            extent_cy: cy,
            embed_id: String::new(),
            link_id: None,
            chart_rel_id: None,
            diagram_data_rel_id: None,
            description,
            title,
            decorative,
            name,
            source_rect,
            raw_xml: None, // Will be set by CT_Drawing::from_xml
            shape,
            group,
        })
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.to_xml_in(writer, None, None, None)
    }

    #[doc(hidden)]
    pub fn to_xml_with_body_work<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        capture: &crate::document::ParseCaptureWork<'_>,
    ) -> Result<()> {
        self.to_xml_in(writer, None, Some(capture), None)
    }

    fn to_xml_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        emission: Option<&crate::text::FieldXmlEmission>,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
        style: Option<PictureWriteStyle<'_>>,
    ) -> Result<()> {
        // If we have raw XML from parsing, use it for perfect round-trip
        if let Some(ref raw) = self.raw_xml {
            if let Some(capture) = capture {
                capture.admit_namespace(0)?;
            }
            writer.write_indent()?;
            writer.get_mut().write_all(raw)?;
            return Ok(());
        }

        let payload = match style.and_then(|style| style.word_payload) {
            Some(payload) => payload,
            None => drawing_payload(&self.embed_id, self.chart_rel_id.as_deref())?,
        };
        if let Some(capture) = capture {
            capture.admit_namespace(0)?;
        }

        // wp:inline
        let mut buf = itoa::Buffer::new();
        let mut inline = crate::text::FieldXmlStart::new("wp:inline", emission)?;
        inline.push("distT", "0")?;
        inline.push("distB", "0")?;
        inline.push("distL", "0")?;
        inline.push("distR", "0")?;
        if style.is_some()
            || emission.is_some_and(crate::text::FieldXmlEmission::note_drawing_bindings)
        {
            inline.push("xmlns:r", drawing_ns::R)?;
            inline.push("xmlns:wp", drawing_ns::WP)?;
        }
        inline.write(writer, false)?;

        // wp:extent
        let mut extent = crate::text::FieldXmlStart::new("wp:extent", emission)?;
        extent.push("cx", buf.format(self.extent_cx.0))?;
        extent.push("cy", buf.format(self.extent_cy.0))?;
        extent.write(writer, true)?;

        // wp:docPr
        write_doc_pr(
            writer,
            self.doc_pr_id,
            self.name.as_deref(),
            self.description.as_deref(),
            self.title.as_deref(),
            self.decorative,
            emission,
        )?;

        // a:graphic
        write_graphic_element(
            writer,
            payload,
            self.extent_cx,
            self.extent_cy,
            self.name.as_deref(),
            self.source_rect,
            emission,
            style.and_then(|style| style.properties),
            style.and_then(|style| style.svg_relationship),
        )?;

        writer.write_event(Event::End(BytesEnd::new("wp:inline")))?;

        Ok(())
    }
}

#[derive(Clone, Copy)]
enum DrawingPayload<'a> {
    Picture(&'a str),
    Chart(&'a str),
    Word { uri: &'a str, xml: &'a [u8] },
}

fn drawing_payload<'a>(
    embed_id: &'a str,
    chart_rel_id: Option<&'a str>,
) -> Result<DrawingPayload<'a>> {
    match (
        !embed_id.is_empty(),
        chart_rel_id.filter(|id| !id.is_empty()),
    ) {
        (true, None) => Ok(DrawingPayload::Picture(embed_id)),
        (false, Some(id)) => Ok(DrawingPayload::Chart(id)),
        (true, Some(_)) => Err(crate::OxmlError::InvalidValue(
            "a Word drawing cannot contain both picture and chart relationships".to_owned(),
        )),
        (false, None) => Err(crate::OxmlError::InvalidValue(
            "a Word drawing requires exactly one picture or chart relationship".to_owned(),
        )),
    }
}

fn chart_relationship_id(xml: &[u8]) -> Result<Option<String>> {
    let mut reader = NsReader::from_reader(xml);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut graphic = false;
    let mut chart_graphic_data_depth = None;
    loop {
        let (namespace, event) = reader.read_resolved_event_into(&mut buffer)?;
        match event {
            Event::Start(ref element) => {
                // The chart belongs to this frame only when it is its direct graphic payload.
                // A text box frame can contain a distinct chart drawing in its own story.
                if depth == 1 {
                    graphic = namespace_matches(&namespace, drawing_ns::A, b"a")
                        && matches_local_name(element.name().as_ref(), b"graphic");
                }
                if depth == 2
                    && graphic
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(element.name().as_ref(), b"graphicData")
                    && graphic_data_uri_is_chart(element)?
                {
                    chart_graphic_data_depth = Some(depth);
                } else if chart_graphic_data_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&namespace, drawing_ns::C, b"c")
                    && matches_local_name(element.name().as_ref(), b"chart")
                {
                    return chart_element_relationship_id(&reader, element);
                }
                depth = depth.checked_add(1).ok_or_else(|| {
                    crate::OxmlError::InvalidValue("drawing XML depth overflow".to_owned())
                })?;
            }
            Event::Empty(ref element)
                if chart_graphic_data_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&namespace, drawing_ns::C, b"c")
                    && matches_local_name(element.name().as_ref(), b"chart") =>
            {
                return chart_element_relationship_id(&reader, element);
            }
            Event::End(ref element) => {
                depth = depth.saturating_sub(1);
                if chart_graphic_data_depth == Some(depth)
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(element.name().as_ref(), b"graphicData")
                {
                    chart_graphic_data_depth = None;
                }
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
        buffer.clear();
    }
}

fn image_relationship_ids(xml: &[u8]) -> Result<(String, Option<String>)> {
    let mut reader = NsReader::from_reader(xml);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut graphic_depth = None;
    let mut graphic_data_depth = None;
    let mut picture_depth = None;
    let mut blip_fill_depth = None;
    let mut picture_count = 0usize;
    let mut blip_count = 0usize;
    let mut relationship_ids = None;
    let mut ambiguous = false;
    loop {
        let (namespace, event) = reader.read_resolved_event_into(&mut buffer)?;
        match event {
            Event::Start(ref element) => {
                if depth == 1
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(element.name().as_ref(), b"graphic")
                {
                    graphic_depth = Some(depth);
                } else if graphic_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(element.name().as_ref(), b"graphicData")
                    && graphic_data_uri_is_picture(element)?
                {
                    graphic_data_depth = Some(depth);
                } else if graphic_data_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&namespace, drawing_ns::PIC, b"pic")
                    && matches_local_name(element.name().as_ref(), b"pic")
                {
                    picture_count += 1;
                    ambiguous |= picture_count > 1;
                    picture_depth = Some(depth);
                } else if picture_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&namespace, drawing_ns::PIC, b"pic")
                    && matches_local_name(element.name().as_ref(), b"blipFill")
                {
                    blip_fill_depth = Some(depth);
                } else if blip_fill_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(element.name().as_ref(), b"blip")
                {
                    blip_count += 1;
                    ambiguous |= blip_count > 1;
                    match blip_relationship_ids(&reader, element)? {
                        Some(ids) if blip_count == 1 => relationship_ids = Some(ids),
                        Some(_) | None => ambiguous = true,
                    }
                }
                depth = depth.checked_add(1).ok_or_else(|| {
                    crate::OxmlError::InvalidValue("drawing XML depth overflow".to_owned())
                })?;
            }
            Event::Empty(ref element) => {
                if graphic_data_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&namespace, drawing_ns::PIC, b"pic")
                    && matches_local_name(element.name().as_ref(), b"pic")
                {
                    picture_count += 1;
                    ambiguous |= picture_count > 1;
                } else if blip_fill_depth.is_some_and(|parent| depth == parent + 1)
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(element.name().as_ref(), b"blip")
                {
                    blip_count += 1;
                    ambiguous |= blip_count > 1;
                    match blip_relationship_ids(&reader, element)? {
                        Some(ids) if blip_count == 1 => relationship_ids = Some(ids),
                        Some(_) | None => ambiguous = true,
                    }
                }
            }
            Event::End(ref element) => {
                depth = depth.saturating_sub(1);
                if blip_fill_depth == Some(depth)
                    && namespace_matches(&namespace, drawing_ns::PIC, b"pic")
                    && matches_local_name(element.name().as_ref(), b"blipFill")
                {
                    blip_fill_depth = None;
                }
                if picture_depth == Some(depth)
                    && namespace_matches(&namespace, drawing_ns::PIC, b"pic")
                    && matches_local_name(element.name().as_ref(), b"pic")
                {
                    picture_depth = None;
                }
                if graphic_data_depth == Some(depth)
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(element.name().as_ref(), b"graphicData")
                {
                    graphic_data_depth = None;
                }
                if graphic_depth == Some(depth)
                    && namespace_matches(&namespace, drawing_ns::A, b"a")
                    && matches_local_name(element.name().as_ref(), b"graphic")
                {
                    graphic_depth = None;
                }
            }
            Event::Eof => {
                return Ok(if ambiguous || picture_count != 1 || blip_count != 1 {
                    (String::new(), None)
                } else {
                    relationship_ids.unwrap_or_default()
                });
            }
            _ => {}
        }
        buffer.clear();
    }
}

fn blip_relationship_ids(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
) -> Result<Option<(String, Option<String>)>> {
    let mut embed_id = None;
    let mut link_id = None;
    for attribute in element.attributes() {
        let attribute = attribute?;
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        if !namespace_matches(&namespace, drawing_ns::R, b"r") {
            continue;
        }
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())?
            .into_owned();
        let duplicate = match local.as_ref() {
            b"embed" => embed_id.replace(value).is_some(),
            b"link" => link_id.replace(value).is_some(),
            _ => false,
        };
        if duplicate {
            return Ok(None);
        }
    }
    Ok(Some((embed_id.unwrap_or_default(), link_id)))
}

fn graphic_data_uri_is_chart(element: &BytesStart<'_>) -> Result<bool> {
    for attribute in element.attributes() {
        let attribute = attribute?;
        if attribute.key.as_ref() == b"uri" {
            return Ok(oxml_core::xml::is_same_ooxml_namespace(
                attribute.value.as_ref(),
                drawing_ns::C,
            ));
        }
    }
    Ok(false)
}

fn graphic_data_uri_is_picture(element: &BytesStart<'_>) -> Result<bool> {
    for attribute in element.attributes() {
        let attribute = attribute?;
        if attribute.key.as_ref() == b"uri" {
            return Ok(oxml_core::xml::is_same_ooxml_namespace(
                attribute.value.as_ref(),
                drawing_ns::PIC,
            ));
        }
    }
    Ok(false)
}

fn graphic_data_uri_is_group(element: &BytesStart<'_>) -> Result<bool> {
    for attribute in element.attributes() {
        let attribute = attribute?;
        if attribute.key.as_ref() == b"uri" {
            return Ok(oxml_core::xml::is_same_ooxml_namespace(
                attribute.value.as_ref(),
                WPG_NS,
            ));
        }
    }
    Ok(false)
}

fn graphic_data_uri_is_canvas(element: &BytesStart<'_>) -> Result<bool> {
    for attribute in element.attributes() {
        let attribute = attribute?;
        if attribute.key.as_ref() == b"uri" {
            return Ok(oxml_core::xml::is_same_ooxml_namespace(
                attribute.value.as_ref(),
                WPC_NS,
            ));
        }
    }
    Ok(false)
}

fn normalize_canvas_group_extents(group: &mut CT_GroupShape, extent_cx: Emu, extent_cy: Emu) {
    let mut child_cx = 0i64;
    let mut child_cy = 0i64;
    if extent_cx.0 <= 0 || extent_cy.0 <= 0 {
        for child in &group.children {
            let xfrm = match child {
                GroupChild::Picture { xfrm, .. } | GroupChild::Shape { xfrm, .. } => xfrm,
                GroupChild::Group(nested) => &nested.xfrm,
            };
            child_cx = child_cx.max(xfrm.off_x.0.saturating_add(xfrm.ext_cx.0));
            child_cy = child_cy.max(xfrm.off_y.0.saturating_add(xfrm.ext_cy.0));
        }
    }
    let cx = if extent_cx.0 > 0 {
        extent_cx.0
    } else {
        child_cx
    };
    let cy = if extent_cy.0 > 0 {
        extent_cy.0
    } else {
        child_cy
    };
    if group.xfrm.ext_cx.0 <= 0 {
        group.xfrm.ext_cx = Emu(cx.max(1));
    }
    if group.xfrm.ext_cy.0 <= 0 {
        group.xfrm.ext_cy = Emu(cy.max(1));
    }
    if group.ch_ext_cx.0 <= 0 {
        group.ch_ext_cx = Emu(cx.max(1));
    }
    if group.ch_ext_cy.0 <= 0 {
        group.ch_ext_cy = Emu(cy.max(1));
    }
    for child in &mut group.children {
        if let GroupChild::Shape { xfrm, shape } = child
            && shape.xfrm.is_none()
            && xfrm.ext_cx.0 <= 0
            && xfrm.ext_cy.0 <= 0
            && shape.preset.as_deref() == Some("rect")
        {
            xfrm.ext_cx = Emu(cx.max(1));
            xfrm.ext_cy = Emu(cy.max(1));
        }
    }
}

fn chart_element_relationship_id(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
) -> Result<Option<String>> {
    for attribute in element.attributes() {
        let attribute = attribute?;
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        if namespace_matches(&namespace, drawing_ns::R, b"r") && local.as_ref() == b"id" {
            return Ok(Some(
                attribute
                    .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())?
                    .into_owned(),
            ));
        }
    }
    Ok(None)
}

fn namespace_matches(namespace: &ResolveResult<'_>, expected: &str, _conventional: &[u8]) -> bool {
    match namespace {
        ResolveResult::Bound(Namespace(uri)) => {
            oxml_core::xml::is_same_ooxml_namespace(uri, expected)
        }
        ResolveResult::Unknown(_) => false,
        ResolveResult::Unbound => false,
    }
}

fn canonical_wp_element(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    expected_local: &[u8],
) -> bool {
    let (namespace, local) = reader.resolver().resolve_element(element.name());
    namespace_matches(&namespace, drawing_ns::WP, b"wp") && local.as_ref() == expected_local
}

/// Project the complete selected text-box body with its inherited namespace scope.
/// Drawing source bytes remain the serializer's authority.
fn text_box_body(
    reader: &mut NsReader<&[u8]>,
    start: &BytesStart<'_>,
    cursor: Option<&crate::document::ControlSourceCursor<'_>>,
    event_start: u64,
    capture: Option<&crate::document::ParseCaptureWork<'_>>,
) -> Result<crate::document::CT_Body> {
    let mut bindings = Vec::new();
    for (prefix, namespace) in reader.resolver().bindings() {
        let prefix = match prefix {
            PrefixDeclaration::Default => "",
            PrefixDeclaration::Named(prefix) => std::str::from_utf8(prefix)?,
        };
        let namespace = quick_xml::escape::unescape(std::str::from_utf8(namespace.as_ref())?)
            .map_err(quick_xml::Error::from)?;
        bindings.push((prefix.to_owned(), namespace.into_owned()));
    }
    let captured = capture_ns_element(reader, start)?;
    let input = cursor.and_then(|cursor| {
        cursor.field_input(
            crate::document::CursorReadPosition::from_slice(reader),
            event_start..reader.buffer_position(),
            &captured,
        )
    });
    let (raw, input) = if let Some(input) = input {
        let (bytes, input) = input.close_namespaces(&captured, &bindings, capture)?;
        (bytes, Some(input))
    } else {
        (
            crate::text::raw_with_external_bindings_and_map(
                &captured, &bindings, None, None, capture,
            )?
            .0,
            None,
        )
    };
    let controls = input.as_ref().map(|input| input.cursor(&raw)).transpose()?;
    let mut parse_context = Some(crate::document::WordParseContext {
        body_lexicals: None,
        namespace_read: None,
        cursor: controls,
        capture,
    });
    let mut body_reader = Reader::from_reader(raw.as_slice());
    let mut buffer = Vec::new();
    let Event::Start(root) = body_reader.read_event_into(&mut buffer)? else {
        return Err(crate::error::OxmlError::InvalidValue(
            "missing text-box body root".into(),
        ));
    };
    let prefixes = crate::numbering::word_prefixes_at(&root, &["w".to_owned()], None)?.into_owned();
    crate::document::CT_Body::from_xml_with_prefixes_and_owner_bindings_until(
        &mut body_reader,
        &prefixes,
        &bindings,
        b"txbxContent",
        parse_context.as_mut(),
    )
}

fn capture_ns_element(reader: &mut NsReader<&[u8]>, start: &BytesStart<'_>) -> Result<Vec<u8>> {
    let mut writer = Writer::new(Vec::new());
    writer.write_event(Event::Start(start.to_owned()))?;
    let tag_name = start.name().as_ref().to_vec();
    let mut depth = 1u32;
    let mut buffer = Vec::new();
    loop {
        let event = reader.read_event_into(&mut buffer)?;
        match event {
            Event::Start(ref element) => {
                if element.name().as_ref() == tag_name {
                    depth += 1;
                }
                writer.write_event(Event::Start(element.to_owned()))?;
            }
            Event::End(ref element) => {
                if element.name().as_ref() == tag_name {
                    depth -= 1;
                }
                writer.write_event(Event::End(element.to_owned()))?;
                if depth == 0 {
                    break;
                }
            }
            Event::Empty(ref element) => {
                writer.write_event(Event::Empty(element.to_owned()))?;
            }
            Event::Text(ref text) => {
                writer.write_event(Event::Text(text.to_owned().into_owned()))?;
            }
            Event::CData(ref text) => {
                writer.write_event(Event::CData(text.to_owned().into_owned()))?;
            }
            Event::Comment(ref text) => {
                writer.write_event(Event::Comment(text.to_owned().into_owned()))?;
            }
            Event::PI(ref text) => {
                writer.write_event(Event::PI(text.to_owned().into_owned()))?;
            }
            Event::Decl(ref declaration) => {
                writer.write_event(Event::Decl(declaration.to_owned().into_owned()))?;
            }
            Event::DocType(ref declaration) => {
                writer.write_event(Event::DocType(declaration.to_owned().into_owned()))?;
            }
            Event::GeneralRef(ref reference) => {
                writer.write_event(Event::GeneralRef(reference.to_owned().into_owned()))?;
            }
            Event::Eof => break,
        }
        buffer.clear();
    }
    Ok(writer.into_inner())
}

#[derive(Clone, Copy)]
struct PictureWriteStyle<'a> {
    properties: Option<&'a oxml_drawing::shape_props::CT_ShapeProperties>,
    allow_overlap: Option<bool>,
    word_payload: Option<DrawingPayload<'a>>,
    svg_relationship: Option<&'a str>,
}

/// Write the `a:graphic` payload shared by inline and anchored drawings.
#[allow(clippy::too_many_arguments)]
fn write_graphic_element<W: std::io::Write>(
    writer: &mut Writer<W>,
    payload: DrawingPayload<'_>,
    cx: Emu,
    cy: Emu,
    name: Option<&str>,
    source_rect: Option<SourceRect>,
    emission: Option<&crate::text::FieldXmlEmission>,
    properties: Option<&oxml_drawing::shape_props::CT_ShapeProperties>,
    svg_relationship: Option<&str>,
) -> Result<()> {
    let mut buf = itoa::Buffer::new();
    let mut graphic = crate::text::FieldXmlStart::new("a:graphic", emission)?;
    graphic.push("xmlns:a", drawing_ns::A)?;
    graphic.write(writer, false)?;

    let mut gd = crate::text::FieldXmlStart::new("a:graphicData", emission)?;
    gd.push(
        "uri",
        match payload {
            DrawingPayload::Picture(_) => drawing_ns::PIC,
            DrawingPayload::Chart(_) => drawing_ns::C,
            DrawingPayload::Word { uri, .. } => uri,
        },
    )?;
    gd.write(writer, false)?;

    if let DrawingPayload::Chart(chart_rel_id) = payload {
        let mut chart = crate::text::FieldXmlStart::new("c:chart", emission)?;
        chart.push("xmlns:c", drawing_ns::C)?;
        chart.push("xmlns:r", drawing_ns::R)?;
        chart.push("r:id", chart_rel_id)?;
        chart.write(writer, true)?;
        writer.write_event(Event::End(BytesEnd::new("a:graphicData")))?;
        writer.write_event(Event::End(BytesEnd::new("a:graphic")))?;
        return Ok(());
    }

    if let DrawingPayload::Word { xml, .. } = payload {
        writer.get_mut().write_all(xml)?;
        writer.write_event(Event::End(BytesEnd::new("a:graphicData")))?;
        writer.write_event(Event::End(BytesEnd::new("a:graphic")))?;
        return Ok(());
    }

    let DrawingPayload::Picture(embed_id) = payload else {
        unreachable!();
    };

    let mut pic = crate::text::FieldXmlStart::new("pic:pic", emission)?;
    pic.push("xmlns:pic", drawing_ns::PIC)?;
    pic.write(writer, false)?;

    // pic:nvPicPr
    crate::text::FieldXmlStart::new("pic:nvPicPr", emission)?.write(writer, false)?;
    let mut cnvpr = crate::text::FieldXmlStart::new("pic:cNvPr", emission)?;
    cnvpr.push("id", "0")?;
    cnvpr.push("name", name.unwrap_or("Picture"))?;
    cnvpr.write(writer, true)?;
    crate::text::FieldXmlStart::new("pic:cNvPicPr", emission)?.write(writer, true)?;
    writer.write_event(Event::End(BytesEnd::new("pic:nvPicPr")))?;

    // pic:blipFill
    crate::text::FieldXmlStart::new("pic:blipFill", emission)?.write(writer, false)?;
    let mut blip = crate::text::FieldXmlStart::new("a:blip", emission)?;
    blip.push("r:embed", embed_id)?;
    blip.write(writer, svg_relationship.is_none())?;
    if let Some(svg_relationship) = svg_relationship {
        crate::text::FieldXmlStart::new("a:extLst", emission)?.write(writer, false)?;
        let mut extension = crate::text::FieldXmlStart::new("a:ext", emission)?;
        extension.push("uri", "{96DAC541-7B7A-43D3-8B79-37D633B846F1}")?;
        extension.write(writer, false)?;
        let mut svg = crate::text::FieldXmlStart::new("asvg:svgBlip", emission)?;
        svg.push(
            "xmlns:asvg",
            "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
        )?;
        svg.push("r:embed", svg_relationship)?;
        svg.write(writer, true)?;
        writer.write_event(Event::End(BytesEnd::new("a:ext")))?;
        writer.write_event(Event::End(BytesEnd::new("a:extLst")))?;
        writer.write_event(Event::End(BytesEnd::new("a:blip")))?;
    }
    if let Some(source_rect) = source_rect {
        let mut rect = crate::text::FieldXmlStart::new("a:srcRect", emission)?;
        rect.push("l", buf.format(source_rect.left))?;
        rect.push("t", buf.format(source_rect.top))?;
        rect.push("r", buf.format(source_rect.right))?;
        rect.push("b", buf.format(source_rect.bottom))?;
        rect.write(writer, true)?;
    }
    crate::text::FieldXmlStart::new("a:stretch", emission)?.write(writer, false)?;
    crate::text::FieldXmlStart::new("a:fillRect", emission)?.write(writer, true)?;
    writer.write_event(Event::End(BytesEnd::new("a:stretch")))?;
    writer.write_event(Event::End(BytesEnd::new("pic:blipFill")))?;

    if let Some(properties) = properties {
        properties
            .write_xml_as(writer, "pic:spPr")
            .map_err(|error| crate::OxmlError::InvalidValue(error.to_string()))?;
    } else {
        // pic:spPr
        crate::text::FieldXmlStart::new("pic:spPr", emission)?.write(writer, false)?;
        crate::text::FieldXmlStart::new("a:xfrm", emission)?.write(writer, false)?;
        let mut off = crate::text::FieldXmlStart::new("a:off", emission)?;
        off.push("x", "0")?;
        off.push("y", "0")?;
        off.write(writer, true)?;
        let mut ext = crate::text::FieldXmlStart::new("a:ext", emission)?;
        ext.push("cx", buf.format(cx.0))?;
        ext.push("cy", buf.format(cy.0))?;
        ext.write(writer, true)?;
        writer.write_event(Event::End(BytesEnd::new("a:xfrm")))?;
        let mut prst = crate::text::FieldXmlStart::new("a:prstGeom", emission)?;
        prst.push("prst", "rect")?;
        prst.write(writer, false)?;
        crate::text::FieldXmlStart::new("a:avLst", emission)?.write(writer, true)?;
        writer.write_event(Event::End(BytesEnd::new("a:prstGeom")))?;
        writer.write_event(Event::End(BytesEnd::new("pic:spPr")))?;
    }

    writer.write_event(Event::End(BytesEnd::new("pic:pic")))?;
    writer.write_event(Event::End(BytesEnd::new("a:graphicData")))?;
    writer.write_event(Event::End(BytesEnd::new("a:graphic")))?;

    Ok(())
}

pub(crate) fn parse_source_rect(element: &BytesStart<'_>) -> Result<SourceRect> {
    let mut rect = SourceRect::default();
    for attribute in element.attributes() {
        let attribute = attribute?;
        let value = std::str::from_utf8(&attribute.value)?.parse()?;
        match attribute.key.as_ref() {
            b"l" => rect.left = value,
            b"t" => rect.top = value,
            b"r" => rect.right = value,
            b"b" => rect.bottom = value,
            _ => {}
        }
    }
    Ok(rect)
}

/// `CT_Drawing` — A drawing element that wraps inline or anchor images.
#[derive(Debug, Clone, PartialEq)]
pub struct CT_Drawing {
    pub inline: Option<CT_Inline>,
    pub anchor: Option<CT_Anchor>,
}

/// Apply the actual Empty-extent attribute action without constructing a drawing.
/// Missing dimensions retain the caller's previous values.
pub(crate) fn read_extent(element: &BytesStart<'_>, cx: &mut Emu, cy: &mut Emu) -> Result<()> {
    for attribute in element.attributes() {
        let attribute = attribute?;
        let key = attribute.key.as_ref();
        let value =
            attribute.decoded_and_normalized_value(XmlVersion::Implicit1_0, element.decoder())?;
        if key == b"cx" {
            *cx = Emu(value.parse()?);
        } else if key == b"cy" {
            *cy = Emu(value.parse()?);
        }
    }
    Ok(())
}

pub(crate) struct AnchorAttributes {
    behind_doc: bool,
    simple_pos: bool,
    layout_in_cell: bool,
    relative_height: u32,
    dist_t: Emu,
    dist_b: Emu,
    dist_l: Emu,
    dist_r: Emu,
}

impl AnchorAttributes {
    pub(crate) fn read(start: &BytesStart<'_>) -> Result<Self> {
        let mut result = Self {
            behind_doc: false,
            simple_pos: false,
            layout_in_cell: false,
            relative_height: 0,
            dist_t: Emu(0),
            dist_b: Emu(0),
            dist_l: Emu(0),
            dist_r: Emu(0),
        };
        for attribute in start.attributes() {
            let attribute = attribute?;
            let value = std::str::from_utf8(&attribute.value)?;
            match attribute.key.as_ref() {
                b"behindDoc" => result.behind_doc = value == "1" || value == "true",
                b"simplePos" => result.simple_pos = value == "1" || value == "true",
                b"layoutInCell" => result.layout_in_cell = value == "1" || value == "true",
                b"relativeHeight" => result.relative_height = value.parse().unwrap_or(0),
                b"distT" => result.dist_t = Emu(value.parse().unwrap_or(0)),
                b"distB" => result.dist_b = Emu(value.parse().unwrap_or(0)),
                b"distL" => result.dist_l = Emu(value.parse().unwrap_or(0)),
                b"distR" => result.dist_r = Emu(value.parse().unwrap_or(0)),
                _ => {}
            }
        }
        Ok(result)
    }
}

fn parse_simple_pos_coords(element: &BytesStart<'_>) -> Result<(Emu, Emu)> {
    let mut x = Emu(0);
    let mut y = Emu(0);
    for attr in element.attributes() {
        let attr = attr?;
        let value = std::str::from_utf8(&attr.value)?;
        match attr.key.as_ref() {
            b"x" => x = Emu(value.trim().parse().unwrap_or(0)),
            b"y" => y = Emu(value.trim().parse().unwrap_or(0)),
            _ => {}
        }
    }
    Ok((x, y))
}

fn parse_wp14_size_rel_pct(
    reader: &mut NsReader<&[u8]>,
    end_local: &[u8],
    pct_local: &[u8],
) -> Result<Option<u32>> {
    let mut inner_buf = Vec::new();
    let mut pct: Option<u32> = None;
    loop {
        match reader.read_event_into(&mut inner_buf) {
            Ok(Event::Start(ref ie)) => {
                let (ins, ilocal) = reader.resolver().resolve_element(ie.name());
                if namespace_matches(&ins, WP14_NS, b"wp14") && ilocal.as_ref() == pct_local {
                    let text = reader
                        .read_text(ie.name())
                        .map(|t| crate::xml_text::decode_escaped(&t))
                        .unwrap_or_default();
                    if let Ok(value) = text.trim().parse::<u32>() {
                        pct = Some(value);
                    }
                }
            }
            Ok(Event::End(ref ie)) if matches_local_name(ie.name().as_ref(), end_local) => {
                break;
            }
            Ok(Event::Eof) => break,
            Err(e) => return Err(e.into()),
            _ => {}
        }
        inner_buf.clear();
    }
    Ok(pct)
}

pub(crate) enum DrawingPositionReference {
    Horizontal(ST_RelativeFromH),
    Vertical(ST_RelativeFromV),
}

impl DrawingPositionReference {
    pub(crate) fn read(start: &BytesStart<'_>, horizontal: bool) -> Result<Option<Self>> {
        let mut selected = None;
        for attribute in start.attributes() {
            let attribute = attribute?;
            if attribute.key.as_ref() == b"relativeFrom" {
                let value = std::str::from_utf8(&attribute.value)?;
                selected = Some(if horizontal {
                    Self::Horizontal(ST_RelativeFromH::from_str(value))
                } else {
                    Self::Vertical(ST_RelativeFromV::from_str(value))
                });
            }
        }
        Ok(selected)
    }
}

/// One actual container event action. Consuming Started actions do not expose
/// their descendants to the container loop.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum DrawingChildAction {
    Extent,
    DocPr,
    SourceRect,
    PositionH,
    PositionV,
    Wrap(WrapType),
    ShapeProperties,
    TextBox,
    Blip,
    Walk,
}

impl DrawingChildAction {
    pub(crate) fn for_name(
        kind: DrawingContainerKind,
        name: &[u8],
        empty: bool,
        doc_pr: bool,
        word_text_box: bool,
    ) -> Self {
        if empty {
            if matches_local_name(name, b"extent") {
                Self::Extent
            } else if doc_pr {
                Self::DocPr
            } else if matches_local_name(name, b"srcRect") {
                Self::SourceRect
            } else if kind == DrawingContainerKind::Anchor {
                wrap_type_of(name).map_or(Self::Walk, Self::Wrap)
            } else {
                Self::Walk
            }
        } else if matches_local_name(name, b"srcRect") {
            Self::SourceRect
        } else if kind == DrawingContainerKind::Anchor {
            if matches_local_name(name, b"positionH") {
                Self::PositionH
            } else if let Some(wrap) = wrap_type_of(name) {
                Self::Wrap(wrap)
            } else if matches_local_name(name, b"positionV") {
                Self::PositionV
            } else if matches_local_name(name, b"spPr") {
                Self::ShapeProperties
            } else if word_text_box {
                Self::TextBox
            } else if matches_local_name(name, b"blip") {
                Self::Blip
            } else if doc_pr {
                Self::DocPr
            } else {
                Self::Walk
            }
        } else if matches_local_name(name, b"spPr") {
            Self::ShapeProperties
        } else if word_text_box {
            Self::TextBox
        } else if matches_local_name(name, b"blip") {
            Self::Blip
        } else if doc_pr {
            Self::DocPr
        } else {
            Self::Walk
        }
    }
}

/// The actual docPr reader decodes every attribute, including ignored ones.
pub(crate) enum DrawingDocPrAttribute<'a> {
    Description(std::borrow::Cow<'a, str>),
    Title(std::borrow::Cow<'a, str>),
    Name(std::borrow::Cow<'a, str>),
    Id(u32),
    Ignored,
}

impl<'a> DrawingDocPrAttribute<'a> {
    pub(crate) fn read(
        attribute: &'a quick_xml::events::attributes::Attribute<'_>,
        decoder: quick_xml::encoding::Decoder,
    ) -> Result<Self> {
        let value = attribute.decoded_and_normalized_value(XmlVersion::Implicit1_0, decoder)?;
        Ok(match attribute.key.as_ref() {
            b"descr" => Self::Description(value),
            b"title" => Self::Title(value),
            b"name" => Self::Name(value),
            b"id" => Self::Id(value.parse()?),
            _ => Self::Ignored,
        })
    }
}

/// Direct nonempty drawing containers selected by the actual drawing reader.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum DrawingContainerKind {
    Inline,
    Anchor,
}
impl DrawingContainerKind {
    pub(crate) fn matches_end(self, name: &[u8]) -> bool {
        matches_local_name(
            name,
            match self {
                Self::Inline => b"inline",
                Self::Anchor => b"anchor",
            },
        )
    }

    pub(crate) fn for_name(name: &[u8], empty: bool) -> Option<Self> {
        if empty {
            None
        } else if matches_local_name(name, b"inline") {
            Some(Self::Inline)
        } else if matches_local_name(name, b"anchor") {
            Some(Self::Anchor)
        } else {
            None
        }
    }
}

#[derive(Clone, Debug, Default)]
pub(crate) struct DrawingSourceMaps {
    pub(crate) inline: Option<std::sync::Arc<crate::document::WordSourceMap>>,
    pub(crate) anchor: Option<std::sync::Arc<crate::document::WordSourceMap>>,
}

impl CT_Drawing {
    /// Stages an authored picture fragment through the qualified drawing writer.
    #[doc(hidden)]
    pub fn apply_authored_picture_style(
        &mut self,
        properties: Option<&oxml_drawing::shape_props::CT_ShapeProperties>,
        allow_overlap: Option<bool>,
        svg_relationship: Option<&str>,
    ) -> Result<()> {
        let style = Some(PictureWriteStyle {
            properties,
            allow_overlap,
            word_payload: None,
            svg_relationship,
        });
        let mut writer = Writer::new(Vec::new());
        if let Some(anchor) = &mut self.anchor {
            anchor.to_xml_in(&mut writer, None, None, style)?;
            anchor.raw_xml = Some(writer.into_inner());
        } else if let Some(inline) = &mut self.inline {
            inline.to_xml_in(&mut writer, None, None, style)?;
            inline.raw_xml = Some(writer.into_inner());
        }
        Ok(())
    }

    /// Wrap a serialized, typed WordprocessingShape or WordprocessingGroup in
    /// this drawing's existing inline or anchor frame.
    #[doc(hidden)]
    pub fn write_authored_word_payload(
        &self,
        writer: &mut Writer<Vec<u8>>,
        group: bool,
        xml: &[u8],
    ) -> Result<()> {
        let style = Some(PictureWriteStyle {
            properties: None,
            allow_overlap: None,
            svg_relationship: None,
            word_payload: Some(DrawingPayload::Word {
                uri: if group { WPG_NS } else { WPS_NS },
                xml,
            }),
        });
        match (&self.anchor, &self.inline) {
            (Some(anchor), None) => anchor.to_xml_in(writer, None, None, style),
            (None, Some(inline)) => inline.to_xml_in(writer, None, None, style),
            _ => Err(crate::OxmlError::InvalidValue(
                "expected one Word drawing frame".into(),
            )),
        }
    }

    pub fn inline(inline: CT_Inline) -> Self {
        CT_Drawing {
            inline: Some(inline),
            anchor: None,
        }
    }

    pub fn anchor(anchor: CT_Anchor) -> Self {
        CT_Drawing {
            inline: None,
            anchor: Some(anchor),
        }
    }

    /// Report whether this drawing carries a modelled payload that the layout
    /// engine actually renders (embedded picture, chart, drawable shape, or
    /// non-empty group). Empty placeholder shapes from unmodelled containers
    /// (such as `<lc:lockedCanvas>` or unembedded `<pic:pic>`) and unrendered
    /// external `link_id` entries return `false` so `<mc:Fallback><w:pict>`
    /// stays active.
    pub fn has_renderable_payload(&self) -> bool {
        let shape_renderable = |s: &CT_Shape| {
            s.solid_fill.is_some()
                || s.fill_color.is_some()
                || s.gradient_fill.is_some()
                || s.pattern_fill.is_some()
                || s.image_fill_embed_id.is_some()
                || s.stroke_color.is_some()
                || s.stroke_color_spec.is_some()
                || !s.text.is_empty()
                || s.text_body.is_some()
        };
        self.inline.as_ref().is_some_and(|d| {
            !d.embed_id.is_empty()
                || d.chart_rel_id.is_some()
                || d.shape.as_ref().is_some_and(shape_renderable)
                || d.group.as_ref().is_some_and(|g| !g.children.is_empty())
        }) || self.anchor.as_ref().is_some_and(|d| {
            !d.embed_id.is_empty()
                || d.chart_rel_id.is_some()
                || d.shape.as_ref().is_some_and(shape_renderable)
                || d.group.as_ref().is_some_and(|g| !g.children.is_empty())
        })
    }

    pub fn from_xml(reader: &mut Reader<&[u8]>) -> Result<Self> {
        let admitted = crate::document::admit_word_reader(
            reader,
            &["w".to_owned()],
            b"drawing",
            Some(crate::namespace::W_NS),
        )?;
        let capture = admitted.body_capture().ok_or_else(|| {
            crate::OxmlError::InvalidValue("Body raw namespace accounting state unavailable".into())
        })?;
        let drawing =
            Self::from_xml_with_prefixes_in(reader, &[], &[], None, None, Some(&capture))?;
        capture.finish()?;
        Ok(drawing)
    }

    #[cfg(test)]
    pub(crate) fn from_xml_with_prefixes(
        reader: &mut Reader<&[u8]>,
        prefixes: &[String],
        ancestor_prefixes: &[String],
    ) -> Result<Self> {
        Self::from_xml_with_prefixes_in(reader, prefixes, ancestor_prefixes, None, None, None)
    }

    pub(crate) fn from_xml_with_prefixes_in(
        reader: &mut Reader<&[u8]>,
        prefixes: &[String],
        ancestor_prefixes: &[String],
        cursor: Option<&crate::document::ControlSourceCursor<'_>>,
        read_output: Option<&mut DrawingSourceMaps>,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> Result<Self> {
        #[cfg(test)]
        FX211_DRAWING_READS.with(|reads| reads.set(reads.get() + 1));
        let mut bindings = namespace_bindings(prefixes);
        // Fragment callers can supply implicit canonical Word semantics.
        // An explicit foreign rebinding removes that canonical prefix and
        // therefore cannot acquire this projection-only namespace closure.
        if prefixes.iter().any(|prefix| prefix == "w")
            && !bindings.iter().any(|(prefix, _)| prefix == "w")
        {
            bindings.push(("w".to_owned(), crate::namespace::W_NS.to_owned()));
        }

        // The drawing wrapper is regenerated, so only its introduced or
        // rebound bindings disappear. Ancestor bindings remain where they were.
        let ancestors = namespace_bindings(ancestor_prefixes);
        let lost_bindings: Vec<_> = bindings
            .iter()
            .filter(|(prefix, namespace)| {
                !ancestors
                    .iter()
                    .any(|(previous_prefix, previous_namespace)| {
                        previous_prefix == prefix && previous_namespace == namespace
                    })
            })
            .cloned()
            .collect();
        let mut retained = DrawingSourceMaps::default();
        let mut inline = None;
        let mut anchor = None;
        let mut buf = Vec::new();

        loop {
            let event_start = reader.buffer_position();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) => {
                    let name = e.name();
                    if DrawingContainerKind::for_name(name.as_ref(), false)
                        == Some(DrawingContainerKind::Inline)
                    {
                        // Capture full raw XML, then re-parse for structured fields
                        let (raw, captured) = if read_output.is_some()
                            && let Some(cursor) = cursor
                        {
                            cursor.capture_element(reader, e, event_start)?
                        } else {
                            (capture_element(reader, e)?, None)
                        };
                        let scoped_raw = crate::text::raw_with_external_bindings_and_map(
                            &raw, &bindings, None, None, capture,
                        )?
                        .0;
                        let mut re_reader = NsReader::from_reader(scoped_raw.as_slice());
                        re_reader.config_mut().trim_text(false);
                        // Skip to the <wp:inline> start
                        let mut rbuf = Vec::new();
                        loop {
                            match re_reader.read_event_into(&mut rbuf) {
                                Ok(Event::Start(ref ie))
                                    if matches_local_name(ie.name().as_ref(), b"inline") =>
                                {
                                    let mut inl =
                                        CT_Inline::from_xml_admitted(&mut re_reader, capture)?;
                                    inl.doc_pr_id = non_visual_drawing_id(&scoped_raw)?;
                                    (inl.embed_id, inl.link_id) =
                                        image_relationship_ids(&scoped_raw)?;
                                    inl.chart_rel_id = chart_relationship_id(&scoped_raw)?;
                                    inl.diagram_data_rel_id =
                                        diagram_relationship_id(&scoped_raw, b"dm")?;
                                    let (stored, map, _) =
                                        crate::text::raw_with_external_bindings_and_map(
                                            &raw,
                                            &lost_bindings,
                                            None,
                                            captured.as_ref().map(|input| {
                                                std::sync::Arc::new(
                                                    input.projection_parts().0.clone(),
                                                )
                                            }),
                                            capture,
                                        )?;
                                    inl.raw_xml = Some(stored);
                                    retained.inline = map;
                                    inline = Some(inl);
                                    break;
                                }
                                Ok(Event::Eof) => break,
                                Err(e) => return Err(e.into()),
                                _ => {}
                            }
                            rbuf.clear();
                        }
                    } else if DrawingContainerKind::for_name(name.as_ref(), false)
                        == Some(DrawingContainerKind::Anchor)
                    {
                        // Capture full raw XML, then re-parse for structured fields
                        let (raw, captured) = if let Some(cursor) = cursor {
                            cursor.capture_element(reader, e, event_start)?
                        } else {
                            (capture_element(reader, e)?, None)
                        };
                        let (scoped_raw, scoped_input) = if let Some(input) = captured.as_ref() {
                            let (bytes, input) =
                                input.close_namespaces(&raw, &bindings, capture)?;
                            (bytes, Some(input))
                        } else {
                            (
                                crate::text::raw_with_external_bindings_and_map(
                                    &raw, &bindings, None, None, capture,
                                )?
                                .0,
                                None,
                            )
                        };
                        let mut re_reader = NsReader::from_reader(scoped_raw.as_slice());
                        re_reader.config_mut().trim_text(false);
                        let mut rbuf = Vec::new();
                        loop {
                            match re_reader.read_event_into(&mut rbuf) {
                                Ok(Event::Start(ref ie))
                                    if matches_local_name(ie.name().as_ref(), b"anchor") =>
                                {
                                    let mut anc = CT_Anchor::from_xml_admitted_in(
                                        &mut re_reader,
                                        ie,
                                        scoped_input
                                            .as_ref()
                                            .map(|input| (input, scoped_raw.as_slice())),
                                        capture,
                                    )?;
                                    anc.doc_pr_id = non_visual_drawing_id(&scoped_raw)?;
                                    (anc.embed_id, anc.link_id) =
                                        image_relationship_ids(&scoped_raw)?;
                                    anc.chart_rel_id = chart_relationship_id(&scoped_raw)?;
                                    anc.diagram_data_rel_id =
                                        diagram_relationship_id(&scoped_raw, b"dm")?;
                                    let (stored, map, _) =
                                        crate::text::raw_with_external_bindings_and_map(
                                            &raw,
                                            &lost_bindings,
                                            None,
                                            read_output.as_ref().and(captured.as_ref()).map(
                                                |input| {
                                                    std::sync::Arc::new(
                                                        input.projection_parts().0.clone(),
                                                    )
                                                },
                                            ),
                                            capture,
                                        )?;
                                    anc.raw_xml = Some(stored);
                                    retained.anchor = map;
                                    // Projection scope excludes only prefixes absent from the
                                    // entire physical owner, including opaque values and text.
                                    // Default bindings and all referenced foreign bindings stay.
                                    let decoded_raw = anc.raw_xml.as_ref().and_then(|raw| {
                                        std::str::from_utf8(raw).ok().and_then(|xml| {
                                            quick_xml::escape::unescape(xml)
                                                .ok()
                                                .map(|xml| xml.into_owned())
                                        })
                                    });
                                    anc.source_namespace_bindings = bindings
                                        .iter()
                                        .filter(|(prefix, _)| {
                                            prefix.is_empty()
                                                || decoded_raw
                                                    .as_ref()
                                                    .is_none_or(|decoded| decoded.contains(prefix))
                                                || anc.raw_xml.as_ref().is_some_and(|raw| {
                                                    raw.windows(prefix.len())
                                                        .any(|bytes| bytes == prefix.as_bytes())
                                                })
                                        })
                                        .cloned()
                                        .collect();
                                    anchor = Some(anc);
                                    break;
                                }
                                Ok(Event::Eof) => break,
                                Err(e) => return Err(e.into()),
                                _ => {}
                            }
                            rbuf.clear();
                        }
                    } else {
                        reader.read_to_end_into(name, &mut Vec::new())?;
                    }
                }
                Ok(Event::End(ref e)) if matches_local_name(e.name().as_ref(), b"drawing") => {
                    break;
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        if let Some(capture) = capture {
            capture.admit_namespace(0)?;
        }
        if let Some(output) = read_output {
            *output = retained;
        }
        Ok(CT_Drawing { inline, anchor })
    }

    pub fn to_xml<W: std::io::Write>(&self, writer: &mut Writer<W>) -> Result<()> {
        self.write_xml_role_in(
            writer,
            crate::text::XmlWriteRole::Publication,
            None,
            None,
            None,
        )
    }

    /// Serialize the actual drawing under an existing Body owner.
    #[doc(hidden)]
    pub fn to_xml_with_body_work(
        &self,
        capture: &crate::document::ParseCaptureWork<'_>,
    ) -> Result<Vec<u8>> {
        let mut writer = Writer::new(Vec::new());
        self.write_xml_role_in(
            &mut writer,
            crate::text::XmlWriteRole::Publication,
            None,
            None,
            Some(capture),
        )?;
        capture.check_refusal()?;
        Ok(writer.into_inner())
    }

    pub(crate) fn write_xml_role_in<W: std::io::Write>(
        &self,
        writer: &mut Writer<W>,
        role: crate::text::XmlWriteRole,
        source_context: Option<&[(&str, &str)]>,
        emission: Option<&crate::text::FieldXmlEmission>,
        capture: Option<&crate::document::ParseCaptureWork<'_>>,
    ) -> Result<()> {
        crate::document::admit_word_model(crate::document::WordOwner::Drawing(self))?;
        let mut root = crate::text::FieldXmlStart::new("w:drawing", emission)?;
        let source = role == crate::text::XmlWriteRole::Source;
        let prefix = if source {
            std::borrow::Cow::Owned(root.qualify(&[], role, source_context)?)
        } else {
            std::borrow::Cow::Borrowed("w")
        };
        root.write(writer, false)?;
        // Raw payloads keep their original consumer. Fresh payloads retain
        // their existing concrete local binding declarations.
        if let Some(inline) = &self.inline {
            inline.to_xml_in(writer, emission, capture, None)?;
        }
        if let Some(anchor) = &self.anchor {
            anchor.to_xml_in(writer, emission, capture, None)?;
        }
        if let Some(emission) = emission {
            emission.write_word_end(writer, &prefix, "drawing")?;
        } else if source {
            writer.write_event(Event::End(BytesEnd::new(format!("{prefix}:drawing"))))?;
        } else {
            writer.write_event(Event::End(BytesEnd::new("w:drawing")))?;
        }
        Ok(())
    }
}

/// Decode only the actually selected unqualified metadata id attribute.
pub(crate) fn drawing_id_value(
    attribute: &quick_xml::events::attributes::Attribute<'_>,
    selected: bool,
    decoder: quick_xml::encoding::Decoder,
) -> Result<Option<u32>> {
    if selected {
        Ok(Some(
            attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, decoder)?
                .parse()?,
        ))
    } else {
        Ok(None)
    }
}

fn non_visual_drawing_id(xml: &[u8]) -> Result<u32> {
    let mut reader = NsReader::from_reader(xml);
    let mut buffer = Vec::new();
    loop {
        let (namespace, event) = reader.read_resolved_event_into(&mut buffer)?;
        match event {
            Event::Start(ref element) | Event::Empty(ref element)
                if namespace_matches(&namespace, drawing_ns::WP, b"wp")
                    && element.local_name().as_ref() == b"docPr" =>
            {
                for attribute in element.attributes() {
                    let attribute = attribute?;
                    let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
                    if let Some(value) = drawing_id_value(
                        &attribute,
                        matches!(namespace, ResolveResult::Unbound) && local.as_ref() == b"id",
                        element.decoder(),
                    )? {
                        return Ok(value);
                    }
                }
                return Err(crate::OxmlError::InvalidValue(
                    "wp:docPr requires an unqualified id attribute".to_owned(),
                ));
            }
            Event::Eof => {
                return Err(crate::OxmlError::MissingElement("wp:docPr".to_owned()));
            }
            _ => {}
        }
        buffer.clear();
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn fx405_drawing_vec_companion_uses_the_original_publication_writer_and_parent() {
        let drawing = CT_Drawing::anchor(CT_Anchor::background("rId1", 120, 60));
        let mut writer = Writer::new(Vec::new());
        drawing.to_xml(&mut writer).unwrap();
        let empty = crate::document::CT_Document::new();
        let parent =
            crate::document::ParseCaptureWork::for_document(&empty, None, None, None, &[]).unwrap();
        let actual = drawing.to_xml_with_body_work(&parent).unwrap();
        assert_eq!(
            actual,
            writer.into_inner(),
            "ordinary typed constants and schema output stay exact"
        );
        parent.check_refusal().unwrap();
        let mut pending = BytesStart::new("w:drawing");
        assert!(
            parent
                .try_push_preescaped_namespace_attribute(
                    &mut pending,
                    "xmlns:w",
                    crate::namespace::W_NS
                )
                .is_err()
        );
        assert_eq!(pending.attributes().count(), 0);
        assert!(
            drawing.to_xml_with_body_work(&parent).is_err(),
            "borrowed output cannot renew or clear a refused parent"
        );
        assert!(parent.finish().is_err());
    }

    #[test]
    fn drawing_container_shared_actions_preserve_anchor_and_decorative_policy() {
        for horizontal in [false, true] {
            let start =
                BytesStart::from_content(r#"position relativeFrom="column" unused="&unknown;""#, 8);
            let value = DrawingPositionReference::read(&start, horizontal)
                .unwrap()
                .unwrap();
            match value {
                DrawingPositionReference::Horizontal(value) => {
                    assert_eq!(value, ST_RelativeFromH::Column)
                }
                DrawingPositionReference::Vertical(value) => {
                    assert_eq!(value, ST_RelativeFromV::Page)
                }
            }
        }
        let anchor = BytesStart::from_content(
            r#"anchor behindDoc="true" relativeHeight="bad" distT="-2" distB="bad""#,
            6,
        );
        let parsed = AnchorAttributes::read(&anchor).unwrap();
        assert!(parsed.behind_doc);
        assert_eq!(parsed.relative_height, 0);
        assert_eq!(parsed.dist_t, Emu(-2));
        assert_eq!(parsed.dist_b, Emu(0));
        let bad = BytesStart::from_content(r#"decorative val="&unknown;""#, 10);
        assert!(DecorativeChildPlan::read(&bad, 2, true, false, true, bad.decoder()).is_err());
        assert!(
            !DecorativeChildPlan::read(&bad, 2, false, false, true, bad.decoder())
                .unwrap()
                .decorative
        );
        assert!(
            !DecorativeChildPlan::read(&bad, 3, true, false, true, bad.decoder())
                .unwrap()
                .admitted
        );
        assert!(
            !DecorativeChildPlan::read(&bad, 2, true, false, false, bad.decoder())
                .unwrap()
                .admitted
        );
    }

    use super::*;

    #[test]
    fn fx211_imported_drawing_retains_only_lost_wrapper_bindings() {
        let ancestor = vec![
            crate::numbering::namespace_binding("w", crate::namespace::W_NS),
            crate::numbering::namespace_binding("wp", drawing_ns::WP),
            crate::numbering::namespace_binding("a", drawing_ns::A),
            crate::numbering::namespace_binding("x", "urn:ancestor"),
        ];
        for owner in ["inline", "anchor"] {
            let raw = format!(
                r#"<wp:{owner}><wp:docPr id="1"/><a:graphic><a:graphicData uri="urn:producer"/></a:graphic></wp:{owner}>"#
            );
            let xml = format!("<w:drawing>{raw}</w:drawing>");
            let mut reader = Reader::from_str(&xml);
            reader.read_event().unwrap();
            let drawing =
                CT_Drawing::from_xml_with_prefixes(&mut reader, &ancestor, &ancestor).unwrap();
            let retained = drawing
                .inline
                .as_ref()
                .and_then(|owner| owner.raw_xml.as_ref())
                .or_else(|| {
                    drawing
                        .anchor
                        .as_ref()
                        .and_then(|owner| owner.raw_xml.as_ref())
                })
                .unwrap();
            assert_eq!(
                retained,
                raw.as_bytes(),
                "unchanged ancestor bindings must preserve exact raw"
            );
            let opaque = r#"<x:payload xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xsi:type="x:Future"><payload value='keep'/></x:payload>"#;
            let raw = format!(
                r#"<wp:{owner}><wp:docPr id="1"/>{opaque}<a:graphic><a:graphicData uri="urn:producer"/></a:graphic></wp:{owner}>"#
            );
            let xml = format!(
                r#"<w:drawing xmlns:wp="{}" xmlns:a="{}" xmlns:x="urn:local" xmlns="urn:default">{raw}</w:drawing>"#,
                drawing_ns::WP,
                drawing_ns::A
            );
            let parent = vec![
                crate::numbering::namespace_binding("w", crate::namespace::W_NS),
                crate::numbering::namespace_binding("wp", "urn:foreign-wp"),
                crate::numbering::namespace_binding("a", "urn:foreign-a"),
                crate::numbering::namespace_binding("x", "urn:ancestor"),
            ];
            let mut reader = Reader::from_str(&xml);
            let Event::Start(start) = reader.read_event().unwrap() else {
                unreachable!()
            };
            let scope = crate::numbering::word_prefixes_at(&start, &parent, None).unwrap();
            let drawing = CT_Drawing::from_xml_with_prefixes(&mut reader, &scope, &parent).unwrap();
            let retained = drawing
                .inline
                .as_ref()
                .and_then(|owner| owner.raw_xml.as_ref())
                .or_else(|| {
                    drawing
                        .anchor
                        .as_ref()
                        .and_then(|owner| owner.raw_xml.as_ref())
                })
                .unwrap();
            let text = std::str::from_utf8(retained).unwrap();
            assert!(text.contains(r#"xmlns:x="urn:local""#));
            assert!(text.contains(r#"xmlns="urn:default""#));
            assert!(text.contains(&format!(r#"xmlns:a="{}""#, drawing_ns::A)));
            assert!(text.contains(&format!(r#"xmlns:wp="{}""#, drawing_ns::WP)));
            assert!(
                retained
                    .windows(opaque.len())
                    .any(|window| window == opaque.as_bytes())
            );
            let mut qualified = quick_xml::reader::NsReader::from_reader(retained.as_slice());
            let mut buffer = Vec::new();
            let mut checked = false;
            loop {
                let (namespace, event) = qualified.read_resolved_event_into(&mut buffer).unwrap();
                match event {
                    Event::Empty(ref node) if node.local_name().as_ref() == b"payload" => {
                        assert!(
                            matches!(namespace,quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref()==b"urn:default")
                        );
                        checked = true;
                    }
                    Event::Eof => break,
                    _ => {}
                }
                buffer.clear();
            }
            assert!(checked);
        }
    }

    #[test]
    fn fx211_choice_parent_scope_excludes_previous_sibling_bindings() {
        let payload = r#"<x:payload><payload value='keep'/></x:payload>"#;
        let raw = format!(
            r#"<wp:inline><wp:docPr id="1"/>{payload}<a:graphic><a:graphicData uri="urn:producer"/></a:graphic></wp:inline>"#
        );
        let alternate = format!(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w="{}" xmlns:wp="{}" xmlns:a="{}" xmlns:x="urn:parent" xmlns="urn:parent-default"><mc:Choice Requires="foreign" xmlns:wp="urn:foreign" xmlns:x="urn:sibling" xmlns="urn:sibling-default"><x:ignored/></mc:Choice><mc:Choice xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="wps"><w:drawing xmlns:x="urn:local" xmlns="urn:local-default">{raw}</w:drawing></mc:Choice></mc:AlternateContent>"#,
            crate::namespace::W_NS,
            drawing_ns::WP,
            drawing_ns::A
        );
        let selected = parse_alternate_content(alternate.as_bytes(), &[]).unwrap();
        let retained = selected.inline.unwrap().raw_xml.unwrap();
        let expected = raw.replacen(
            "<wp:inline>",
            r#"<wp:inline xmlns:x="urn:local" xmlns="urn:local-default">"#,
            1,
        );
        assert_eq!(retained, expected.as_bytes());
        assert_eq!(
            expected.split_once('>').unwrap().1,
            raw.split_once('>').unwrap().1
        );
        assert!(!expected.contains("urn:sibling"));
        assert!(!expected.contains("xmlns:wp"));
        assert!(!expected.contains("xmlns:a"));
    }

    fn parse_drawing(xml: &str) -> CT_Drawing {
        let mut valid_xml = xml.to_owned();
        if !valid_xml.contains("<wp:docPr") {
            let owner = ["<wp:inline", "<wp:anchor"]
                .into_iter()
                .find_map(|start| valid_xml.find(start));
            if let Some(owner) = owner {
                let insertion = valid_xml[owner..].find('>').unwrap() + owner + 1;
                valid_xml.insert_str(
                    insertion,
                    &format!(r#"<wp:docPr xmlns:wp="{}" id="1"/>"#, drawing_ns::WP),
                );
            }
        }
        let mut reader = Reader::from_str(&valid_xml);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();
        let prefixes = loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) if matches_local_name(e.name().as_ref(), b"drawing") => {
                    break crate::numbering::word_prefixes_at(e, &[], None).unwrap();
                }
                _ => {}
            }
            buf.clear();
        };
        CT_Drawing::from_xml_with_prefixes(&mut reader, &prefixes, &[]).unwrap()
    }

    fn parse_inline_direct(xml: &str) -> CT_Inline {
        let mut reader = NsReader::from_str(xml);
        let mut buffer = Vec::new();
        loop {
            match reader.read_event_into(&mut buffer).unwrap() {
                Event::Start(ref element)
                    if matches_local_name(element.name().as_ref(), b"inline") =>
                {
                    return CT_Inline::from_xml(&mut reader).unwrap();
                }
                Event::Eof => panic!("inline start not found"),
                _ => {}
            }
            buffer.clear();
        }
    }

    fn parse_anchor_direct(xml: &str) -> CT_Anchor {
        let mut reader = NsReader::from_str(xml);
        let mut buffer = Vec::new();
        loop {
            match reader.read_event_into(&mut buffer).unwrap() {
                Event::Start(ref element)
                    if matches_local_name(element.name().as_ref(), b"anchor") =>
                {
                    return CT_Anchor::from_xml(&mut reader, element).unwrap();
                }
                Event::Eof => panic!("anchor start not found"),
                _ => {}
            }
            buffer.clear();
        }
    }

    #[test]
    fn picture_and_diagram_projections_use_retained_owner_namespaces() {
        use crate::text::{CT_R, RunContent};

        let picture = format!(
            r#"<wp:{{frame}}><wp:extent cx="12700" cy="12700"/><wp:docPr id="1" name="Picture"/><a:graphic>
                <a:graphicData uri="{pic}"><p:pic><p:blipFill><a:blip r:embed="rId1"/></p:blipFill>
                    <p:spPr><a:ln cap="rnd"><a:bevel/></a:ln>
                        <x:effectLst><a:outerShdw rotWithShape="1"/></x:effectLst>
                        <a:effectLst><a:outerShdw sx="120%" sy="80000" kx="60000"
                            ky="-60000" algn="ctr" rotWithShape="0"/></a:effectLst>
                    </p:spPr>
                </p:pic></a:graphicData></a:graphic></wp:{{frame}}>"#,
            pic = drawing_ns::PIC,
        );
        for frame in ["inline", "anchor"] {
            let raw_owner = picture.replace("{frame}", frame);
            let source = format!(
                r#"<w:r xmlns:w="{w}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:r="{r}" xmlns:p="{p}" xmlns:x="urn:producer">
                    <w:drawing>{raw_owner}</w:drawing></w:r>"#,
                w = crate::namespace::W_NS,
                wp = drawing_ns::WP,
                a = drawing_ns::A,
                r = drawing_ns::R,
                p = drawing_ns::PIC,
            );
            let run = CT_R::from_xml_fragment_checked(source.as_bytes()).unwrap();
            let RunContent::Drawing(drawing) = &run.content[0] else {
                panic!("expected a direct drawing");
            };
            let (style, raw) = if let Some(inline) = &drawing.inline {
                (
                    inline.picture_source_style(&run, None),
                    inline.raw_xml.as_deref(),
                )
            } else {
                let anchor = drawing.anchor.as_ref().unwrap();
                (anchor.picture_source_style(), anchor.raw_xml.as_deref())
            };
            assert_eq!(raw.unwrap(), raw_owner.as_bytes());
            let style = style.unwrap();
            let line = style.line.unwrap();
            assert_eq!(line.cap.as_deref(), Some("rnd"));
            assert_eq!(line.join.as_deref(), Some("bevel"));
            assert_eq!(
                style.shadow_transform,
                PictureShadowTransform {
                    scale_x: 120_000,
                    scale_y: 80_000,
                    skew_x_60k: 60_000,
                    skew_y_60k: -60_000,
                    alignment: oxml_drawing::effect::RectAlignment::Center,
                    rotate_with_shape: false,
                }
            );
        }

        let diagram = format!(
            r#"<wp:inline><wp:docPr id="1" name="Diagram"/><a:graphic><a:graphicData uri="{DGM_NS}">
                <d:relIds rel:dm="rId2" rel:lo="rId3"/>
            </a:graphicData></a:graphic></wp:inline>"#,
        );
        let choice = format!(
            r#"<mc:AlternateContent xmlns:mc="{mc}">
                <mc:Choice Requires="d" xmlns:d="{DGM_NS}" xmlns:rel="{r}">
                    <w:drawing>{diagram}</w:drawing>
                </mc:Choice>
                <mc:Fallback/>
            </mc:AlternateContent>"#,
            mc = crate::namespace::MC_NS,
            r = drawing_ns::R,
        );
        let source = format!(
            r#"<w:r xmlns:w="{w}" xmlns:wp="{wp}" xmlns:a="{a}">{choice}</w:r>"#,
            w = crate::namespace::W_NS,
            wp = drawing_ns::WP,
            a = drawing_ns::A,
        );
        let run = CT_R::from_xml_fragment_checked(source.as_bytes()).unwrap();
        let inline = run.alt_drawings[0].inline.as_ref().unwrap();
        assert_eq!(inline.raw_xml.as_deref(), Some(diagram.as_bytes()));
        assert_eq!(
            inline.diagram_layout_relationship(&run, Some(0)).as_deref(),
            Some("rId3")
        );
        let mut writer = Writer::new(Vec::new());
        run.to_xml(&mut writer).unwrap();
        let emitted = writer.into_inner();
        assert!(
            emitted
                .windows(choice.len())
                .any(|window| window == choice.as_bytes())
        );
    }

    #[test]
    fn round_trip_inline_drawing() {
        let inline = CT_Inline {
            doc_pr_id: 1,
            extent_cx: Emu(914400), // 1 inch
            extent_cy: Emu(457200), // 0.5 inch
            embed_id: "rId5".to_string(),
            link_id: None,
            chart_rel_id: None,
            diagram_data_rel_id: None,
            description: Some("A test image".to_string()),
            title: None,
            decorative: false,
            name: Some("TestPic".to_string()),
            source_rect: Some(SourceRect {
                left: 10_000,
                top: 5_000,
                right: 20_000,
                bottom: 0,
            }),
            raw_xml: None,
            shape: None,
            group: None,
        };

        let drawing = CT_Drawing::inline(inline);

        let mut output = Vec::new();
        let mut writer = Writer::new(&mut output);
        drawing.to_xml(&mut writer).unwrap();
        let xml = String::from_utf8(output).unwrap().replacen(
            "<w:drawing",
            &format!(
                r#"<w:drawing xmlns:r="{}" xmlns:wp="{}""#,
                drawing_ns::R,
                drawing_ns::WP
            ),
            1,
        );

        let parsed = parse_drawing(&xml);
        let inl = parsed.inline.unwrap();
        assert_eq!(inl.extent_cx, Emu(914400));
        assert_eq!(inl.extent_cy, Emu(457200));
        assert_eq!(inl.embed_id, "rId5");
        assert_eq!(
            inl.source_rect,
            Some(SourceRect {
                left: 10_000,
                top: 5_000,
                right: 20_000,
                bottom: 0,
            })
        );

        let expanded = xml.replace(
            r#"<a:srcRect l="10000" t="5000" r="20000" b="0"/>"#,
            r#"<a:srcRect l="10000" t="5000" r="20000" b="0"></a:srcRect>"#,
        );
        assert_eq!(
            parse_drawing(&expanded).inline.unwrap().source_rect,
            inl.source_rect
        );
    }

    #[test]
    fn alternate_content_uses_namespaces_declared_on_its_own_root() {
        let drawing = parse_alternate_content(
            concat!(
                r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
                r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
                r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
                r#"xmlns:shape="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">"#,
                r#"<mc:Choice Requires="shape"><w:drawing><wp:anchor><wp:extent cx="10" cy="20"/>"#,
                r#"<wp:docPr id="7"/></wp:anchor></w:drawing></mc:Choice><mc:Fallback/></mc:AlternateContent>"#,
            )
            .as_bytes(),
            &[],
        )
        .expect("DrawingML choice");

        let anchor = drawing.anchor.expect("anchored drawing");
        assert_eq!(anchor.doc_pr_id, 7);
        assert_eq!(anchor.extent_cx, Emu(10));
        assert_eq!(anchor.extent_cy, Emu(20));
    }

    #[test]
    fn linked_image_relationships_are_retained_for_inline_and_anchor_drawings() {
        let inline = parse_drawing(concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            r#"<wp:inline><wp:extent cx="10" cy="20"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:link="rId7"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
        ));
        assert_eq!(inline.inline.unwrap().link_id.as_deref(), Some("rId7"));

        let anchor = parse_drawing(concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            r#"<wp:anchor><wp:extent cx="10" cy="20"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:link="rId8"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing>"#,
        ));
        assert_eq!(anchor.anchor.unwrap().link_id.as_deref(), Some("rId8"));
    }

    #[test]
    fn linked_image_relationships_require_the_office_relationship_namespace() {
        let foreign = parse_drawing(concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">"#,
            r#"<wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip xmlns:x="urn:producer" x:link="rIdBad"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
        ));
        assert!(foreign.inline.unwrap().link_id.is_none());

        let aliased = parse_drawing(concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">"#,
            r#"<wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip xmlns:q="http://schemas.openxmlformats.org/officeDocument/2006/relationships" q:link="rId9"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
        ));
        assert_eq!(aliased.inline.unwrap().link_id.as_deref(), Some("rId9"));
    }

    #[test]
    fn public_nested_drawing_parsers_do_not_type_unresolved_relationship_attributes() {
        let inline = parse_inline_direct(
            r#"<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:docPr id="9"/><a:blip xmlns:a="urn:a" xmlns:ext="urn:producer" ext:embed="rIdBad" ext:link="rIdBad"/></wp:inline>"#,
        );
        assert_eq!(inline.doc_pr_id, 9);
        assert!(inline.embed_id.is_empty());
        assert!(inline.link_id.is_none());

        let anchor = parse_anchor_direct(
            r#"<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:docPr id="10"/><a:blip xmlns:a="urn:a" xmlns:ext="urn:producer" ext:embed="rIdBad" ext:link="rIdBad"/></wp:anchor>"#,
        );
        assert_eq!(anchor.doc_pr_id, 10);
        assert!(anchor.embed_id.is_empty());
        assert!(anchor.link_id.is_none());
    }

    #[test]
    fn public_nested_drawing_parsers_ignore_foreign_doc_pr_decoys() {
        let inline = parse_inline_direct(concat!(
            r#"<root xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:x="urn:producer">"#,
            r#"<wp:inline><x:docPr id="99"/><wp:docPr id="9"/></wp:inline></root>"#,
        ));
        assert_eq!(inline.doc_pr_id, 9);

        let anchor = parse_anchor_direct(concat!(
            r#"<root xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:x="urn:producer">"#,
            r#"<wp:anchor><x:docPr id="99"/><wp:docPr id="10"/></wp:anchor></root>"#,
        ));
        assert_eq!(anchor.doc_pr_id, 10);
    }

    #[test]
    fn numeric_character_references_decode_in_every_doc_pr_parser() {
        let inline = parse_inline_direct(
            r#"<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:docPr id="&#57;"/></wp:inline>"#,
        );
        assert_eq!(inline.doc_pr_id, 9);

        let anchor = parse_anchor_direct(
            r#"<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:docPr id="&#49;0"/></wp:anchor>"#,
        );
        assert_eq!(anchor.doc_pr_id, 10);

        let wrapped = parse_drawing(concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">"#,
            r#"<wp:inline><wp:docPr id="1&#49;"/></wp:inline></w:drawing>"#,
        ));
        assert_eq!(wrapped.inline.unwrap().doc_pr_id, 11);
    }

    #[test]
    fn relationship_character_references_decode_for_picture_and_chart_payloads() {
        let picture = parse_drawing(concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            r#"<wp:inline><wp:docPr id="1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="r&#73;d7" r:link="rId&#56;"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
        ));
        let picture = picture.inline.expect("inline picture");
        assert_eq!(picture.embed_id, "rId7");
        assert_eq!(picture.link_id.as_deref(), Some("rId8"));

        let chart = parse_drawing(concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            r#"<wp:inline><wp:docPr id="2"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId&#57;"/></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
        ));
        let chart = chart.inline.expect("inline chart");
        assert!(chart.embed_id.is_empty());
        assert_eq!(chart.chart_rel_id.as_deref(), Some("rId9"));
    }

    #[test]
    fn undeclared_conventional_picture_prefixes_do_not_gain_namespace_semantics() {
        let drawing = parse_drawing(concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">"#,
            r#"<wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdBad" r:link="rIdBad"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
        ));
        let inline = drawing.inline.expect("inline drawing");
        assert!(inline.embed_id.is_empty());
        assert!(inline.link_id.is_none());

        let drawing = parse_drawing(concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            r#"<wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdBad"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
        ));
        assert!(drawing.inline.expect("inline drawing").embed_id.is_empty());

        let xml = concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
            r#"<wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdPublic"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
        );
        let mut reader = Reader::from_str(xml);
        let mut buffer = Vec::new();
        loop {
            match reader.read_event_into(&mut buffer).unwrap() {
                Event::Start(element)
                    if matches_local_name(element.name().as_ref(), b"drawing") =>
                {
                    break;
                }
                Event::Eof => panic!("drawing start not found"),
                _ => {}
            }
            buffer.clear();
        }
        let error = CT_Drawing::from_xml(&mut reader).unwrap_err();
        assert!(matches!(error, crate::OxmlError::MissingElement(_)));
    }

    #[test]
    fn picture_relationships_require_the_schema_owned_graphic_payload() {
        let drawing = parse_drawing(concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            r#"<wp:inline><wp:extent cx="10" cy="20"/><a:extLst><a:ext><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdExtension"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></a:ext></a:extLst></wp:inline></w:drawing>"#,
        ));
        assert!(drawing.inline.expect("inline drawing").embed_id.is_empty());

        let drawing = parse_drawing(concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            r#"<wp:inline><a:graphic><a:graphicData uri="urn:producer"><pic:pic><pic:blipFill><a:blip r:embed="rIdWrongPayload"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
        ));
        assert!(drawing.inline.expect("inline drawing").embed_id.is_empty());
    }

    #[test]
    fn ambiguous_picture_payloads_do_not_merge_relationship_facts() {
        let two_pictures = parse_drawing(concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            r#"<wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill></pic:pic><pic:pic><pic:blipFill><a:blip r:link="rId2"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
        ));
        let inline = two_pictures.inline.expect("inline drawing");
        assert!(inline.embed_id.is_empty());
        assert!(inline.link_id.is_none());

        let two_blips = parse_drawing(concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            r#"<wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId1"/><a:blip r:link="rId2"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
        ));
        let inline = two_blips.inline.expect("inline drawing");
        assert!(inline.embed_id.is_empty());
        assert!(inline.link_id.is_none());
    }

    #[test]
    fn shape_bitmap_fills_do_not_become_picture_relationships() {
        let drawing = parse_drawing(concat!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            r#"<wp:anchor><wps:wsp><wps:spPr><a:blipFill><a:blip r:embed="rIdFill"/></a:blipFill></wps:spPr></wps:wsp></wp:anchor></w:drawing>"#,
        ));
        let anchor = drawing.anchor.expect("shape anchor");
        assert!(anchor.shape.is_some());
        assert!(anchor.embed_id.is_empty());
        assert!(anchor.link_id.is_none());
    }

    #[test]
    fn direct_and_selected_drawing_sources_preserve_field_and_literal_whitespace() {
        let body = concat!(
            r#"<wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent><w:p>"#,
            r#"<w:r><w:t xml:space="preserve">  leading  internal  trailing  </w:t></w:r>"#,
            r#"<w:r><w:fldChar w:fldCharType="begin" w:fldLock="1"/></w:r>"#,
            r#"<w:r><w:instrText xml:space="preserve">  SEQ  Figure  </w:instrText></w:r>"#,
            r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t xml:space="preserve">  cached  result  </w:t></w:r>"#,
            r#"<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp>"#,
        );
        for owner in ["inline", "anchor"] {
            let raw = format!(
                r#"<w:drawing xmlns:w="{}" xmlns:wp="{}" xmlns:a="{}" xmlns:wps="{}"><wp:{owner}><wp:extent cx="10" cy="20"/><wp:docPr id="9"/>{body}</wp:{owner}></w:drawing>"#,
                crate::namespace::W_NS,
                drawing_ns::WP,
                drawing_ns::A,
                "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
            );
            let mut reader = Reader::from_str(&raw);
            let mut buffer = Vec::new();
            let Event::Start(root) = reader.read_event_into(&mut buffer).unwrap() else {
                unreachable!()
            };
            let prefixes = crate::numbering::word_prefixes_at(&root, &[], None).unwrap();
            let direct = CT_Drawing::from_xml_with_prefixes(&mut reader, &prefixes, &[]).unwrap();
            let alternate = format!(
                r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:shape="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="shape">{raw}</mc:Choice><mc:Fallback><w:r xmlns:w="{}"><w:t>UNSELECTED</w:t></w:r></mc:Fallback></mc:AlternateContent>"#,
                crate::namespace::W_NS
            );
            let selected = parse_alternate_content(alternate.as_bytes(), &[]).unwrap();
            assert_eq!(direct, selected);
            for drawing in [direct, selected] {
                let mut writer = Writer::new(Vec::new());
                drawing.to_xml(&mut writer).unwrap();
                let saved = String::from_utf8(writer.into_inner()).unwrap();
                assert!(saved.contains(body), "{saved}");
                assert!(!saved.contains("UNSELECTED"));
                if let Some(anchor) = drawing.anchor {
                    assert_eq!((anchor.extent_cx, anchor.extent_cy), (Emu(10), Emu(20)));
                    let shape = anchor.shape.unwrap();
                    assert_eq!(shape.preset.as_deref(), Some("rect"));
                    assert!(shape.text.is_empty(), "parsed body is authoritative");
                    let body = shape.text_body.as_ref().expect("typed shape body");
                    let paragraph = body.paragraphs().next().expect("shape paragraph");
                    assert_eq!(
                        paragraph.text(),
                        "  leading  internal  trailing    cached  result  "
                    );
                    let field = paragraph
                        .runs()
                        .into_iter()
                        .flat_map(|run| &run.content)
                        .find_map(|content| match content {
                            crate::text::RunContent::Field(field) => Some(field),
                            _ => None,
                        })
                        .unwrap();
                    assert_eq!(field.instruction.raw, "SEQ  Figure");
                    assert_eq!(field.cached_result, "  cached  result  ");
                    assert_eq!(field.locked(), Some(true));
                    assert!(
                        std::str::from_utf8(field.source_replacement().unwrap().unwrap().0)
                            .unwrap()
                            .contains("  SEQ  Figure  ")
                    );
                }
            }
        }
    }

    #[test]
    fn ct_anchor_background_constructor() {
        let anchor = CT_Anchor::background("rId1", 7772400, 10058400);
        assert!(anchor.behind_doc);
        assert_eq!(anchor.pos_h_offset, Emu(0));
        assert_eq!(anchor.pos_v_offset, Emu(0));
        assert_eq!(anchor.pos_h_relative_from, ST_RelativeFromH::Page);
        assert_eq!(anchor.pos_v_relative_from, ST_RelativeFromV::Page);
        assert_eq!(anchor.extent_cx, Emu(7772400));
        assert_eq!(anchor.extent_cy, Emu(10058400));
        assert_eq!(anchor.embed_id, "rId1");
        assert_eq!(anchor.relative_height, 0);
    }

    #[test]
    fn ct_anchor_round_trip_xml() {
        let anchor = CT_Anchor::background("rId3", 7772400, 10058400);

        let drawing = CT_Drawing::anchor(anchor);
        let mut output = Vec::new();
        let mut writer = Writer::new(&mut output);
        drawing.to_xml(&mut writer).unwrap();
        let xml = String::from_utf8(output).unwrap().replacen(
            "<w:drawing",
            &format!(
                r#"<w:drawing xmlns:r="{}" xmlns:wp="{}""#,
                drawing_ns::R,
                drawing_ns::WP
            ),
            1,
        );

        let parsed = parse_drawing(&xml);
        assert!(parsed.anchor.is_some());
        let anc = parsed.anchor.unwrap();
        assert!(anc.behind_doc);
        assert_eq!(anc.pos_h_offset, Emu(0));
        assert_eq!(anc.pos_v_offset, Emu(0));
        assert_eq!(anc.pos_h_relative_from, ST_RelativeFromH::Page);
        assert_eq!(anc.pos_v_relative_from, ST_RelativeFromV::Page);
        assert_eq!(anc.extent_cx, Emu(7772400));
        assert_eq!(anc.extent_cy, Emu(10058400));
        assert_eq!(anc.embed_id, "rId3");
    }

    #[test]
    fn ct_drawing_with_anchor_and_inline() {
        // A drawing can have either inline or anchor (not both in practice, but test both paths)
        let inline = CT_Inline::new("rId1", 914400, 457200);
        let d1 = CT_Drawing::inline(inline);
        assert!(d1.inline.is_some());
        assert!(d1.anchor.is_none());

        let anchor = CT_Anchor::background("rId2", 7772400, 10058400);
        let d2 = CT_Drawing::anchor(anchor);
        assert!(d2.inline.is_none());
        assert!(d2.anchor.is_some());
    }

    // F-X015, wrap and alignment model.

    const W_NS_URI: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const WP_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";

    fn parse_anchor(inner: &str) -> CT_Anchor {
        let xml = format!(
            r#"<w:drawing xmlns:w="{W_NS_URI}" xmlns:wp="{WP_NS}"><wp:anchor {inner}</wp:anchor></w:drawing>"#
        );
        let drawing = parse_drawing(&xml);
        drawing.anchor.expect("an anchor")
    }

    const ANCHOR_TAIL: &str = r#"<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>
        <wp:positionV relativeFrom="paragraph"><wp:align>bottom</wp:align></wp:positionV>
        <wp:extent cx="914400" cy="457200"/>"#;

    #[test]
    fn every_wrap_element_parses_to_its_own_mode() {
        let cases = [
            ("wrapNone", WrapType::None),
            ("wrapSquare", WrapType::Square),
            ("wrapTopAndBottom", WrapType::TopAndBottom),
            ("wrapTight", WrapType::Tight),
            ("wrapThrough", WrapType::Through),
        ];

        for (element, expected) in cases {
            // Empty spelling.
            let anchor = parse_anchor(&format!(
                r#"distT="0" distB="0" distL="0" distR="0">{ANCHOR_TAIL}<wp:{element}/>"#
            ));
            assert_eq!(anchor.wrap, expected, "{element} as an empty element");

            // Expanded spelling, with a child subtree we do not model.
            let anchor = parse_anchor(&format!(
                r#"distT="0" distB="0" distL="0" distR="0">{ANCHOR_TAIL}<wp:{element}><wp:wrapPolygon/></wp:{element}>"#
            ));
            assert_eq!(anchor.wrap, expected, "{element} as an expanded element");
        }
    }

    #[test]
    fn anchor_alignments_and_distances_are_read() {
        let anchor = parse_anchor(&format!(
            r#"distT="10" distB="20" distL="30" distR="40">{ANCHOR_TAIL}<wp:wrapSquare/>"#
        ));

        assert_eq!(anchor.dist_t, Emu(10));
        assert_eq!(anchor.dist_b, Emu(20));
        assert_eq!(anchor.dist_l, Emu(30));
        assert_eq!(anchor.dist_r, Emu(40));
        assert_eq!(anchor.pos_h_align, Some(AnchorAlignH::Right));
        assert_eq!(anchor.pos_v_align, Some(AnchorAlignV::Bottom));
    }

    #[test]
    fn an_unknown_alignment_reads_as_no_alignment() {
        // Falling back to the offset beats inventing a position.
        let anchor = parse_anchor(
            r#"distT="0" distB="0" distL="0" distR="0"><wp:positionH relativeFrom="margin"><wp:align>sideways</wp:align></wp:positionH>
            <wp:positionV relativeFrom="paragraph"><wp:posOffset>5000</wp:posOffset></wp:positionV>
            <wp:extent cx="914400" cy="457200"/><wp:wrapSquare/>"#,
        );

        assert_eq!(anchor.pos_h_align, None);
        assert_eq!(anchor.pos_v_align, None);
        assert_eq!(anchor.pos_v_offset, Emu(5000));
    }

    #[test]
    fn an_anchor_round_trips_its_wrap_distances_and_alignments() {
        for wrap in [
            WrapType::None,
            WrapType::Square,
            WrapType::TopAndBottom,
            WrapType::Tight,
            WrapType::Through,
        ] {
            let mut built = CT_Anchor::background("rId7", 914400, 457200);
            built.wrap = wrap;
            built.dist_t = Emu(11);
            built.dist_b = Emu(22);
            built.dist_l = Emu(33);
            built.dist_r = Emu(44);
            built.pos_h_align = Some(AnchorAlignH::Center);
            built.pos_v_align = Some(AnchorAlignV::Top);

            let mut writer = Writer::new(Vec::new());
            built.to_xml(&mut writer).expect("serialises");
            let bytes = writer.into_inner();
            let emitted = String::from_utf8(bytes.clone()).expect("utf8");
            match wrap {
                WrapType::Square => assert!(
                    emitted.contains(r#"<wp:wrapSquare wrapText="bothSides"/>"#),
                    "{emitted}"
                ),
                WrapType::Tight | WrapType::Through => {
                    let wrap_start = format!(
                        r#"<{} wrapText="bothSides"><wp:wrapPolygon edited="0">"#,
                        wrap.element_name()
                    );
                    assert!(emitted.contains(&wrap_start), "{emitted}");
                    assert_eq!(emitted.matches("<wp:lineTo ").count(), 4, "{emitted}");
                    assert!(
                        emitted.find(wrap.element_name()).unwrap()
                            < emitted.find("<wp:docPr").unwrap(),
                        "{emitted}"
                    );
                }
                WrapType::None | WrapType::TopAndBottom => {}
            }
            let xml = format!(
                r#"<w:drawing xmlns:w="{W_NS_URI}" xmlns:wp="{WP_NS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{}</w:drawing>"#,
                emitted
            );

            let parsed = parse_drawing(&xml).anchor.expect("an anchor");

            assert_eq!(parsed.wrap, wrap, "wrap survives");
            assert_eq!(parsed.dist_t, Emu(11));
            assert_eq!(parsed.dist_b, Emu(22));
            assert_eq!(parsed.dist_l, Emu(33));
            assert_eq!(parsed.dist_r, Emu(44));
            assert_eq!(parsed.pos_h_align, Some(AnchorAlignH::Center));
            assert_eq!(parsed.pos_v_align, Some(AnchorAlignV::Top));
        }
    }

    #[test]
    fn a_parsed_anchor_re_emits_its_original_bytes() {
        // The capture path is what keeps an unmodelled subtree intact. This
        // story must not disturb it.
        let xml = format!(
            r#"<w:drawing xmlns:w="{W_NS_URI}" xmlns:wp="{WP_NS}"><wp:anchor distT="5" distB="6" distL="7" distR="8">{ANCHOR_TAIL}<wp:wrapSquare wrapText="bothSides"/><wp:unmodelled foo="bar"/></wp:anchor></w:drawing>"#
        );
        let drawing = parse_drawing(&xml);
        let anchor = drawing.anchor.as_ref().expect("an anchor");
        assert!(anchor.raw_xml.is_some(), "the anchor bytes are captured");

        let mut writer = Writer::new(Vec::new());
        anchor.to_xml(&mut writer).expect("serialises");
        let emitted = String::from_utf8(writer.into_inner()).expect("utf8");
        assert!(
            emitted.contains("wp:unmodelled"),
            "the unmodelled subtree survives, got {emitted}"
        );
        assert!(
            emitted.contains(r#"wrapText="bothSides""#),
            "attributes we do not model survive, got {emitted}"
        );
    }

    // F-157 start-feature stubs. These assertions describe the missing chart
    // relationship payload before the implementation adds its typed seam.

    #[test]
    fn word_chart_drawing_writes_schema_order_and_fixed_prefixes() {
        let inline = CT_Inline::new_chart("rId9", 4_572_000, 2_743_200);
        let mut writer = Writer::new(Vec::new());
        inline.to_xml(&mut writer).expect("serialises");
        let xml = String::from_utf8(writer.into_inner()).expect("utf8");

        assert!(
            xml.contains(r#"<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId9"/>"#),
            "Word chart drawing payload is not implemented: {xml}"
        );
        let positions = [
            "<wp:extent",
            "<wp:docPr",
            "<a:graphic",
            "<a:graphicData",
            "<c:chart",
        ]
        .map(|tag| xml.find(tag).expect("required schema child"));
        assert!(positions.windows(2).all(|pair| pair[0] < pair[1]));

        let anchor = CT_Anchor::new_chart("rId10", 4_572_000, 2_743_200);
        let mut writer = Writer::new(Vec::new());
        anchor
            .to_xml(&mut writer)
            .expect("anchored chart serialises");
        let xml = String::from_utf8(writer.into_inner()).expect("utf8");
        assert!(xml.contains(r#"<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId10"/>"#));

        let mut ambiguous = CT_Inline::new("rId1", 100, 100);
        ambiguous.chart_rel_id = Some("rId2".to_owned());
        let mut writer = Writer::new(Vec::new());
        assert!(ambiguous.to_xml(&mut writer).is_err());
        assert!(writer.into_inner().is_empty());

        let mut ambiguous = CT_Anchor::new_chart("rId2", 100, 100);
        ambiguous.embed_id = "rId1".to_owned();
        let mut writer = Writer::new(Vec::new());
        assert!(ambiguous.to_xml(&mut writer).is_err());
        assert!(writer.into_inner().is_empty());
    }

    #[test]
    fn opened_chart_drawing_preserves_unmodelled_xml() {
        let xml = format!(
            r#"<w:drawing xmlns:w="{W_NS_URI}" xmlns:wp="{WP_NS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><wp:inline><wp:extent cx="4572000" cy="2743200"/><wp:docPr id="1" name="Chart 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId4"/><x:producer xmlns:x="urn:producer" keep="yes"/></a:graphicData></a:graphic></wp:inline></w:drawing>"#
        );
        let drawing = parse_drawing(&xml);
        let inline = drawing.inline.expect("inline chart");

        assert_eq!(inline.chart_rel_id.as_deref(), Some("rId4"));
        let mut writer = Writer::new(Vec::new());
        inline.to_xml(&mut writer).expect("raw chart re-emits");
        assert_eq!(writer.into_inner(), inline.raw_xml.expect("captured bytes"));

        let picture_uri = xml.replace(drawing_ns::C, drawing_ns::PIC);
        let parsed = parse_drawing(&picture_uri).inline.expect("inline drawing");
        assert_eq!(
            parsed.chart_rel_id, None,
            "c:chart is typed only inside ChartML graphicData"
        );

        let aliased = format!(
            r#"<w:drawing xmlns:w="{W_NS_URI}" xmlns:wp="{WP_NS}" xmlns:a="{}"><wp:inline><wp:extent cx="1" cy="1"/><a:graphic><a:graphicData uri="{}"><q:chart xmlns:q="{}" xmlns:rel="{}" rel:id="rId8"/></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
            drawing_ns::A,
            drawing_ns::C,
            drawing_ns::C,
            drawing_ns::R,
        );
        assert_eq!(
            parse_drawing(&aliased)
                .inline
                .expect("aliased inline chart")
                .chart_rel_id
                .as_deref(),
            Some("rId8")
        );

        let foreign = aliased
            .replace(
                &format!(r#"xmlns:q="{}""#, drawing_ns::C),
                r#"xmlns:q="urn:foreign""#,
            )
            .replace(
                &format!(r#"xmlns:rel="{}""#, drawing_ns::R),
                r#"xmlns:rel="urn:foreign-rel""#,
            );
        assert_eq!(
            parse_drawing(&foreign)
                .inline
                .expect("foreign inline drawing")
                .chart_rel_id,
            None
        );

        let empty_container = format!(
            r#"<w:drawing xmlns:w="{W_NS_URI}" xmlns:wp="{WP_NS}" xmlns:a="{}"><wp:inline><wp:extent cx="1" cy="1"/><a:graphic><a:graphicData uri="{}"/><q:chart xmlns:q="{}" xmlns:rel="{}" rel:id="rId8"/></a:graphic></wp:inline></w:drawing>"#,
            drawing_ns::A,
            drawing_ns::C,
            drawing_ns::C,
            drawing_ns::R,
        );
        assert_eq!(
            parse_drawing(&empty_container)
                .inline
                .expect("empty chart container")
                .chart_rel_id,
            None
        );

        let nested = aliased
            .replace("<q:chart", "<x:wrapper xmlns:x=\"urn:producer\"><q:chart")
            .replace("/></a:graphicData>", "/></x:wrapper></a:graphicData>");
        assert_eq!(
            parse_drawing(&nested)
                .inline
                .expect("nested chart lookalike")
                .chart_rel_id,
            None
        );
    }
    #[test]
    fn fx201_picture_effects_use_qualified_source_chain_and_keep_physical_xml() {
        let raw = br#"<q:anchor><g:graphic><g:graphicData><p:pic><p:blipFill><g:blip><g:alphaModFix amt="50000"/></g:blip></p:blipFill><p:spPr><g:xfrm rot="1800000"/></p:spPr></p:pic></g:graphicData></g:graphic></q:anchor>"#.to_vec();
        let mut anchor = CT_Anchor::background("rId0", 127000, 127000);
        anchor.raw_xml = Some(raw.clone());
        anchor.source_namespace_bindings = vec![
            ("q".into(), drawing_ns::WP.into()),
            ("g".into(), drawing_ns::A.into()),
            (
                "p".into(),
                "http://schemas.openxmlformats.org/drawingml/2006/picture".into(),
            ),
        ];
        assert_eq!(anchor.picture_effects(), Some((0.5, 30.0)));
        assert_eq!(anchor.raw_xml.as_ref(), Some(&raw));
        let parse_raw = String::from_utf8(raw.clone())
            .unwrap()
            .replace("<q:anchor>", "<q:anchor><q:docPr id=\"5\"/>");
        let declaration = format!(
            "<w:drawing xmlns:w=\"{}\" xmlns:q=\"{}\" xmlns:g=\"{}\" xmlns:p=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"{}>{}</w:drawing>",
            crate::namespace::W_NS,
            drawing_ns::WP,
            drawing_ns::A,
            " xmlns:unused=\"urn:unused\"",
            parse_raw
        );
        let parsed = parse_drawing(&declaration);
        let without_unused =
            parse_drawing(&declaration.replace(" xmlns:unused=\"urn:unused\"", ""));
        assert_eq!(parsed, without_unused);
        let parsed_anchor = parsed.anchor.as_ref().unwrap();
        let expected = parse_raw.replace("<q:anchor>", &format!(r#"<q:anchor xmlns:q="{}" xmlns:g="{}" xmlns:p="http://schemas.openxmlformats.org/drawingml/2006/picture">"#, drawing_ns::WP, drawing_ns::A));
        assert_eq!(parsed_anchor.raw_xml.as_deref(), Some(expected.as_bytes()));
        assert!(!expected.contains("xmlns:unused"));
        assert_eq!(
            expected.split_once('>').unwrap().1,
            parse_raw.split_once('>').unwrap().1
        );
        assert_eq!(parsed_anchor.picture_effects(), Some((0.5, 30.0)));
        assert!(
            !parsed_anchor
                .source_namespace_bindings
                .iter()
                .any(|(prefix, _)| prefix == "unused")
        );
        let foreign_binding = parse_drawing(&declaration.replace(drawing_ns::A, "urn:foreign"));
        assert_ne!(parsed, foreign_binding);
        assert_eq!(
            foreign_binding.anchor.as_ref().unwrap().picture_effects(),
            None
        );
        assert_eq!(
            foreign_binding.anchor.as_ref().unwrap().raw_xml.as_deref(),
            Some(parse_raw.replace("<q:anchor>", &format!(r#"<q:anchor xmlns:q="{}" xmlns:g="urn:foreign" xmlns:p="http://schemas.openxmlformats.org/drawingml/2006/picture">"#, drawing_ns::WP)).as_bytes())
        );
        let opaque_value = declaration.replace("<q:anchor>", "<q:anchor opaque=\"unused:fact\">");
        let opaque = parse_drawing(&opaque_value);
        assert!(
            opaque
                .anchor
                .as_ref()
                .unwrap()
                .source_namespace_bindings
                .iter()
                .any(|(prefix, uri)| prefix == "unused" && uri == "urn:unused")
        );
        let entity_value =
            declaration.replace("<q:anchor>", "<q:anchor opaque=\"un&#117;sed:fact\">");
        let entity_owner = parse_drawing(&entity_value);
        assert!(
            entity_owner
                .anchor
                .as_ref()
                .unwrap()
                .source_namespace_bindings
                .iter()
                .any(|(prefix, uri)| prefix == "unused" && uri == "urn:unused")
        );
        assert_ne!(
            entity_owner,
            parse_drawing(&entity_value.replace("urn:unused", "urn:foreign-used"))
        );
        let mut entity_saved = Writer::new(Vec::new());
        entity_owner.to_xml(&mut entity_saved).unwrap();
        assert!(
            String::from_utf8(entity_saved.into_inner())
                .unwrap()
                .contains("opaque=\"un&#117;sed:fact\"")
        );
        let mut saved = Writer::new(Vec::new());
        opaque.to_xml(&mut saved).unwrap();
        assert!(
            String::from_utf8(saved.into_inner())
                .unwrap()
                .contains("opaque=\"unused:fact\"")
        );
        let foreign = String::from_utf8(raw.clone())
            .unwrap()
            .replace("<g:alphaModFix", "<f:alphaModFix xmlns:f=\"urn:foreign\"")
            .replace("<g:xfrm", "<f:xfrm xmlns:f=\"urn:foreign\"");
        anchor.raw_xml = Some(foreign.as_bytes().to_vec());
        assert_eq!(anchor.picture_effects(), None);
        assert_eq!(anchor.raw_xml.as_deref(), Some(foreign.as_bytes()));
        anchor.raw_xml = Some(
            String::from_utf8(raw.clone())
                .unwrap()
                .replace("amt=\"50000\"", "amt=\"100001\"")
                .into_bytes(),
        );
        assert_eq!(anchor.picture_effects(), None);
        anchor.raw_xml = Some(
            String::from_utf8(raw)
                .unwrap()
                .replace(
                    "<g:alphaModFix amt=\"50000\"/>",
                    "<g:alphaModFix amt=\"50000\"/><g:alphaModFix amt=\"50000\"/>",
                )
                .into_bytes(),
        );
        assert_eq!(anchor.picture_effects(), None);
    }
    #[test]
    fn fx202_decorative_marker_decodes_owned_entities_and_preserves_foreign_source() {
        let mut inline = CT_Inline::new("rId1", 1000, 2000);
        inline.title = Some("literal title".into());
        inline.decorative = true;
        let mut writer = Writer::new(Vec::new());
        CT_Drawing::inline(inline).to_xml(&mut writer).unwrap();
        let xml = String::from_utf8(writer.into_inner()).unwrap();
        let xml = xml.replace("<w:drawing>",&format!(r#"<w:drawing xmlns:w="{}" xmlns:wp="{}" xmlns:a="{}" xmlns:pic="{}" xmlns:r="{}">"#,
            crate::namespace::W_NS,drawing_ns::WP,drawing_ns::A,drawing_ns::PIC,drawing_ns::R));
        let source = xml
            .replace("{C183D7F6", "&#123;C183D7F6")
            .replace("val=\"1\"", "val=\"&#49;\"");
        assert_ne!(source, xml);
        for source in [
            source.clone(),
            source
                .replace("adec:", "marker:")
                .replace("xmlns:adec=", "xmlns:marker="),
        ] {
            let parsed = parse_drawing(&source).inline.unwrap();
            assert!(parsed.decorative);
            assert_eq!(parsed.title.as_deref(), Some("literal title"));
            let mut out = Writer::new(Vec::new());
            parsed.to_xml(&mut out).unwrap();
            let emitted = out.into_inner();
            let begin = source.find("<wp:inline").unwrap();
            let end = source.find("</wp:inline>").unwrap() + "</wp:inline>".len();
            let original = &source[begin..end];
            let expected = original.replacen(
                '>',
                &format!(
                    r#" xmlns:wp="{}" xmlns:r="{}">"#,
                    drawing_ns::WP,
                    drawing_ns::R
                ),
                1,
            );
            assert_eq!(emitted, expected.as_bytes());
            assert_eq!(
                expected.split_once('>').unwrap().1,
                original.split_once('>').unwrap().1
            );
        }
        let foreign = source.replace(DECORATIVE_NAMESPACE, "urn:foreign-decorative");
        let parsed = parse_drawing(&foreign).inline.unwrap();
        assert!(!parsed.decorative);
        let mut out = Writer::new(Vec::new());
        parsed.to_xml(&mut out).unwrap();
        let begin = foreign.find("<wp:inline").unwrap();
        let end = foreign.find("</wp:inline>").unwrap() + "</wp:inline>".len();
        let original = &foreign[begin..end];
        let expected = original.replacen(
            '>',
            &format!(
                r#" xmlns:wp="{}" xmlns:r="{}">"#,
                drawing_ns::WP,
                drawing_ns::R
            ),
            1,
        );
        assert_eq!(out.into_inner(), expected.as_bytes());
        let wrong_uri = source.replace("C183D7F6", "C183D7F7");
        assert!(!parse_drawing(&wrong_uri).inline.unwrap().decorative);
        let nested = source
            .replace("<a:ext uri=", "<a:opaque><a:ext uri=")
            .replace("</a:ext>", "</a:ext></a:opaque>");
        assert!(!parse_drawing(&nested).inline.unwrap().decorative);
    }

    #[test]
    fn fx486_shape_blip_fill_parses_embed_and_src_rect_and_preserves_xml() {
        let body = concat!(
            r#"<wps:wsp><wps:spPr>"#,
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#,
            r#"<a:blipFill dpi="0" rotWithShape="1">"#,
            r#"<a:blip r:embed="rId7"><a:extLst><a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}"/></a:extLst></a:blip>"#,
            r#"<a:srcRect l="25000" t="10000" r="15000" b="5000"/>"#,
            r#"<a:stretch><a:fillRect/></a:stretch></a:blipFill>"#,
            r#"<a:ln w="12700"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:ln>"#,
            r#"</wps:spPr></wps:wsp>"#,
        );
        for owner in ["anchor", "inline"] {
            let xml = format!(
                r#"<w:drawing xmlns:w="{}" xmlns:wp="{}" xmlns:a="{}" xmlns:wps="{}" xmlns:r="{}"><wp:{owner}><wp:extent cx="1828800" cy="914400"/><wp:docPr id="1" name="PicShape"/>{body}</wp:{owner}></w:drawing>"#,
                crate::namespace::W_NS,
                drawing_ns::WP,
                drawing_ns::A,
                "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
                drawing_ns::R,
            );
            let parsed = parse_drawing(&xml);
            let (embed_id, shape) = if owner == "anchor" {
                let anchor = parsed.anchor.as_ref().expect("anchor");
                (
                    anchor.embed_id.as_str(),
                    anchor.shape.as_ref().expect("shape"),
                )
            } else {
                let inline = parsed.inline.as_ref().expect("inline");
                (
                    inline.embed_id.as_str(),
                    inline.shape.as_ref().expect("shape"),
                )
            };
            assert!(
                embed_id.is_empty(),
                "{owner}: picture embed_id must stay empty"
            );
            assert_eq!(shape.preset.as_deref(), Some("rect"));
            assert_eq!(shape.image_fill_embed_id.as_deref(), Some("rId7"));
            assert_eq!(
                shape.image_fill_source_rect,
                Some(SourceRect {
                    left: 25_000,
                    top: 10_000,
                    right: 15_000,
                    bottom: 5_000,
                })
            );
            assert_eq!(shape.stroke_color.as_deref(), Some("112233"));
            assert_eq!(shape.stroke_width_emu, Some(12_700));
            assert_eq!(shape.solid_fill, None);

            // Serialization must preserve raw XML unchanged.
            let mut out = Writer::new(Vec::new());
            parsed.to_xml(&mut out).unwrap();
            let written = String::from_utf8(out.into_inner()).unwrap();
            assert!(written.contains(r#"r:embed="rId7""#));
            assert!(written.contains(r#"l="25000""#));
        }

        // Custom relationship namespace prefix succeeds; foreign namespace prefix is ignored.
        let custom_prefix = format!(
            r#"<w:drawing xmlns:w="{}" xmlns:wp="{}" xmlns:a="{}" xmlns:wps="{}" xmlns:q="{}"><wp:anchor><wp:extent cx="100" cy="100"/><wps:wsp><wps:spPr><a:prstGeom prst="rect"/><a:blipFill><a:blip q:embed="rIdCustom"/></a:blipFill></wps:spPr></wps:wsp></wp:anchor></w:drawing>"#,
            crate::namespace::W_NS,
            drawing_ns::WP,
            drawing_ns::A,
            "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
            drawing_ns::R,
        );
        assert_eq!(
            parse_drawing(&custom_prefix)
                .anchor
                .unwrap()
                .shape
                .unwrap()
                .image_fill_embed_id
                .as_deref(),
            Some("rIdCustom")
        );

        let foreign_prefix = custom_prefix.replace(drawing_ns::R, "urn:foreign-rel");
        assert_eq!(
            parse_drawing(&foreign_prefix)
                .anchor
                .unwrap()
                .shape
                .unwrap()
                .image_fill_embed_id,
            None
        );

        // Nested a:blipFill inside a:ln or a:extLst must not become a shape fill.
        let nested_in_ln = format!(
            r#"<w:drawing xmlns:w="{}" xmlns:wp="{}" xmlns:a="{}" xmlns:wps="{}" xmlns:r="{}"><wp:anchor><wp:extent cx="100" cy="100"/><wps:wsp><wps:spPr><a:prstGeom prst="rect"/><a:ln><a:blipFill><a:blip r:embed="rIdLn"/></a:blipFill></a:ln><a:extLst><a:ext uri="u"><a:blipFill><a:blip r:embed="rIdExt"/></a:blipFill></a:ext></a:extLst></wps:spPr></wps:wsp></wp:anchor></w:drawing>"#,
            crate::namespace::W_NS,
            drawing_ns::WP,
            drawing_ns::A,
            "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
            drawing_ns::R,
        );
        assert_eq!(
            parse_drawing(&nested_in_ln)
                .anchor
                .unwrap()
                .shape
                .unwrap()
                .image_fill_embed_id,
            None
        );

        // Non-WPS spPr (pic:spPr on linked-only picture or foreign x:spPr) must never bind blipFill.
        let pic_sp_pr = format!(
            r#"<w:drawing xmlns:w="{}" xmlns:wp="{}" xmlns:a="{}" xmlns:pic="{}" xmlns:r="{}"><wp:anchor><wp:extent cx="100" cy="100"/><a:graphic><a:graphicData uri="{}"><pic:pic><pic:blipFill><a:blip r:link="rIdLink"/></pic:blipFill><pic:spPr><a:prstGeom prst="rect"/><a:blipFill><a:blip r:embed="rIdLeak"/></a:blipFill></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing>"#,
            crate::namespace::W_NS,
            drawing_ns::WP,
            drawing_ns::A,
            drawing_ns::PIC,
            drawing_ns::R,
            drawing_ns::PIC,
        );
        let parsed_pic = parse_drawing(&pic_sp_pr).anchor.unwrap();
        assert!(parsed_pic.embed_id.is_empty());
        assert_eq!(parsed_pic.shape.and_then(|s| s.image_fill_embed_id), None);

        let foreign_sp_pr = format!(
            r#"<w:drawing xmlns:w="{}" xmlns:wp="{}" xmlns:a="{}" xmlns:x="urn:foreign-sppr" xmlns:r="{}"><wp:anchor><wp:extent cx="100" cy="100"/><x:spPr><a:prstGeom prst="rect"/><a:blipFill><a:blip r:embed="rIdForeign"/></a:blipFill></x:spPr></wp:anchor></w:drawing>"#,
            crate::namespace::W_NS,
            drawing_ns::WP,
            drawing_ns::A,
            drawing_ns::R,
        );
        assert_eq!(
            parse_drawing(&foreign_sp_pr)
                .anchor
                .unwrap()
                .shape
                .and_then(|s| s.image_fill_embed_id),
            None
        );

        // a:srcRect with an xmlns declaration parses cleanly; non-integer percentage degrades to None without failing parse.
        let src_rect_with_xmlns = format!(
            r#"<w:drawing xmlns:w="{}" xmlns:wp="{}" xmlns:a="{}" xmlns:wps="{}" xmlns:r="{}"><wp:anchor><wp:extent cx="100" cy="100"/><wps:wsp><wps:spPr><a:prstGeom prst="rect"/><a:blipFill><a:blip r:embed="rIdXmlns"/><a:srcRect xmlns:a="{}" l="25000"/></a:blipFill></wps:spPr></wps:wsp></wp:anchor></w:drawing>"#,
            crate::namespace::W_NS,
            drawing_ns::WP,
            drawing_ns::A,
            WPS_NS,
            drawing_ns::R,
            drawing_ns::A,
        );
        let parsed_xmlns = parse_drawing(&src_rect_with_xmlns)
            .anchor
            .unwrap()
            .shape
            .unwrap();
        assert_eq!(
            parsed_xmlns.image_fill_embed_id.as_deref(),
            Some("rIdXmlns")
        );
        assert_eq!(
            parsed_xmlns.image_fill_source_rect,
            Some(SourceRect {
                left: 25_000,
                top: 0,
                right: 0,
                bottom: 0,
            })
        );

        let src_rect_percent = src_rect_with_xmlns.replace(r#"l="25000""#, r#"l="25%""#);
        let parsed_percent = parse_drawing(&src_rect_percent)
            .anchor
            .unwrap()
            .shape
            .unwrap();
        assert_eq!(
            parsed_percent.image_fill_embed_id.as_deref(),
            Some("rIdXmlns")
        );
        assert_eq!(parsed_percent.image_fill_source_rect, None);
    }

    #[test]
    fn fx502_wpg_group_shapes_parse_pictures_shapes_and_nested_groups_without_leaking() {
        let group_body = format!(
            concat!(
                r#"<a:graphic><a:graphicData uri="{wpg}">"#,
                r#"<wpg:wgp>"#,
                r#"<wpg:cNvGrpSpPr/>"#,
                r#"<wpg:grpSpPr><a:xfrm rot="5400000" flipH="1"><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/><a:chOff x="100" y="200"/><a:chExt cx="1828800" cy="914400"/></a:xfrm></wpg:grpSpPr>"#,
                r#"<pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="Img1"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdPic1"/><a:srcRect l="10000" t="0" r="0" b="0"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="100" y="200"/><a:ext cx="914400" cy="457200"/></a:xfrm></pic:spPr></pic:pic>"#,
                r#"<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="1014500" y="200"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="112233"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="445566"/></a:solidFill></a:ln></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>GRPBOX</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:extLst><a:ext uri="urn:ext"><w:txbxContent><w:p><w:r><w:t>EXTLEAK</w:t></w:r></w:p></w:txbxContent></a:ext></wps:extLst></wps:wsp>"#,
                r#"<wpg:grpSp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="100" y="657200"/><a:ext cx="914400" cy="457200"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="457200"/></a:xfrm></wpg:grpSpPr><pic:pic><pic:blipFill><a:blip r:embed="rIdNested"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm></pic:spPr></pic:pic></wpg:grpSp>"#,
                r#"</wpg:wgp></a:graphicData></a:graphic>"#,
            ),
            wpg = WPG_NS
        );

        let anchor_xml = format!(
            r#"<w:drawing xmlns:w="{w}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:pic="{pic}" xmlns:wps="{wps}" xmlns:wpg="{wpg}" xmlns:r="{r}"><wp:anchor><wp:extent cx="1828800" cy="914400"/><wp:docPr id="1" name="Group1"/>{group_body}</wp:anchor></w:drawing>"#,
            w = crate::namespace::W_NS,
            wp = drawing_ns::WP,
            a = drawing_ns::A,
            pic = drawing_ns::PIC,
            wps = WPS_NS,
            wpg = WPG_NS,
            r = drawing_ns::R,
        );
        let parsed_anchor_drawing = parse_drawing(&anchor_xml);
        let parsed_anchor = parsed_anchor_drawing.anchor.as_ref().unwrap();
        assert!(parsed_anchor.embed_id.is_empty());
        assert!(parsed_anchor.shape.is_none());
        let grp = parsed_anchor.group.as_ref().expect("parsed anchor wpg:wgp");
        assert_eq!(grp.xfrm.rot_60k, 5_400_000);
        assert!(grp.xfrm.flip_h);
        assert_eq!(grp.ch_off_x, Emu(100));
        assert_eq!(grp.ch_off_y, Emu(200));
        assert_eq!(grp.ch_ext_cx, Emu(1_828_800));
        assert_eq!(grp.children.len(), 3);
        match &grp.children[0] {
            GroupChild::Picture {
                embed_id,
                source_rect,
                xfrm,
                ..
            } => {
                assert_eq!(embed_id, "rIdPic1");
                assert_eq!(xfrm.ext_cx, Emu(914_400));
                assert_eq!(
                    *source_rect,
                    Some(SourceRect {
                        left: 10_000,
                        top: 0,
                        right: 0,
                        bottom: 0,
                    })
                );
            }
            other => panic!("expected Picture child, got {other:?}"),
        }
        match &grp.children[1] {
            GroupChild::Shape { shape, xfrm } => {
                assert_eq!(xfrm.off_x, Emu(1_014_500));
                assert_eq!(shape.preset.as_deref(), Some("rect"));
                assert_eq!(shape.solid_fill.as_deref(), Some("112233"));
                assert_eq!(shape.stroke_color.as_deref(), Some("445566"));
                let body = shape.text_body.as_ref().expect("direct wps:txbx body");
                let text: String = body.paragraphs().map(|p| p.text()).collect();
                assert_eq!(
                    text, "GRPBOX",
                    "extLst w:txbxContent must not overwrite direct wps:txbx"
                );
            }
            other => panic!("expected Shape child, got {other:?}"),
        }
        match &grp.children[2] {
            GroupChild::Group(nested) => {
                assert_eq!(nested.children.len(), 1);
                assert!(matches!(
                    &nested.children[0],
                    GroupChild::Picture { embed_id, .. } if embed_id == "rIdNested"
                ));
            }
            other => panic!("expected nested wpg:grpSp child, got {other:?}"),
        }
        // Round-trip serialization preserves raw <wpg:wgp> XML verbatim (D7).
        let mut round_trip = Vec::new();
        let mut writer = Writer::new(&mut round_trip);
        parsed_anchor_drawing.to_xml(&mut writer).unwrap();
        let serialized = String::from_utf8(round_trip).unwrap();
        assert!(serialized.contains("<wpg:wgp>"));
        assert!(serialized.contains("<wpg:grpSp>"));
        assert!(serialized.contains("rIdNested"));

        let inline_xml = format!(
            r#"<w:drawing xmlns:w="{w}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:pic="{pic}" xmlns:wps="{wps}" xmlns:wpg="{wpg}" xmlns:r="{r}"><wp:inline><wp:extent cx="1828800" cy="914400"/><wp:docPr id="2" name="InlineGroup"/>{group_body}</wp:inline></w:drawing>"#,
            w = crate::namespace::W_NS,
            wp = drawing_ns::WP,
            a = drawing_ns::A,
            pic = drawing_ns::PIC,
            wps = WPS_NS,
            wpg = WPG_NS,
            r = drawing_ns::R,
        );
        let parsed_inline_drawing = parse_drawing(&inline_xml);
        let parsed_inline = parsed_inline_drawing.inline.as_ref().unwrap();
        assert!(parsed_inline.embed_id.is_empty());
        assert!(parsed_inline.shape.is_none());
        assert_eq!(
            parsed_inline.group.as_ref().unwrap().children.len(),
            3,
            "inline wpg:wgp must parse all 3 children including nested wpg:grpSp"
        );
        let mut inline_rt = Vec::new();
        let mut inline_writer = Writer::new(&mut inline_rt);
        parsed_inline_drawing.to_xml(&mut inline_writer).unwrap();
        assert!(
            String::from_utf8(inline_rt)
                .unwrap()
                .contains("<wpg:grpSp>")
        );

        // Negative controls (D2): wrong graphicData/@uri and wpg:wgp inside wps:extLst must not adopt a group.
        let wrong_uri_xml = anchor_xml.replace(
            &format!(r#"uri="{WPG_NS}""#),
            r#"uri="http://example.com/other""#,
        );
        assert!(
            parse_drawing(&wrong_uri_xml)
                .anchor
                .unwrap()
                .group
                .is_none(),
            "wrong graphicData/@uri must not populate group"
        );
        let ext_hijack_xml = format!(
            r#"<w:drawing xmlns:w="{w}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:pic="{pic}" xmlns:wps="{wps}" xmlns:wpg="{wpg}" xmlns:r="{r}"><wp:anchor><wp:extent cx="1828800" cy="914400"/><wp:docPr id="3" name="ShapeWithExt"/><a:graphic><a:graphicData uri="{wps}"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:extLst><a:ext uri="urn:ext"><wpg:wgp><pic:pic><pic:blipFill><a:blip r:embed="rIdLeak"/></pic:blipFill></pic:pic></wpg:wgp></a:ext></wps:extLst></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>"#,
            w = crate::namespace::W_NS,
            wp = drawing_ns::WP,
            a = drawing_ns::A,
            pic = drawing_ns::PIC,
            wps = WPS_NS,
            wpg = WPG_NS,
            r = drawing_ns::R,
        );
        let ext_anchor = parse_drawing(&ext_hijack_xml).anchor.unwrap();
        assert!(
            ext_anchor.group.is_none(),
            "wpg:wgp inside wps:extLst must not hijack anchor.group"
        );
        assert!(ext_anchor.shape.is_some());
    }

    #[test]
    fn fx525_alternate_content_empty_choice_falls_back_to_vml_and_parses_wpc_canvas() {
        let w = crate::namespace::W_NS;
        let wp = drawing_ns::WP;
        let a = drawing_ns::A;
        let pic = drawing_ns::PIC;
        let wpc = WPC_NS;
        let r = drawing_ns::R;
        let mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        let v = "urn:schemas-microsoft-com:vml";

        // 1. <mc:Choice> holding an unmodelled SmartArt graphicData or a <lc:lockedCanvas>
        //    with an empty *:spPr produces a CT_Drawing whose has_renderable_payload() is
        //    false, so CT_R leaves RAW_ALTERNATE_CONTENT_DRAWING_FLAG unset and
        //    CT_R::legacy_drawings() recovers the <mc:Fallback><w:pict> while preserving
        //    alt_drawings' selection contract.
        let smartart_p_xml = format!(
            r##"<w:p xmlns:w="{w}" xmlns:mc="{mc}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:r="{r}" xmlns:v="{v}"><w:r>
                <mc:AlternateContent>
                    <mc:Choice xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" Requires="dgm">
                        <w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Diagram 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:graphicData></a:graphic></wp:inline></w:drawing>
                    </mc:Choice>
                    <mc:Fallback>
                        <w:pict><v:rect style="width:72pt;height:36pt" fillcolor="#FF0000"><v:textbox><w:txbxContent><w:p><w:r><w:t>FallbackText</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect></w:pict>
                    </mc:Fallback>
                </mc:AlternateContent>
            </w:r></w:p>"##
        );
        let p = crate::text::CT_P::from_xml_fragment(smartart_p_xml.as_bytes()).unwrap();
        let run = &p.runs[0];
        assert!(
            run.alt_drawings.len() == 1 && !run.alt_drawings[0].has_renderable_payload(),
            "empty unmodelled Choice drawing retains selection but reports non-renderable"
        );
        let legacy = run.legacy_drawings();
        assert_eq!(
            legacy.len(),
            1,
            "mc:Fallback VML picture must be recovered when Choice has no renderable payload"
        );
        let shape = legacy[0].inline.as_ref().unwrap().shape.as_ref().unwrap();
        assert!(
            shape
                .text_body
                .as_ref()
                .unwrap()
                .paragraphs()
                .any(|p| p.text().contains("FallbackText")),
            "Fallback VML textbox text must survive"
        );

        let locked_canvas_p_xml = format!(
            r##"<w:p xmlns:w="{w}" xmlns:mc="{mc}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:r="{r}" xmlns:v="{v}"><w:r>
                <mc:AlternateContent>
                    <mc:Choice xmlns:lc="http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas" Requires="lc">
                        <w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="LC"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas"><lc:lockedCanvas xmlns:lc="http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas"><lc:spPr/></lc:lockedCanvas></a:graphicData></a:graphic></wp:inline></w:drawing>
                    </mc:Choice>
                    <mc:Fallback>
                        <w:pict><v:rect style="width:72pt;height:36pt" fillcolor="#00FF00"><v:textbox><w:txbxContent><w:p><w:r><w:t>LockedFallback</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect></w:pict>
                    </mc:Fallback>
                </mc:AlternateContent>
            </w:r></w:p>"##
        );
        let p_lc = crate::text::CT_P::from_xml_fragment(locked_canvas_p_xml.as_bytes()).unwrap();
        assert!(
            !p_lc.runs[0].alt_drawings[0].has_renderable_payload(),
            "empty spPr inside lockedCanvas must not report renderable"
        );
        assert_eq!(
            p_lc.runs[0].legacy_drawings().len(),
            1,
            "lockedCanvas with empty spPr must recover mc:Fallback VML"
        );

        // 2. <mc:AlternateContent>-wrapped <wpc:wpc> DrawingML Canvas parses directly as a
        //    renderable CT_GroupShape and suppresses mc:Fallback VML.
        let canvas_ac_xml = format!(
            r##"<w:p xmlns:w="{w}" xmlns:mc="{mc}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:pic="{pic}" xmlns:wpc="{wpc}" xmlns:r="{r}" xmlns:v="{v}"><w:r>
                <mc:AlternateContent>
                    <mc:Choice Requires="wpc">
                        <w:drawing><wp:inline><wp:extent cx="1828800" cy="914400"/><wp:docPr id="2" name="Canvas AC"/><a:graphic><a:graphicData uri="{wpc}"><wpc:wpc><pic:pic><pic:blipFill><a:blip r:embed="rIdCanvasAC"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm></pic:spPr></pic:pic></wpc:wpc></a:graphicData></a:graphic></wp:inline></w:drawing>
                    </mc:Choice>
                    <mc:Fallback>
                        <w:pict><v:rect style="width:72pt;height:36pt" fillcolor="#FF0000"/></w:pict>
                    </mc:Fallback>
                </mc:AlternateContent>
            </w:r></w:p>"##
        );
        let p_ac = crate::text::CT_P::from_xml_fragment(canvas_ac_xml.as_bytes()).unwrap();
        assert_eq!(p_ac.runs[0].alt_drawings.len(), 1);
        assert!(p_ac.runs[0].alt_drawings[0].has_renderable_payload());
        assert!(
            p_ac.runs[0].legacy_drawings().is_empty(),
            "renderable wpc:wpc Choice must suppress mc:Fallback VML"
        );

        // 3. normalize_canvas_group_extents preserves a positive axis when only the other axis is 0 (D3).
        let mut partial_group = CT_GroupShape {
            children: vec![GroupChild::Picture {
                xfrm: GroupTransform {
                    off_x: Emu(0),
                    off_y: Emu(0),
                    ext_cx: Emu(500_000),
                    ext_cy: Emu(400_000),
                    rot_60k: 0,
                    flip_h: false,
                    flip_v: false,
                },
                embed_id: "rId1".to_owned(),
                source_rect: None,
                preset: None,
                adjust_values: Vec::new(),
                custom_geom_xml: None,
                stroke_color: None,
                stroke_color_spec: None,
                explicit_no_stroke: false,
                stroke_width_emu: None,
                stroke_dash: None,
            }],
            ..CT_GroupShape::default()
        };
        normalize_canvas_group_extents(&mut partial_group, Emu(2_000_000), Emu(0));
        assert_eq!(partial_group.xfrm.ext_cx, Emu(2_000_000));
        assert_eq!(partial_group.xfrm.ext_cy, Emu(400_000));

        // 4. F-X552: grouped <pic:pic> parses <pic:spPr> preset geometry, stroke color,
        //    stroke width, and explicit <a:noFill/> stroke suppression.
        let pic_sp_xml = format!(
            r#"<w:p xmlns:w="{w}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:pic="{pic}" xmlns:wpg="{wpg}" xmlns:r="{r}"><w:r><w:drawing><wp:inline>
                <wp:extent cx="914400" cy="457200"/>
                <wp:docPr id="1" name="GrpPicStroke"/>
                <a:graphic><a:graphicData uri="{wpg}"><wpg:wgp>
                    <wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="457200"/></a:xfrm></wpg:grpSpPr>
                    <pic:pic>
                        <pic:nvPicPr><pic:cNvPr id="2" name="P1"/><pic:cNvPicPr/></pic:nvPicPr>
                        <pic:blipFill><a:blip r:embed="rIdA"/></pic:blipFill>
                        <pic:spPr>
                            <a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm>
                            <a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>
                            <a:ln w="19050"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:ln>
                        </pic:spPr>
                    </pic:pic>
                    <pic:pic>
                        <pic:nvPicPr><pic:cNvPr id="3" name="P2"/><pic:cNvPicPr/></pic:nvPicPr>
                        <pic:blipFill><a:blip r:embed="rIdB"/></pic:blipFill>
                        <pic:spPr>
                            <a:xfrm><a:off x="457200" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm>
                            <a:ln><a:noFill/></a:ln>
                        </pic:spPr>
                    </pic:pic>
                </wpg:wgp></a:graphicData></a:graphic>
            </wp:inline></w:drawing></w:r></w:p>"#,
            w = crate::namespace::W_NS,
            wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
            a = "http://schemas.openxmlformats.org/drawingml/2006/main",
            pic = "http://schemas.openxmlformats.org/drawingml/2006/picture",
            wpg = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
            r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        );
        let p_pic = crate::text::CT_P::from_xml_fragment(pic_sp_xml.as_bytes()).unwrap();
        let crate::text::RunContent::Drawing(drawing) = &p_pic.runs[0].content[0] else {
            panic!("expected drawing");
        };
        let grp = drawing.inline.as_ref().unwrap().group.as_ref().unwrap();
        assert_eq!(grp.children.len(), 2);
        match &grp.children[0] {
            GroupChild::Picture {
                embed_id,
                preset,
                stroke_color,
                stroke_width_emu,
                explicit_no_stroke,
                ..
            } => {
                assert_eq!(embed_id, "rIdA");
                assert_eq!(preset.as_deref(), Some("ellipse"));
                assert_eq!(stroke_color.as_deref(), Some("112233"));
                assert_eq!(*stroke_width_emu, Some(19050));
                assert!(!explicit_no_stroke);
            }
            other => panic!("expected Picture child 0, got {other:?}"),
        }
        match &grp.children[1] {
            GroupChild::Picture {
                embed_id,
                preset,
                explicit_no_stroke,
                ..
            } => {
                assert_eq!(embed_id, "rIdB");
                assert_eq!(*preset, None);
                assert!(*explicit_no_stroke);
            }
            other => panic!("expected Picture child 1, got {other:?}"),
        }

        // 4. Direct <wpc:wpc> DrawingML Canvas parses for both inline and anchor.
        let canvas_inline_p_xml = format!(
            r#"<w:p xmlns:w="{w}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:pic="{pic}" xmlns:wpc="{wpc}" xmlns:r="{r}"><w:r><w:drawing><wp:inline><wp:extent cx="1828800" cy="914400"/><wp:docPr id="2" name="Canvas 1"/><a:graphic><a:graphicData uri="{wpc}"><wpc:wpc><pic:pic><pic:blipFill><a:blip r:embed="rIdCanvasImg"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm></pic:spPr></pic:pic></wpc:wpc></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
        );
        let p_inline =
            crate::text::CT_P::from_xml_fragment(canvas_inline_p_xml.as_bytes()).unwrap();
        let parsed = p_inline.runs[0]
            .content
            .iter()
            .find_map(|c| match c {
                crate::text::RunContent::Drawing(d) => Some(d),
                _ => None,
            })
            .expect("inline canvas drawing must parse");
        assert!(parsed.has_renderable_payload());
        let grp = parsed.inline.as_ref().unwrap().group.as_ref().unwrap();
        assert_eq!(grp.children.len(), 1);
        assert_eq!(grp.xfrm.ext_cx, Emu(1_828_800));
        assert_eq!(grp.ch_ext_cy, Emu(914_400));

        let canvas_anchor_p_xml = format!(
            r#"<w:p xmlns:w="{w}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:pic="{pic}" xmlns:wpc="{wpc}" xmlns:r="{r}"><w:r><w:drawing><wp:anchor><wp:extent cx="1828800" cy="914400"/><wp:docPr id="3" name="Canvas Anchor"/><a:graphic><a:graphicData uri="{wpc}"><wpc:wpc><pic:pic><pic:blipFill><a:blip r:embed="rIdCanvasAnchor"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm></pic:spPr></pic:pic></wpc:wpc></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>"#
        );
        let p_anchor =
            crate::text::CT_P::from_xml_fragment(canvas_anchor_p_xml.as_bytes()).unwrap();
        let parsed_anchor = p_anchor.runs[0]
            .content
            .iter()
            .find_map(|c| match c {
                crate::text::RunContent::Drawing(d) => Some(d),
                _ => None,
            })
            .expect("anchor canvas drawing must parse");
        assert!(parsed_anchor.has_renderable_payload());
        let agrp = parsed_anchor
            .anchor
            .as_ref()
            .unwrap()
            .group
            .as_ref()
            .unwrap();
        assert_eq!(agrp.children.len(), 1);
        assert_eq!(agrp.xfrm.ext_cx, Emu(1_828_800));
        assert_eq!(agrp.ch_ext_cy, Emu(914_400));

        // 5. Multi-<mc:Choice> fallback: when the first <mc:Choice><w:drawing> fails to parse,
        //    depth stays balanced and a subsequent <mc:Choice><w:drawing> still parses (D12).
        let multi_choice_xml = format!(
            r#"<w:p xmlns:w="{w}" xmlns:mc="{mc}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:pic="{pic}" xmlns:r="{r}"><w:r>
                <mc:AlternateContent>
                    <mc:Choice xmlns:bad="{wp}" Requires="bad">
                        <w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/></wp:inline></w:drawing>
                    </mc:Choice>
                    <mc:Choice xmlns:ok="{pic}" Requires="ok">
                        <w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="9" name="SecondChoice"/><a:graphic><a:graphicData uri="{pic}"><pic:pic><pic:blipFill><a:blip r:embed="rIdSecond"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>
                    </mc:Choice>
                </mc:AlternateContent>
            </w:r></w:p>"#
        );
        let p_mc = crate::text::CT_P::from_xml_fragment(multi_choice_xml.as_bytes()).unwrap();
        assert_eq!(p_mc.runs[0].alt_drawings.len(), 1);
        assert_eq!(
            p_mc.runs[0].alt_drawings[0]
                .inline
                .as_ref()
                .unwrap()
                .embed_id,
            "rIdSecond"
        );

        // 6. Strict 1-to-1 bijection between RAW_ALTERNATE_CONTENT_DRAWING_FLAG and
        //    alt_drawings when a run holds a non-renderable Choice followed by a renderable one (D9).
        let mixed_run_xml = format!(
            r##"<w:p xmlns:w="{w}" xmlns:mc="{mc}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:pic="{pic}" xmlns:r="{r}" xmlns:v="{v}"><w:r>
                <mc:AlternateContent>
                    <mc:Choice xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" Requires="dgm">
                        <w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="EmptyChoice"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:graphicData></a:graphic></wp:inline></w:drawing>
                    </mc:Choice>
                    <mc:Fallback>
                        <w:pict><v:rect style="width:72pt;height:36pt" fillcolor="#FF0000"><v:textbox><w:txbxContent><w:p><w:r><w:t>FirstFallback</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect></w:pict>
                    </mc:Fallback>
                </mc:AlternateContent>
                <mc:AlternateContent>
                    <mc:Choice Requires="pic">
                        <w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="2" name="RealPic"/><a:graphic><a:graphicData uri="{pic}"><pic:pic><pic:blipFill><a:blip r:embed="rIdReal"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>
                    </mc:Choice>
                    <mc:Fallback>
                        <w:pict><v:rect style="width:72pt;height:36pt" fillcolor="#00FF00"><v:textbox><w:txbxContent><w:p><w:r><w:t>SuppressedSecondFallback</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect></w:pict>
                    </mc:Fallback>
                </mc:AlternateContent>
            </w:r></w:p>"##
        );
        let p_mixed = crate::text::CT_P::from_xml_fragment(mixed_run_xml.as_bytes()).unwrap();
        let mixed_run = &p_mixed.runs[0];
        let flagged_count = mixed_run
            .extra_xml_positions
            .iter()
            .filter(|&&pos| crate::text::CT_R::raw_child_has_alternate_content_drawing(pos))
            .count();
        assert_eq!(
            flagged_count,
            mixed_run.alt_drawings.len(),
            "RAW_ALTERNATE_CONTENT_DRAWING_FLAG count must match alt_drawings.len() 1-to-1"
        );
        let mixed_legacy = mixed_run.legacy_drawings();
        assert_eq!(
            mixed_legacy.len(),
            1,
            "only the first non-renderable Choice recovers its VML fallback; the second renderable Choice stays suppressed"
        );
        assert!(
            mixed_legacy[0]
                .inline
                .as_ref()
                .unwrap()
                .shape
                .as_ref()
                .unwrap()
                .text_body
                .as_ref()
                .unwrap()
                .paragraphs()
                .any(|p| p.text().contains("FirstFallback"))
        );
    }

    #[test]
    fn fx535_wps_body_pr_parses_insets_anchor_and_sp_auto_fit() {
        let word = crate::namespace::W_NS;
        let wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        let a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        let wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
        let wpg = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
        let xml = format!(
            r#"<w:p xmlns:w="{word}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:wps="{wps}" xmlns:wpg="{wpg}">
                <w:r>
                    <w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="914400" cy="914400"/><wp:wrapNone/><wp:docPr id="1" name="A"/><a:graphic><a:graphicData uri="{wps}"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>AutoFit</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr lIns="127000" tIns="63500" rIns="127000" bIns="63500" anchor="ctr"><a:spAutoFit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>
                    <w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="2" name="I"/><a:graphic><a:graphicData uri="{wps}"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>Defaults</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr anchor="b"/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>
                    <w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="3" name="G"/><a:graphic><a:graphicData uri="{wpg}"><wpg:wgp><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="457200"/></a:xfrm></wpg:grpSpPr><wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>Grp</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:spAutoFit/></wps:bodyPr></wps:wsp></wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing>
                </w:r>
            </w:p>"#
        );
        let para = crate::text::CT_P::from_xml_fragment(xml.as_bytes()).unwrap();
        let drawings: Vec<_> = para.runs[0]
            .content
            .iter()
            .filter_map(|c| match c {
                crate::text::RunContent::Drawing(d) => Some(d),
                _ => None,
            })
            .collect();
        assert_eq!(drawings.len(), 3);
        let anchor_body = drawings[0]
            .anchor
            .as_ref()
            .unwrap()
            .shape
            .as_ref()
            .unwrap()
            .body_pr
            .as_ref()
            .expect("anchored wps:bodyPr parsed");
        assert_eq!(
            anchor_body,
            &CT_TextBodyPr {
                l_ins_emu: 127_000,
                t_ins_emu: 63_500,
                r_ins_emu: 127_000,
                b_ins_emu: 63_500,
                anchor: Some("ctr".to_owned()),
                vert: None,
                sp_auto_fit: true,
                ..CT_TextBodyPr::default()
            }
        );
        let inline_body = drawings[1]
            .inline
            .as_ref()
            .unwrap()
            .shape
            .as_ref()
            .unwrap()
            .body_pr
            .as_ref()
            .expect("inline empty wps:bodyPr parsed");
        assert_eq!(
            inline_body,
            &CT_TextBodyPr {
                l_ins_emu: 91_440,
                t_ins_emu: 45_720,
                r_ins_emu: 91_440,
                b_ins_emu: 45_720,
                anchor: Some("b".to_owned()),
                vert: None,
                sp_auto_fit: false,
                ..CT_TextBodyPr::default()
            }
        );
        let GroupChild::Shape { shape, .. } = &drawings[2]
            .inline
            .as_ref()
            .unwrap()
            .group
            .as_ref()
            .unwrap()
            .children[0]
        else {
            panic!("expected group child shape");
        };
        assert_eq!(
            shape.body_pr.as_ref().expect("group child wps:bodyPr"),
            &CT_TextBodyPr {
                l_ins_emu: 0,
                t_ins_emu: 0,
                r_ins_emu: 0,
                b_ins_emu: 0,
                anchor: None,
                vert: None,
                sp_auto_fit: true,
                ..CT_TextBodyPr::default()
            }
        );

        // Verify negative inset clamping, extLst isolation, foreign attribute
        // rejection, and non-fabrication of CT_Shape on pic:pic drawings.
        let pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        let r = crate::namespace::R_NS;
        let edge_xml = format!(
            r#"<w:p xmlns:w="{word}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:wps="{wps}" xmlns:pic="{pic}" xmlns:r="{r}" xmlns:x="urn:foreign">
                <w:r>
                    <w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="914400" cy="457200"/><wp:wrapNone/><wp:docPr id="4" name="ExtIsolated"/><a:graphic><a:graphicData uri="{wps}"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:extLst><a:ext uri="urn:ext"><wps:bodyPr lIns="0" tIns="0"><a:spAutoFit/></wps:bodyPr></a:ext></wps:extLst><wps:bodyPr lIns="-500" tIns="-100" x:rIns="999" rIns="127000" bIns="0"/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>
                    <w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="5" name="PicOnly"/><a:graphic><a:graphicData uri="{pic}"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="img"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill><pic:spPr><a:extLst><a:ext uri="urn:ext"><wps:bodyPr lIns="0"/></a:ext></a:extLst></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>
                </w:r>
            </w:p>"#
        );
        let edge_para = crate::text::CT_P::from_xml_fragment(edge_xml.as_bytes()).unwrap();
        let edge_drawings: Vec<_> = edge_para.runs[0]
            .content
            .iter()
            .filter_map(|c| match c {
                crate::text::RunContent::Drawing(d) => Some(d),
                _ => None,
            })
            .collect();
        assert_eq!(edge_drawings.len(), 2);
        let isolated = edge_drawings[0]
            .anchor
            .as_ref()
            .unwrap()
            .shape
            .as_ref()
            .unwrap()
            .body_pr
            .as_ref()
            .expect("direct wps:bodyPr parsed despite preceding extLst");
        assert_eq!(
            isolated,
            &CT_TextBodyPr {
                l_ins_emu: 0,
                t_ins_emu: 0,
                r_ins_emu: 127_000,
                b_ins_emu: 0,
                anchor: None,
                vert: None,
                sp_auto_fit: false,
                ..CT_TextBodyPr::default()
            }
        );
        assert!(
            edge_drawings[1]
                .inline
                .as_ref()
                .unwrap()
                .shape
                .as_ref()
                .and_then(|s| s.body_pr.as_ref())
                .is_none(),
            "pic:pic extLst must not attach wps:bodyPr"
        );
    }

    #[test]
    fn fx536_shape_parses_sys_prst_scheme_colors_and_wps_style_refs_with_ext_isolation() {
        let word = crate::namespace::W_NS;
        let wp = drawing_ns::WP;
        let a = drawing_ns::A;
        let wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
        let xml = format!(
            r#"<w:p xmlns:w="{word}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:wps="{wps}">
                <w:r>
                    <w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="914400" cy="457200"/><wp:wrapNone/><wp:docPr id="1" name="SysPrst"/><a:graphic><a:graphicData uri="{wps}"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/><a:solidFill><a:prstClr val="red"/></a:solidFill><a:ln w="19050"><a:solidFill><a:sysClr val="windowText" lastClr="000000"/></a:solidFill></a:ln><a:effectLst><a:outerShdw><a:srgbClr val="999999"/></a:outerShdw></a:effectLst></wps:spPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>
                    <w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="914400" cy="457200"/><wp:wrapNone/><wp:docPr id="2" name="StyleRef"/><a:graphic><a:graphicData uri="{wps}"><wps:wsp><wps:spPr><a:prstGeom prst="line"/><a:noFill/><a:ln w="19050"/></wps:spPr><wps:extLst><a:ext uri="urn:ext"><wps:style><a:lnRef idx="1"><a:srgbClr val="FF00FF"/></a:lnRef></wps:style></a:ext></wps:extLst><wps:style><a:lnRef idx="3"><a:schemeClr val="dk1"><a:lumMod val="75000"/><a:lumOff val="25000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef></wps:style></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>
                    <w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="3" name="InlineStyle"/><a:graphic><a:graphicData uri="{wps}"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:style><a:lnRef idx="2"><a:sysClr val="windowText"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent2"><a:tint val="50000"/></a:schemeClr></a:fillRef></wps:style></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>
                    <w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="4" name="NoStroke"/><a:graphic><a:graphicData uri="{wps}"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/><a:ln w="19050"><a:noFill/></a:ln></wps:spPr><wps:style><a:lnRef idx="3"><a:schemeClr val="dk1"/></a:lnRef></wps:style></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>
                </w:r>
            </w:p>"#
        );
        let para = crate::text::CT_P::from_xml_fragment(xml.as_bytes()).unwrap();
        let drawings: Vec<_> = para.runs[0]
            .content
            .iter()
            .filter_map(|c| match c {
                crate::text::RunContent::Drawing(d) => Some(d),
                _ => None,
            })
            .collect();
        assert_eq!(drawings.len(), 4);

        let s1 = drawings[0].anchor.as_ref().unwrap().shape.as_ref().unwrap();
        assert_eq!(s1.solid_fill.as_deref(), Some("FF0000"));
        assert_eq!(s1.stroke_color.as_deref(), Some("000000"));
        assert_eq!(s1.stroke_width_emu, Some(19_050));

        let s2 = drawings[1].anchor.as_ref().unwrap().shape.as_ref().unwrap();
        assert!(drawings[1].has_renderable_payload());
        assert!(s2.explicit_no_fill);
        assert_eq!(s2.solid_fill, None);
        assert_eq!(s2.fill_color, None, "explicit noFill must suppress fillRef");
        assert_eq!(
            s2.stroke_width_emu,
            Some(19_050),
            "empty a:ln/@w must override lnRef default width"
        );
        assert_eq!(
            s2.stroke_color_spec.as_ref(),
            Some(&CT_ShapeColor {
                srgb: None,
                scheme: Some("dk1".into()),
                transforms: vec![
                    ShapeColorTransform::LumMod(75_000),
                    ShapeColorTransform::LumOff(25_000),
                ],
                alpha: None,
            })
        );

        let s3 = drawings[2].inline.as_ref().unwrap().shape.as_ref().unwrap();
        assert!(drawings[2].has_renderable_payload());
        assert_eq!(s3.stroke_color.as_deref(), Some("000000"));
        assert_eq!(s3.stroke_width_emu, Some(19_050));
        assert_eq!(
            s3.fill_color.as_ref(),
            Some(&CT_ShapeColor {
                srgb: None,
                scheme: Some("accent2".into()),
                transforms: vec![ShapeColorTransform::Tint(50_000)],
                alpha: None,
            })
        );

        let s4 = drawings[3].inline.as_ref().unwrap().shape.as_ref().unwrap();
        assert!(s4.explicit_no_stroke);
        assert_eq!(s4.stroke_color, None);
        assert_eq!(
            s4.stroke_color_spec, None,
            "explicit a:ln/a:noFill must suppress wps:style lnRef"
        );
        assert_eq!(s4.stroke_width_emu, None);
    }

    #[test]
    fn fx548_parses_wrap_polygon_vertical_body_pr_and_gradient_fill() {
        let word = crate::namespace::W_NS;
        let wp = drawing_ns::WP;
        let a = drawing_ns::A;
        let wps = WPS_NS;
        let xml = format!(
            r#"<w:p xmlns:w="{word}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:wps="{wps}">
                <w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                    <wp:simplePos x="0" y="0"/>
                    <wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
                    <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
                    <wp:extent cx="914400" cy="914400"/>
                    <wp:wrapTight wrapText="bothSides">
                        <wp:wrapPolygon edited="0">
                            <wp:start x="0" y="0"/>
                            <wp:lineTo x="10800" y="0"/>
                            <wp:lineTo x="21600" y="21600"/>
                            <wp:lineTo x="0" y="21600"/>
                            <wp:lineTo x="0" y="0"/>
                        </wp:wrapPolygon>
                    </wp:wrapTight>
                    <wp:docPr id="77" name="TightGradVert"/>
                    <a:graphic><a:graphicData uri="{wps}"><wps:wsp>
                        <wps:spPr>
                            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                            <a:gradFill>
                                <a:gsLst>
                                    <a:gs pos="0"><a:srgbClr val="112233"/></a:gs>
                                    <a:gs pos="100000"><a:schemeClr val="accent1"><a:tint val="50000"/></a:schemeClr></a:gs>
                                </a:gsLst>
                                <a:lin ang="5400000" scaled="0"/>
                            </a:gradFill>
                        </wps:spPr>
                        <wps:bodyPr vert="vert270" anchor="ctr"/>
                    </wps:wsp></a:graphicData></a:graphic>
                </wp:anchor></w:drawing></w:r>
            </w:p>"#
        );
        let para = crate::text::CT_P::from_xml_fragment(xml.as_bytes()).unwrap();
        let crate::text::RunContent::Drawing(drawing) = &para.runs[0].content[0] else {
            panic!("expected drawing");
        };
        assert!(drawing.has_renderable_payload());
        let anchor = drawing.anchor.as_ref().unwrap();
        assert_eq!(anchor.wrap, WrapType::Tight);
        assert_eq!(
            anchor.wrap_polygon.as_deref(),
            Some(&[(0, 0), (10_800, 0), (21_600, 21_600), (0, 21_600), (0, 0)][..])
        );
        let shape = anchor.shape.as_ref().unwrap();
        assert_eq!(
            shape.body_pr.as_ref().and_then(|b| b.vert.as_deref()),
            Some("vert270")
        );
        let grad = shape.gradient_fill.as_ref().expect("gradient parsed");
        assert_eq!(grad.stops.len(), 2);
        assert_eq!(grad.stops[0].pos, 0);
        assert_eq!(grad.stops[0].color.srgb.as_deref(), Some("112233"));
        assert_eq!(grad.stops[1].pos, 100_000);
        assert_eq!(grad.stops[1].color.scheme.as_deref(), Some("accent1"));
        assert_eq!(grad.linear_angle_60k, Some(5_400_000));
        assert!(!grad.linear_scaled);
    }

    #[test]
    fn fx548_shape_gradient_fill_parses_and_emits_linear_and_radial_paint() {
        let word = crate::namespace::W_NS;
        let wp = drawing_ns::WP;
        let a = drawing_ns::A;
        let wps = WPS_NS;
        // 1. Omitted @path on <a:path> defaults to "rect"; omitted @scaled on <a:lin>
        //    defaults to false; <a:ln><a:gradFill> stays isolated; <a:noFill/> clears
        //    gradient_fill; wps:style/a:fillRef does not override explicit gradient_fill;
        //    <wp:wrapPolygon> with < 3 vertices returns None.
        let parse_anchor = |wrap_xml: &str, sp_pr_xml: &str, style_xml: &str| -> CT_Anchor {
            let xml = format!(
                r#"<w:p xmlns:w="{word}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:wps="{wps}">
                    <w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                        <wp:simplePos x="0" y="0"/>
                        <wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
                        <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
                        <wp:extent cx="914400" cy="914400"/>
                        {wrap_xml}
                        <wp:docPr id="1" name="Case"/>
                        <a:graphic><a:graphicData uri="{wps}"><wps:wsp>
                            <wps:spPr>{sp_pr_xml}</wps:spPr>
                            {style_xml}
                            <wps:bodyPr/>
                        </wps:wsp></a:graphicData></a:graphic>
                    </wp:anchor></w:drawing></w:r>
                </w:p>"#
            );
            let para = crate::text::CT_P::from_xml_fragment(xml.as_bytes()).unwrap();
            let crate::text::RunContent::Drawing(drawing) = &para.runs[0].content[0] else {
                panic!("expected drawing");
            };
            drawing.anchor.clone().unwrap()
        };

        // Omitted @path defaults to "rect", and wps:style/a:fillRef must not override gradient_fill.
        let path_default = parse_anchor(
            r#"<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="21600" y="21600"/></wp:wrapPolygon></wp:wrapTight>"#,
            r#"<a:prstGeom prst="roundRect"/><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:path><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>"#,
            r#"<wps:style><a:fillRef idx="1"><a:srgbClr val="00FF00"/></a:fillRef></wps:style>"#,
        );
        assert_eq!(
            path_default.wrap_polygon, None,
            "wrapPolygon with fewer than 3 vertices must return None"
        );
        let path_shape = path_default.shape.as_ref().unwrap();
        assert_eq!(
            path_shape
                .gradient_fill
                .as_ref()
                .and_then(|g| g.path_kind.as_deref()),
            Some("rect")
        );
        assert_eq!(
            path_shape.fill_color, None,
            "wps:style fillRef must not override explicit gradient_fill"
        );

        // Explicit path="circle" and omitted @scaled on <a:lin>.
        let path_circle = parse_anchor(
            r#"<wp:wrapNone/>"#,
            r#"<a:prstGeom prst="ellipse"/><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="112233"/></a:gs></a:gsLst><a:path path="circle"/></a:gradFill>"#,
            "",
        );
        assert_eq!(
            path_circle
                .shape
                .as_ref()
                .unwrap()
                .gradient_fill
                .as_ref()
                .and_then(|g| g.path_kind.as_deref()),
            Some("circle")
        );

        let lin_default_scaled = parse_anchor(
            r#"<wp:wrapNone/>"#,
            r#"<a:prstGeom prst="rect"/><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="112233"/></a:gs></a:gsLst><a:lin ang="2700000"/></a:gradFill>"#,
            "",
        );
        let lin_grad = lin_default_scaled
            .shape
            .as_ref()
            .unwrap()
            .gradient_fill
            .as_ref()
            .unwrap();
        assert_eq!(lin_grad.linear_angle_60k, Some(2_700_000));
        assert!(
            !lin_grad.linear_scaled,
            "omitted a:lin/@scaled must default to false (unscaled)"
        );

        // <a:gradFill> nested inside <a:ln> must not populate shape gradient_fill.
        let ln_grad = parse_anchor(
            r#"<wp:wrapNone/>"#,
            r#"<a:prstGeom prst="rect"/><a:ln w="12700"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="AABBCC"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill></a:ln>"#,
            "",
        );
        assert!(
            ln_grad.shape.as_ref().unwrap().gradient_fill.is_none(),
            "a:gradFill inside a:ln must not populate shape gradient_fill"
        );

        // Trailing <a:noFill/> clears gradient_fill.
        let no_fill = parse_anchor(
            r#"<wp:wrapNone/>"#,
            r#"<a:prstGeom prst="rect"/><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="AABBCC"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill><a:noFill/>"#,
            "",
        );
        assert!(
            no_fill.shape.as_ref().unwrap().gradient_fill.is_none(),
            "a:noFill must clear gradient_fill"
        );
    }

    #[test]
    fn fx553_shape_xfrm_adjust_values_custom_geom_and_dash_parsing() {
        let wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        let a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        let wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
        let xml = format!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <wp:anchor xmlns:wp="{wp}" xmlns:a="{a}" xmlns:wps="{wps}" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="100" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                    <wp:simplePos x="0" y="0"/>
                    <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
                    <wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
                    <wp:extent cx="914400" cy="457200"/>
                    <wp:wrapNone/>
                    <wp:docPr id="1" name="Arrow"/>
                    <a:graphic><a:graphicData uri="{wps}">
                        <wps:wsp>
                            <wps:spPr>
                                <a:xfrm rot="5400000" flipH="1" flipV="1"><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>
                                <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 35000"/></a:avLst></a:prstGeom>
                                <a:solidFill><a:srgbClr val="112233"/></a:solidFill>
                                <a:ln w="19050"><a:solidFill><a:srgbClr val="CC0000"/></a:solidFill><a:prstDash val="dashDot"/></a:ln>
                            </wps:spPr>
                        </wps:wsp>
                    </a:graphicData></a:graphic>
                </wp:anchor>
            </w:drawing>"#
        );
        let mut reader = Reader::from_str(&xml);
        let mut buf = Vec::new();
        let drawing = loop {
            match reader.read_event_into(&mut buf).unwrap() {
                Event::Start(e) if matches_local_name(e.name().as_ref(), b"drawing") => {
                    break CT_Drawing::from_xml(&mut reader).unwrap();
                }
                Event::Eof => panic!("missing drawing"),
                _ => {}
            }
            buf.clear();
        };
        let shape = drawing.anchor.as_ref().unwrap().shape.as_ref().unwrap();
        let xfrm = shape.xfrm.expect("xfrm parsed on standalone anchor shape");
        assert_eq!(xfrm.rot_60k, 5_400_000);
        assert!(xfrm.flip_h && xfrm.flip_v);
        assert_eq!(shape.preset.as_deref(), Some("roundRect"));
        assert_eq!(
            shape.adjust_values,
            vec![("adj".to_owned(), "val 35000".to_owned())]
        );
        assert_eq!(shape.stroke_dash.as_deref(), Some("dashDot"));

        // Custom geometry capture on inline shape.
        let cust_xml = format!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <wp:inline xmlns:wp="{wp}" xmlns:a="{a}" xmlns:wps="{wps}" distT="0" distB="0" distL="0" distR="0">
                    <wp:extent cx="914400" cy="914400"/>
                    <wp:docPr id="2" name="Custom"/>
                    <a:graphic><a:graphicData uri="{wps}">
                        <wps:wsp>
                            <wps:spPr>
                                <a:xfrm rot="2700000"/>
                                <a:custGeom><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="50"/></a:lnTo><a:lnTo><a:pt x="0" y="100"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>
                                <a:solidFill><a:srgbClr val="00AA44"/></a:solidFill>
                            </wps:spPr>
                        </wps:wsp>
                    </a:graphicData></a:graphic>
                </wp:inline>
            </w:drawing>"#
        );
        let mut reader = Reader::from_str(&cust_xml);
        let drawing = loop {
            buf.clear();
            match reader.read_event_into(&mut buf).unwrap() {
                Event::Start(e) if matches_local_name(e.name().as_ref(), b"drawing") => {
                    break CT_Drawing::from_xml(&mut reader).unwrap();
                }
                Event::Eof => panic!("missing drawing"),
                _ => {}
            }
        };
        let inline_shape = drawing.inline.as_ref().unwrap().shape.as_ref().unwrap();
        assert_eq!(inline_shape.xfrm.unwrap().rot_60k, 2_700_000);
        assert!(
            inline_shape
                .custom_geom_xml
                .as_deref()
                .is_some_and(|s| s.contains("custGeom") && s.contains("pathLst"))
        );
    }

    #[test]
    fn fx555_parse_drawingml_and_vml_arrowheads_and_body_pr_autofit() {
        let wp = drawing_ns::WP;
        let a = drawing_ns::A;
        let wps = WPS_NS;
        let xml = format!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <wp:inline xmlns:wp="{wp}" xmlns:a="{a}" xmlns:wps="{wps}" distT="0" distB="0" distL="0" distR="0">
                    <wp:extent cx="914400" cy="457200"/>
                    <wp:docPr id="5" name="ArrowAndAutofit"/>
                    <a:graphic><a:graphicData uri="{wps}">
                        <wps:wsp>
                            <wps:spPr>
                                <a:prstGeom prst="line"><a:avLst/></a:prstGeom>
                                <a:ln w="19050">
                                    <a:solidFill><a:srgbClr val="112233"/></a:solidFill>
                                    <a:headEnd type="oval" w="sm" len="sm"/>
                                    <a:tailEnd type="stealth" w="lg" len="med"/>
                                </a:ln>
                            </wps:spPr>
                            <wps:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0">
                                <a:normAutofit fontScale="75000" lnSpcReduction="15000"/>
                            </wps:bodyPr>
                        </wps:wsp>
                    </a:graphicData></a:graphic>
                </wp:inline>
            </w:drawing>"#
        );
        let mut reader = Reader::from_str(&xml);
        let mut buf = Vec::new();
        let drawing = loop {
            buf.clear();
            match reader.read_event_into(&mut buf).unwrap() {
                Event::Start(e) if matches_local_name(e.name().as_ref(), b"drawing") => {
                    break CT_Drawing::from_xml(&mut reader).unwrap();
                }
                Event::Eof => panic!("missing drawing"),
                _ => {}
            }
        };
        let shape = drawing.inline.as_ref().unwrap().shape.as_ref().unwrap();
        assert_eq!(
            shape.head_end,
            Some(CT_LineEnd {
                kind: "oval".to_owned(),
                width: Some("sm".to_owned()),
                length: Some("sm".to_owned()),
            })
        );
        assert_eq!(
            shape.tail_end,
            Some(CT_LineEnd {
                kind: "stealth".to_owned(),
                width: Some("lg".to_owned()),
                length: Some("med".to_owned()),
            })
        );
        let body_pr = shape.body_pr.as_ref().expect("bodyPr parsed");
        assert!(body_pr.wrap_none);
        assert_eq!(body_pr.norm_autofit_font_scale, Some(75_000));
        assert_eq!(body_pr.norm_autofit_ln_spc_reduction, Some(15_000));

        // VML <v:line><v:stroke startarrow="classic" endarrow="block" endarrowwidth="wide" endarrowlength="short"/>
        let vml_doc_xml = r##"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml">
            <w:body><w:p><w:r><w:pict>
                <v:line from="0pt,0pt" to="100pt,0pt" strokecolor="#445566" strokeweight="1.5pt">
                    <v:stroke startarrow="classic" endarrow="block" endarrowwidth="wide" endarrowlength="short"/>
                </v:line>
            </w:pict></w:r></w:p></w:body></w:document>"##;
        let doc = crate::document::CT_Document::from_xml(vml_doc_xml.as_bytes()).unwrap();
        let crate::document::BodyContent::Paragraph(p) = doc.body.content[0].as_ref() else {
            panic!("expected paragraph");
        };
        let vml_drawings = p.runs[0].legacy_drawings();
        let vml_drawing = vml_drawings
            .first()
            .expect("vml line parsed as legacy drawing");
        let vml_shape = vml_drawing
            .anchor
            .as_ref()
            .and_then(|anc| anc.shape.as_ref())
            .or_else(|| {
                vml_drawing
                    .inline
                    .as_ref()
                    .and_then(|inl| inl.shape.as_ref())
            })
            .expect("vml CT_Shape");
        assert_eq!(
            vml_shape.head_end,
            Some(CT_LineEnd {
                kind: "stealth".to_owned(),
                width: None,
                length: None,
            })
        );
        assert_eq!(
            vml_shape.tail_end,
            Some(CT_LineEnd {
                kind: "triangle".to_owned(),
                width: Some("lg".to_owned()),
                length: Some("sm".to_owned()),
            })
        );

        // Percentage-suffixed normAutofit values ("75%", "15%") parse to thousandth-percent.
        let pct_xml = format!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <wp:inline xmlns:wp="{wp}" xmlns:a="{a}" xmlns:wps="{wps}" distT="0" distB="0" distL="0" distR="0">
                    <wp:extent cx="914400" cy="457200"/>
                    <wp:docPr id="6" name="PctAutofit"/>
                    <a:graphic><a:graphicData uri="{wps}">
                        <wps:wsp>
                            <wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>
                            <wps:bodyPr><a:normAutofit fontScale="75%" lnSpcReduction="15%"/></wps:bodyPr>
                        </wps:wsp>
                    </a:graphicData></a:graphic>
                </wp:inline>
            </w:drawing>"#
        );
        let mut reader2 = Reader::from_str(&pct_xml);
        let mut buf2 = Vec::new();
        let pct_drawing = loop {
            buf2.clear();
            match reader2.read_event_into(&mut buf2).unwrap() {
                Event::Start(e) if matches_local_name(e.name().as_ref(), b"drawing") => {
                    break CT_Drawing::from_xml(&mut reader2).unwrap();
                }
                Event::Eof => panic!("missing drawing"),
                _ => {}
            }
        };
        let pct_body = pct_drawing
            .inline
            .as_ref()
            .unwrap()
            .shape
            .as_ref()
            .unwrap()
            .body_pr
            .as_ref()
            .unwrap();
        assert_eq!(pct_body.norm_autofit_font_scale, Some(75_000));
        assert_eq!(pct_body.norm_autofit_ln_spc_reduction, Some(15_000));

        // VML shapetype inheritance: endarrow="none" clears inherited arrowhead,
        // and size-only override (endarrowwidth="wide") merges onto inherited kind.
        let vml_inherit_xml = r##"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml"
            xmlns:o="urn:schemas-microsoft-com:office:office">
            <w:body><w:p><w:r><w:pict>
                <v:shapetype id="_x0000_t20" o:spt="20">
                    <v:stroke endarrow="block" endarrowlength="short"/>
                </v:shapetype>
                <v:shape type="#_x0000_t20" style="width:100pt;height:1pt" from="0pt,0pt" to="100pt,0pt">
                    <v:stroke endarrow="none"/>
                </v:shape>
                <v:shape type="#_x0000_t20" style="width:100pt;height:1pt" from="0pt,10pt" to="100pt,10pt">
                    <v:stroke endarrowwidth="wide"/>
                </v:shape>
            </w:pict></w:r></w:p></w:body></w:document>"##;
        let inherit_doc =
            crate::document::CT_Document::from_xml(vml_inherit_xml.as_bytes()).unwrap();
        let crate::document::BodyContent::Paragraph(ip) = inherit_doc.body.content[0].as_ref()
        else {
            panic!("expected paragraph");
        };
        let inherit_drawings = ip.runs[0].legacy_drawings();
        assert_eq!(inherit_drawings.len(), 2);
        let cleared = inherit_drawings[0]
            .anchor
            .as_ref()
            .and_then(|a| a.shape.as_ref())
            .or_else(|| {
                inherit_drawings[0]
                    .inline
                    .as_ref()
                    .and_then(|i| i.shape.as_ref())
            })
            .expect("first vml shape");
        assert_eq!(
            cleared.tail_end, None,
            "explicit VML endarrow=\"none\" must clear inherited shapetype arrowhead"
        );
        let resized = inherit_drawings[1]
            .anchor
            .as_ref()
            .and_then(|a| a.shape.as_ref())
            .or_else(|| {
                inherit_drawings[1]
                    .inline
                    .as_ref()
                    .and_then(|i| i.shape.as_ref())
            })
            .expect("second vml shape");
        assert_eq!(
            resized.tail_end,
            Some(CT_LineEnd {
                kind: "triangle".to_owned(),
                width: Some("lg".to_owned()),
                length: Some("sm".to_owned()),
            }),
            "size-only VML endarrowwidth override must merge onto inherited shapetype arrowhead"
        );
    }

    #[test]
    fn fx556_parse_outer_shadow_and_vml_custom_paths_polyline_curve_arc() {
        let wp = drawing_ns::WP;
        let a = drawing_ns::A;
        let wps = WPS_NS;
        let shdw_xml = format!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <wp:inline xmlns:wp="{wp}" xmlns:a="{a}" xmlns:wps="{wps}" distT="0" distB="0" distL="0" distR="0">
                    <wp:extent cx="914400" cy="457200"/>
                    <wp:docPr id="7" name="ShadowBox"/>
                    <a:graphic><a:graphicData uri="{wps}">
                        <wps:wsp>
                            <wps:spPr>
                                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                                <a:solidFill><a:srgbClr val="336699"/></a:solidFill>
                                <a:effectLst>
                                    <a:outerShdw blurRad="38100" dist="50800" dir="2700000">
                                        <a:srgbClr val="112233"><a:alpha val="40000"/></a:srgbClr>
                                    </a:outerShdw>
                                </a:effectLst>
                            </wps:spPr>
                        </wps:wsp>
                    </a:graphicData></a:graphic>
                </wp:inline>
            </w:drawing>"#
        );
        let mut reader = Reader::from_str(&shdw_xml);
        let mut buf = Vec::new();
        let drawing = loop {
            buf.clear();
            match reader.read_event_into(&mut buf).unwrap() {
                Event::Start(e) if matches_local_name(e.name().as_ref(), b"drawing") => {
                    break CT_Drawing::from_xml(&mut reader).unwrap();
                }
                Event::Eof => panic!("missing drawing"),
                _ => {}
            }
        };
        let shdw = drawing
            .inline
            .as_ref()
            .unwrap()
            .shape
            .as_ref()
            .unwrap()
            .outer_shadow
            .as_ref()
            .expect("outerShdw parsed");
        assert_eq!(shdw.blur_rad_emu, 38_100);
        assert_eq!(shdw.dist_emu, 50_800);
        assert_eq!(shdw.dir_60k, 2_700_000);
        assert_eq!(shdw.color.srgb.as_deref(), Some("112233"));
        assert_eq!(shdw.color.alpha, Some(40_000));

        // VML custom path, polyline, curve, and arc lower cleanly into DrawingML <a:custGeom>.
        let vml_xml = r##"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml">
            <w:body><w:p><w:r><w:pict>
                <v:shape style="width:100pt;height:50pt" coordsize="1000,500" fillcolor="#FF0000" strokecolor="#000000">
                    <v:path v="m0,0l1000,0,500,500xe"/>
                </v:shape>
                <v:polyline points="0pt,0pt 40pt,20pt 80pt,0pt" strokecolor="#00AA00"/>
                <v:curve from="0pt,0pt" control1="20pt,40pt" control2="60pt,40pt" to="80pt,0pt" strokecolor="#0000FF"/>
                <v:arc style="width:60pt;height:60pt" startangle="0" endangle="180" strokecolor="#AA00AA"/>
            </w:pict></w:r></w:p></w:body></w:document>"##;
        let doc = crate::document::CT_Document::from_xml(vml_xml.as_bytes()).unwrap();
        let crate::document::BodyContent::Paragraph(p) = doc.body.content[0].as_ref() else {
            panic!("expected paragraph");
        };
        let drawings = p.runs[0].legacy_drawings();
        assert_eq!(drawings.len(), 4, "all 4 VML path primitives must lower");
        fn get_shape(d: &CT_Drawing) -> &CT_Shape {
            d.anchor
                .as_ref()
                .and_then(|a| a.shape.as_ref())
                .or_else(|| d.inline.as_ref().and_then(|i| i.shape.as_ref()))
                .expect("shape")
        }
        let s_path = get_shape(&drawings[0]);
        assert!(
            s_path
                .custom_geom_xml
                .as_deref()
                .is_some_and(|g| g.contains("<a:lnTo>") && g.contains("<a:close/>")),
            "v:path must lower to custGeom with lnTo and close: {:?}",
            s_path.custom_geom_xml
        );
        let s_poly = get_shape(&drawings[1]);
        assert!(
            s_poly.solid_fill.is_none()
                && s_poly
                    .custom_geom_xml
                    .as_deref()
                    .is_some_and(|g| g.contains("<a:lnTo>")),
            "v:polyline defaults to unfilled stroked custGeom"
        );
        let s_curve = get_shape(&drawings[2]);
        assert!(
            s_curve
                .custom_geom_xml
                .as_deref()
                .is_some_and(|g| g.contains("<a:cubicBezTo>")),
            "v:curve must lower to custGeom with cubicBezTo"
        );
        let s_arc = get_shape(&drawings[3]);
        assert!(
            s_arc
                .custom_geom_xml
                .as_deref()
                .is_some_and(|g| g.contains("<a:arcTo")),
            "v:arc must lower to custGeom with arcTo"
        );

        // Non-self-closing <a:outerShdw ...></a:outerShdw> without color child defaults to black "000000".
        let empty_shdw_xml = format!(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <wp:inline xmlns:wp="{wp}" xmlns:a="{a}" xmlns:wps="{wps}" distT="0" distB="0" distL="0" distR="0">
                    <wp:extent cx="914400" cy="457200"/>
                    <wp:docPr id="8" name="EmptyShadowBox"/>
                    <a:graphic><a:graphicData uri="{wps}">
                        <wps:wsp><wps:spPr>
                            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                            <a:effectLst><a:outerShdw blurRad="12700" dist="25400" dir="0"></a:outerShdw></a:effectLst>
                        </wps:spPr></wps:wsp>
                    </a:graphicData></a:graphic>
                </wp:inline>
            </w:drawing>"#
        );
        let mut r2 = Reader::from_str(&empty_shdw_xml);
        let mut b2 = Vec::new();
        let d2 = loop {
            b2.clear();
            match r2.read_event_into(&mut b2).unwrap() {
                Event::Start(e) if matches_local_name(e.name().as_ref(), b"drawing") => {
                    break CT_Drawing::from_xml(&mut r2).unwrap();
                }
                Event::Eof => panic!("missing drawing"),
                _ => {}
            }
        };
        let shdw2 = d2
            .inline
            .as_ref()
            .unwrap()
            .shape
            .as_ref()
            .unwrap()
            .outer_shadow
            .as_ref()
            .expect("non-self-closing outerShdw without child color must default to black");
        assert_eq!(shdw2.color.srgb.as_deref(), Some("000000"));
        assert_eq!(shdw2.dist_emu, 25_400);

        // VML <v:group> unitless polyline/curve keep exact group bounds (no pt_to_coord blowup),
        // and standalone polyline with non-zero margin-left + non-zero min_x adds both offsets.
        let grp_vml_xml = r##"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml">
            <w:body><w:p><w:r><w:pict>
                <v:group style="width:100pt;height:100pt" coordsize="1000,1000">
                    <v:polyline points="100,200 600,200 600,700" strokecolor="#000000"/>
                    <v:curve from="0,0" control1="200,400" control2="600,400" to="800,0" strokecolor="#000000"/>
                </v:group>
                <v:polyline style="position:absolute;margin-left:10pt;margin-top:20pt" points="5pt,15pt 45pt,35pt" strokecolor="#000000"/>
            </w:pict></w:r></w:p></w:body></w:document>"##;
        let grp_doc = crate::document::CT_Document::from_xml(grp_vml_xml.as_bytes()).unwrap();
        let crate::document::BodyContent::Paragraph(gp) = grp_doc.body.content[0].as_ref() else {
            panic!("expected paragraph");
        };
        let gds = gp.runs[0].legacy_drawings();
        assert_eq!(gds.len(), 2);
        let group = gds[0]
            .inline
            .as_ref()
            .and_then(|i| i.group.as_ref())
            .or_else(|| gds[0].anchor.as_ref().and_then(|a| a.group.as_ref()))
            .expect("vml group");
        assert_eq!(
            group.children.len(),
            2,
            "both unitless polyline and curve must survive in group"
        );
        if let GroupChild::Shape { xfrm, .. } = &group.children[0] {
            // In group space (coordsize=1000,1000), polyline [100..600, 200..700] has w=500, h=500 -> 500pt EMU, NOT 500*10!
            assert_eq!(xfrm.ext_cx.0, 500 * 12_700);
            assert_eq!(xfrm.off_x.0, 100 * 12_700);
        } else {
            panic!("expected group child shape");
        }
        let anc_poly = gds[1].anchor.as_ref().expect("positioned polyline");
        assert_eq!(
            anc_poly.pos_h_offset.0,
            15 * 12_700,
            "margin-left (10pt) + min_x (5pt) must combine to 15pt"
        );
        assert_eq!(
            anc_poly.pos_v_offset.0,
            35 * 12_700,
            "margin-top (20pt) + min_y (15pt) must combine to 35pt"
        );
    }

    #[test]
    fn fx558_diagram_rel_ids_and_dsp_sp_tree_parse_transitional_and_strict() {
        let inline_xml = r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                <wp:extent cx="4572000" cy="2286000"/>
                <wp:docPr id="1" name="Diagram 1"/>
                <a:graphic>
                    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
                        <dgm:relIds r:dm="rId27" r:lo="rId28" r:qs="rId29" r:cs="rId30"/>
                    </a:graphicData>
                </a:graphic>
            </wp:inline>
        </w:drawing>"#;
        let mut reader = Reader::from_str(inline_xml);
        let mut buf = Vec::new();
        loop {
            if let Event::Start(e) = reader.read_event_into(&mut buf).unwrap()
                && e.local_name().as_ref() == b"drawing"
            {
                break;
            }
            buf.clear();
        }
        let d1 = CT_Drawing::from_xml(&mut reader).expect("transitional diagram inline");
        assert_eq!(
            d1.inline
                .as_ref()
                .and_then(|i| i.diagram_data_rel_id.as_deref()),
            Some("rId27")
        );

        assert_eq!(
            d1.inline
                .as_ref()
                .and_then(|i| i.diagram_layout_relationship(&crate::text::CT_R::new(""), None)),
            Some("rId28".to_owned())
        );

        let rel_ids = r#"<dgm:relIds r:dm="rId27" r:lo="rId28" r:qs="rId29" r:cs="rId30"/>"#;
        let encoded_prefix = r#"xmlns:layout="http://schemas.openxmlformats.org/officeDocument/2006/relationshi&#x70;s""#;
        let equivalent = rel_ids.replace("r:lo=", &format!("{encoded_prefix} layout:lo="));
        let encoded = inline_xml.replace(rel_ids, &equivalent);
        let mut reader = Reader::from_str(&encoded);
        assert!(matches!(reader.read_event().unwrap(), Event::Start(_)));
        let parsed = CT_Drawing::from_xml(&mut reader).unwrap().inline.unwrap();
        assert_eq!(parsed.diagram_data_rel_id.as_deref(), Some("rId27"));
        assert_eq!(
            parsed.diagram_layout_relationship(&crate::text::CT_R::new(""), None),
            Some("rId28".to_owned())
        );
        for changed in [
            format!(r#"{rel_ids}<dgm:relIds r:lo="rId31"/>"#),
            rel_ids.replace("r:lo=", r#"xmlns:x="urn:producer" x:lo="#),
            rel_ids.replace(
                "r:lo=",
                &format!(r#"{encoded_prefix} layout:lo="rId31" r:lo="#),
            ),
        ] {
            let input = inline_xml.replace(rel_ids, &changed);
            let mut reader = Reader::from_str(&input);
            assert!(matches!(reader.read_event().unwrap(), Event::Start(_)));
            let parsed = CT_Drawing::from_xml(&mut reader).unwrap().inline.unwrap();
            assert_eq!(parsed.diagram_data_rel_id.as_deref(), Some("rId27"));
            assert_eq!(
                parsed.diagram_layout_relationship(&crate::text::CT_R::new(""), None),
                None
            );
        }

        let strict_anchor_xml = r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:dgm="http://purl.oclc.org/ooxml/drawingml/diagram"
                xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships"
                behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1" simplePos="0" relativeHeight="1">
                <wp:simplePos x="0" y="0"/>
                <wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
                <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
                <wp:extent cx="2286000" cy="1143000"/>
                <wp:wrapNone/>
                <wp:docPr id="2" name="Strict Diagram"/>
                <a:graphic>
                    <a:graphicData uri="http://purl.oclc.org/ooxml/drawingml/diagram">
                        <dgm:relIds r:dm="rId36" r:lo="rId37" r:qs="rId38" r:cs="rId39"/>
                    </a:graphicData>
                </a:graphic>
            </wp:anchor>
        </w:drawing>"#;
        let mut reader = Reader::from_str(strict_anchor_xml);
        buf.clear();
        loop {
            if let Event::Start(e) = reader.read_event_into(&mut buf).unwrap()
                && e.local_name().as_ref() == b"drawing"
            {
                break;
            }
            buf.clear();
        }
        let d2 = CT_Drawing::from_xml(&mut reader).expect("strict diagram anchor");
        assert_eq!(
            d2.anchor
                .as_ref()
                .and_then(|a| a.diagram_data_rel_id.as_deref()),
            Some("rId36")
        );

        let data_xml = br#"<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:extLst><dgm:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="rId31"/></dgm:ext></dgm:extLst></dgm:dataModel>"#;
        assert_eq!(
            extract_diagram_drawing_rel_id(data_xml).as_deref(),
            Some("rId31")
        );

        let drawing_xml = br#"<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
            <dsp:spTree>
                <dsp:grpSpPr/>
                <dsp:sp>
                    <dsp:spPr>
                        <a:xfrm rot="5400000"><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm>
                        <a:prstGeom prst="chevron"><a:avLst/></a:prstGeom>
                        <a:solidFill><a:schemeClr val="accent1"/></a:solidFill>
                    </dsp:spPr>
                    <dsp:style>
                        <a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>
                    </dsp:style>
                    <dsp:txBody>
                        <a:bodyPr lIns="12700" tIns="12700" rIns="12700" bIns="12700" anchor="ctr"/>
                        <a:p>
                            <a:pPr algn="ctr"><a:lnSpc><a:spcPct val="90%"/></a:lnSpc></a:pPr>
                            <a:r><a:rPr sz="1400" b="1"/><a:t>STEP ONE</a:t></a:r>
                        </a:p>
                    </dsp:txBody>
                    <dsp:txXfrm rot="-5400000"><a:off x="127000" y="127000"/><a:ext cx="635000" cy="381000"/></dsp:txXfrm>
                </dsp:sp>
            </dsp:spTree>
        </dsp:drawing>"#;
        let group = parse_diagram_drawing(drawing_xml).expect("parse dsp:spTree");
        assert_eq!(
            group.children.len(),
            2,
            "shape with txXfrm must split into geometry shape + counter-rotated text child"
        );
        if let GroupChild::Shape { xfrm, shape } = &group.children[1] {
            assert_eq!(
                xfrm.rot_60k, 0,
                "+90deg + -90deg must counter-rotate to 0deg"
            );
            let body = shape.text_body.as_ref().expect("text body");
            let crate::document::BodyContent::Paragraph(p) = body.content[0].as_ref() else {
                panic!("expected paragraph");
            };
            let rpr = p.runs[0].properties.as_ref().expect("rpr");
            assert_eq!(rpr.color_theme.as_deref(), Some("lt1"));
            assert_eq!(rpr.font_ascii_theme.as_deref(), Some("minorHAnsi"));
            assert_eq!(rpr.sz, Some(crate::units::HalfPoint(28)));
            assert_eq!(rpr.bold, Some(true));
        } else {
            panic!("expected text child shape");
        }

        // Edge cases: <dsp:style> after <dsp:txBody>, bare <a:r> without <a:rPr>,
        // foreign-prefixed attribute rejection, extreme i64 rot/indent without panic,
        // non-finite spcPct rejection, fontRef idx="none", and <dsp:txXfrm> lacking
        // explicit <a:ext> falling back to spPr extents.
        let edge_xml = br#"<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:x="urn:foreign">
            <dsp:spTree>
                <dsp:grpSpPr/>
                <dsp:sp>
                    <dsp:spPr>
                        <a:xfrm rot="9223372036854775807"><a:off x="100" y="200"/><a:ext cx="1270000" cy="635000"/></a:xfrm>
                        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                        <a:solidFill><a:srgbClr val="112233"/></a:solidFill>
                    </dsp:spPr>
                    <dsp:txBody>
                        <a:bodyPr/>
                        <a:p>
                            <a:pPr x:algn="r" indent="-9223372036854775808">
                                <a:lnSpc><a:spcPct val="NaN"/></a:lnSpc>
                            </a:pPr>
                            <a:r><a:t>BARE RUN</a:t></a:r>
                        </a:p>
                    </dsp:txBody>
                    <dsp:style>
                        <a:fontRef idx="major"><a:schemeClr val="lt1"/></a:fontRef>
                    </dsp:style>
                    <dsp:txXfrm rot="1"/>
                </dsp:sp>
                <dsp:sp>
                    <dsp:spPr>
                        <a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="317500"/></a:xfrm>
                        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                    </dsp:spPr>
                    <dsp:style>
                        <a:fontRef idx="none"><a:schemeClr val="dk1"/></a:fontRef>
                    </dsp:style>
                    <dsp:txBody>
                        <a:bodyPr/>
                        <a:p><a:r><a:t>R&amp;D &lt;1&gt; &quot;ok&quot; &apos;s&#x21;<![CDATA[ [raw]]]></a:t></a:r></a:p>
                    </dsp:txBody>
                </dsp:sp>
            </dsp:spTree>
        </dsp:drawing>"#;
        let edge_group = parse_diagram_drawing(edge_xml).expect("edge dsp:spTree must not panic");
        assert_eq!(
            edge_group.children.len(),
            3,
            "txXfrm without explicit ext must fall back to spPr extents instead of dropping text"
        );
        if let GroupChild::Shape { xfrm, shape } = &edge_group.children[1] {
            assert_eq!(xfrm.ext_cx, Emu(1_270_000));
            assert_eq!(xfrm.ext_cy, Emu(635_000));
            let body = shape.text_body.as_ref().expect("text body");
            let crate::document::BodyContent::Paragraph(p) = body.content[0].as_ref() else {
                panic!("expected paragraph");
            };
            let ppr = p.properties.as_ref().expect("ppr");
            assert_eq!(
                ppr.jc, None,
                "foreign x:algn attribute must not override unqualified algn"
            );
            assert_eq!(ppr.ind_hanging, Some(crate::units::Twips(31_680)));
            assert_eq!(
                ppr.line_spacing,
                Some(crate::units::Twips(240)),
                "non-finite spcPct must be ignored instead of producing Twips(0)"
            );
            let rpr = p.runs[0].properties.as_ref().expect("bare run rpr");
            assert_eq!(rpr.color_theme.as_deref(), Some("lt1"));
            assert_eq!(rpr.font_ascii_theme.as_deref(), Some("majorHAnsi"));
        } else {
            panic!("expected fallback text child shape");
        }
        if let GroupChild::Shape { shape, .. } = &edge_group.children[2] {
            let body = shape.text_body.as_ref().expect("none-theme text body");
            let crate::document::BodyContent::Paragraph(p) = body.content[0].as_ref() else {
                panic!("expected paragraph");
            };
            let rpr = p.runs[0].properties.as_ref().expect("none-theme run rpr");
            assert_eq!(rpr.color_theme.as_deref(), Some("dk1"));
            assert_eq!(
                rpr.font_ascii_theme, None,
                "fontRef idx=\"none\" must not force a theme font"
            );
            assert_eq!(rpr.font_hansi_theme, None);
            assert_eq!(
                p.runs[0].text(),
                "R&D <1> \"ok\" 's! [raw]",
                "named entities, numeric char refs, and CDATA must decode intact in SmartArt <a:t>"
            );
        } else {
            panic!("expected none-theme shape child");
        }
    }

    #[test]
    fn fx570_wrap_text_side_parses_and_roundtrips() {
        let parse_wrap_case = |wrap_xml: &str| {
            parse_anchor(&format!(
                r#"distT="0" distB="0" distL="0" distR="0">{ANCHOR_TAIL}{wrap_xml}<wp:docPr id="1" name="WrapTest"/>"#
            ))
        };

        let a_square_left = parse_wrap_case(r#"<wp:wrapSquare wrapText="left"/>"#);
        assert_eq!(a_square_left.wrap, WrapType::Square);
        assert_eq!(a_square_left.wrap_text, WrapTextSide::Left);

        let a_square_right = parse_wrap_case(r#"<wp:wrapSquare wrapText="right"></wp:wrapSquare>"#);
        assert_eq!(a_square_right.wrap, WrapType::Square);
        assert_eq!(a_square_right.wrap_text, WrapTextSide::Right);

        let a_tight_largest = parse_wrap_case(
            r#"<wp:wrapTight wrapText="largest"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapTight>"#,
        );
        assert_eq!(a_tight_largest.wrap, WrapType::Tight);
        assert_eq!(a_tight_largest.wrap_text, WrapTextSide::Largest);

        let a_default = parse_wrap_case(r#"<wp:wrapSquare/>"#);
        assert_eq!(a_default.wrap_text, WrapTextSide::BothSides);

        for (wrap, side) in [
            (WrapType::Square, WrapTextSide::Left),
            (WrapType::Tight, WrapTextSide::Right),
            (WrapType::Through, WrapTextSide::Largest),
            (WrapType::Square, WrapTextSide::BothSides),
        ] {
            let mut anchor = CT_Anchor::background("rId1", 914_400, 914_400);
            anchor.behind_doc = false;
            anchor.wrap = wrap;
            anchor.wrap_text = side;
            let mut buf = Vec::new();
            let mut writer = Writer::new(&mut buf);
            anchor.to_xml(&mut writer).expect("serialize anchor");
            let xml = String::from_utf8(buf).expect("utf8");
            assert!(
                xml.contains(&format!(r#"wrapText="{}""#, side.as_str())),
                "serialized anchor must carry wrapText=\"{}\", got: {xml}",
                side.as_str()
            );
            let wrapped = format!(
                r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{xml}</w:drawing>"#
            );
            let mut reader = NsReader::from_str(&wrapped);
            let mut rbuf = Vec::new();
            loop {
                match reader.read_event_into(&mut rbuf).expect("read") {
                    Event::Start(e) if matches_local_name(e.name().as_ref(), b"anchor") => {
                        let parsed = CT_Anchor::from_xml(&mut reader, &e).expect("reparse");
                        assert_eq!(parsed.wrap, wrap);
                        assert_eq!(parsed.wrap_text, side);
                        break;
                    }
                    Event::Eof => panic!("missing anchor element"),
                    _ => {}
                }
                rbuf.clear();
            }
        }
    }

    #[test]
    fn fx580_strict_blip_and_shape_percentages() {
        let xml = r#"<w:document xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main" xmlns:wp="http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing" xmlns:a="http://purl.oclc.org/ooxml/drawingml/main" xmlns:pic="http://purl.oclc.org/ooxml/drawingml/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="StrictPic"/><a:graphic><a:graphicData uri="http://purl.oclc.org/ooxml/drawingml/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="StrictPic"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId5"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p><w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="2" name="StrictShape"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:gradFill><a:gsLst><a:gs pos="0%"><a:srgbClr val="112233"><a:tint val="60%"/><a:lumMod val="110%"/><a:lumOff val="-15%"/></a:srgbClr></a:gs><a:gs pos="100%"><a:srgbClr val="445566"><a:shade val="75%"/></a:srgbClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></wps:spPr></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>"#;
        let doc = crate::CT_Document::from_xml(xml.as_bytes()).expect("parse strict document");
        let get_drawing = |idx: usize| match doc.body.content[idx].as_ref() {
            crate::BodyContent::Paragraph(para) => match &para.runs[0].content[0] {
                crate::text::RunContent::Drawing(d) => d,
                _ => panic!("expected drawing at para {idx}"),
            },
            _ => panic!("expected para {idx}"),
        };
        assert_eq!(
            get_drawing(0).inline.as_ref().map(|i| i.embed_id.as_str()),
            Some("rId5")
        );
        let grad_shape = get_drawing(1)
            .inline
            .as_ref()
            .and_then(|i| i.shape.as_ref())
            .expect("grad shape");
        let grad = grad_shape.gradient_fill.as_ref().expect("gradient fill");
        assert_eq!(grad.stops.len(), 2);
        assert_eq!(grad.stops[0].pos, 0);
        assert_eq!(grad.stops[1].pos, 100_000);
        assert_eq!(
            grad.stops[0].color.transforms,
            vec![
                ShapeColorTransform::Tint(60_000),
                ShapeColorTransform::LumMod(110_000),
                ShapeColorTransform::LumOff(-15_000),
            ]
        );
        assert_eq!(
            grad.stops[1].color.transforms,
            vec![ShapeColorTransform::Shade(75_000)]
        );
    }

    #[test]
    fn fx586_anchor_layout_in_cell_parsing_and_serialization() {
        let parse_with_attr = |attr: &str| {
            let xml = format!(
                r#"<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                    xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
                    distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" {attr} allowOverlap="1">
                    <wp:simplePos x="0" y="0"/>
                    <wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>
                    <wp:positionV relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionV>
                    <wp:extent cx="914400" cy="457200"/>
                    <wp:wrapNone/>
                    <wp:docPr id="1" name="LicTest"/>
                    <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                        <pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="LicTest"/><pic:cNvPicPr/></pic:nvPicPr>
                        <pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill>
                        <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic>
                    </a:graphicData></a:graphic>
                </wp:anchor>"#
            );
            parse_anchor_direct(&xml)
        };
        assert!(parse_with_attr(r#"layoutInCell="1""#).layout_in_cell);
        assert!(parse_with_attr(r#"layoutInCell="true""#).layout_in_cell);
        assert!(!parse_with_attr(r#"layoutInCell="0""#).layout_in_cell);
        assert!(!parse_with_attr(r#"layoutInCell="false""#).layout_in_cell);
        assert!(!parse_with_attr("").layout_in_cell);

        let mut a = CT_Anchor::background("rId1", 914400, 457200);
        a.layout_in_cell = false;
        let mut buf = Vec::new();
        let mut writer = Writer::new(&mut buf);
        a.to_xml(&mut writer).unwrap();
        let out = String::from_utf8(buf).unwrap();
        assert!(
            out.contains(r#"layoutInCell="0""#),
            "serialized anchor with layout_in_cell=false must emit layoutInCell=\"0\", got: {out}"
        );
    }

    #[test]
    fn fx587_group_alt_content_nested_fallback_simple_pos_and_wp14() {
        // 1. <mc:AlternateContent> inside <wpg:wgp> selects first populated Choice (not second Choice or Fallback)
        //    and falls back to Fallback when Choice has no modeled children.
        let group_xml = r#"<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
            <wp:simplePos x="0" y="0"/>
            <wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>
            <wp:positionV relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionV>
            <wp:extent cx="914400" cy="914400"/>
            <wp:wrapNone/>
            <wp:docPr id="1" name="GrpAlt"/>
            <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
                <wpg:wgp>
                    <wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></wpg:grpSpPr>
                    <mc:AlternateContent>
                        <mc:Choice xmlns:shape="http://schemas.microsoft.com/office/word/2010/wordprocessing&#x53;hape" Requires="shape wps">
                            <wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr></wps:wsp>
                        </mc:Choice>
                        <mc:Choice Requires="wps2">
                            <wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm><a:prstGeom prst="ellipse"/></wps:spPr></wps:wsp>
                        </mc:Choice>
                        <mc:Fallback>
                            <wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm><a:prstGeom prst="triangle"/></wps:spPr></wps:wsp>
                        </mc:Fallback>
                    </mc:AlternateContent>
                    <mc:AlternateContent>
                        <mc:Choice Requires="unknown"><unknown/></mc:Choice>
                        <mc:Fallback>
                            <wps:wsp><wps:spPr><a:xfrm><a:off x="10" y="10"/><a:ext cx="50" cy="50"/></a:xfrm><a:prstGeom prst="diamond"/></wps:spPr></wps:wsp>
                        </mc:Fallback>
                    </mc:AlternateContent>
                </wpg:wgp>
            </a:graphicData></a:graphic>
        </wp:anchor>"#;
        let grp_anchor = parse_anchor_direct(group_xml);
        let group = grp_anchor.group.expect("group must be parsed");
        assert_eq!(group.children.len(), 2);
        match &group.children[0] {
            GroupChild::Shape { shape, .. } => assert_eq!(shape.preset.as_deref(), Some("rect")),
            other => panic!("expected Choice rect shape, got {other:?}"),
        }
        match &group.children[1] {
            GroupChild::Shape { shape, .. } => {
                assert_eq!(shape.preset.as_deref(), Some("diamond"))
            }
            other => panic!("expected Fallback diamond shape, got {other:?}"),
        }

        // 2. parse_alternate_content: nested <mc:AlternateContent> inside Choice + DrawingML Fallback + VML Fallback returns None.
        let nested_alt = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">
                <mc:AlternateContent>
                    <mc:Choice xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" Requires="w14"><w:r/></mc:Choice>
                    <mc:Fallback>
                        <w:drawing>
                            <wp:inline distT="0" distB="0" distL="0" distR="0">
                                <wp:extent cx="914400" cy="457200"/>
                                <wp:docPr id="7" name="FallbackDrawing"/>
                                <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                                    <pic:pic><pic:nvPicPr><pic:cNvPr id="7" name="FallbackDrawing"/><pic:cNvPicPr/></pic:nvPicPr>
                                    <pic:blipFill><a:blip r:embed="rId7"/></pic:blipFill>
                                    <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic>
                                </a:graphicData></a:graphic>
                            </wp:inline>
                        </w:drawing>
                    </mc:Fallback>
                </mc:AlternateContent>
            </mc:Choice>
            <mc:Fallback><w:pict/></mc:Fallback>
        </mc:AlternateContent>"#;
        let parsed_nested = parse_alternate_content(nested_alt.as_bytes(), &[])
            .expect("nested AlternateContent with DrawingML Fallback must parse");
        assert_eq!(parsed_nested.inline.as_ref().unwrap().embed_id, "rId7");

        let vml_only_alt = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <mc:Choice Requires="a14"><w:r/></mc:Choice>
            <mc:Fallback><w:pict/></mc:Fallback>
        </mc:AlternateContent>"#;
        assert!(
            parse_alternate_content(vml_only_alt.as_bytes(), &[]).is_none(),
            "VML-only Fallback must return None so text.rs projects legacy VML without duplication"
        );

        // 3. <wp:anchor simplePos="1"> resolves x/y as Page offsets and clears align/pct.
        let simple_xml = r#"<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
            distT="0" distB="0" distL="0" distR="0" simplePos="1" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
            <wp:simplePos x="127000" y="254000"/>
            <wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>
            <wp:positionV relativeFrom="margin"><wp14:pctPosVOffset>50000</wp14:pctPosVOffset></wp:positionV>
            <wp:extent cx="914400" cy="457200"/>
            <wp:wrapNone/>
            <wp:docPr id="2" name="SimplePos"/>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="SimplePos"/><pic:cNvPicPr/></pic:nvPicPr>
                <pic:blipFill><a:blip r:embed="rId2"/></pic:blipFill>
                <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic>
            </a:graphicData></a:graphic>
        </wp:anchor>"#;
        let simple = parse_anchor_direct(simple_xml);
        assert_eq!(simple.pos_h_relative_from, ST_RelativeFromH::Page);
        assert_eq!(simple.pos_v_relative_from, ST_RelativeFromV::Page);
        assert_eq!(simple.pos_h_offset, Emu(127_000));
        assert_eq!(simple.pos_v_offset, Emu(254_000));
        assert_eq!(simple.pos_h_align, None);
        assert_eq!(simple.pos_v_pct, None);

        // 4. wp14:pctPosHOffset, wp14:pctPosVOffset, wp14:sizeRelH (active > 0) and wp14:sizeRelV (0 = inactive).
        let wp14_xml = r#"<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
            distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
            <wp:simplePos x="0" y="0"/>
            <wp:positionH relativeFrom="margin"><wp14:pctPosHOffset>25000</wp14:pctPosHOffset></wp:positionH>
            <wp:positionV relativeFrom="page"><wp14:pctPosVOffset>-10000</wp14:pctPosVOffset></wp:positionV>
            <wp:extent cx="914400" cy="457200"/>
            <wp:wrapNone/>
            <wp:docPr id="3" name="Wp14"/>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic><pic:nvPicPr><pic:cNvPr id="3" name="Wp14"/><pic:cNvPicPr/></pic:nvPicPr>
                <pic:blipFill><a:blip r:embed="rId3"/></pic:blipFill>
                <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic>
            </a:graphicData></a:graphic>
            <wp14:sizeRelH relativeFrom="margin"><wp14:pctWidth>50000</wp14:pctWidth></wp14:sizeRelH>
            <wp14:sizeRelV relativeFrom="page"><wp14:pctHeight>0</wp14:pctHeight></wp14:sizeRelV>
        </wp:anchor>"#;
        let wp14 = parse_anchor_direct(wp14_xml);
        assert_eq!(wp14.pos_h_pct, Some(25_000));
        assert_eq!(wp14.pos_v_pct, Some(-10_000));
        assert_eq!(wp14.size_rel_h, Some((ST_RelativeFromH::Margin, 50_000)));
        assert_eq!(wp14.size_rel_v, None);
    }

    #[test]
    fn fx588_pattern_fill_canvas_bg_whole_and_cxnsp() {
        let canvas_xml = r#"<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
            distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
            <wp:simplePos x="0" y="0"/>
            <wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>
            <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
            <wp:extent cx="914400" cy="457200"/>
            <wp:wrapNone/>
            <wp:docPr id="10" name="Canvas1"/>
            <a:graphic>
                <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas">
                    <wpc:wpc>
                        <wpc:bg>
                            <a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill>
                        </wpc:bg>
                        <wpc:whole>
                            <a:ln w="12700"><a:solidFill><a:srgbClr val="333333"/></a:solidFill></a:ln>
                        </wpc:whole>
                        <wps:wsp>
                            <wps:cNvSpPr/>
                            <wps:spPr>
                                <a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="228600"/></a:xfrm>
                                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                                <a:pattFill prst="pct25">
                                    <a:fgClr><a:srgbClr val="000000"/></a:fgClr>
                                    <a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr>
                                </a:pattFill>
                            </wps:spPr>
                        </wps:wsp>
                        <wps:cxnSp>
                            <wps:nvCxnSpPr><wps:cNvPr id="11" name="Conn1"/><wps:cNvCxnSpPr/></wps:nvCxnSpPr>
                            <wps:spPr>
                                <a:xfrm><a:off x="457200" y="0"/><a:ext cx="457200" cy="228600"/></a:xfrm>
                                <a:prstGeom prst="line"><a:avLst/></a:prstGeom>
                                <a:ln w="19050"><a:solidFill><a:srgbClr val="CC0000"/></a:solidFill></a:ln>
                            </wps:spPr>
                        </wps:cxnSp>
                    </wpc:wpc>
                </a:graphicData>
            </a:graphic>
        </wp:anchor>"#;
        let anchor = parse_anchor_direct(canvas_xml);
        let group = anchor.group.expect("canvas parsed as group");
        assert_eq!(
            group.children.len(),
            4,
            "canvas must contain bg, whole, pattFill shape, and cxnSp connector"
        );
        match &group.children[0] {
            GroupChild::Shape { xfrm, shape: bg } => {
                assert_eq!(bg.solid_fill.as_deref(), Some("EEEEEE"));
                assert_eq!(xfrm.ext_cx, Emu(914_400));
                assert_eq!(xfrm.ext_cy, Emu(457_200));
            }
            other => panic!("expected bg shape first, got {other:?}"),
        }
        match &group.children[1] {
            GroupChild::Shape { shape: whole, .. } => {
                assert_eq!(whole.stroke_color.as_deref(), Some("333333"));
                assert_eq!(whole.stroke_width_emu, Some(12_700));
            }
            other => panic!("expected whole outline shape second, got {other:?}"),
        }
        match &group.children[2] {
            GroupChild::Shape {
                shape: patt_shape, ..
            } => {
                let patt = patt_shape
                    .pattern_fill
                    .as_ref()
                    .expect("pattern_fill parsed");
                assert_eq!(patt.preset, "pct25");
                assert_eq!(
                    patt.fg_color.as_ref().and_then(|c| c.srgb.as_deref()),
                    Some("000000")
                );
                assert_eq!(
                    patt.bg_color.as_ref().and_then(|c| c.srgb.as_deref()),
                    Some("FFFFFF")
                );
            }
            other => panic!("expected pattern shape third, got {other:?}"),
        }
        match &group.children[3] {
            GroupChild::Shape { shape: conn, .. } => {
                assert_eq!(conn.preset.as_deref(), Some("line"));
                assert_eq!(conn.stroke_color.as_deref(), Some("CC0000"));
                assert_eq!(conn.stroke_width_emu, Some(19_050));
            }
            other => panic!("expected cxnSp connector fourth, got {other:?}"),
        }

        // D3 + D4 + N1: <a:cxnSp> with <a:spPr>, pattern_fill survives <wps:style><a:fillRef>,
        // borderless pattern_fill passes has_renderable_payload, trailing <a:noFill/> clears
        // pattern_fill, and zero-extent authored <wps:wsp> rect is NOT expanded by canvas bg logic.
        let extra_xml = r#"<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
            distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
            <wp:simplePos x="0" y="0"/>
            <wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>
            <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
            <wp:extent cx="914400" cy="457200"/>
            <wp:wrapNone/>
            <wp:docPr id="12" name="CanvasExtra"/>
            <a:graphic>
                <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas">
                    <wpc:wpc>
                        <a:cxnSp>
                            <a:nvCxnSpPr><a:cNvPr id="13" name="AConn"/><a:cNvCxnSpPr/></a:nvCxnSpPr>
                            <a:spPr>
                                <a:xfrm><a:off x="0" y="0"/><a:ext cx="127000" cy="127000"/></a:xfrm>
                                <a:prstGeom prst="line"><a:avLst/></a:prstGeom>
                                <a:ln w="25400"><a:solidFill><a:srgbClr val="00AA00"/></a:solidFill></a:ln>
                            </a:spPr>
                        </a:cxnSp>
                        <wps:wsp>
                            <wps:cNvSpPr/>
                            <wps:spPr>
                                <a:xfrm><a:off x="0" y="0"/><a:ext cx="254000" cy="254000"/></a:xfrm>
                                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                                <a:pattFill prst="pct50">
                                    <a:fgClr><a:srgbClr val="112233"/></a:fgClr>
                                    <a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr>
                                </a:pattFill>
                            </wps:spPr>
                            <wps:style>
                                <a:lnRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef>
                                <a:fillRef idx="1"><a:srgbClr val="FF0000"/></a:fillRef>
                                <a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef>
                                <a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>
                            </wps:style>
                        </wps:wsp>
                        <wps:wsp>
                            <wps:cNvSpPr/>
                            <wps:spPr>
                                <a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm>
                                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                                <a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="000000"/></a:fgClr></a:pattFill>
                                <a:noFill/>
                            </wps:spPr>
                        </wps:wsp>
                    </wpc:wpc>
                </a:graphicData>
            </a:graphic>
        </wp:anchor>"#;
        let extra = parse_anchor_direct(extra_xml);
        let eg = extra.group.expect("extra canvas");
        assert_eq!(eg.children.len(), 3);
        match &eg.children[0] {
            GroupChild::Shape { xfrm, shape } => {
                assert_eq!(xfrm.ext_cx, Emu(127_000));
                assert_eq!(shape.stroke_color.as_deref(), Some("00AA00"));
            }
            other => panic!("expected <a:cxnSp>, got {other:?}"),
        }
        match &eg.children[1] {
            GroupChild::Shape { shape, .. } => {
                assert!(
                    shape.pattern_fill.is_some(),
                    "pattern_fill must survive wps:style"
                );
                assert!(
                    shape.fill_color.is_none() && shape.solid_fill.is_none(),
                    "wps:style fillRef must not overwrite explicit pattern_fill"
                );
                let mut solo_anchor = CT_Anchor::background("", 914_400, 457_200);
                solo_anchor.shape = Some(shape.clone());
                let solo = CT_Drawing {
                    inline: None,
                    anchor: Some(solo_anchor),
                };
                assert!(
                    solo.has_renderable_payload(),
                    "borderless pattern-filled shape must report has_renderable_payload() == true"
                );
            }
            other => panic!("expected styled pattern shape, got {other:?}"),
        }
        match &eg.children[2] {
            GroupChild::Shape { xfrm, shape } => {
                assert!(
                    shape.pattern_fill.is_none(),
                    "explicit <a:noFill/> must clear pattern_fill"
                );
                assert_eq!(
                    xfrm.ext_cx,
                    Emu(0),
                    "authored zero-extent rect with explicit <a:xfrm> must not be expanded to canvas size"
                );
            }
            other => panic!("expected zero-extent noFill shape, got {other:?}"),
        }
    }
}
